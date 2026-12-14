import hashlib
import json
import re
import os
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from pathlib import Path

from deck import Presentation, digest, geometry, pdf_lib, save


def norm(s):
    return ''.join(unicodedata.normalize('NFKC', s).split()).replace('−','-')


LABEL = re.compile(r'(?i)(图|表|\bfig(?:ure)?\.?|\btable)\s*((?:[sS]?\d+(?:[.\-]\d+)*(?:\s*\([a-z]\)|[a-z])?|[A-Z])(?=!|[^a-z0-9]|$))')


def labels(s):
    result = set()
    for kind, code in LABEL.findall(s):
        key = '表' if kind.lower() in ('表','table') else '图'
        result.add(key + norm(code).lower().replace('(','').replace(')',''))
    return result


def numbers(s):
    text = unicodedata.normalize('NFKC', LABEL.sub(' ', s)).replace('−','-')
    tokens = re.findall(r'[+\-]?\d+(?:\.\d+)?(?:[eE][+\-]?\d+)?(?:\s*(?:%|‰|°C|[μmknMG]?Hz|[μmkn]?g|[μmkn]?m|[μmn]?s|[μmn]?L|[kM]?Pa|[mμ]?V|[mμ]?A|[kmM]?W|秒|小时|毫秒|分钟|人|例)(?![a-zA-Z]))?', text)
    return [norm(v) for v in tokens]


def validate_result(case, result):
    """按运行时 output_contract 离线核验 result.json。
    合同支持三种形态：JSON Schema（type=object + properties）、
    顶层必填键列表（字符串数组）、嵌套样例（值可含类型标签字符串）。
    未知形态与 $ref 一律拒绝，不猜字段。"""
    errors = []
    type_labels = ('string', 'integer', 'number', 'boolean', 'object', 'array', 'null')
    if not isinstance(case, dict) or not isinstance(result, dict):
        return ['case 或 result 必须是 JSON object']
    case_id = case.get('case_id')
    contract = case.get('output_contract')
    if not isinstance(case_id, str) or not case_id:
        errors.append('case_id 缺失或不匹配')
    if not isinstance(contract, (dict, list)) or not contract:
        return errors + ['output_contract 缺失或未知，无法核验']
    if '$ref' in json.dumps(contract, ensure_ascii=False):
        return errors + ['output_contract 含外部或内部 $ref，离线验证器不能解析']
    if result.get('case_id') != case_id:
        errors.append('case_id 不匹配')
    schema_mode = (isinstance(contract, dict) and contract.get('type') == 'object'
                   and isinstance(contract.get('properties'), dict)
                   and bool({'required', 'additionalProperties'} & set(contract)))
    if schema_mode:
        try:
            from jsonschema import Draft202012Validator
            from jsonschema.exceptions import SchemaError
            from referencing import Registry
        except ImportError:
            return errors + ['jsonschema 依赖缺失，无法离线验证 JSON Schema 合同']
        try:
            Draft202012Validator.check_schema(contract)
            payload = {k: v for k, v in result.items() if k != 'case_id'}
            Draft202012Validator(contract, registry=Registry()).validate(payload)
        except SchemaError as exc:
            return errors + [f'output_contract schema 无效: {exc.message}']
        except Exception as exc:
            if exc.__class__.__name__ == 'ValidationError':
                pointer = '.'.join(str(x) for x in getattr(exc, 'absolute_path', [])).replace('.[', '[')
                errors.append(f'{pointer} {exc.message}'.strip())
            else:
                errors.append(f'output_contract 无法离线验证: {exc}')
        return errors
    if isinstance(contract, list) and all(isinstance(key, str) for key in contract):
        for key in contract:
            if key not in result:
                errors.append(f'缺少 output_contract 字段: {key}')
        return errors

    def path_name(prefix, key):
        return f'{prefix}.{key}' if prefix else key

    def walk(sample, value, prefix):
        if isinstance(sample, dict):
            if not isinstance(value, dict):
                errors.append(f'{prefix or "result"} 类型应为 object')
                return
            for key, child in sample.items():
                if key not in value:
                    errors.append(f'缺少 output_contract 字段: {path_name(prefix,key)}')
                else:
                    walk(child, value[key], path_name(prefix,key))
            extra = set(value) - set(sample) - ({'case_id'} if not prefix else set())
            if extra:
                errors.append(f'{prefix or "result"} 含未声明字段: {sorted(extra)}')
        elif isinstance(sample, list):
            if not isinstance(value, list):
                errors.append(f'{prefix} 类型应为 array')
            elif sample:
                for i, child in enumerate(value):
                    walk(sample[0], child, f'{prefix}[{i}]')
        elif isinstance(sample, bool):
            if type(value) is not bool:
                errors.append(f'{prefix} 类型应为 boolean')
        elif isinstance(sample, int):
            if type(value) is not int:
                errors.append(f'{prefix} 类型应为 integer')
        elif isinstance(sample, float):
            if type(value) not in (int, float):
                errors.append(f'{prefix} 类型应为 number')
        elif sample is None:
            if value is not None:
                errors.append(f'{prefix} 类型应为 null')
        elif isinstance(sample, str) and sample in type_labels:
            check = {'string': lambda x: isinstance(x, str), 'integer': lambda x: type(x) is int,
                     'number': lambda x: type(x) in (int, float), 'boolean': lambda x: type(x) is bool,
                     'object': lambda x: isinstance(x, dict), 'array': lambda x: isinstance(x, list),
                     'null': lambda x: x is None}[sample]
            if not check(value):
                errors.append(f'{prefix} 类型应为 {sample}')
        elif isinstance(sample, str) and not isinstance(value, str):
            errors.append(f'{prefix} 类型应为 string')

    walk(contract, result, '')
    return errors


def audit_qa(qa, refs):
    """问答核对：主张须取自引用原句的完整分句或 supports 短语；
    回答方向不得与证据方向冲突；数字、图表编号、边界量值不得超出引用。"""
    errors = []
    kinds = {'direct_observation', 'reported_result', 'interpretation', 'inference', 'limitation', 'recommendation'}
    positive = ('改善', '提高', '有效', 'improved', 'increased', 'significant')
    negative = ('未测', '没有', '无显著', '未报告', '不支持', '未知', 'not measured', 'no evidence', 'not significant')
    cautious = ('不能断定', '无法判断', '不能推断', 'cannot conclude', 'cannot determine')
    contradictory = ('没有改善', '未改善', '无改善', '证明无效', 'did not improve', 'no improvement')

    def sentence_parts(text):
        return [norm(x) for x in re.split(r'[。！？!?；;\n]+', text) if norm(x)]

    for item in qa:
        idx = item.get('ref')
        if type(idx) is not int or not 1 <= idx <= len(refs) or not all(item.get(k) for k in ('q', 'a', 'limit')):
            errors.append('问答缺项或引用越界')
            continue
        ref = refs[idx-1]
        quote = ref.get('quote', '')
        supports = ref.get('supports', '')
        claim = norm(item.get('claim', ''))
        answer = norm(item['a'])
        q_norm = norm(quote)
        if not claim or not (claim in q_norm or any(claim in part for part in sentence_parts(quote)) or claim in norm(supports)):
            errors.append('问答主张与回答或所引证据不一致；不等于所引证据短语')
        if ref.get('kind') not in kinds:
            errors.append('问答证据 kind 未声明或值不合法')
        evidence = norm(quote + supports)
        if any(x in evidence for x in negative) and any(x in answer for x in positive) and not any(x in answer for x in cautious):
            errors.append('问答回答方向与证据方向冲突')
        if any(x in evidence for x in positive) and any(x in answer for x in contradictory):
            errors.append('问答回答方向与证据方向冲突')
        if set(numbers(item['a'])) - set(numbers(quote)):
            errors.append('问答量值未获所引证据支持')
        if labels(item['a']) - labels(quote):
            errors.append('问答图表编号未获所引证据支持')
        if set(numbers(item.get('limit', ''))) - set(numbers(quote)):
            errors.append('问答边界引入未获证据支持的量值')
        if not item.get('limit', '').strip() or item.get('limit', '').strip() in ('未知', '无'):
            errors.append('问答未说明回答边界')
    return errors


def excerpt(ref):
    path = Path(ref['file'])
    page = ref['page']
    if page < 1 or not ref['loc'].strip() or not ref['quote'].strip():
        raise ValueError('查无明确定位或原句')
    if path.suffix.lower() == '.pdf':
        with pdf_lib().open(str(path)) as doc:
            return doc[page-1].get_text()
    return path.read_text(encoding='utf-8-sig').split('\f')[page-1]


def texts(shapes):
    for s in shapes:
        if s.has_text_frame and s.text.strip():
            yield s.text
        if s.has_table:
            for row in s.table.rows:
                for c in row.cells:
                    if c.text.strip():
                        yield c.text
        if hasattr(s, 'shapes'):
            yield from texts(s.shapes)


def export(src, folder):
    exe = shutil.which('soffice') or shutil.which('libreoffice')
    if exe:
        with tempfile.TemporaryDirectory() as tmp:
            version = subprocess.check_output([exe,'--version'], timeout=12, text=True).strip()
            subprocess.run([exe, '-env:UserInstallation='+Path(tmp).as_uri(), '--headless', '--convert-to', 'pdf',
                            '--outdir', str(folder), str(src)], timeout=100, check=True)
            return version
    if sys.platform == 'win32':
        import win32com.client
        app = win32com.client.Dispatch('PowerPoint.Application')
        deck = app.Presentations.Open(str(src.resolve()), True, False, False)
        try:
            deck.SaveAs(str((folder / src.with_suffix('.pdf').name).resolve()), 32)
            return 'PowerPoint '+app.Version
        finally:
            deck.Close()
    raise RuntimeError('没有可用的 Office 渲染器')


def check(plan, out):
    src = out / (plan['name']+'.pptx')
    prs = Presentation(str(src))
    errors = []
    report = dict(case_id=plan['case_id'], sha256=digest(src), issues=errors, render='未完成', visual='需逐页目检', previews={})
    evidence = json.loads((out/'evidence.json').read_text(encoding='utf-8'))
    if evidence['output_hash'] != report['sha256'] or evidence['base_hash'] != digest(plan['base']):
        errors.append('演示或模板与证据版本不符，需重新建立映射')
    if evidence.get('plan_hash') != hashlib.sha256(json.dumps(plan, ensure_ascii=False, sort_keys=True).encode('utf-8')).hexdigest():
        errors.append('演示计划与证据记录不一致或已过期')
    if len(prs.slides) != plan['count']:
        errors.append('源稿页数错误')
    if plan.get('conclusion_page') is not None and not 1 <= plan['conclusion_page'] <= len(prs.slides):
        errors.append('结论留屏页超出实际页数')
    if not plan.get('goal') or not plan['audience'] or not any(p.get('qa') for p in plan['slides']):
        errors.append('缺少目标、听众或问答')
    report['outline'] = [row['title'] for row in evidence['slides']]
    report['pacing_review'] = [r['page'] for r in evidence['rehearsal'] if r['slack'] > r['estimated']]
    pages = []
    for n, (sl, spec) in enumerate(zip(prs.slides,plan['slides']), 1):
        content = list(texts(sl.shapes))
        pages.append(content)
        note = sl.notes_slide.notes_text_frame.text if sl.has_notes_slide and sl.notes_slide.notes_text_frame else ''
        if not content or sl._element.get('show') in ('0','false'):
            errors.append([n,'空白或隐藏'])
        if not note.strip() or norm(note) in norm(''.join(content)):
            errors.append([n,'备注缺失或复述'])
        if evidence['rehearsal'][n-1]['slack'] < 0:
            errors.append([n,'预计讲稿超时'])
        for key in ('claim','question','strength','uncertainty'):
            if not spec.get(key):
                errors.append([n,'遗漏页级字段',key])
        for qa_error in audit_qa(spec.get('qa', []), spec['refs']):
            errors.append([n, qa_error])
        support = []
        cited = set()
        for ref in spec['refs']:
            try:
                if not ref.get('supports'):
                    errors.append([n,'未指明引用支持哪项内容'])
                original = excerpt(ref)
                if norm(ref['quote']) not in norm(original):
                    errors.append([n, '原句与来源页不符',ref['loc']])
                else:
                    support.extend(numbers(ref['quote']))
                    located = labels(ref['loc'])
                    quoted = labels(ref['quote'])
                    if located - labels(original) or (quoted and located and not quoted.intersection(located)):
                        errors.append([n,'来源图表编号待核',ref['loc']])
                    cited.update(quoted | (located & labels(original)))
            except Exception as exc:
                errors.append([n, '来源无法确认',str(exc)])
        slide_code = set()
        for t in content + [note]:
            slide_code.update(labels(t))
        if any(s.has_table or s.has_chart or int(s.shape_type)==13 for s in sl.shapes) and cited and not any(labels(t) & cited for t in content):
            errors.append([n,'图表来源编号未在页面显示，核对图内标注'])
        for ref in spec['refs']:
            if ref.get('kind') not in ('direct_observation','reported_result','interpretation','inference','limitation','recommendation'):
                errors.append([n,'kind 未声明或值不合法'])
            if not isinstance(ref.get('condition'), str) or not ref.get('condition','').strip():
                errors.append([n,'condition 未声明或为空'])
        for binding in spec.get('bindings', []):
            if type(binding.get('ref')) is not int or not 1 <= binding['ref'] <= len(spec['refs']):
                errors.append([n,'组值引用越界'])
                continue
            expected = norm(binding['pair'])
            quote = norm(spec['refs'][binding['ref']-1]['quote'])
            actual = [norm(t) for t in content]
            actual += [norm(''.join(c.text for c in row.cells)) for sh in sl.shapes if sh.has_table for row in sh.table.rows]
            if not expected or expected not in quote or not any(expected in line for line in actual):
                errors.append([n,'组别与数值配对不符',binding['pair']])
        if not cited and slide_code:
            errors.append([n,'含论文图表标签的页面没有带标签定位的来源'])
        for code in sorted(slide_code - cited):
            errors.append([n,'图表编号缺少对应证据',code])
        for t in content + [note, spec.get('claim', ''), spec.get('question', '')]:
            for val in numbers(t):
                if val not in support:
                    errors.append([n,'逐字核验数字或单位',val])
        bounds = []
        for s in sl.shapes:
            if not (s.has_table or s.has_chart or s.has_text_frame and s.text.strip() or int(s.shape_type)==13):
                continue
            x,y,w,h = geometry(s,prs)
            if None in (x,y,w,h) or min(x,y)<0 or min(w,h)<=0 or max(x+w,y+h)>1.0001:
                errors.append([n,'尺寸或边界异常',s.name])
                continue
            if s.has_text_frame and not s.text.strip():
                continue
            for name,a,b,c,d in bounds:
                dx = min(a+c,x+w)-max(a,x)
                dy = min(b+d,y+h)-max(b,y)
                if dx > .003 and dy > .003 and dx*dy > .02*min(w*h,c*d):
                    errors.append([n,'对象重叠待核',name,s.name])
            bounds.append((s.name,x,y,w,h))
    try:
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            report['renderer'] = export(src,folder)
            pdf = folder / src.with_suffix('.pdf').name
            with pdf_lib().open(str(pdf)) as doc:
                if len(doc) != len(prs.slides):
                    errors.append('导出页数错误')
                fonts = set()
                for n, pg in enumerate(doc,1):
                    text = norm(pg.get_text())
                    for t in pages[n-1]:
                        for line in t.splitlines():
                            if norm(line) not in text:
                                errors.append([n,'导出缺字或顺序待核',line[:70]])
                    fonts.update(f[3] for f in pg.get_fonts())
                    preview = out / f'page-{n:02}.png'
                    pg.get_pixmap(matrix=pdf_lib().Matrix(1.35,1.35)).save(str(preview))
                    report['previews'][preview.name] = digest(preview)
                report['fonts'] = sorted(fonts)
            shutil.copyfile(pdf, out / pdf.name)
            report.update(render='已实际导出', pdf_sha256=digest(pdf))
    except Exception as exc:
        errors.append(['渲染或回读失败',str(exc)])
    save(out/'checks.json',report)
    print(json.dumps(report, ensure_ascii=False))
    return int(bool(errors))


def load_json(path):
    def pairs(items):
        obj = {}
        for key, value in items:
            if key in obj: raise ValueError(f'重复 JSON 键: {key}')
            obj[key] = value
        return obj
    def invalid(value): raise ValueError(f'无效 JSON 值: {value}')
    return json.loads(Path(path).read_text(encoding='utf-8-sig'), object_pairs_hook=pairs, parse_constant=invalid)


def validate_command(case_path, draft_path, out_dir):
    case = load_json(case_path); result = load_json(draft_path)
    errors = validate_result(case, result)
    if errors:
        print(json.dumps(errors, ensure_ascii=False)); return 1
    target = Path(out_dir) / 'result.json'
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, temp = tempfile.mkstemp(prefix='.result-', suffix='.tmp', dir=target.parent)
    try:
        with open(fd, 'w', encoding='utf-8', newline='\n') as stream:
            json.dump(result, stream, ensure_ascii=False, indent=2, allow_nan=False)
            stream.flush(); os.fsync(stream.fileno())
        os.replace(temp, target)
    except Exception:
        try: os.unlink(temp)
        except OSError: pass
        raise
    print(target); return 0


if __name__ == '__main__':
    if len(sys.argv) == 5 and sys.argv[1] == '--result':
        try: sys.exit(validate_command(sys.argv[2], sys.argv[3], sys.argv[4]))
        except Exception as exc: print(str(exc)); sys.exit(1)
    sys.exit(check(load_json(sys.argv[1]), Path(sys.argv[2])))
