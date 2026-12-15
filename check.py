import json
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from pathlib import Path

from deck import Presentation, digest, geometry, pdf_lib, save, plan_hash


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
    tokens = re.findall(r'[+\-]?\d+(?:\.\d+)?(?:[eE][+\-]?\d+)?(?:\s*(?:%|‰|°C|[μmkn]?(?:g|mol)\s*/\s*(?:mL|L|kg)|[μmkn]?m\s*/\s*s|[μmknMG]?Hz|[μmkn]?g|[μmkn]?m|[μmn]?s|[μmn]?L|[kM]?Pa|[mμ]?V|[mμ]?A|[kmM]?W|秒|小时|毫秒|分钟|人|例)(?![a-zA-Z]))?', text)
    return [norm(v) for v in tokens]


def validate_result(case, result):
    errors = []
    if not isinstance(result, dict) or not isinstance(case, dict) or not case.get('output_contract'):
        return ['缺少有效合同或结果对象']
    if case.get('case_id') in (None, '') or result.get('case_id') != case.get('case_id'):
        errors.append('case_id 不匹配')

    schema = case['output_contract']
    if not isinstance(schema, dict):
        return ['合同格式无法识别，需对照原文核验']
    if schema.get('type') == 'object' or isinstance(schema.get('properties'), dict):
        if re.search(r'"\$(?:dynamicRef|ref|recursiveRef)"\s*:\s*"(?!#)', json.dumps(schema)):
            return ['含外部引用，离线不解析，请人工核验']
        try:
            from jsonschema import Draft202012Validator
        except ImportError:
            pass  # 缺少 jsonschema 时退回下方结构检查，不阻断合法交付
        else:
            try:
                Draft202012Validator.check_schema(schema)
                payload = dict(result)
                if 'case_id' not in schema.get('properties', {}) and 'case_id' not in schema.get('required', []):
                    payload.pop('case_id', None)
                errors.extend(f'{e.json_path}: {e.message}' for e in Draft202012Validator(schema).iter_errors(payload))
            except Exception as exc:
                errors.append(f'合同解析失败，需人工核验：{exc}')
            return errors

    def walk(contract, value, prefix=''):
        # 无 jsonschema 时的退回路径：只含 enum/const 的属性也要按取值校验，不能当成对象。
        if isinstance(contract, dict) and 'type' not in contract and ('enum' in contract or 'const' in contract):
            if 'enum' in contract and value not in contract['enum']:
                errors.append(f'{prefix or "result"} 不在枚举范围内')
            if 'const' in contract and value != contract['const']:
                errors.append(f'{prefix or "result"} 应等于 {contract["const"]!r}')
            return
        if isinstance(contract, dict) and 'type' in contract and isinstance(contract['type'], str):
            kind = contract['type']
            types = {'object': dict, 'array': list, 'string': str, 'boolean': bool}
            if kind in types and (not isinstance(value, types[kind]) or kind == 'boolean' and type(value) is not bool):
                errors.append(f'{prefix or "result"} 类型应为 {kind}')
                return
            if kind == 'integer' and type(value) is not int:
                errors.append(f'{prefix or "result"} 类型应为 integer')
                return
            if kind == 'number' and type(value) not in (int, float):
                errors.append(f'{prefix or "result"} 类型应为 number')
                return
            if 'enum' in contract and value not in contract['enum']:
                errors.append(f'{prefix or "result"} 不在枚举范围内')
            if kind == 'object':
                props = contract.get('properties', {})
                for key in contract.get('required', []):
                    if key not in value:
                        errors.append(f'缺少 output_contract 字段: {prefix+"." if prefix else ""}{key}')
                for key, spec in props.items():
                    if key in value:
                        walk(spec, value[key], f'{prefix+"." if prefix else ""}{key}')
                if contract.get('additionalProperties') is False:
                    extras = set(value) - set(props) - ({'case_id'} if not prefix else set())
                    if extras:
                        errors.append(f'{prefix or "result"} 含未声明字段: {sorted(extras)}')
            if kind == 'array' and 'items' in contract:
                for index, item in enumerate(value):
                    walk(contract['items'], item, f'{prefix}[{index}]')
            return
        if isinstance(contract, dict):
            if not isinstance(value, dict):
                errors.append(f'{prefix or "result"} 类型应为 object')
                return
            for key, expected in contract.items():
                path = f'{prefix}.{key}' if prefix else key
                if key not in value:
                    errors.append(f'缺少 output_contract 字段: {path}')
                else:
                    walk(expected, value[key], path)
            extras = set(value) - set(contract) - ({'case_id'} if not prefix else set())
            if extras:
                errors.append(f'{prefix} 含未声明字段: {sorted(extras)}')
        elif isinstance(contract, list):
            if not isinstance(value, list):
                errors.append(f'{prefix} 类型应为 array')
            elif contract:
                for index, item in enumerate(value):
                    walk(contract[0], item, f'{prefix}[{index}]')
        elif contract is None:
            if value is not None:
                errors.append(f'{prefix} 类型应为 null')
        elif isinstance(contract, bool):
            if not isinstance(value, bool):
                errors.append(f'{prefix} 类型应为 boolean')
        elif isinstance(contract, int):
            if type(value) is not int:
                errors.append(f'{prefix} 类型应为 integer')
        elif isinstance(contract, float):
            if type(value) not in (int, float):
                errors.append(f'{prefix} 类型应为 number')
        elif isinstance(contract, str) and not isinstance(value, str):
            errors.append(f'{prefix} 类型应为 string')

    walk(case.get('output_contract', {}), result)
    return errors


def audit_qa(qa, refs):
    errors = []
    for item in qa:
        idx = item.get('ref')
        if type(idx) is not int or not 1 <= idx <= len(refs) or not all(item.get(k) for k in ('q','a','limit')):
            errors.append('问答缺项或引用越界')
            continue
        ref = refs[idx-1]
        quote = norm(ref.get('quote', '')).rstrip('.。!?;')
        claim = norm(item.get('claim', '')).rstrip('.。!?;')
        answer = norm(item['a'])
        clauses = re.split(r'[。!?;]|(?<!\d),|,(?!\d)|\.(?!\d)', quote)
        claim_supported = bool(claim) and (claim == quote or claim in clauses)
        uncertain = re.fullmatch(r'(?:无法|不能)(?:据此)?(?:判断|确定|推断)(?:方向|因果|因果关系|差异是否稳定)?[。.]?', answer)
        if re.search(r'相关|关联|associat|correlat', claim, re.I):
            # 仅筛查明确的反转与因果断言，不把“不能证明因果”当成肯定句。
            for part in re.split(r'[，,。;；!?]|\.(?!\d)', item['a']):
                if re.search(r'不能|无法|不足以|不代表|不意味着|不能据此|\b(?:not|cannot|never)\s+(?:prove|establish|imply|show)\b', part, re.I):
                    continue
                if re.search(r'(?:证明|证实|确定).{0,16}(?:导致|因果)|\b(?:proves?|establishes?)\b.{0,50}\b(?:caused|causes|causation|causality|causal)\b', part, re.I) or (not re.search('notassociated|无关|不相关|无关联', claim, re.I) and re.search(r'\bnot associated\b|并不相关|毫无关联', part, re.I)):
                    errors.append('问答可能把相关性改为因果或否定关联，请复核')
                    break
        pairs = re.split(r'(?<!\d),|,(?!\d)', claim)
        comparison = len(pairs) == 2 and claim in quote and all(numbers(part) for part in pairs) and answer.rstrip('.') == 'exceeds'.join(pairs)
        if comparison:
            values = [re.fullmatch(r'([+-]?\d+(?:\.\d+)?)(.*)', numbers(part)[0]) for part in pairs]
            comparison = all(values) and values[0][2] == values[1][2] and float(values[0][1]) > float(values[1][1])
        if not comparison and (not claim_supported or (claim not in answer and not uncertain)):
            errors.append('问答主张与回答或所引证据不一致')
        if set(numbers(item['a'])) - set(numbers(ref.get('quote', ''))):
            errors.append('问答量值未获所引证据支持')
        if labels(item['a']) - labels(ref.get('quote', '')):
            errors.append('问答图表编号未获所引证据支持')
        if item.get('limit', '').strip() in ('', '未知', '无'):
            errors.append('问答未说明回答边界')
        if re.search('未测量|仅观察相关性|无法判断', claim) and re.search('已证明|必然|一定有效', answer):
            errors.append('问答结论强度与原文冲突')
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
    if evidence.get('plan_hash') != plan_hash(plan):
        errors.append('计划与生成版本不符，请按当前计划重新构建')
    for path, recorded in evidence.get('source_hashes', {}).items():
        current = digest(Path(path)) if Path(path).is_file() else None
        if current != recorded:
            errors.append(f'来源文件与生成时不一致，需重新核验：{path}')
    if len(prs.slides) != plan['count']:
        errors.append('源稿页数错误')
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
        for t in content + [note]:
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
            if int(s.shape_type) == 13:
                try:
                    px, py = s.image.size
                except Exception:
                    errors.append([n,'图片分辨率无法读取',s.name])
                else:
                    # 按 96 dpi 折算显示尺寸：原图像素不足以覆盖显示面积即视为放大。
                    if min(px, py) < 200 or px * 914400 < s.width * 96 or py * 914400 < s.height * 96:
                        errors.append([n,'图片分辨率不足',s.name,f'{px}x{py}px'])
            elif s.has_text_frame and not s.text.strip():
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


if __name__ == '__main__':
    if sys.argv[1:2] == ['contract']:
        issues = validate_result(*(json.loads(Path(p).read_text(encoding='utf-8-sig')) for p in sys.argv[2:4]))
        print(json.dumps(issues, ensure_ascii=False))
        sys.exit(int(bool(issues)))
    sys.exit(check(json.loads(Path(sys.argv[1]).read_text(encoding='utf-8-sig')), Path(sys.argv[2])))
