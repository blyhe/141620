import json
import re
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
        for qa in spec.get('qa', []):
            idx = qa.get('ref')
            if type(idx) is not int or not 1 <= idx <= len(spec['refs']) or not all(qa.get(k) for k in ('q','a','limit')):
                errors.append([n,'问答缺项或引用越界'])
            elif set(numbers(qa['a'])) - set(numbers(spec['refs'][idx-1]['quote'])):
                errors.append([n,'问答量值未获所引证据支持'])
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


if __name__ == '__main__':
    sys.exit(check(json.loads(Path(sys.argv[1]).read_text(encoding='utf-8-sig')), Path(sys.argv[2])))
