import argparse
import re
import math
import hashlib
import json
import sys
from pathlib import Path

import pptx
from pptx import Presentation
from pptx.util import Pt
from PIL import Image


def pdf_lib():
    try:
        import pymupdf as lib
    except ImportError:
        import fitz as lib
    return lib


def save(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def plan_hash(plan):
    return hashlib.sha256(json.dumps(plan, ensure_ascii=False, sort_keys=True).encode('utf-8')).hexdigest()


def geometry(sh, prs):
    return [round(x / size, 5) if x is not None else None for x, size in zip(
        (sh.left, sh.top, sh.width, sh.height), (prs.slide_width, prs.slide_height) * 2)]


def describe(sh, prs):
    info = dict(id=sh.shape_id, name=sh.name, rect=geometry(sh, prs), type=str(sh.shape_type))
    if sh.is_placeholder:
        info.update(idx=sh.placeholder_format.idx, role=str(sh.placeholder_format.type))
    if sh.has_text_frame:
        info['text'] = sh.text
    if sh.has_table:
        info['rows'] = [[c.text for c in row.cells] for row in sh.table.rows]
    if hasattr(sh, 'shapes'):
        info['children'] = [describe(s, prs) for s in sh.shapes]
    return info


def inventory(path):
    prs = Presentation(str(path))
    layouts = []
    for i, master in enumerate(prs.slide_masters):
        for j, layout in enumerate(master.slide_layouts):
            layouts.append(dict(master=i, layout=j, name=layout.name,
                                shapes=[describe(s, prs) for s in layout.shapes]))
    slides = [dict(old=i, layout=sl.slide_layout.name, shapes=[describe(s, prs) for s in sl.shapes],
                   background=str(sl.background.fill.type),
                   relationships=[dict(type=r.reltype, target=r.target_ref) for r in sl.part.rels.values()],
                   notes=sl.notes_slide.notes_text_frame.text if sl.has_notes_slide and sl.notes_slide.notes_text_frame else '')
              for i, sl in enumerate(prs.slides, 1)]
    return dict(size=[prs.slide_width, prs.slide_height], layouts=layouts, slides=slides)


def inspect(root, out):
    out.mkdir(parents=True, exist_ok=True)
    log = []
    for i, path in enumerate(sorted(root.rglob('*'))):
        if not path.is_file() or out.resolve() in path.resolve().parents:
            continue
        item = dict(file=str(path), sha256=digest(path))
        log.append(item)
        try:
            if path.suffix.lower() == '.pptx':
                item['structure'] = f'{i}-slides.json'
                save(out / item['structure'], inventory(path))
            elif path.suffix.lower() == '.pdf':
                with pdf_lib().open(str(path)) as doc:
                    if doc.needs_pass:
                        raise ValueError('加密文档，未读取')
                    item.update(pages=len(doc), pattern=f'{i}-pNNNN.txt', review=[])
                    for n, page in enumerate(doc, 1):
                        text = page.get_text()
                        (out / f'{i}-p{n:04}.txt').write_text(text, encoding='utf-8')
                        if len(text.strip()) < 50 or '�' in text:
                            item['review'].append(n)
        except Exception as exc:
            item['error'] = str(exc)
    save(out / 'index.json', log)
    print(out / 'index.json')


def rectangle(rect, prs):
    x, y, w, h = rect
    if min(x, y) < 0 or min(w, h) <= 0 or max(x+w, y+h) > 1.000001:
        raise ValueError(f'越界区域 {rect}')
    return tuple(round(v*s) for v, s in zip(rect, (prs.slide_width, prs.slide_height)*2))


def put(sh, spec, prs):
    if isinstance(spec, str):
        spec = {'text': spec}
    if 'rect' in spec:
        sh.left, sh.top, sh.width, sh.height = rectangle(spec['rect'], prs)
    if not sh.has_text_frame:
        raise ValueError(f'{sh.name} 不是文本对象')
    frame = sh.text_frame
    lines = spec['text'].split('\n')
    # 保留原有的段落和首个文字片段样式，避免整框重置主题。
    for i, line in enumerate(lines):
        p = frame.paragraphs[i] if i < len(frame.paragraphs) else frame.add_paragraph()
        if p.runs:
            p.runs[0].text = line
            for run in p.runs[1:]:
                p._p.remove(run._r)
        else:
            p.text = line
        for br in p._p.xpath('./a:br'):
            p._p.remove(br)
        if spec.get('pt'):
            p.runs[0].font.size = Pt(spec['pt'])
    for p in frame.paragraphs[len(lines):]:
        frame._txBody.remove(p._p)


def add_box(sl, spec, prs):
    x, y, w, h = rectangle(spec['rect'], prs)
    if 'table' in spec:
        rows = spec['table']
        if not rows or not rows[0] or any(len(r) != len(rows[0]) for r in rows):
            raise ValueError('表格不规则')
        sh = sl.shapes.add_table(len(rows), len(rows[0]), x, y, w, h)
        for i, row in enumerate(rows):
            for j, val in enumerate(row):
                cell = sh.table.cell(i, j)
                cell.text = str(val)
                cell.text_frame.paragraphs[0].font.size = Pt(spec.get('pt', 18))
    elif 'image' in spec:
        with Image.open(spec['image']) as im:
            a, b = im.size
        k = min(w/a, h/b)
        sh = sl.shapes.add_picture(spec['image'], int(x+(w-a*k)/2), int(y+(h-b*k)/2), int(a*k), int(b*k))
    else:
        sh = sl.shapes.add_textbox(x, y, w, h)
        sh.text_frame.word_wrap = True
        sh.text_frame.auto_size = None
        put(sh, {'pt': 18, **spec}, prs)
    if 'name' in spec:
        sh.name = spec['name']


def build(plan, out):
    out.mkdir(parents=True, exist_ok=True)
    prs = Presentation(plan['base'])
    pages = plan['slides']
    if not pages or len(pages) != plan['count']:
        raise ValueError('页数与计划不一致')
    reserve = plan.get('reserve', 0)
    if reserve < 0 or any(p['seconds'] <= 0 or p.get('pause', 0) < 0 for p in pages) or sum(p['seconds'] for p in pages) + reserve > plan['seconds']:
        raise ValueError('超时或未分配讲解时间')
    old = list(prs.slides)
    order = []
    mode = plan.get('mode') or ('adapt' if any('from' in p for p in pages) else 'edit' if any('old' in p for p in pages) else 'new')
    if mode not in ('new','edit','adapt'):
        raise ValueError('模式须为 new、edit 或 adapt')
    if mode == 'edit':
        omitted = set(range(1,len(old)+1)) - {p.get('old') for p in pages}
        if omitted != {int(k) for k,v in plan.get('drop', {}).items() if v.strip()}:
            raise ValueError(f'须逐页说明删页理由，实际遗漏页 {sorted(omitted)}')
    origins = {}
    if mode == 'adapt':
        for page in pages:
            path, sep, number = page.get('from','').rpartition('#')
            if not sep or not number.isdigit() or not Path(path).is_file():
                raise ValueError('迁移页须标明实际来源：起始稿路径#页码')
            if path not in origins:
                origins[path] = {'sha256':digest(path), 'pages':len(Presentation(path).slides)}
            if not 1 <= int(number) <= origins[path]['pages']:
                raise ValueError('迁移来源页不存在')
    for n, page in enumerate(pages, 1):
        if not page['refs'] or not page['change'].strip():
            raise ValueError(f'第 {n} 页缺少来源或修改说明')
        if 'old' in page and not 1 <= page['old'] <= len(old):
            raise ValueError(f'无此原页 {page["old"]}')
        note = page.get('notes', '')
        if 'old' in page and 'notes' not in page:
            inherited = old[page['old']-1]
            note = inherited.notes_slide.notes_text_frame.text if inherited.has_notes_slide and inherited.notes_slide.notes_text_frame else ''
        estimate = math.ceil(len(re.findall(r'[\u3400-\u9fff]', note))/4 +
                             len(re.findall(r'[A-Za-z]+|\d+', note))*60/130 + page.get('pause', 0))
        if estimate > page['seconds']:
            raise ValueError(f'第 {n} 页讲稿估算 {estimate} 秒，大于分配的 {page["seconds"]} 秒')
        if 'old' in page:
            if not 1 <= page['old'] <= len(old):
                raise ValueError(f'无此原页 {page["old"]}')
            sl = old[page['old']-1]
        else:
            sl = prs.slides.add_slide(prs.slide_masters[page.get('master', 0)].slide_layouts[page['layout']])
        if sl.slide_id in order:
            raise ValueError('同一原页不可重复引用')
        order.append(sl.slide_id)
        for idx, text in page.get('slots', {}).items():
            put(sl.placeholders[int(idx)], text, prs)
        shapes = {s.shape_id: s for s in sl.shapes}
        for idx, text in page.get('replace', {}).items():
            put(shapes[int(idx)], text, prs)
        for box in page.get('boxes', []):
            if 'old' in page and 'table' in box and any(s.has_table and all(a is not None and abs(a-b)<0.001 for a,b in zip(geometry(s,prs),box['rect'])) for s in sl.shapes):
                raise ValueError(f'第 {n} 页同位置已有表格，请编辑原表，勿重复添加')
            add_box(sl, box, prs)
        if 'notes' in page:
            sl.notes_slide.notes_text_frame.text = page['notes']
    # 全部新页创建完再移除旧页，避免重用被引用的页部件名称。
    ids = prs.slides._sldIdLst
    nodes = {int(el.id): el for el in ids}
    for key, el in nodes.items():
        ids.remove(el)
        if key not in order:
            prs.part.drop_rel(el.rId)
    for key in order:
        ids.append(nodes[key])
    target = out / (plan['name']+'.pptx')
    if target.resolve() == Path(plan['base']).resolve():
        raise ValueError('禁止覆盖输入')
    prs.save(str(target))
    proof = dict(case_id=plan['case_id'], plan_hash=plan_hash(plan), audience=plan['audience'], base=plan['base'],
                 decision=dict(page=plan.get('conclusion_page', len(pages)), answer=pages[-1]['claim'], goal=plan.get('goal')),
                 mode=mode, origins=origins, drop=plan.get('drop', {}),
                 seconds=sum(p['seconds'] for p in pages), budget=plan['seconds'],
                 base_hash=digest(plan['base']), output_hash=digest(target),
                 python=sys.version.split()[0], pptx=pptx.__version__, slides=[])
    for n, (page, sl) in enumerate(zip(pages, Presentation(str(target)).slides), 1):
        proof['slides'].append(dict(page=n, layout=sl.slide_layout.name,
            layout_part=str(sl.slide_layout.part.partname), master_part=str(sl.slide_layout.slide_master.part.partname),
            objects=[describe(s, prs) for s in sl.shapes],
            title=sl.shapes.title.text if sl.shapes.title is not None else page.get('claim', ''),
            notes=sl.notes_slide.notes_text_frame.text if sl.has_notes_slide and sl.notes_slide.notes_text_frame else '',
            **{k:page[k] for k in ('seconds','refs','change','from','old','uncertainty','claim') if k in page}))
    conclusion_page = plan.get('conclusion_page', len(pages))
    if type(conclusion_page) is not int or not 1 <= conclusion_page <= len(pages):
        raise ValueError('结论页须位于实际页数范围内')
    proof['qa_index'] = [dict(page=row['page'], loc=qa.get('loc', spec.get('refs', [{}])[qa.get('ref',1)-1].get('loc','')) if type(qa.get('ref',1)) is int and 1 <= qa.get('ref',1) <= len(spec.get('refs',[])) else '', **qa) for spec, row in zip(pages, proof['slides']) for qa in spec.get('qa', [])]
    end = 0
    proof.update(goal=plan.get('goal'), reserve=plan.get('reserve', 0), talk_budget=plan['seconds']-plan.get('reserve', 0), rehearsal=[])
    for spec, row in zip(pages, proof['slides']):
        end += spec['seconds']
        note = row['notes']
        estimate = math.ceil(len(re.findall(r'[\u3400-\u9fff]', note))/4 +
                             len(re.findall(r'[A-Za-z]+|\d+', note))*60/130 + spec.get('pause', 0))
        row.update({k:spec.get(k) for k in ('claim','question','strength','uncertainty','qa')})
        proof['rehearsal'].append(dict(page=row['page'], end=end, estimated=estimate,
                                       slack=spec['seconds']-estimate))
    save(out / 'evidence.json', proof)
    print(target)


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('action', choices=['inspect','build'])
    parser.add_argument('source', type=Path)
    parser.add_argument('out', type=Path)
    args = parser.parse_args()
    if args.action == 'inspect':
        inspect(args.source, args.out)
    else:
        build(json.loads(args.source.read_text(encoding='utf-8-sig')), args.out)
