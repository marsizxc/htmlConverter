"""Элементы -> HTML. Повторяет разметку helpElementRender редактора."""
D = ('lg', 'tb', 'mb')

def cls(prefix, v):
    return ' '.join(f'{prefix}-{d}-{v[d]}' for d in D if v[d] != 'default')

def spacing(prefix, v):
    return ' '.join(f'{prefix}-{d}-{s}-{v[d][s]}' for d in D for s in 'lrtb' if v[d][s] != 'default')

def var(name, v, unit=''):
    return ' '.join(f'--{name}-{d}: {v[d]}{unit};' for d in D)

def join(*parts):
    return ' '.join(p for p in parts if p)

def render(el):
    t = el['type']
    kids = ''.join(render(c) for c in el.get('elements', []))
    if t == 'page':
        return (f'<div id="{el["id"]}" data-element-type="page" data-element-container data-element-template="base" '
                f'class="page base {cls("common-padding", el["commonPadding"])}">{kids}</div>\n')
    if t == 'div':
        c = join(spacing('p', el['padding']) if 'padding' in el else '', cls('direction', el['direction']), cls('justify-content', el['justifyContent']),
                 cls('align-items', el['alignItems']), cls('gap', el['gap']), 'flex')
        return f'<div id="{el["id"]}" data-element-type="div" data-element-container class="{c}">{kids}</div>\n'
    if t in ('text', 'h'):
        c = join(cls('fz', el['fontSize']), spacing('p', el['padding']), spacing('m', el['margin']),
                 cls('fw', el['fontWeight']), cls('text-align', el['align']), 'adaptive-color w-100')
        s = join(var('color', el['color']), var('lineHeight', el['lineHeight'], '%'),
                 var('letterSpacing', el['letterSpacing'], '%'))
        if t == 'h':
            tag = el['headingType']
            return f'<{tag} id="{el["id"]}" data-element-type="h" class="{c}" style="{s}">{el["content"]}</{tag}>\n'
        body = ''
        for i, p in enumerate(el['parts']):
            src = p if p['type'] == 'span' else el
            pc = join(cls('fz', src['fontSize']), cls('fw', src['fontWeight']), 'adaptive-color')
            body += (f'<span data-element-part-type="{p["type"]}" data-element-part-index="{i}" class="{pc}" '
                     f'style="{var("color", src["color"])}">{p["content"]}</span>')
        return f'<p id="{el["id"]}" data-element-type="text" class="{c}" style="{s}">{body}</p>\n'
    if t == 'toc':
        def items(rows, level=0):
            out = ''
            for r in rows:
                sub = f'<div class="toc-children">{items(r["children"], level + 1)}</div>' if r['children'] else ''
                out += (f'<div class="toc-item"><div class="toc-row level-{level}"><span class="toc-title">{r["title"]}</span>'
                        f'<span class="toc-dots"></span><span class="toc-page">{r["page"]}</span></div>{sub}</div>\n')
            return out
        return f'<div id="{el["id"]}" class="toc" data-element-type="toc">{items(el["items"])}</div>\n'
    if t == 'img':
        side = {'center': 'center', 'right': 'flex-end', 'left': 'flex-start'}
        just = ' '.join(f'justify-content-{d}-{side[el["align"][d]]}' for d in D)
        return (f'<div id="{el["id"]}" data-element-type="img" class="image-html flex flex-1 {just}">'
                f'<div class="flex flex-col items-center adaptive-width" style="{var("width", el["width"], "%")}">'
                f'<img src="{el["src"]}" alt="Изображение" class="adaptive-aspect-ratio" style="width: 100%; height: auto"/></div></div>\n')
    if t == 'tbl':
        rows = ''.join('<div class="table-row">' + ''.join(
            f'<div class="table-col value ratio-{ratio} {join(cls("fz", el["contentFontSize"]), cls("text-align", el["contentAlign"]))}">{col["value"]}</div>'
            for col, ratio in zip(row['cols'], row['columnRatio'])) + '</div>' for row in el['content'])
        return f'<div id="{el["id"]}" data-element-type="tbl" class=""><div class="editor-table">{rows}</div></div>\n'
    raise ValueError(t)


CSS = '''@import url("https://fonts.googleapis.com/css2?family=Inter:wght@400;700&display=swap");
body{background:#ddd;margin:0;font-family:Inter,sans-serif}
.page{background:#fff;width:800px;height:1131px;margin:16px auto;padding:20px;box-sizing:border-box;zoom:1.2508}
p,h1,h2,h3{margin:0;line-height:var(--lineHeight-lg)}.flex{display:flex}.direction-lg-col{flex-direction:column}.p-lg-l-7{padding-left:33.33px}.p-lg-r-7{padding-right:33.33px}.p-lg-l-5{padding-left:20px}.p-lg-r-5{padding-right:20px}.p-lg-t-7{padding-top:33.33px}.p-lg-b-7{padding-bottom:33.33px}.flex-1{flex:1 1 0;min-width:0}.flex-col{flex-direction:column}
.direction-lg-row{flex-direction:row}.justify-content-lg-space-between{justify-content:space-between}
.justify-content-lg-center{justify-content:center}.justify-content-lg-flex-end{justify-content:flex-end}
.justify-content-lg-flex-start{justify-content:flex-start}.items-center{align-items:center}.align-items-lg-flex-end{align-items:flex-end}.w-100{width:100%}
.text-align-lg-left{text-align:left}.text-align-lg-center{text-align:center}.text-align-lg-right{text-align:right}
.text-align-lg-justify{text-align:justify}.fw-lg-font-bold{font-weight:bold}.adaptive-width{width:var(--width-lg)}
.toc{font-size:16px}.toc-row{display:flex;gap:5px;align-items:baseline;margin-top:7px;line-height:1.2}.toc-dots{flex:1;border-bottom:1px dotted}
.toc-children{padding-left:20px}.editor-table{width:100%}.table-row{display:flex}
.table-col{border:1px solid #000;padding:2px 4px;min-width:0;overflow-wrap:anywhere;hyphens:auto;line-height:1.2}
''' + ''.join(f'.fz-lg-{n}{{font-size:{n}px}}' for n in range(8, 41)) + ''.join(
    f'.ratio-{n}{{flex:{n} 1 0}}' for n in range(1, 13))