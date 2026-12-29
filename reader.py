"""DOCX -> список страниц (элементы редактора). Только базовый шаблон."""
import base64, html, posixpath, re, zipfile
import xml.etree.ElementTree as ET

from paginate import CAPTION, SIDES, VERTICAL, number_toc, paginate, fit_cover

NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'}
BREAK = object()
# 1.0 = кегль как в Word (14 pt -> 19). Меньше 1.0 — мельче и меньше страниц.
FONT_RATIO = 1.0
EM = '\u2003'  # широкий пробел: не схлопывается в HTML и держит отступ
VOWELS = 'аеёиоуыэюя'

def pixel_size(data):
    """Ширина и высота PNG, GIF или JPEG из заголовка файла."""
    if data[:8] == b'\x89PNG\r\n\x1a\n':
        return int.from_bytes(data[16:20], 'big'), int.from_bytes(data[20:24], 'big')
    if data[:3] == b'GIF':
        return int.from_bytes(data[6:8], 'little'), int.from_bytes(data[8:10], 'little')
    pos = 2
    while data[:2] == b'\xff\xd8' and pos + 9 < len(data) and data[pos] == 0xFF:
        if 0xC0 <= data[pos + 1] <= 0xCF and data[pos + 1] not in (0xC4, 0xC8, 0xCC):
            return int.from_bytes(data[pos + 7:pos + 9], 'big'), int.from_bytes(data[pos + 5:pos + 7], 'big')
        pos += 2 + int.from_bytes(data[pos + 2:pos + 4], 'big')

def hyphenate(text):
    """Мягкие переносы, чтобы длинные слова не обрезались в узких ячейках."""
    def split(match):
        word, out = match[0], ''
        last = 0
        for i in range(2, len(word) - 2):
            if (word[i - 1].lower() in VOWELS and i - last >= 3
                    and any(c.lower() in VOWELS for c in word[i:])
                    and word[i].lower() not in 'ьъый'):
                out += word[last:i] + '\xad'
                last = i
        return out + word[last:]
    return re.sub(r'[А-Яа-яЁё]{7,}', split, text)

def q(name):
    p, n = name.split(':')
    return '{%s}%s' % (NS[p], n)

def val(node, path, default=None):
    found = node.find(path, NS) if node is not None else None
    return default if found is None else found.get(q('w:val'), '1')

def each(v):
    return dict.fromkeys(('lg', 'tb', 'mb'), v)

def box():
    return each(dict.fromkeys('lrtb', 'default'))

def element(kind, size=16, align='left', bold=False, **extra):
    return dict(type=kind, fontSize=each(size), fontWeight=each('font-bold' if bold else 'default'),
                align=each(align), padding=box(), margin=box(), color=each('#000000'),
                lineHeight=each(120), letterSpacing=each(0), **extra)

class Docx:
    def __init__(self, path):
        with zipfile.ZipFile(path) as z:
            self.files = {n: z.read(n) for n in z.namelist()}
        self.doc = self.xml('word/document.xml')
        self.styles = {s.get(q('w:styleId')): s for s in self.xml('word/styles.xml').findall('w:style', NS)}
        self.rels = {r.get('Id'): r.get('Target') for r in self.xml('word/_rels/document.xml.rels')}
        self.numbering = self.xml('word/numbering.xml')
        self.counters = {}
        size = self.doc.find('.//w:sectPr/w:pgSz', NS)
        mar = self.doc.find('.//w:sectPr/w:pgMar', NS)
        twips = 9638
        if size is not None and mar is not None:
            twips = int(size.get(q('w:w'))) - int(mar.get(q('w:left'))) - int(mar.get(q('w:right')))
        self.width = twips * 635  # ширина полосы набора в EMU
        styles = self.xml('word/styles.xml')
        self.default_p = styles.find('w:docDefaults/w:pPrDefault/w:pPr', NS)
        self.default_r = styles.find('w:docDefaults/w:rPrDefault/w:rPr', NS)
        self.default_style = next((k for k, v in self.styles.items() if v.get(q('w:type')) == 'paragraph'
                                   and v.get(q('w:default')) == '1'), None)

    def xml(self, name):
        return ET.fromstring(self.files[name]) if name in self.files else ET.Element('empty')

    def chain(self, style_id):
        """Стиль и его родители, начиная с ближайшего."""
        seen = set()
        while style_id in self.styles and style_id not in seen:
            seen.add(style_id)
            yield self.styles[style_id]
            style_id = val(self.styles[style_id], 'w:basedOn')

    def sources(self, p):
        """pPr по приоритету: абзац, стиль и родители, настройки документа."""
        style = val(p, 'w:pPr/w:pStyle') or self.default_style
        found = [p.find('w:pPr', NS), *(s.find('w:pPr', NS) for s in self.chain(style)), self.default_p]
        return [f for f in found if f is not None]

    def prop(self, p, path):
        for source in self.sources(p):
            found = val(source, path)
            if found is not None:
                return found

    def attr(self, p, tag, name, extra=None):
        """Атрибут из w:ind или w:spacing с учётом наследования."""
        sources = self.sources(p)
        if extra is not None:
            sources.insert(1, extra)  # отступы уровня списка
        for source in sources:
            node = source.find('w:' + tag, NS)
            if node is not None and node.get(q('w:' + name)) is not None:
                return int(node.get(q('w:' + name)))
        return 0

    def font_size(self, p, run):
        style = val(p, 'w:pPr/w:pStyle') or self.default_style
        for source in [run, *self.chain(style)]:
            found = val(source, 'w:rPr/w:sz')
            if found is not None:
                return round(int(found) * 2 / 3 * FONT_RATIO)  # полупункты -> px
        return round(int(val(self.default_r, 'w:sz', 20)) * 2 / 3 * FONT_RATIO)

    def style_name(self, p):
        style = self.styles.get(val(p, 'w:pPr/w:pStyle'))
        return (val(style, 'w:name') or '').lower()

    def line_height(self, p):
        """Межстрочный интервал Word в процентах CSS (одинарный = 115%)."""
        line = self.attr(p, 'spacing', 'line')
        return round(line / 240 * 115) if line else 115

    def level(self, p):
        """Описание уровня списка этого абзаца."""
        num_id = self.prop(p, 'w:numPr/w:numId')
        if num_id in (None, '0'):
            return None
        aid = val(self.numbering.find(f"w:num[@w:numId='{num_id}']", NS), 'w:abstractNumId')
        level = int(self.prop(p, 'w:numPr/w:ilvl') or 0)
        return self.numbering.find(f"w:abstractNum[@w:abstractNumId='{aid}']/w:lvl[@w:ilvl='{level}']", NS)

    def indent(self, p, size):
        """Отступ первой строки (абзацный или положение маркера), в широких пробелах."""
        lvl = self.level(p)
        extra = lvl.find('w:pPr', NS) if lvl is not None else None
        first = self.attr(p, 'ind', 'firstLine', extra)
        hanging = self.attr(p, 'ind', 'hanging', extra)
        if extra is not None and hanging:
            first = 0
        start = (self.attr(p, 'ind', 'left', extra) or self.attr(p, 'ind', 'start', extra)) + first - hanging
        return EM * min(6, max(0, round(start / 15 / size)))

    def bold(self, p, run):
        for source in [run, *self.chain(val(p, 'w:pPr/w:pStyle'))]:
            found = val(source, 'w:rPr/w:b')
            if found is not None:
                return found not in ('0', 'false')
        return False

    def number(self, p):
        num_id, level = self.prop(p, 'w:numPr/w:numId'), int(self.prop(p, 'w:numPr/w:ilvl') or 0)
        if num_id in (None, '0'):
            return ''
        num = self.numbering.find(f"w:num[@w:numId='{num_id}']", NS)
        aid = val(num, 'w:abstractNumId')
        levels = {int(l.get(q('w:ilvl'))): l for l in self.numbering.findall(f"w:abstractNum[@w:abstractNumId='{aid}']/w:lvl", NS)}
        if level not in levels:
            return ''
        counts = self.counters.setdefault(aid, {})
        counts[level] = counts.get(level, int(val(levels[level], 'w:start', 1)) - 1) + 1
        for deeper in [k for k in counts if k > level]:
            del counts[deeper]
        if val(levels[level], 'w:numFmt') == 'bullet':
            mark = val(levels[level], 'w:lvlText', '')
            if mark in ('\uf02d', '-'):
                return '– '
            return {'–': '– ', '—': '— ', 'o': '◦ ', '\uf0a7': '▪ '}.get(mark, '• ')
        text = val(levels[level], 'w:lvlText', '')
        for i, lvl in levels.items():
            n, fmt = counts.get(i, int(val(lvl, 'w:start', 1))), val(lvl, 'w:numFmt')
            letters = {'lowerLetter': 'abcdefghijklmnopqrstuvwxyz', 'russianLower': 'абвгдежзиклмнопрстуфхцчшщэюя'}.get(fmt)
            text = text.replace(f'%{i + 1}', letters[(n - 1) % len(letters)] if letters else str(n))
        return text + ' ' if text else ''

    def image(self, drawing):
        blip, extent = drawing.find('.//a:blip', NS), drawing.find('.//wp:extent', NS)
        target = self.rels.get(blip.get(q('r:embed'))) if blip is not None else None
        if not target:
            return None
        name = posixpath.normpath(posixpath.join('word', target)).lstrip('/')
        ext = name.rsplit('.', 1)[-1].lower().replace('jpg', 'jpeg')
        width = 100 if extent is None else max(5, min(100, round(int(extent.get('cx')) * 100 / self.width)))
        src = f'data:image/{ext};base64,' + base64.b64encode(self.files[name]).decode()
        pixels = pixel_size(self.files[name])
        crop = drawing.find('.//a:srcRect', NS)
        if crop is not None and pixels and any(int(crop.get(k, 0)) for k in 'ltrb'):
            # обрезка из Word: SVG-рамка вокруг исходной картинки (в долях 1/100000)
            left, top, right, bottom = (int(crop.get(k, 0)) / 100000 for k in 'ltrb')
            w, h = pixels
            view = (w * left, h * top, w * (1 - left - right), h * (1 - top - bottom))
            svg = ('<svg xmlns="http://www.w3.org/2000/svg" width="%.0f" height="%.0f" viewBox="%.1f %.1f %.1f %.1f">'
                   % (view[2], view[3], *view) + f'<image href="{src}" width="{w}" height="{h}"/></svg>')
            src = 'data:image/svg+xml;base64,' + base64.b64encode(svg.encode()).decode()
            pixels = view[2], view[3]
        # браузер рисует картинку по её пикселям, а не по рамке Word
        if pixels:
            ratio = pixels[1] / max(1, pixels[0])
        else:
            ratio = 0.75 if extent is None else int(extent.get('cy')) / max(1, int(extent.get('cx')))
        return {'type': 'img', 'src': src, 'width': each(width), 'ratio': ratio}

    def runs(self, p):
        """Поток абзаца: (текст, жирный), картинки и разрывы страниц."""
        for run in p.iter(q('w:r')):
            for node in run:
                if node.tag == q('w:t'):
                    yield node.text or '', self.bold(p, run)
                elif node.tag == q('w:tab'):
                    yield '\t', self.bold(p, run)
                elif node.tag == q('w:br') and node.get(q('w:type')) == 'page':
                    yield BREAK
                elif node.tag in (q('w:br'), q('w:cr')):
                    yield '\n', False
                elif node.tag == q('w:drawing'):
                    image = self.image(node)
                    if image:
                        yield image

    def paragraph(self, p, cover):
        """Возвращает элементы абзаца; BREAK означает новую страницу."""
        level = re.match(r'heading (\d)', self.style_name(p))
        jc = self.prop(p, 'w:jc')
        align = {'center': 'center', 'right': 'right', 'end': 'right', 'both': 'justify',
                 'distribute': 'justify'}.get(jc, 'left')
        if cover and self.attr(p, 'ind', 'left') >= 4000:
            align = 'right'
        run = next((r for r in p.iter(q('w:r')) if r.find('w:t', NS) is not None), None)
        if run is None:
            run = p.find('w:pPr', NS)
        size = self.font_size(p, run)
        indent = self.indent(p, size) if align in ('left', 'justify') else ''
        out, pieces = [], []
        if self.prop(p, 'w:pageBreakBefore') not in (None, '0', 'false'):
            out.append(BREAK)
        prefix = self.number(p)

        def flush(keep_empty=False):
            nonlocal prefix, pieces, indent
            text = ''.join(t for t, _ in pieces)
            if text.strip():
                out.append(self.text_element(pieces, indent + prefix, align, level, cover, size))
                prefix = indent = ''
            elif keep_empty:
                out.append(self.blank(size))
            pieces = []

        had_content = False
        for item in self.runs(p):
            if item is BREAK or isinstance(item, dict):
                flush()
                if isinstance(item, dict):
                    item['align'] = each('left' if align == 'justify' else align)
                    had_content = True
                else:
                    had_content = True
                out.append(item)
            elif item[0] == '\n' and not level:
                flush(True)
            else:
                pieces.append((' ', item[1]) if item[0] == '\n' else item)
                had_content = had_content or bool(item[0].strip())
        flush(not had_content)
        # Рисунок (или ряд), занимающий почти всю строку, в Word выглядит
        # центрованным, даже если абзац выровнен по ширине или по левому краю.
        images = [i for i in out if isinstance(i, dict) and i['type'] == 'img']
        if align in ('left', 'justify') and images:
            first = self.attr(p, 'ind', 'firstLine') * 635 * 100 / self.width
            if first + sum(i['width']['lg'] for i in images) >= 85:
                for image in images:
                    image['align'] = each('center')
        out = self.image_rows(out)
        height = each(self.line_height(p))
        for el in out:
            if isinstance(el, dict) and el['type'] != 'img':
                for text in el.get('elements', [el]):
                    text['lineHeight'] = height
        # интервалы «перед» и «после» — пустой строкой нужной высоты
        for name, place in (('before', 0), ('after', len(out))):
            gap = self.attr(p, 'spacing', name) // 15
            if gap >= 8 and had_content:
                out.insert(place, self.blank(14, round(gap / 14 * 100)))
        return out

    @staticmethod
    def image_rows(items):
        """Соседние рисунки абзаца, умещающиеся по ширине, ставятся в один ряд."""
        out, row = [], []
        def flush():
            if len(row) > 1:
                count = len(row)
                widest = max(i['width']['lg'] for i in row)
                scale = min(count, 100 / widest)  # пропорции между рисунками сохраняются
                for image in row:
                    image['width'] = each(max(5, int(image['width']['lg'] * scale)))
                side = row[0]['align']['lg']
                out.append({'type': 'div', 'images': True, 'direction': each('row'),
                            'justifyContent': each({'left': 'flex-start', 'right': 'flex-end'}.get(side, side)), 'alignItems': each('flex-end'),
                            'gap': each(0), 'elements': list(row)})
            else:
                out.extend(row)
            row.clear()
        for item in items:
            if isinstance(item, dict) and item['type'] == 'img':
                if sum(i['width']['lg'] for i in row) + item['width']['lg'] > 102:
                    flush()
                row.append(item)
            else:
                flush()
                out.append(item)
        flush()
        return out

    def blank(self, size=14, line=173):
        el = element('text', size, parts=[self.part('&nbsp;')])
        el['lineHeight'] = each(line)
        return el

    @staticmethod
    def part(content, bold=False, size=14):
        if not bold:
            return {'type': 'text', 'content': content}
        return {'type': 'span', 'content': content, 'fontSize': each(size),
                'fontWeight': each('font-bold'), 'color': each('#000000')}

    def text_element(self, pieces, prefix, align, level, cover, size):
        plain = ''.join(t for t, _ in pieces)
        if level:
            n = min(int(level[1]), 3)
            return element('h', size, align, True, headingType=f'h{n}',
                           content=html.escape(prefix[:len(prefix) - len(prefix.lstrip(EM))]
                                                + ' '.join((prefix.lstrip(EM) + plain).split()), quote=False))
        # «Подготовил: <табуляции> Фамилия» -> подпись слева, фамилия справа
        signature = cover and re.fullmatch(r'\s*(\S.*?)\s*\t{2,}\s*(\S[^\t]*?)\s*', plain)
        if signature:
            left = re.sub(r'\s+:', ':', signature[1])
            columns = [element('text', size, side, parts=[self.part(html.escape(value))])
                       for side, value in (('left', left), ('right', signature[2]))]
            return {'type': 'div', 'direction': each('row'), 'justifyContent': each('space-between'),
                    'alignItems': each('flex-start'), 'gap': each(0), 'elements': columns}
        merged = [[prefix, False]] if prefix else []
        for text, bold in pieces:
            if merged and merged[-1][1] == bold:
                merged[-1][0] += text
            else:
                merged.append([text, bold])
        parts = [self.part(html.escape(t.replace('\t', EM * 3), quote=False), b, size) for t, b in merged]
        return element('text', size, align, parts=parts)

    def table(self, tbl):
        grid = [int(g.get(q('w:w'), 0)) for g in tbl.findall('w:tblGrid/w:gridCol', NS)]
        # ширины столбцов из Word в долях от 1 до 6
        unit = max(min(grid, default=1), max(grid, default=1) / 6) or 1
        many = len(grid) >= 5
        rows, images, aligns, sizes = [], [], [], []
        for tr in tbl.findall('w:tr', NS):
            cols, ratios, column = [], [], 0
            for tc in tr.findall('w:tc', NS):
                lines = []
                for p in tc.iter(q('w:p')):
                    items = [i for i in self.runs(p) if i is not BREAK]
                    images += [dict(i, align=each('center')) for i in items if isinstance(i, dict)]
                    line = ''.join(i[0] for i in items if isinstance(i, tuple))
                    lines.append(line)
                    if line.strip():
                        aligns.append({'center': 'center', 'right': 'right', 'end': 'right'}.get(
                            self.prop(p, 'w:jc'), 'left'))
                        sizes.append(self.font_size(p, p.find('.//w:r', NS)))
                text = ' '.join(' '.join(lines).split())
                cols.append({'type': 'val', 'value': html.escape(hyphenate(text), quote=False)})
                span = int(val(tc, 'w:tcPr/w:gridSpan', 1))
                width = sum(grid[column:column + span])
                ratios.append(str(max(1, min(12, round(width / unit)))) if width else str(span))
                column += span
            rows.append({'cols': cols, 'columnRatio': ratios})
        size = max(set(sizes), key=sizes.count) if sizes else 16
        font = {'lg': 13, 'tb': 11, 'mb': 9} if many else {'lg': size, 'tb': 14, 'mb': 12}
        align = max(set(aligns), key=aligns.count) if aligns else 'left'
        return [element('tbl', content=rows, contentFontSize=font, contentAlign=each(align)), *images]

    def blocks(self, node):
        for child in node:
            if child.tag in (q('w:p'), q('w:tbl')):
                yield child
            elif child.tag != q('w:sectPr'):
                yield from self.blocks(child)

    @staticmethod
    def is_empty(el):
        return el['type'] == 'text' and all(p['content'] == '&nbsp;' for p in el['parts'])

    @staticmethod
    def margins(content, side, vertical='default'):
        padding = {device: {'l': side if device == 'lg' else small, 'r': side if device == 'lg' else small,
                            't': vertical if device == 'lg' or vertical == 'default' else small,
                            'b': vertical if device == 'lg' or vertical == 'default' else small}
                   for device, small in (('lg', side), ('tb', 3), ('mb', 1))}
        return {'type': 'div', 'direction': each('col'), 'justifyContent': each('flex-start'),
                'alignItems': each('stretch'), 'gap': each(0), 'padding': padding, 'elements': content}

    def pages(self):
        pages, toc = [[]], None
        cover_words = r'министерств|минобр|университет|институт|колледж|техникум|академи'
        first_text = ''
        caption_end = False
        has_cover = False
        for node in self.blocks(self.doc.find('w:body', NS)):
            if len(pages) == 1:
                first_text += ''.join(node.itertext())
            cover = len(pages) == 1 and bool(re.search(cover_words, first_text, re.I))
            has_cover = has_cover or cover
            if node.tag == q('w:tbl'):
                pages[-1] += [*self.table(node), self.blank()]
                toc = None
                continue
            entry = re.match(r'toc (\d)', self.style_name(node))
            if entry:
                items = list(self.runs(node))
                line = ''.join(i[0] for i in items if isinstance(i, tuple)).strip()
                found = re.match(r'(.*?)\t\s*(\d+)$', line, re.S)
                if found:
                    if toc is None:
                        toc = {'type': 'toc', 'items': [], 'levels': {}}
                        pages[-1].append(toc)
                    row = {'title': html.escape(' '.join(found[1].split()), quote=False), 'page': int(found[2]), 'children': []}
                    depth = int(entry[1])
                    parents = [r for d, r in toc['levels'].items() if d < depth]
                    (parents[-1]['children'] if parents else toc['items']).append(row)
                    toc['levels'] = {d: r for d, r in toc['levels'].items() if d < depth} | {depth: row}
                    continue
            caption = CAPTION.match(''.join(t.text or '' for t in node.iter(q('w:t'))))
            for item in self.paragraph(node, cover):
                if item is BREAK:
                    if pages[-1]:
                        pages.append([])
                    toc, cover = None, False
                else:
                    if (caption_end and not self.is_empty(item) and item['type'] != 'img'):
                        pages[-1].append(self.blank())  # отступ после подписи
                    caption_end = False
                    pages[-1].append(item)
            # подпись под рисунком: после неё нужен отступ
            if caption and len(pages[-1]) > 1 and any(e['type'] == 'img' for e in pages[-1][-3:]):
                caption_end = True

        flows = [p for p in pages if not all(map(self.is_empty, p))]
        for flow in flows:
            for el in flow:
                el.pop('levels', None)
        if has_cover and flows:
            fit_cover(flows[0], lambda: self.blank(14, 115))
        laid_out = paginate(flows, has_cover)
        self.missing = number_toc(laid_out)
        result = []
        for index, content in enumerate(laid_out):
            if not (has_cover and index == 0):  # боковые поля, кроме титульной
                content = [self.margins(content, SIDES[1])]
                content = [self.margins(content, SIDES[0], VERTICAL)]
            result.append({'type': 'page', 'template': 'base', 'elements': content,
                           'commonPadding': {'lg': 5, 'tb': 4, 'mb': 3}})
        counter = 0
        def ids(el):
            nonlocal counter
            counter += 1
            el['id'] = f'element-{counter}'
            el['visibility'] = each(True)
            for child in el.get('elements', []):
                ids(child)
        for page in result:
            ids(page)
        return result