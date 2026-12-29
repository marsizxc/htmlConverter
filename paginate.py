"""Разбивка на страницы A4 по расчётной высоте: шрифт, интервал, поля Word."""
import copy, html, re


SCALE = 23.7648 / 19
PAGE = {'width': round((1001 - 2 * 25.0156) / SCALE),    # область текста
        'height': round((1415 - 2 * 25.0156) / SCALE)}
# Поля на всех страницах, кроме титульной, поверх 24 px самой страницы.
# Значения отступов редактора: 1..7 = 4, 8, 12, 16, 24, 32, 40 px.
SIDES = (7, 5)  # два вложенных блока: 40 + 24 px, всего с каждого бока 88 px
VERTICAL = 7    # сверху и снизу ещё 40 px, всего 64 px
PX = (0, 4, 8, 12, 16, 24, 32, 40)
UNIT = 25.0156 / 24 / SCALE  # px стилей редактора -> единицы расчёта
FULL_WIDTH, FULL_HEIGHT = PAGE['width'], PAGE['height']
TEXT_WIDTH = FULL_WIDTH - 2 * round(sum(PX[n] for n in SIDES) * UNIT)
TEXT_HEIGHT = FULL_HEIGHT - 2 * round(PX[VERTICAL] * UNIT)
RESERVE = 10  # запас внизу страницы
FONT_SCALE = 1.0

# Ширины символов шрифта Inter в долях кегля.
_W = {
    0.24: 'ijl',
    0.27: 'I',
    0.28: ' ',
    0.29: '.,:!',
    0.3: ';',
    0.33: 't',
    0.35: '▪◦',
    0.36: '()[]/',
    0.37: 'f',
    0.38: 'r',
    0.41: '1',
    0.44: '“”г',
    0.46: '-',
    0.47: '"т',
    0.49: 'з',
    0.5: '–',
    0.51: '?',
    0.53: 's',
    0.54: 'к',
    0.55: 'хяkxz',
    0.56: '•авуьavy',
    0.57: '7сэJLc',
    0.58: '«»Гелчёe',
    0.59: '5бийнпFhnu',
    0.6: 'ЕоцЁEo',
    0.61: '2дрbdgpq',
    0.62: '3689З',
    0.63: '0УZ',
    0.64: 'РЯъPRS',
    0.65: '4БВТЬBT',
    0.66: '+',
    0.67: 'КK',
    0.68: 'ХXY',
    0.69: 'АфAV',
    0.7: 'Ч',
    0.72: 'ЦD',
    0.73: 'СЭC',
    0.74: 'НПыHU',
    0.75: 'ИЙЛGN',
    0.76: 'ОOQ',
    0.77: 'м',
    0.81: 'ж',
    0.82: 'ДЪшw',
    0.83: 'Ф',
    0.84: 'щю',
    0.88: 'Ыm',
    0.9: 'МM',
    0.95: '№',
    0.96: 'ЖШ',
    0.97: 'Щ',
    0.98: '%',
    0.99: 'W',
    1.0: '—\u2003',
    1.01: 'Ю',
}
WIDTHS = {c: w for w, chars in _W.items() for c in chars}

CAPTION = re.compile(r'^\s*(Рисунок|Рис\.|Таблица)\s*\d')

def wrap(text, size, width):
    """Позиции начала строк при переносе по словам."""
    starts, used, pos = [0], 0.0, 0
    for token in re.findall(r'[^ ]+ *| +', text):
        word = token.rstrip(' ')
        w = sum(WIDTHS.get(c, 0.6) for c in word) * size * FONT_SCALE
        space = (len(token) - len(word)) * 0.28 * size * FONT_SCALE
        if used and used + w > width:
            starts.append(pos)
            used = 0.0
        used += w + space
        pos += len(token)
    return starts

def plain(el):
    raw = el['content'] if el['type'] == 'h' else ''.join(p['content'] for p in el['parts'])
    return html.unescape(raw).replace('\xa0', ' ')

def is_blank(el):
    return el['type'] == 'text' and not plain(el).strip(' ')

def is_picture(el):
    """Рисунок или ряд рисунков."""
    return el['type'] == 'img' or bool(el.get('images'))

def pictures(elements):
    for el in elements:
        if el['type'] == 'img':
            yield el
        elif el.get('images'):
            yield from el['elements']

def line_px(el):
    return el['fontSize']['lg'] * el['lineHeight']['lg'] / 100

def height(el):
    t = el['type']
    if t in ('text', 'h'):
        bold = 1.06 if t == 'h' else 1
        return len(wrap(plain(el), el['fontSize']['lg'] * bold, PAGE['width'])) * line_px(el)
    if el.get('images'):
        cell = PAGE['width'] / len(el['elements'])
        return max(cell * i['width']['lg'] / 100 * i['ratio'] for i in el['elements']) + 4
    if t == 'div':
        return max(map(line_px, el['elements']))
    if t == 'img':
        return PAGE['width'] * el['width']['lg'] / 100 * el['ratio'] + 4
    if t == 'tbl':
        return sum(row_height(el, r) for r in el['content'])
    def rows(items, level=0):
        return sum(len(wrap(html.unescape(i['title']), 16, PAGE['width'] - 60 - 20 * level)) * 19.2 + 7
                   + rows(i['children'], level + 1) for i in items)
    return rows(el['items'])

def row_height(tbl, row):
    size, total = tbl['contentFontSize']['lg'], sum(map(int, row['columnRatio'])) or 1
    lines = []
    for col, ratio in zip(row['cols'], row['columnRatio']):
        text = html.unescape(col['value']).replace('\xad', '')
        lines.append(len(wrap(text, size, max(20, PAGE['width'] * int(ratio) / total - 10))))
    return max(lines, default=1) * size * 1.2 + 6

def cut(el, index):
    head, tail, pos = copy.deepcopy(el), copy.deepcopy(el), 0
    head['parts'], tail['parts'] = [], []
    tail['id'] = el.get('id')
    for part in el['parts']:
        text = html.unescape(part['content'])
        a = max(0, min(len(text), index - pos))
        for target, piece in ((head, text[:a]), (tail, text[a:])):
            if piece:
                target['parts'].append(dict(part, content=html.escape(piece, quote=False)))
        pos += len(text)
    return head, tail

def split_text(el, room):
    starts = wrap(plain(el), el['fontSize']['lg'], PAGE['width'])
    fit = min(int(room // line_px(el)), len(starts) - 2)
    return cut(el, starts[fit]) if fit >= 2 else None

def is_caption(el, after=False):
    if el['type'] != 'text' or is_blank(el):
        return False
    # под рисунком подписью считается и любая строка по центру
    return bool(CAPTION.match(plain(el))) or after and el['align']['lg'] == 'center'

def group(flow):
    out, i = [], 0
    def skip_blank(k):
        while k < len(flow) and is_blank(flow[k]):
            k += 1
        return k
    while i < len(flow):
        el = flow[i]
        picture = is_picture(el)
        if not picture and el['type'] != 'tbl':
            out.append(el)
            i += 1
            continue
        end = i + 1
        while True:
            k = skip_blank(end)
            if picture and k < len(flow) and is_picture(flow[k]):
                end = k + 1
            else:
                break
        block = flow[i:end]
        k = skip_blank(end)
        if k < len(flow) and is_caption(flow[k], after=picture):
            table_of_next = (picture and plain(flow[k]).lstrip().startswith('Таблица'))
            if not table_of_next:
                block += flow[end:k + 1]
                end = k + 1
        if el['type'] == 'tbl':
            back = len(out) - 1
            while back >= 0 and is_blank(out[back]):
                back -= 1
            if back >= 0 and out[back]['type'] == 'text' and CAPTION.match(plain(out[back])) \
                    and plain(out[back]).lstrip().startswith('Таблица'):
                block = out[back:] + block
                del out[back:]
        if block[-1]['type'] == 'text':
            block[-1]['_caption'] = True  # после подписи нужен отступ
        out.append({'type': 'group', 'elements': block})
        i = end
    return out

def block_height(el):
    if el['type'] == 'group':
        return sum(map(height, el['elements']))
    return height(el)

def shrink(block, room, least):
    rows = [e for e in block['elements'] if is_picture(e)]
    total = sum(map(height, rows))
    if not total:
        return False
    ratio = (room - (block_height(block) - total) - 4 * len(rows)) / total
    if ratio < least:
        return False
    if ratio < 1:
        for e in pictures(rows):
            e['width'] = dict.fromkeys(e['width'], max(5, int(e['width']['lg'] * ratio)))
    return True

def split_table(block, room):
    items = block['elements']
    at = next((n for n, e in enumerate(items) if e['type'] == 'tbl'), None)
    if at is None:
        return None
    table, rows = items[at], items[at]['content']
    used, fit = sum(map(height, items[:at])), 0
    for row in rows[:-1]:
        used += row_height(table, row)
        if used > room:
            break
        fit += 1
    if fit < 2:
        return None
    head = items[:at] + [dict(table, content=rows[:fit])]
    tail = [dict(table, content=rows[fit:])] + items[at + 1:]
    return head, {'type': 'group', 'elements': tail}

def fill_before_figure(queue, room):
    figure, filled = queue.pop(0), []
    while queue and queue[0]['type'] == 'text':
        need = height(queue[0])
        if need <= room:
            filled.append(queue.pop(0))
            room -= need
            continue
        parts = split_text(queue[0], room)
        if parts:
            filled.append(parts[0])
            queue[0] = parts[1]
        break
    queue.insert(0, figure)
    return filled

def paginate(flows, cover=False):
    pages, limit = [], PAGE['height'] - RESERVE
    for number, flow in enumerate(flows):
        title = cover and number == 0
        PAGE['width'] = FULL_WIDTH if title else TEXT_WIDTH
        PAGE['height'] = FULL_HEIGHT if title else TEXT_HEIGHT
        limit = PAGE['height'] - RESERVE
        queue, page, used = group(flow), [], 0.0
        def close():
            nonlocal page, used
            if any(not is_blank(e) for e in page):
                pages.append(page)
            page, used = [], 0.0
        while queue:
            el = queue.pop(0)
            if not page and is_blank(el) and pages:
                continue  # пустая строка в начале страницы не нужна
            if page and page[-1].get('_caption') and el['type'] == 'text' and not is_blank(el):
                gap = dict(page[-1], parts=[{'type': 'text', 'content': '&nbsp;'}],
                           lineHeight=dict.fromkeys(('lg', 'tb', 'mb'), 115))
                del gap['_caption']
                queue.insert(0, el)
                el = gap
            need, room = block_height(el), limit - used
            if el['type'] == 'h' and page and room < need + 3 * 28:
                close(); queue.insert(0, el); continue
            if need <= room:
                page += el['elements'] if el['type'] == 'group' else [el]
                used += need
                continue
            if el['type'] == 'text':
                parts = split_text(el, room)
                if parts:
                    page.append(parts[0]); close(); queue.insert(0, parts[1])
                    continue
            if el['type'] == 'group':
                if shrink(el, room, 0.75):  # чуть уменьшить и оставить здесь
                    page += el['elements']; used = limit
                    continue
                if page:
                    figure = any(map(is_picture, el['elements']))
                    queue.insert(0, el)
                    if figure and room > 60:
                        page += fill_before_figure(queue, room)
                    else:
                        parts = split_table(el, room) if need > limit else None
                        if parts:
                            queue.pop(0)
                            page += parts[0]
                            queue.insert(0, parts[1])
                    close()
                    continue
                parts = split_table(el, room)
                if parts:
                    page += parts[0]; close(); queue.insert(0, parts[1])
                    continue
                shrink(el, room, 0.05)
                page += el['elements']; used = limit
                continue
            if page:
                close(); queue.insert(0, el)
            else:
                page.append(el); used = limit  # больше страницы: оставить целиком
        close()
    for page in pages:
        for el in page:
            el.pop('_caption', None)
    return pages

def fit_cover(page, make_blank):
    while page and is_blank(page[-1]):
        page.pop()
    if not page:
        return
    limit = PAGE['height'] - RESERVE
    while sum(map(height, page)) > limit:
        runs, start = [], None
        for i, el in enumerate(page):
            if is_blank(el):
                start = i if start is None else start
            elif start is not None:
                runs.append((i - start, start))
                start = None
        if not runs:
            break
        del page[max(runs)[1]]  # строка из самого большого промежутка
    blank = make_blank()
    spare = limit - sum(map(height, page))
    page[-1:-1] = [copy.deepcopy(blank) for _ in range(max(0, int(spare // height(blank))))]

def key(title):
    title = re.sub(r'^\s*[\d.]+', '', html.unescape(title))
    return re.sub(r'\W', '', title).casefold()

def number_toc(pages):
    tocs, headings, texts = [], {}, {}
    for number, page in enumerate(pages, 1):
        for el in page:
            if el['type'] == 'toc':
                tocs.append(el)
            elif tocs and el['type'] in ('h', 'text'):  # титульный лист не в счёт
                (headings if el['type'] == 'h' else texts).setdefault(key(plain(el)), number)
    found = {**texts, **headings}
    missing = []
    def walk(rows):
        for row in rows:
            if key(row['title']) in found:
                row['page'] = found[key(row['title'])]
            else:
                missing.append(html.unescape(row['title']))
            walk(row['children'])
    for toc in tocs:
        walk(toc['items'])
    return missing