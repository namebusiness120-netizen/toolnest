#!/usr/bin/env python3
"""PDF -> DOCX / XLSX.  Usage: convert.py docx|xlsx in.pdf out [--per-page]
Exit codes: 0 ok, 2 no text (scanned), 3 too many pages."""
import io
import re
import sys
from collections import Counter

import pdfplumber
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

MAX_PAGES = 100
BULLET = re.compile(r'^\s*(?:[•▪◦‣●○■□➢►✓\uf0b7\uf0a7]|\(cid:127\)|[-–*](?=\s))\s*')
NUMBER = re.compile(r'^\s*(?:\d{1,3}|[a-zA-Z])[.)]\s+')
PAGENO = re.compile(r'^\W*(?:(?:page|pg\.?)\s*\d+(?:\s*(?:of|/)\s*\d+)?|\d+\s*(?:of|/)\s*\d+|\d{1,3})\W*$', re.I)
BAD_XML = re.compile(r'[^\x09\x0a\x0d\x20-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]')


class NoText(Exception):
    pass


class TooMany(Exception):
    pass


def clean(s):
    return BAD_XML.sub('', s)


# ---------------------------------------------------------------- reading
def read_words(page):
    # x_tolerance_ratio: word gap is judged against the font size, so words do not merge
    words = page.dedupe_chars().extract_words(
        x_tolerance_ratio=0.15, y_tolerance=3, extra_attrs=['fontname', 'size', 'non_stroking_color'],
        keep_blank_chars=False, use_text_flow=False)
    for w in words:
        f = w['fontname'].split('+')[-1].lower()
        w['bold'] = any(k in f for k in ('bold', 'black', 'heavy', 'semibd', 'demi'))
        w['italic'] = 'italic' in f or 'oblique' in f
        w['underline'] = False
        w['text'] = clean(w['text'].replace('(cid:127)', '\u2022'))
    return [w for w in words if w['text']]


def group_lines(words):
    lines = []
    for w in sorted(words, key=lambda w: ((w['top'] + w['bottom']) / 2, w['x0'])):
        mid = (w['top'] + w['bottom']) / 2
        if lines and abs(mid - lines[-1]['mid']) <= max(2.5, w['size'] * 0.45):
            lines[-1]['words'].append(w)
        else:
            lines.append({'words': [w], 'mid': mid})
    for ln in lines:
        ws = ln['words']
        ws.sort(key=lambda w: w['x0'])
        ln.update(x0=ws[0]['x0'], x1=max(w['x1'] for w in ws), top=min(w['top'] for w in ws),
                  bottom=max(w['bottom'] for w in ws), size=max(w['size'] for w in ws),
                  text=' '.join(w['text'] for w in ws))
    return lines


def segments(line, factor=1.1):
    """Split a line into cells wherever the gap is much wider than a space."""
    segs = []
    for w in line['words']:
        if segs and w['x0'] - segs[-1]['x1'] <= w['size'] * factor:
            segs[-1]['words'].append(w)
            segs[-1]['x1'] = max(segs[-1]['x1'], w['x1'])
        else:
            segs.append({'words': [w], 'x0': w['x0'], 'x1': w['x1']})
    return segs


def margin_noise(pages_lines, heights):
    """ids of page-number / repeated header-footer lines in the top and bottom margins."""
    seen = Counter()
    zone = []
    for lines, h in zip(pages_lines, heights):
        keys = set()
        for ln in lines:
            if ln['top'] < h * 0.07 or ln['bottom'] > h * 0.93:
                key = re.sub(r'\d+', '#', ln['text'].strip().lower())
                zone.append((ln, key))
                keys.add(key)
        seen.update(keys)
    n = len(pages_lines)
    drop_num, drop_rep = set(), set()
    kept_once = set()
    for ln, key in zone:
        if PAGENO.match(ln['text'].strip()):
            drop_num.add(id(ln))
        elif n > 2 and seen[key] >= max(3, int(n * 0.6)):
            if key in kept_once:          # keep the first copy so no information is lost
                drop_rep.add(id(ln))
            kept_once.add(key)
    return drop_num | drop_rep


def ruled_tables(page, words):
    out = []
    for t in page.find_tables():
        xs = merge_edges([c[0] for c in t.cells] + [c[2] for c in t.cells])
        ys = merge_edges([c[1] for c in t.cells] + [c[3] for c in t.cells])
        if len(xs) < 3 or len(ys) < 2:       # a single box is a frame, not a table
            continue
        cells = []
        for x0, top, x1, bottom in t.cells:
            r0, r1, c0, c1 = nearest(ys, top), nearest(ys, bottom), nearest(xs, x0), nearest(xs, x1)
            inside = [w for w in words if x0 - 1 <= (w['x0'] + w['x1']) / 2 < x1 + 1
                      and top - 1 <= (w['top'] + w['bottom']) / 2 < bottom + 1]
            if r1 > r0 and c1 > c0:
                cells.append((r0, c0, r1, c1, group_lines(inside)))
        out.append({'type': 'table', 'bbox': t.bbox, 'top': t.bbox[1], 'xs': xs,
                    'rows': len(ys) - 1, 'cols': len(xs) - 1, 'cells': cells, 'ruled': True})
    return out


def merge_edges(vals):
    out = []
    for v in sorted(vals):
        if not out or v - out[-1] > 2:
            out.append(v)
    return out


def nearest(edges, v):
    return min(range(len(edges)), key=lambda i: abs(edges[i] - v))


def inside(w, box):
    cx, cy = (w['x0'] + w['x1']) / 2, (w['top'] + w['bottom']) / 2
    return box[0] - 1 <= cx <= box[2] + 1 and box[1] - 1 <= cy <= box[3] + 1


def find_columns(rows_segs):
    """Column x-ranges taken from the whole table, so sparse rows stay anchored."""
    cols = []
    for segs in sorted((r for r in rows_segs if len(r) > 1), key=len, reverse=True):
        for s in segs:
            hit = [c for c in cols if s['x0'] < c[1] + 1 and s['x1'] > c[0] - 1]
            if not hit:
                cols.append([s['x0'], s['x1']])
            elif len(hit) == 1:             # a segment bridging two columns must not merge them
                hit[0][0] = min(hit[0][0], s['x0'])
                hit[0][1] = max(hit[0][1], s['x1'])
    return sorted(cols)


def column_of(seg, cols):
    overlap = [min(seg['x1'], c[1]) - max(seg['x0'], c[0]) for c in cols]
    hits = [i for i, o in enumerate(overlap) if o > 0]
    if hits:
        text = ' '.join(w['text'] for w in seg['words'])
        if to_number(text) is None:        # a wide label such as "Grand Total" starts in its left column
            return hits[0]
        return max(hits, key=lambda i: overlap[i])
    mid = (seg['x0'] + seg['x1']) / 2
    return min(range(len(cols)), key=lambda i: min(abs(mid - cols[i][0]), abs(mid - cols[i][1])))


def place(segs, cols):
    row = [[] for _ in cols]
    for s in segs:
        row[column_of(s, cols)].extend(s['words'])
    return row


# ---------------------------------------------------------------- DOCX
def text_tables(lines):
    """Borderless tables: 3+ close lines that each have 2+ widely separated cells."""
    out, run = [], []

    def flush():
        if len(run) >= 3:
            segs = [segments(l, 1.5) for l in run]
            cols = find_columns(segs)
            avg = sum(len(l['text']) for l in run) / max(1, sum(len(s) for s in segs))
            if 2 <= len(cols) <= 12 and avg < 30:      # long cells = two text columns, not a table
                cells = []
                for r, sg in enumerate(segs):
                    for c, ws in enumerate(place(sg, cols)):
                        cells.append((r, c, r + 1, c + 1, group_lines(ws)))
                xs = [cols[0][0]] + [(a[1] + b[0]) / 2 for a, b in zip(cols, cols[1:])] + [cols[-1][1]]
                out.append({'type': 'table', 'top': run[0]['top'], 'rows': len(run), 'cols': len(cols),
                            'cells': cells, 'xs': xs, 'ruled': False, 'used': [id(l) for l in run]})
        run.clear()

    for ln in lines:
        multi = len(segments(ln, 1.5)) > 1 and not BULLET.match(ln['text']) and not NUMBER.match(ln['text'])
        if multi and run and ln['top'] - run[-1]['bottom'] > ln['size'] * 2:
            flush()
        if multi:
            run.append(ln)
        else:
            flush()
    flush()
    return out


def split_columns(lines, width):
    """Two-column pages: return lines in reading order (left column, then right)."""
    if len(lines) < 10:
        return [lines]
    best = None
    for gx in range(int(width * 0.38), int(width * 0.62), 4):
        cross = sum(any(w['x0'] < gx < w['x1'] for w in l['words']) for l in lines)
        both = sum(any(w['x1'] <= gx for w in l['words']) and any(w['x0'] >= gx for w in l['words'])
                   and min((w['x0'] for w in l['words'] if w['x0'] >= gx)) -
                   max((w['x1'] for w in l['words'] if w['x1'] <= gx)) > 12 for l in lines)
        if cross <= len(lines) * 0.12 and both >= max(6, len(lines) * 0.4):
            if not best or both - cross > best[0]:
                best = (both - cross, gx)
    if not best:
        return [lines]
    gx, groups, left, right = best[1], [], [], []

    def flush():
        for part in (left, right):
            if part:
                groups.append(group_lines(part))
        left.clear()
        right.clear()

    for l in lines:
        if any(w['x0'] < gx < w['x1'] for w in l['words']):   # full-width title
            flush()
            groups.append([l])
        else:
            left.extend(w for w in l['words'] if w['x1'] <= gx)
            right.extend(w for w in l['words'] if w['x0'] >= gx)
    flush()
    return groups


def paragraphs(lines):
    out = []
    if not lines:
        return out
    left = min(l['x0'] for l in lines)
    right = max(l['x1'] for l in lines)
    for ln in lines:
        prev = out[-1]['lines'][-1] if out else None
        marker = 'ul' if BULLET.match(ln['text']) else 'ol' if NUMBER.match(ln['text']) else None
        new = prev is None or marker is not None
        if not new:
            first = ln['words'][0]
            new = (ln['top'] - prev['bottom'] > prev['size'] * 0.75
                   or ln['top'] < prev['top']                                   # next column
                   or abs(ln['size'] - prev['size']) > 1
                   # previous line ended early although the next word would have fitted
                   or prev['x1'] + (first['x1'] - first['x0']) + prev['size'] * 0.6 < right - 2
                   or (ln['x0'] - prev['x0'] > ln['size'] * 1.5 and not out[-1]['kind'])
                   or all(w['bold'] for w in prev['words']) != all(w['bold'] for w in ln['words']))
        if new:
            out.append({'type': 'para', 'lines': [ln], 'kind': marker, 'top': ln['top'],
                        'left': left, 'right': right})
        else:
            out[-1]['lines'].append(ln)
    return out


def font_name(w):
    f = re.split(r'[-,]', w['fontname'].split('+')[-1])[0]
    f = re.sub(r'(PSMT|PS|MT)$', '', f)
    f = re.sub(r'(?<=[a-z])(?=[A-Z])', ' ', f)
    return {'Helvetica': 'Arial', 'Times': 'Times New Roman', 'Courier': 'Courier New'}.get(f, f) or 'Calibri'


def rgb(w):
    c = w.get('non_stroking_color')
    try:
        if c is None or not all(0 <= float(v) <= 1 for v in c):
            return None
        if len(c) == 3:
            v = tuple(int(x * 255) for x in c)
        elif len(c) == 4:
            v = tuple(int(255 * (1 - x) * (1 - c[3])) for x in c[:3])
        else:
            return None
    except (TypeError, ValueError):
        return None
    return None if max(v) < 30 or min(v) > 245 else v     # black/white: keep Word default


def add_runs(par, words):
    runs = []
    for i, w in enumerate(words):
        style = (w['bold'], w['italic'], w['underline'], round(w['size'] * 2) / 2, font_name(w), rgb(w))
        nxt = words[i + 1] if i < len(words) - 1 else None
        glued = nxt and abs(nxt['top'] - w['top']) < 2 and nxt['x0'] - w['x1'] < w['size'] * 0.15
        text = w['text'] + (' ' if nxt and not glued else '')
        if runs and runs[-1][0] == style:
            runs[-1][1] += text
        else:
            runs.append([style, text])
    for (b, i, u, size, name, color), text in runs:
        r = par.add_run(text)
        r.bold, r.italic, r.underline = b, i, u
        r.font.size = Pt(size)
        r.font.name = name
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), name)
        if color:
            r.font.color.rgb = RGBColor(*color)


def new_number_list(doc, start):
    numbering = doc.part.numbering_part.element
    style_num = doc.styles['List Number'].element.pPr.numPr.numId.val
    abstract = numbering.num_having_numId(style_num).abstractNumId.val
    num = numbering.add_num(abstract)
    num.add_lvlOverride(ilvl=0).add_startOverride(start)
    return num.numId


def write_para(doc, p, body_size, state, page_width, margins):
    lines = p['lines']
    words = [w for l in lines for w in l['words']]
    size = max(l['size'] for l in lines)
    style, num_id = None, None
    if p['kind']:
        text0 = words[0]['text']
        pattern = BULLET if p['kind'] == 'ul' else NUMBER
        joined = ' '.join(w['text'] for w in words)
        cut = pattern.match(joined).end()
        marker = joined[:cut].strip()
        while words and cut > 0:                    # remove the typed bullet; Word draws its own
            if len(words[0]['text']) < cut:
                cut -= len(words[0]['text']) + 1
                words = words[1:]
            else:
                words = [dict(words[0], text=words[0]['text'][cut:])] + words[1:]
                cut = 0
        words = [w for w in words if w['text']]
        if p['kind'] == 'ul':
            style = 'List Bullet'
        elif marker[:-1].isdigit():
            style = 'List Number'
            n = int(marker[:-1])
            if state.get('n') is None or n != state['n'] + 1:
                state['id'] = new_number_list(doc, n)
            state['n'], num_id = n, state['id']
        else:                                       # a) b) c): keep the letters as typed
            words = [dict(words[0], text=text0)] + words[1:] if words and words[0]['text'] != text0 else words
    elif len(lines) <= 3:
        bold = all(w['bold'] for w in words)
        if size >= body_size * 1.5:
            style = 'Heading 1'
        elif size >= body_size * 1.22:
            style = 'Heading 2'
        elif size >= body_size * 1.07 and bold:
            style = 'Heading 3'
    if not words:
        return
    par = doc.add_paragraph(style=style)
    if num_id is not None:
        par._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = num_id
        par._p.pPr.numPr.get_or_add_ilvl().val = 0
    add_runs(par, words)
    fmt = par.paragraph_format
    fmt.space_after = Pt(4)
    mid_off = [abs((l['x0'] + l['x1']) / 2 - page_width / 2) for l in lines]
    if not p['kind']:
        if max(mid_off) < 8 and min(l['x0'] for l in lines) > margins[0] + 25:
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif all(l['x1'] > page_width - margins[1] - 4 for l in lines) and lines[0]['x0'] > page_width * 0.55:
            par.alignment = WD_ALIGN_PARAGRAPH.RIGHT


def write_table(doc, t, usable):
    table = doc.add_table(rows=t['rows'], cols=t['cols'])
    if t['ruled']:
        table.style = 'Table Grid'
    total = max(1, t['xs'][-1] - t['xs'][0])
    scale = min(1, usable / total)
    for c in range(t['cols']):
        width = Pt(max(18, (t['xs'][c + 1] - t['xs'][c]) * scale))
        table.columns[c].width = width
        for cell in table.columns[c].cells:
            cell.width = width
    for r0, c0, r1, c1, lines in t['cells']:
        cell = table.cell(r0, c0)
        if (r1 - r0, c1 - c0) != (1, 1):
            cell = cell.merge(table.cell(r1 - 1, c1 - 1))
        for i, ln in enumerate(lines):
            par = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
            par.paragraph_format.space_after = Pt(0)
            add_runs(par, ln['words'])
            if to_number(ln['text']) is not None:
                par.alignment = WD_ALIGN_PARAGRAPH.RIGHT


def page_images(page, table_boxes):
    out = []
    for im in page.images[:20]:
        box = (max(0, im['x0']), max(0, im['top']), min(page.width, im['x1']), min(page.height, im['bottom']))
        w, h = box[2] - box[0], box[3] - box[1]
        if w < 24 or h < 24 or w * h > page.width * page.height * 0.85:
            continue
        if any(box[0] >= t[0] - 1 and box[1] >= t[1] - 1 and box[2] <= t[2] + 1 and box[3] <= t[3] + 1 for t in table_boxes):
            continue
        buf = io.BytesIO()
        page.crop(box).to_image(resolution=150).original.save(buf, 'PNG')
        out.append({'type': 'image', 'top': box[1], 'width': w, 'data': buf})
    return out


def to_docx(pdf, out):
    pages = list(pdf.pages)
    words = [read_words(p) for p in pages]
    if not any(words):
        raise NoText()
    sizes = Counter()
    for ws in words:
        for w in ws:
            sizes[round(w['size'] * 2) / 2] += len(w['text'])
    body = sizes.most_common(1)[0][0]
    lines = [group_lines(ws) for ws in words]
    noise = margin_noise(lines, [p.height for p in pages])

    doc = Document()
    normal = doc.styles['Normal']
    normal.font.size = Pt(body)
    for name in ('Heading 1', 'Heading 2', 'Heading 3'):
        doc.styles[name].paragraph_format.space_before = Pt(8)
    state = {}
    for n, page in enumerate(pages):
        noisy = {id(w) for l in lines[n] if id(l) in noise for w in l['words']}
        ws = [w for w in words[n] if id(w) not in noisy]
        x0 = min((w['x0'] for w in ws), default=54)
        x1 = max((w['x1'] for w in ws), default=page.width - 54)
        margins = (min(max(x0, 24), 90), min(max(page.width - x1, 24), 90))
        sec = doc.sections[-1] if n == 0 else doc.add_section()
        sec.page_width, sec.page_height = Pt(page.width), Pt(page.height)
        sec.left_margin, sec.right_margin = Pt(margins[0]), Pt(margins[1])
        sec.top_margin = sec.bottom_margin = Pt(36)

        for r in page.lines + page.rects:       # thin line right under a word = underline
            if r['bottom'] - r['top'] < 1.5 and r['x1'] - r['x0'] > 4:
                for w in ws:
                    if -2 <= r['top'] - w['bottom'] <= 2.5 and r['x0'] - 2 <= w['x0'] and w['x1'] <= r['x1'] + 2:
                        w['underline'] = True

        tables = ruled_tables(page, ws)
        free = [w for w in ws if not any(inside(w, t['bbox']) for t in tables)]
        flines = group_lines(free)
        loose = text_tables(flines)
        used = {i for t in loose for i in t['used']}
        blocks = sorted(tables + loose + page_images(page, [t['bbox'] for t in tables]), key=lambda b: b['top'])

        # text between tables/images, in reading order
        items, rest = [], [l for l in flines if id(l) not in used]
        for b in blocks + [{'top': float('inf'), 'type': 'end'}]:
            above = [l for l in rest if l['top'] < b['top']]
            rest = [l for l in rest if l['top'] >= b['top']]
            for group in split_columns(above, page.width):
                items.extend(paragraphs(group))
            if b['type'] != 'end':
                items.append(b)

        for item in items:
            if item['type'] == 'para':
                write_para(doc, item, body, state, page.width, margins)
            elif item['type'] == 'table':
                write_table(doc, item, page.width - margins[0] - margins[1])
                doc.add_paragraph().paragraph_format.space_after = Pt(0)
            else:
                doc.add_picture(item['data'], width=Pt(min(item['width'], page.width - sum(margins))))
    doc.save(out)


# ---------------------------------------------------------------- XLSX
NUM = re.compile(r'^(?:\d+|\d{1,3}(?:,\d{3})+|\d{1,2}(?:,\d{2})*,\d{3})(?:\.\d+)?$')


def to_number(text):
    s = text.strip()
    neg = s.startswith('(') and s.endswith(')')
    if neg:
        s = s[1:-1]
    s = re.sub(r'^(?:₹|\$|€|£|Rs\.?|INR)\s*', '', s)
    if s.startswith('-'):
        neg, s = True, s[1:]
    pct = s.endswith('%')
    if pct:
        s = s[:-1]
    if not NUM.match(s):
        return None
    digits = s.replace(',', '')
    whole = digits.split('.')[0]
    if len(digits.replace('.', '')) > 15 or (len(whole) > 1 and whole[0] == '0'):
        return None                                  # account / phone / code: keep as text
    v = float(digits) if '.' in digits else int(digits)
    v = -v if neg else v
    return (v / 100, '0.00%') if pct else (v, ('#,##0.00' if '.' in digits else '#,##0') if ',' in s or '.' in s else 'General')


def cell_value(words):
    text = ' '.join(l['text'] for l in group_lines(words))
    return text, bool(words) and all(w['bold'] for w in words)


def page_rows(page, words, noise_ids):
    """List of rows; each row = list of (text, bold) by column."""
    tables = ruled_tables(page, words)
    blocks = []
    for t in tables:
        grid = [[('', False)] * t['cols'] for _ in range(t['rows'])]
        for r0, c0, _r1, _c1, lines in t['cells']:
            grid[r0][c0] = cell_value([w for l in lines for w in l['words']])
        blocks.append((t['top'], [r for r in grid if any(v[0] for v in r)]))
    free = [w for w in words if id(w) not in noise_ids and not any(inside(w, t['bbox']) for t in tables)]
    lines = group_lines(free)
    segs = [segments(l) for l in lines]
    cols = find_columns(segs)
    if not cols:
        cols = [[0, page.width]]
    for ln, sg in zip(lines, segs):
        if len(sg) == 1 and (sg[0]['x1'] - sg[0]['x0']) > page.width * 0.45:     # title / sentence
            row = [cell_value(ln['words'])] + [('', False)] * (len(cols) - 1)
        else:
            row = [cell_value(ws) for ws in place(sg, cols)]
        blocks.append((ln['top'], [row]))
    return [r for _, rows in sorted(blocks, key=lambda b: b[0]) for r in rows]


def drop_repeated_headers(rows):
    """Drop a column-header row that repeats inside one continuous table."""
    def key(r):
        return tuple(v[0].strip().lower() for v in r if v[0].strip())

    def has_number(r):
        return any(to_number(v[0]) for v in r if v[0])

    seen, out = set(), []
    for i, r in enumerate(rows):
        k = key(r)
        if len(k) == 1:                       # a title line starts a new table
            seen.clear()
        elif k in seen:
            continue
        elif len(k) > 1 and not has_number(r) and i + 1 < len(rows) and has_number(rows[i + 1]):
            seen.add(k)
        out.append(r)
    return out


def write_sheet(ws, rows):
    thin = Side(style='thin', color='BBBBBB')
    widths = {}
    for r, row in enumerate(rows, 1):
        filled = sum(1 for v in row if v[0])
        for c, (text, bold) in enumerate(row, 1):
            cell = ws.cell(r, c)
            if not text:
                continue
            num = to_number(text)
            if num:
                cell.value, cell.number_format = num
            else:
                cell.value = clean(text)[:32000]
                cell.data_type = 's'                 # never let PDF text run as a formula
                cell.alignment = Alignment(vertical='top', wrap_text=len(text) > 60)
            if bold:
                cell.font = Font(bold=True)
            if filled > 1:
                widths[c] = max(widths.get(c, 8), min(60, len(text) + 2))
        if filled > 1:
            for c in range(1, len(row) + 1):
                ws.cell(r, c).border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c, w in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def to_xlsx(pdf, out, per_page):
    pages = list(pdf.pages)
    words = [read_words(p) for p in pages]
    if not any(words):
        raise NoText()
    lines = [group_lines(ws) for ws in words]
    noise = margin_noise(lines, [p.height for p in pages])
    all_rows = []
    for page, ws, ls in zip(pages, words, lines):
        drop = {id(w) for l in ls if id(l) in noise for w in l['words']}
        all_rows.append(page_rows(page, [w for w in ws if id(w) not in drop], set()))
    wb = Workbook()
    wb.remove(wb.active)
    if per_page:
        for i, rows in enumerate(all_rows, 1):
            if rows:
                write_sheet(wb.create_sheet('Page %d' % i), drop_repeated_headers(rows))
    else:
        write_sheet(wb.create_sheet('Sheet1'), drop_repeated_headers([r for rows in all_rows for r in rows]))
    wb.save(out)


def main(argv):
    mode, src, out = argv[1:4]
    try:
        with pdfplumber.open(src) as pdf:
            if len(pdf.pages) > MAX_PAGES:
                raise TooMany()
            if mode == 'docx':
                to_docx(pdf, out)
            else:
                to_xlsx(pdf, out, '--per-page' in argv)
    except NoText:
        return 2
    except TooMany:
        return 3
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv))
