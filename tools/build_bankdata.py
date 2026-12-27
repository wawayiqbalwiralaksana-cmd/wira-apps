#!/usr/bin/env python3
"""Build bankdata.js from Bank Data.docx for the Wira Apps Bank Data tab.

Indexes headings, paragraphs and tables (text-only phase; images are counted
per section so OCR can be layered in later without changing the schema).
"""
import json
import re
import sys
from pathlib import Path

import docx
from docx.table import Table
from docx.text.paragraph import Paragraph

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_SRC = Path('/data/workspace/Bank Data.docx')
LEGACY_SRC = Path('/data/home/.hermes/cache/documents/native-inputs/'
                  '7de9d7a1d8efcaef6224187f6a0018fe46ebc1888ebda1935c65477a2d03e593/'
                  'doc_cc721f63d83c_Bank Data.docx')
if not DEFAULT_SRC.exists() and LEGACY_SRC.exists():
    DEFAULT_SRC = LEGACY_SRC
OUT = ROOT / 'bankdata.js'
DATE_TAIL = re.compile(
    r'\s+((?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},\s*\d{4})\s*$', re.I)
MONTH_DATE = r'(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},\s*\d{4}'
MACRO_RE = re.compile(r'(?im)^\s*Macro\s*:\s*(.+?)\s*$')


def clean_text(s: str) -> str:
    s = (s or '').replace('\u00a0', ' ').replace('\u200b', '').replace('⁠', '')
    s = s.replace('•  ', '• ')
    lines = [re.sub(r'[ \t]+', ' ', ln).strip() for ln in s.replace('\r\n', '\n').split('\n')]
    return '\n'.join(lines).strip()


def cell_text(cell) -> str:
    lines = []
    for p in cell.paragraphs:
        t = clean_text(p.text)
        if t:
            lines.append(t)
    return '\n'.join(lines)


def split_title_date(text: str):
    t = clean_text(text)
    m = DATE_TAIL.search(t)
    if m:
        return t[:m.start()].strip(), m.group(1)
    return t, ''


def slugify(s: str) -> str:
    s = re.sub(r'[^a-z0-9]+', '-', s.lower()).strip('-')
    return s or 'item'


def extract_macros(text: str):
    return [re.sub(r'\s+', ' ', m.group(1)).strip() for m in MACRO_RE.finditer(text or '')]


def iter_blocks(doc):
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag.endswith('}p'):
            yield Paragraph(child, doc)
        elif child.tag.endswith('}tbl'):
            yield Table(child, doc)


def block_array_plain(entry) -> str:
    parts = [entry.get('title', '')]
    if entry.get('group'):
        parts.append(entry['group'])
    if entry.get('date'):
        parts.append(entry['date'])
    for b in entry.get('blocks', []):
        if b.get('t') == 'p':
            parts.append(b.get('text', ''))
        elif b.get('t') == 'table':
            for row in b.get('rows', []):
                parts.extend(row)
        elif b.get('t') == 'fields':
            for it in b.get('items', []):
                parts.append(it.get('k', ''))
                parts.append(it.get('v', ''))
    parts.extend(entry.get('macros', []))
    return '\n'.join(x for x in parts if x)


def build(src: Path):
    doc = docx.Document(str(src))
    meta = {'title': 'Bank Data', 'docUpdated': '', 'description': '', 'pilars': {}}
    entries = []
    ids = set()
    current_pilar = 'Umum'
    current_group = ''
    current_entry = None
    info_mode = False
    info_count = 0
    meta_table_done = False
    in_front = True

    def add_entry(pilar, title, updated='', group='', is_group=False, bucket=None):
        base = slugify((pilar + '-' + group + '-' + title) if group else (pilar + '-' + title))
        eid = base
        n = 2
        while eid in ids:
            eid = base + '-' + str(n)
            n += 1
        ids.add(eid)
        e = {
            'id': eid, 'pilar': pilar, 'bucket': bucket or pilar,
            'group': group, 'title': title, 'updated': updated,
            'imageCount': 0, 'blocks': [], 'macros': [],
            # isGroup marks an empty parent heading (e.g. "Refund"); pruned if empty
            'isGroup': is_group,
        }
        entries.append(e)
        return e

    for block in iter_blocks(doc):
        if isinstance(block, Paragraph):
            style = block.style.name if block.style else ''
            text = clean_text(block.text)
            if style.startswith('Heading'):
                if not text:
                    continue
                # reset info mode whenever a new heading starts
                info_mode = False
                if style == 'Heading 1':
                    is_pilar = text.upper().startswith('PILAR ')
                    title, updated = split_title_date(text)
                    if title == 'Bank Data':
                        current_entry = None
                        in_front = True
                        continue
                    if title.upper() == 'DAFTAR ISI':
                        current_entry = None
                        in_front = False
                        continue
                    if is_pilar:
                        current_pilar = title.replace('PILAR ', '').strip().title()
                        current_group = ''
                        current_entry = None
                        in_front = False
                        continue
                    if title.upper() == 'ALFAGIFT':
                        current_pilar = 'Alfagift'
                        current_group = ''
                        current_entry = None
                        in_front = False
                        continue
                    if title.lower().startswith('informasi terbaru'):
                        current_pilar = 'Alfagift'
                        current_group = 'Informasi Terbaru'
                        current_entry = None
                        info_mode = True
                        in_front = False
                        continue
                    # standalone H1 (Penentuan Kategori)
                    if title.lower().startswith('penentuan kategori'):
                        current_pilar = 'Umum'
                        current_group = ''
                    current_entry = add_entry(current_pilar, title, updated, current_group)
                    in_front = False
                    continue
                if style == 'Heading 2':
                    title, updated = split_title_date(text)
                    # "Refund" is a parent heading for H3 refund entries
                    if current_pilar == 'Alfagift' and title.strip().lower() == 'refund':
                        current_group = title
                        current_entry = add_entry(current_pilar, title, updated, current_group, is_group=True)
                        continue
                    current_group = ''
                    current_entry = add_entry(current_pilar, title, updated, '')
                    continue
                # Heading 3+
                title, updated = split_title_date(text)
                current_entry = add_entry(current_pilar, title, updated, current_group)
                continue

            # normal paragraph
            has_img = len(re.findall(r'<w:drawing>|<w:pict>', block._p.xml))
            if in_front and not meta['docUpdated'] and text.lower().startswith('last updated'):
                meta['docUpdated'] = text.split(':', 1)[1].strip() if ':' in text else text.replace('Last updated', '').strip()
                continue
            if in_front and current_entry is None and text and not meta['description']:
                meta['description'] = text
                continue
            if current_entry is not None:
                if text:
                    current_entry['blocks'].append({'t': 'p', 'text': text})
                    if not current_entry.get('updated'):
                        m = re.search(r'^Di (Alfagift|Toko)(?:\s+(' + MONTH_DATE + r'))?$', text, re.I)
                        if m and m.group(2):
                            current_entry['updated'] = m.group(2)
                current_entry['imageCount'] += has_img
            continue

        # ---- table ----
        rows = [[cell_text(c) for c in r.cells] for r in block.rows]
        if not rows:
            continue
        # pilar metadata table (Pilar | Description | PIC | Last Update)
        if not meta_table_done and rows[0] and rows[0][0].strip().lower() == 'pilar':
            meta_table_done = True
            for r in rows[1:]:
                if not r or not r[0].strip():
                    continue
                vals = r + [''] * (4 - len(r))
                meta['pilars'][vals[0].strip()] = {
                    'description': vals[1].strip(),
                    'pic': vals[2].strip(),
                    'updated': vals[3].strip(),
                }
            continue
        if info_mode:
            headers = rows[0]
            for r in rows[1:]:
                vals = r + [''] * (4 - len(r))
                date_cell = vals[0].strip()
                desc = vals[1].strip()
                if not any(x.strip() for x in vals):
                    continue
                info_count += 1
                # title: first sentence/line of description, full description kept as title for search
                title = re.sub(r'\s+', ' ', desc).strip() or 'Info terbaru'
                fields = []
                for ci in range(2, 4):
                    label = (headers[ci] if ci < len(headers) else '').strip() or ('Kolom ' + str(ci + 1))
                    val = vals[ci].strip()
                    if val:
                        fields.append({'k': label, 'v': val})
                e = {
                    'id': 'info-' + str(info_count),
                    'pilar': 'Alfagift', 'bucket': 'Info Terbaru',
                    'group': 'Informasi Terbaru', 'title': title,
                    'date': date_cell, 'updated': date_cell,
                    'imageCount': 0,
                    'blocks': [{'t': 'fields', 'items': fields}] if fields else [],
                    'macros': [], 'isGroup': False,
                }
                entries.append(e)
            continue
        if current_entry is None:
            continue
        # count images inside table cells
        current_entry['imageCount'] += len(re.findall(r'<w:drawing>|<w:pict>', block._tbl.xml))
        # normalize first cell label variants
        rows[0][0] = re.sub(r'^Kondis$', 'Kondisi', rows[0][0].strip())
        first = rows[0][0].strip().lower()
        has_head = first in ('kondisi', 'clue', 'kategori', 'keterangan', 'contoh tiket',
                             'nomor pic', 'alur', 'tahapan') or (len(rows[0]) > 1 and rows[0][0].strip() in ('Kondisi', 'Clue', 'Kategori', 'Keterangan', 'Contoh tiket'))
        # Table 6 (Nomor PIC / Voucher ...) has no column header; treat as label | value
        if rows[0] and rows[0][0].strip().lower() == 'nomor pic':
            has_head = False
        block_out = {'t': 'table', 'rows': rows}
        if has_head:
            block_out['headers'] = rows[0]
            block_out['rows'] = rows[1:]
        current_entry['blocks'].append(block_out)

    # prune empty parent group headings
    entries = [e for e in entries if not (e.get('isGroup') and not e.get('blocks') and not e.get('imageCount'))]

    # post-process: links to pilar meta, macros, plain text
    slot = 0
    for e in entries:
        slot += 1
        e['order'] = slot
        # drop internal helper key
        e.pop('isGroup', None)
        pmeta = meta['pilars'].get(e['pilar'], {})
        e['pic'] = pmeta.get('pic', '') if e['pilar'] != 'Umum' else ''
        if e['bucket'] == 'Info Terbaru':
            e['pic'] = meta['pilars'].get('Alfagift', {}).get('pic', '')
        plain = block_array_plain(e)
        macros = []
        for m in extract_macros(plain):
            if m not in macros:
                macros.append(m)
        e['macros'] = macros
        e['text'] = plain
        # compact search text (lowercased) is built client-side, keep payload small

    # stats
    buckets = {}
    for e in entries:
        buckets[e['bucket']] = buckets.get(e['bucket'], 0) + 1
    payload = {
        'meta': {
            'title': meta['title'],
            'docUpdated': meta['docUpdated'],
            'description': meta['description'],
            'pilars': meta['pilars'],
            'entries': len(entries),
            'info': info_count,
            'buckets': buckets,
            'source': src.name,
            'phase': 'text-tables',
            'note': 'Teks & tabel sudah di-index. Isi yang berupa gambar/matrix belum di-OCR; bagian image-only cuma bisa dicari lewat judul.',
        },
        'entries': entries,
    }
    return payload


def main():
    src = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_SRC
    payload = build(src)
    js = "/* Auto-generated by tools/build_bankdata.py — jangan edit manual */\nwindow.BANK_DATA = "
    js += json.dumps(payload, ensure_ascii=False, indent=1)
    js += ";\n"
    OUT.write_text(js, encoding='utf-8')
    m = payload['meta']
    print(f"wrote {OUT} ({len(js):,} bytes)")
    print(f"entries={m['entries']} info={m['info']} buckets={m['buckets']} docUpdated={m['docUpdated']}")
    # quick keyword smoke test
    for q in ['qris batpay', 'poin terpotong', 'paklaring', 'shopee pay', 'refund partial', 'mudik asyik', 'transaksi manual']:
        terms = q.lower().split()
        hits = [e for e in payload['entries'] if all(t in e['text'].lower() for t in terms)]
        print(f"  {q!r}: {len(hits)} -> " + ' | '.join((e['bucket'] + '/' + e['title'])[:70] for e in hits[:3]))


if __name__ == '__main__':
    main()
