#!/usr/bin/env python3
"""Build bankdata.js from Bank Data.docx for the Wira Apps Bank Data tab.

Indexes headings, paragraphs, tables and images. Text/tables go into the search
haystack; images are extracted from word/media, optimized (WebP when smaller)
into bankdata-img/ and attached per section so the UI can show them in detail.
OCR of text inside images is still a later phase.
"""
import io
import json
import re
import shutil
import sys
from pathlib import Path

import docx
from docx.table import Table
from docx.text.paragraph import Paragraph
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_SRC = Path('/data/workspace/Bank Data.docx')
LEGACY_SRC = Path('/data/home/.hermes/cache/documents/native-inputs/'
                  '7de9d7a1d8efcaef6224187f6a0018fe46ebc1888ebda1935c65477a2d03e593/'
                  'doc_cc721f63d83c_Bank Data.docx')
if not DEFAULT_SRC.exists() and LEGACY_SRC.exists():
    DEFAULT_SRC = LEGACY_SRC
OUT = ROOT / 'bankdata.js'
IMG_DIR = ROOT / 'bankdata-img'
IMG_REL = 'bankdata-img'
A_NS = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
WP_NS = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
MAX_IMG_WIDTH = 1440
WEBP_QUALITY = 82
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


def blip_refs(el):
    """Yield relationship ids for images inside a paragraph/table element, in doc order."""
    for blip in el.iter(A_NS + 'blip'):
        rid = blip.get(R_NS + 'embed') or blip.get(R_NS + 'link')
        if rid:
            yield rid


def prepare_image(part, cache):
    """Write an optimized copy of the docx image into bankdata-img/ and cache metadata."""
    name = Path(str(part.partname)).name
    if name in cache:
        return cache[name]
    raw = part.blob
    try:
        im = Image.open(io.BytesIO(raw))
        im.load()
        try:
            from PIL import ImageOps
            im = ImageOps.exif_transpose(im)
        except Exception:
            pass
        w, h = im.size
        if w > MAX_IMG_WIDTH:
            nh = max(1, round(h * MAX_IMG_WIDTH / w))
            new_size = (MAX_IMG_WIDTH, nh)
        else:
            new_size = (w, h)
        has_alpha = im.mode in ('RGBA', 'LA') or (im.mode == 'P' and 'transparency' in im.info)
        out_im = im.convert('RGBA' if has_alpha else 'RGB')
        if new_size != im.size:
            resample = getattr(getattr(Image, 'Resampling', Image), 'LANCZOS')
            out_im = out_im.resize(new_size, resample)
        buf = io.BytesIO()
        out_im.save(buf, 'WEBP', quality=WEBP_QUALITY, method=4)
        webp_bytes = buf.getvalue()
        ext = Path(name).suffix.lower()
        browser_ready = ext in ('.png', '.jpg', '.jpeg', '.webp', '.gif')
        if browser_ready and len(raw) <= len(webp_bytes):
            out_name = Path(name).stem + ext
            (IMG_DIR / out_name).write_bytes(raw)
            meta = {'src': IMG_REL + '/' + out_name, 'w': w, 'h': h}
        else:
            out_name = Path(name).stem + '.webp'
            (IMG_DIR / out_name).write_bytes(webp_bytes)
            meta = {'src': IMG_REL + '/' + out_name, 'w': new_size[0], 'h': new_size[1]}
    except Exception as exc:
        # Fallback: keep original bytes if browser-friendly, otherwise skip
        ext = Path(name).suffix.lower()
        if ext not in ('.png', '.jpg', '.jpeg', '.gif', '.webp'):
            print(f"  warn: unsupported image {name}: {exc}", file=sys.stderr)
            meta = None
        else:
            (IMG_DIR / name).write_bytes(raw)
            meta = {'src': IMG_REL + '/' + name, 'w': 0, 'h': 0}
    cache[name] = meta
    return meta


def build(src: Path):
    doc = docx.Document(str(src))
    if IMG_DIR.exists():
        shutil.rmtree(IMG_DIR)
    IMG_DIR.mkdir(parents=True, exist_ok=True)
    img_cache = {}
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
            'imageCount': 0, 'images': [], 'blocks': [], 'macros': [],
            # isGroup marks an empty parent heading (e.g. "Refund"); pruned if empty
            'isGroup': is_group,
        }
        entries.append(e)
        return e

    def attach_images(entry, el):
        """Convert and append images referenced inside el to entry.images."""
        if entry is None:
            return 0
        added = 0
        for rid in blip_refs(el):
            part = doc.part.related_parts.get(rid)
            if part is None:
                continue
            img = prepare_image(part, img_cache)
            if not img:
                continue
            entry['images'].append(dict(img))
            added += 1
        return added

    for block in iter_blocks(doc):
        if isinstance(block, Paragraph):
            style = block.style.name if block.style else ''
            text = clean_text(block.text)
            if style.startswith('Heading'):
                if not text:
                    # empty heading paragraphs often carry images for the previous section
                    attach_images(current_entry, block._p)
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
                    attach_images(current_entry, block._p)
                    in_front = False
                    continue
                if style == 'Heading 2':
                    title, updated = split_title_date(text)
                    # "Refund" is a parent heading for H3 refund entries
                    if current_pilar == 'Alfagift' and title.strip().lower() == 'refund':
                        current_group = title
                        current_entry = add_entry(current_pilar, title, updated, current_group, is_group=True)
                        attach_images(current_entry, block._p)
                        continue
                    current_group = ''
                    current_entry = add_entry(current_pilar, title, updated, '')
                    attach_images(current_entry, block._p)
                    continue
                # Heading 3+
                title, updated = split_title_date(text)
                current_entry = add_entry(current_pilar, title, updated, current_group)
                attach_images(current_entry, block._p)
                continue

            # normal paragraph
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
                attach_images(current_entry, block._p)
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
                    'imageCount': 0, 'images': [],
                    'blocks': [{'t': 'fields', 'items': fields}] if fields else [],
                    'macros': [], 'isGroup': False,
                }
                entries.append(e)
            continue
        if current_entry is None:
            continue
        # images inside table cells belong to the table's section
        attach_images(current_entry, block._tbl)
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

    # finalize counts, prune empty parent group headings
    for e in entries:
        e['imageCount'] = len(e.get('images') or [])
    entries = [e for e in entries if not (e.get('isGroup') and not e.get('blocks') and not e.get('images'))]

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
            'images': sum(len(e.get('images') or []) for e in entries),
            'source': src.name,
            'phase': 'text-tables+images',
            'note': 'Teks, tabel, dan gambar sudah ditampilkan. Teks di dalam gambar (OCR) belum ikut dicari; bagian image-only cuma bisa dicari lewat judul.',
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
