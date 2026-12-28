#!/usr/bin/env python3
"""Ambil detail kolom Excel (Bulan, Tanggal, No Tiket, Kategori, Keterangan)
dan tempel sebagai <script id="repoExtra"> di index.html Wira Apps.

Kolom Keterangan (E) adalah info internal tambahan yang belum ikut di
repoData (repoData hanya date, no tiket, cell comment). Script ini memetakan
baris Excel ke entri repoData lewat kategori+tanggal+tiket (fallback
tanggal+tiket atau tiket kalau unik), lalu menyimpan keterangan per entri.
Comments tidak diubah/ditimpa.

Pemakaian:
  python3 tools/build_repo_extra.py
  python3 tools/build_repo_extra.py --xlsx "/path/file.xlsx" --index index.html
"""
from __future__ import annotations

import argparse
import collections
import datetime as dt
import json
import re
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_XLSX = Path('/data/workspace/rekap-escalate/REKAP ESCALATE TO L2 2026 - RAPIH JAN-NOV.xlsx')
DEFAULT_INDEX = ROOT / 'index.html'
EXTRA_JSON = Path('/data/workspace/rekap-escalate/repo_extra.json')
MONTHS = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli',
          'Agustus', 'September', 'Oktober', 'November', 'Desember']
HEADER_ALIASES = {
    'bulan': 'bulan', 'tanggal': 'tanggal', 'no tiket': 'tiket',
    'no. tiket': 'tiket', 'tiket': 'tiket', 'kategori': 'kategori',
    'keterangan': 'keterangan',
}


def norm_header(v):
    return re.sub(r'\s+', ' ', str(v or '').strip().lower())


def as_date_key(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime('%Y%m%d')
    s = str(v or '').strip()
    if not s:
        return ''
    for fmt in ('%Y%m%d', '%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y'):
        try:
            return dt.datetime.strptime(s, fmt).strftime('%Y%m%d')
        except ValueError:
            pass
    m = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{4})$', s)
    if m:
        return f'{m.group(3)}{int(m.group(2)):02d}{int(m.group(1)):02d}'
    return ''


def as_ticket(v):
    if v is None:
        return None
    s = str(v).strip().replace('.0', '') if re.match(r'^\d+\.0$', str(v).strip()) else str(v).strip()
    s = re.sub(r'\D', '', s)
    return int(s) if s else None


def sheet_rows(ws):
    """Yield dict rows from a worksheet that has recognizable headers."""
    rows = ws.iter_rows(values_only=True)
    header = None
    for i, row in enumerate(rows):
        vals = [norm_header(x) for x in row]
        mapped = {}
        for j, v in enumerate(vals):
            key = HEADER_ALIASES.get(v)
            if key and key not in mapped:
                mapped[key] = j
        if {'tanggal', 'tiket'} <= set(mapped):
            header = mapped
            header_row = i
            break
        if i > 6:
            break
    if header is None:
        return None
    for row in rows:
        def cell(k):
            j = header.get(k)
            return row[j] if j is not None and j < len(row) else None
        tiket = as_ticket(cell('tiket'))
        tanggal = as_date_key(cell('tanggal'))
        if not tiket or not tanggal:
            continue
        ket = cell('keterangan')
        yield {
            'tiket': tiket,
            'tanggal': tanggal,
            'kategori': str(cell('kategori') or '').strip(),
            'keterangan': str(ket).strip() if ket is not None and str(ket).strip() else '',
            'bulan': str(cell('bulan') or '').strip(),
        }


def read_excel(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    # Utamakan sheet gabungan, kalau tidak ada pakai semua sheet yang header-nya cocok.
    names = wb.sheetnames
    preferred = [n for n in names if 'gabung' in n.lower()]
    candidates = preferred + [n for n in names if n not in preferred]
    rows = []
    used = []
    for name in candidates:
        got = list(sheet_rows(wb[name]))
        if got:
            used.append(name)
            rows.extend(got)
            if preferred and name in preferred:
                break
    if not rows:
        raise SystemExit('Tidak ada sheet dengan header Tanggal/No Tiket yang dikenali')
    # Kalau terpaksa baca banyak sheet bulanan, dedupe baris identik.
    if len(used) > 1:
        seen = set()
        uniq = []
        for r in rows:
            sig = (r['tanggal'], r['tiket'], r['kategori'].lower(), r['keterangan'])
            if sig not in seen:
                seen.add(sig)
                uniq.append(r)
        rows = uniq
    return rows, used


def read_repo_data(html):
    m = re.search(r'<script[^>]*id="repoData"[^>]*>(.*?)</script>', html, re.S)
    if not m:
        raise SystemExit('repoData tidak ditemukan di index.html')
    return json.loads(m.group(1))


def build_extras(rows, data):
    exact = {}
    by_date_ticket = collections.defaultdict(list)
    by_ticket = collections.defaultdict(list)
    entry_count = 0
    for cat, arr in data.items():
        for v in arr:
            date = str(v[0])
            ticket = int(v[1])
            rec = {'cat': cat, 'date': date, 'ticket': ticket}
            entry_count += 1
            exact[(cat.strip().lower(), date, ticket)] = rec
            by_date_ticket[(date, ticket)].append(rec)
            by_ticket[ticket].append(rec)

    extras = collections.defaultdict(list)
    how = collections.Counter()
    unmatched = []
    ket_rows = 0
    for r in rows:
        if not r['keterangan']:
            continue
        ket_rows += 1
        rec = exact.get((r['kategori'].lower(), r['tanggal'], r['tiket']))
        kind = 'exact'
        if rec is None:
            c = by_date_ticket.get((r['tanggal'], r['tiket']), [])
            if len(c) == 1:
                rec = c[0]
                kind = 'tanggal+tiket'
        if rec is None:
            c = by_ticket.get(r['tiket'], [])
            if len(c) == 1:
                rec = c[0]
                kind = 'tiket'
        if rec is None:
            unmatched.append(r)
            continue
        how[kind] += 1
        key = f"{rec['cat']}|{rec['date']}|{rec['ticket']}"
        if r['keterangan'] not in extras[key]:
            extras[key].append(r['keterangan'])

    if unmatched:
        for r in unmatched[:30]:
            print('UNMATCHED', r['tiket'], r['tanggal'], repr(r['kategori']), repr(r['keterangan'][:80]))
        raise SystemExit(f'{len(unmatched)} baris Keterangan tidak bisa dipetakan ke repoData')

    by_key = {}
    for key, vals in extras.items():
        date = key.split('|')[1]
        by_key[key] = {'k': ' · '.join(vals), 'b': MONTHS[int(date[4:6]) - 1]}
    return {
        'meta': {
            'rows': len(rows),
            'entries': entry_count,
            'keteranganRows': ket_rows,
            'keteranganEntries': len(by_key),
            'match': dict(how),
        },
        'byKey': by_key,
    }


def sanitize_json(obj):
    s = json.dumps(obj, ensure_ascii=False, separators=(',', ':'))
    return s.replace('</', '<\\/')


def inject_extra(html, payload):
    # Buang blok lama kalau script dijalankan ulang.
    html = re.sub(r'<script[^>]*id="repoExtra"[^>]*>.*?</script>\n?', '', html, flags=re.S)
    tag = f'<script id="repoExtra" type="application/json">{sanitize_json(payload)}</script>\n'
    m = re.search(r'<script[^>]*id="repoData"[^>]*>.*?</script>\n?', html, re.S)
    if not m:
        raise SystemExit('repoData tidak ditemukan untuk disisipi repoExtra')
    return html[:m.end()] + tag + html[m.end():]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--xlsx', default=str(DEFAULT_XLSX))
    ap.add_argument('--index', default=str(DEFAULT_INDEX))
    ap.add_argument('--write-json', default=str(EXTRA_JSON))
    args = ap.parse_args()

    rows, used = read_excel(args.xlsx)
    index_path = Path(args.index)
    html = index_path.read_text(encoding='utf-8')
    data = read_repo_data(html)
    payload = build_extras(rows, data)
    payload['meta']['source'] = Path(args.xlsx).name
    payload['meta']['sheets'] = used

    EXTRA_JSON.write_text(json.dumps(payload, ensure_ascii=False, indent=1), encoding='utf-8')
    out = inject_extra(html, payload)
    index_path.write_text(out, encoding='utf-8')
    print(f"OK rows={len(rows)} keteranganEntries={payload['meta']['keteranganEntries']} match={payload['meta']['match']} sheets={used}")
    print(f"repoExtra ditanam di {index_path} ({len(sanitize_json(payload))} chars); JSON: {EXTRA_JSON}")


if __name__ == '__main__':
    main()
