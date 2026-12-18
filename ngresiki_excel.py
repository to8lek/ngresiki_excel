#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ngresiki_excel.py - Membersihkan file Excel (.xlsx / .xlsm) agar cepat dibuka.

Hanya memakai pustaka standar Python 3.8+ (tanpa pip install), jalan offline.
File asli TIDAK diubah; hasil disimpan sebagai <nama>_bersih.xlsx / .xlsm.

Yang dibersihkan:
  1. Link eksternal (xl/externalLinks) -> dihapus, KECUALI masih dipakai rumus
     atau chart (dalam kasus itu dibiarkan dan diberi peringatan).
  2. Defined name (Name Manager) yang rusak: #REF!, #N/A, atau menunjuk ke file
     eksternal -> dihapus, KECUALI masih dipakai rumus. Print_Area dsb. aman.
  3. Sel kosong yang hanya berisi format di luar area data (mis. sampai kolom
     XFD atau ratusan ribu baris kosong) -> dibuang. Isi, rumus, merge, dan
     format di dalam area data tidak disentuh. Makro VBA (.xlsm) tetap utuh.

Pemakaian:
  python ngresiki_excel.py file1.xlsx file2.xlsm
  python ngresiki_excel.py D:\\Folder\\KKP          (semua xlsx/xlsm di folder)
  python ngresiki_excel.py -r D:\\Folder\\KKP       (termasuk subfolder)
  python ngresiki_excel.py file.xlsx --dry-run     (hanya laporan, tidak menulis)
  python ngresiki_excel.py file.xlsx --margin 10   (cadangan kolom/baris)
  python ngresiki_excel.py file.xlsx --timpa       (timpa file asli; backup .bak dibuat)

Tutup file di Excel sebelum dijalankan.
"""
import argparse
import os
import re
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET

SHEET_RE = re.compile(r'xl/worksheets/sheet\d+\.xml$')
CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)
ROW_RE = re.compile(r'<row [^>]*?(?:/>|>.*?</row>)', re.S)
NAME_RE = re.compile(r'<definedName ([^>]*)>(.*?)</definedName>', re.S)
REAL_RE = re.compile(r'<v>|<f[ >/]|<is>')
ROW_NUM_RE = re.compile(r'\br="(\d+)"')


def col2n(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


def n2col(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def split_ref(ref):
    m = re.match(r'\$?([A-Z]+)\$?(\d+)', ref)
    return (col2n(m.group(1)), int(m.group(2))) if m else (0, 0)


def fmt(n):
    for u in ('B', 'KB', 'MB', 'GB'):
        if n < 1024 or u == 'GB':
            return '%.1f %s' % (n, u) if u != 'B' else '%d B' % n
        n /= 1024.0


def formulas_of(xml):
    return re.findall(r'<f[^>]*>([^<]*)</f>', xml)


def clean_sheet(xml, margin, min_size):
    """Kembalikan (xml_baru, jumlah_sel_dibuang) atau (xml, 0) jika tak berubah."""
    if len(xml) < min_size:
        return xml, 0
    max_c = max_r = 0
    for m in CELL_RE.finditer(xml):
        t = m.group(0)
        if not t.endswith('/>') and REAL_RE.search(t):
            max_c = max(max_c, col2n(m.group(1)))
            max_r = max(max_r, int(m.group(2)))
    if not max_c:
        return xml, 0
    # area merge juga dianggap bagian dari data
    for ref in re.findall(r'<mergeCell ref="([^"]+)"', xml):
        for part in ref.split(':'):
            c, r = split_ref(part)
            if c <= max_c + 50 and r <= max_r + 200:
                max_c, max_r = max(max_c, c), max(max_r, r)
    lim_c, lim_r = max_c + margin, max_r + margin * 5
    removed = [0]

    def fix_cell(m):
        t = m.group(0)
        if t.endswith('/>') and col2n(m.group(1)) > lim_c:
            removed[0] += 1
            return ''
        return t

    def fix_row(m):
        rt = m.group(0)
        mm = ROW_NUM_RE.search(rt)
        if mm is None:
            # baris tanpa atribut r (nomor baris implisit dari posisi):
            # jangan buang seluruh baris -- cukup rapikan sel format di luar kolom.
            return CELL_RE.sub(fix_cell, rt)
        rn = int(mm.group(1))
        if rn > lim_r and not REAL_RE.search(rt):
            removed[0] += len(CELL_RE.findall(rt)) or 1
            return ''
        rt = CELL_RE.sub(fix_cell, rt)
        return re.sub(r' spans="[^"]*"', '', rt, count=1)

    new = ROW_RE.sub(fix_row, xml)
    if not removed[0]:
        return xml, 0
    new = re.sub(r'<dimension ref="[^"]*"/>',
                 '<dimension ref="A1:%s%d"/>' % (n2col(max_c), max_r), new, count=1)
    return new, removed[0]


def process(src, dst, margin, min_size, dry):
    zin = zipfile.ZipFile(src)
    names = zin.namelist()
    log = []

    wb = zin.read('xl/workbook.xml').decode('utf8')

    # Kumpulkan semua rumus (sheet + chart) untuk cek pemakaian
    all_f = []
    for n in names:
        if SHEET_RE.match(n):
            x = zin.read(n).decode('utf8', 'ignore')
            all_f.extend(formulas_of(x))
    chart_txt = ''
    for n in names:
        if n.startswith('xl/charts/chart') and n.endswith('.xml'):
            chart_txt += zin.read(n).decode('utf8', 'ignore')
    f_text = '\n'.join(all_f)
    # abaikan teks di dalam tanda kutip (string literal & nama sheet) agar tidak salah deteksi
    f_text_names = re.sub(r"&quot;.*?&quot;|\"[^\"\n]*\"|'[^'\n]*'", ' ', f_text)

    # ---- link eksternal
    ext_files = [n for n in names if re.match(r'xl/externalLinks/[^/]+\.xml$', n)]
    ext_used = bool(re.search(r'\[\d+\]', f_text)) or bool(re.search(r'\[\d+\]', chart_txt))
    remove_ext = bool(ext_files) and not ext_used
    # link eksternal dipertahankan HANYA kalau file-nya ada DAN masih dipakai
    ext_kept = bool(ext_files) and ext_used
    if ext_files and ext_used:
        log.append('PERINGATAN: rumus/chart masih memakai link eksternal -> link DIPERTAHANKAN.')
    elif ext_files:
        log.append('Link eksternal dihapus: %d' % len(ext_files))

    # ---- defined name
    dn = NAME_RE.findall(wb)
    bad = {}
    for attrs, val in dn:
        if '_xlnm.' in attrs:
            continue
        nm = re.search(r'name="([^"]+)"', attrs).group(1)
        is_bad = '#REF' in val or '#N/A' in val or bool(re.search(r'\[\d+\]', val))
        # Hanya kalau link eksternal benar-benar dipertahankan (ada & dipakai)
        # nama yang menunjuk ke link itu jangan dihapus. Nama yatim yang menunjuk
        # ke [n] padahal tidak ada file externalLinks tetap dianggap rusak (fix #5).
        if is_bad and ext_kept and re.search(r'\[\d+\]', val):
            is_bad = False
        if is_bad:
            bad[nm] = True
    still_used = set()
    for nm in bad:
        if len(nm) <= 3 and nm.isalpha():
            pat = r'(?<![\w.!\'"$:])' + re.escape(nm) + r'(?![\w.(!\'"$:])'
        else:
            pat = r'(?<![\w.$])' + re.escape(nm) + r'(?![\w.($])'
        if re.search(pat, f_text_names):
            still_used.add(nm)
    removable = {n for n in bad if n not in still_used}
    if still_used:
        log.append('Nama rusak yang masih dipakai rumus (dipertahankan): %s' % ', '.join(sorted(still_used)[:10]))
    n_rm = sum(1 for a, v in dn if '_xlnm.' not in a and re.search(r'name="([^"]+)"', a).group(1) in removable)
    log.append('Defined name: %d -> hapus %d' % (len(dn), n_rm))

    # ---- tulis hasil
    removed_cells = 0
    zout = None if dry else zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED, compresslevel=6)
    for it in zin.infolist():
        n = it.filename
        if remove_ext and re.match(r'xl/externalLinks/', n):
            continue
        data = zin.read(n)
        if n == 'xl/workbook.xml':
            kept = [m.group(0) for m in NAME_RE.finditer(wb)
                    if re.search(r'name="([^"]+)"', m.group(1)).group(1) not in removable
                    or '_xlnm.' in m.group(1)]
            rep = '<definedNames>' + ''.join(kept) + '</definedNames>' if kept else ''
            w2 = re.sub(r'<definedNames>.*?</definedNames>', lambda m: rep, wb, flags=re.S)
            if remove_ext:
                w2 = re.sub(r'<externalReferences>.*?</externalReferences>', '', w2, flags=re.S)
            # Fix #2: pastikan workbook.xml hasil masih well-formed sebelum ditulis,
            # supaya file tidak "lolos" verify ZIP tapi gagal dibuka Excel.
            try:
                ET.fromstring(w2.encode('utf8'))
            except ET.ParseError as e:
                raise ValueError('workbook.xml hasil tidak well-formed: %s' % e)
            data = w2.encode('utf8')
        elif remove_ext and n == 'xl/_rels/workbook.xml.rels':
            t = data.decode('utf8')
            t = re.sub(r'<Relationship [^>]*externalLink[^>]*/>', '', t)
            data = t.encode('utf8')
        elif remove_ext and n == '[Content_Types].xml':
            t = data.decode('utf8')
            t = re.sub(r'<Override [^>]*externalLink[^>]*/>', '', t)
            data = t.encode('utf8')
        elif SHEET_RE.match(n):
            x = data.decode('utf8')
            x2, k = clean_sheet(x, margin, min_size)
            if k:
                removed_cells += k
                data = x2.encode('utf8')
        if zout:
            zout.writestr(it, data, compress_type=zipfile.ZIP_DEFLATED)
    if zout:
        zout.close()
    log.append('Sel kosong berformat dibuang: %s' % format(removed_cells, ','))
    return log


def verify(src, dst):
    """Pastikan jumlah isi sel/rumus per sheet sama dengan file asli,
    dan workbook.xml hasil masih XML yang valid (well-formed)."""
    a, b = zipfile.ZipFile(src), zipfile.ZipFile(dst)
    if b.testzip() is not None:
        return False, 'ZIP hasil rusak'
    # Fix #2: well-formedness workbook.xml hasil
    try:
        ET.fromstring(b.read('xl/workbook.xml'))
    except Exception as e:  # noqa
        return False, 'workbook.xml hasil tidak valid: %s' % e
    for n in a.namelist():
        if SHEET_RE.match(n):
            x, y = a.read(n), b.read(n)
            if x != y:
                ca = len(re.findall(rb'<v>|<f[ >/]|<is>', x))
                cb = len(re.findall(rb'<v>|<f[ >/]|<is>', y))
                if ca != cb:
                    return False, 'isi sel berbeda di %s (%d vs %d)' % (n, ca, cb)
    return True, 'OK (isi sel & rumus identik, workbook.xml valid)'


def collect(paths, recursive):
    out = []
    for p in paths:
        if os.path.isdir(p):
            if recursive:
                for r, _, fs in os.walk(p):
                    out += [os.path.join(r, f) for f in fs]
            else:
                out += [os.path.join(p, f) for f in os.listdir(p)]
        else:
            out.append(p)
    return sorted(f for f in out if f.lower().endswith(('.xlsx', '.xlsm', '.xltx', '.xltm'))
                  and not os.path.basename(f).startswith('~$')
                  and not os.path.splitext(f)[0].endswith('_bersih'))


def main():
    ap = argparse.ArgumentParser(prog='ngresiki_excel',
                                 description='Bersihkan file Excel agar cepat dibuka.')
    ap.add_argument('path', nargs='+', help='file .xlsx/.xlsm atau folder')
    ap.add_argument('-r', '--rekursif', action='store_true', help='ikut subfolder')
    ap.add_argument('--dry-run', action='store_true', help='hanya laporan, tidak menulis file')
    ap.add_argument('--margin', type=int, default=6, help='cadangan kolom di luar data (default 6)')
    ap.add_argument('--min-ukuran', type=int, default=100000,
                    help='hanya bersihkan sheet XML lebih besar dari ini, byte (default 100000)')
    ap.add_argument('--timpa', action='store_true', help='timpa file asli (backup .bak dibuat)')
    args = ap.parse_args()

    files = collect(args.path, args.rekursif)
    if not files:
        print('Tidak ada file .xlsx/.xlsm ditemukan.')
        return 1
    for f in files:
        base, ext = os.path.splitext(f)
        dst = base + '_bersih' + ext
        print('=' * 60)
        print(f, '(%s)' % fmt(os.path.getsize(f)))
        try:
            log = process(f, dst, args.margin, args.min_ukuran, args.dry_run)
            for l in log:
                print('  -', l)
            if args.dry_run:
                continue
            ok, msg = verify(f, dst)
            print('  - Verifikasi:', msg)
            if not ok:
                os.remove(dst)
                print('  ! Hasil dibatalkan, file asli tidak diubah.')
                continue
            print('  - Hasil: %s (%s)' % (dst, fmt(os.path.getsize(dst))))
            if args.timpa:
                shutil.copy2(f, f + '.bak')
                shutil.move(dst, f)
                print('  - File asli ditimpa; backup: %s.bak' % f)
        except Exception as e:  # noqa
            print('  ! GAGAL:', e)
            if os.path.exists(dst) and not args.dry_run:
                os.remove(dst)
    return 0


if __name__ == '__main__':
    sys.exit(main())
