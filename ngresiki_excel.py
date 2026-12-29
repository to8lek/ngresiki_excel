#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ngresiki_excel.py - Membersihkan file Excel (.xlsx / .xlsm) agar cepat dibuka.

Hanya memakai pustaka standar Python 3.8+ (tanpa pip install), jalan offline.
File asli TIDAK diubah; hasil disimpan sebagai <nama>_bersih.xlsx / .xlsm.

Yang dibersihkan:
  1. Link eksternal (xl/externalLinks) -> dihapus, KECUALI masih dipakai rumus
     atau chart (dalam kasus itu dibiarkan dan diberi peringatan).
  2. Defined name (Name Manager) yang RUSAK -> dihapus (evaluasi transitif):
     nilai error (#REF!/#NAME?/#N/A/#VALUE!/...), =NA(), konstanta array sisa
     link mati / Excel-4 macro {"..."}, menunjuk link eksternal [n] yang tak
     dipakai, atau merujuk nama lain yang tak-ada/ikut-rusak (-> #NAME?). Nama
     yang menghasilkan nilai nyata (konstanta, rujukan sel/range valid, rumus
     atas nama sehat) DIPERTAHANKAN -- termasuk definisi valid yang namanya
     kebetulan sama dengan nama rusak. Selain itu, hidden defined name (atribut
     hidden="1", sisa add-in/Excel-4 macro mis. @RISK/FactSet) yang TIDAK dipakai
     rumus & tak terjangkau nama dipertahankan ikut dibuang (matikan: --tanpa-hidden).
  3. Sel kosong yang hanya berisi format di luar area data (mis. sampai kolom
     XFD atau ratusan ribu baris kosong) -> dibuang. Isi, rumus, merge, dan
     format di dalam area data tidak disentuh. Makro VBA (.xlsm) tetap utuh.
  4. styles.xml:
     a. cellStyleXfs + named cell style (cellStyles): named style non-builtin
        (sering sampah hasil merge workbook asing) dibuang beserta catatan
        cellStyleXfs yang tak dirujuk cellXfs; xfId di cellXfs/cellStyles
        dinomori ulang. Hanya style bawaan (builtinId) yang dipertahankan.
     b. cellXfs: format sel kembar (byte-identik) digabung dan yang tak terpakai
        dibuang, lalu rujukan s=/style= di tiap sheet dinomori ulang.
  5. sharedStrings.xml: string yang tak lagi dipakai dibuang & string kembar
     digabung, lalu indeks <v> pada sel t="s" dinomori ulang. Dilewati jika ada
     pivot cache.
  6. Bloat aman lain: calcChain.xml (rantai urutan hitung; Excel membangun ulang
     saat buka, fullCalcOnLoad diset) dan printerSettings (*.bin) dibuang beserta
     relationship & content-type/pageSetup r:id-nya. Matikan dgn --tanpa-calcchain
     / --tanpa-printer bila perlu.

Pembersihan #4 dan #5 selalu diverifikasi dengan "resolve": tiap rujukan pada
hasil harus menunjuk ke isi <xf>/<si> yang PERSIS sama seperti di file asli;
kalau tidak, hasil dibatalkan dan file asli tidak disentuh.

Pemakaian:
  python ngresiki_excel.py file1.xlsx file2.xlsm
  python ngresiki_excel.py D:\\Folder\\KKP          (semua xlsx/xlsm di folder)
  python ngresiki_excel.py -r D:\\Folder\\KKP       (termasuk subfolder)
  python ngresiki_excel.py file.xlsx --diagnosa    (rinci & klasifikasi penyebab lambat, tidak menulis)
  python ngresiki_excel.py file.xlsx --dry-run     (hanya laporan, tidak menulis)
  python ngresiki_excel.py file.xlsx --margin 10   (cadangan kolom/baris)
  python ngresiki_excel.py file.xlsx --timpa       (timpa file asli; backup .bak dibuat)
  python ngresiki_excel.py file.xlsx --tanpa-styles --tanpa-strings

Tutup file di Excel sebelum dijalankan.
"""
import argparse
import html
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

# Elemen di styles.xml / sharedStrings.xml
XF_RE = re.compile(r'<xf\b[^>]*?/>|<xf\b[^>]*?>.*?</xf>', re.S)
SI_RE = re.compile(r'<si\b[^>]*?/>|<si\b[^>]*?>.*?</si>', re.S)
CELLXFS_RE = re.compile(r'<cellXfs\b[^>]*?>.*?</cellXfs>', re.S)
CELLXFS_OPEN_RE = re.compile(r'<cellXfs\b[^>]*?>')
SST_OPEN_RE = re.compile(r'<sst\b[^>]*?>')

# styles.xml lebih dalam: named cell style (gallery) + cellStyleXfs (catatan
# style yang dirujuk cellXfs via xfId). Dipakai pembersihan cellStyleXfs/cellStyles.
CELLSTYLEXFS_RE = re.compile(r'(<cellStyleXfs\b[^>]*?>)(.*?)(</cellStyleXfs>)', re.S)
CELLSTYLES_RE = re.compile(r'(<cellStyles\b[^>]*?>)(.*?)(</cellStyles>)', re.S)
CELLXFS_FULL_RE = re.compile(r'(<cellXfs\b[^>]*?>)(.*?)(</cellXfs>)', re.S)
CELLSTYLE_RE = re.compile(r'<cellStyle\b[^>]*?/>|<cellStyle\b[^>]*?>.*?</cellStyle>', re.S)
XFID_RE = re.compile(r'\bxfId="(\d+)"')

# Rujukan indeks ke styles.xml / sharedStrings.xml di dalam sheet.
# PENTING: pola yang dipakai untuk MENGUMPULKAN, MENERAPKAN, dan MEMVERIFIKASI
# harus sama persis agar urutan kemunculan selalu sejajar.
RE_STYLE_REF = re.compile(r'(<(?:c|row)\b[^>]*?\bs=")(\d+)(")')
RE_COL_REF = re.compile(r'(<col\b[^>]*?\bstyle=")(\d+)(")')
RE_SS_REF = re.compile(r'(<c\b[^>]*?\bt="s"[^>]*?>\s*<v>)(\d+)(</v>)', re.S)

# Rujukan link eksternal SEJATI dalam teks rumus: indeks [n] yang diikuti
# (opsional nama sheet, atau sheet berkutip) lalu '!', mis. [1]Sheet1!$A$1 atau
# '[1]Buku.xlsx'!Nama. Dibedakan dari referensi tabel berstruktur yang kolomnya
# kebetulan angka, mis. Table1[2024] (tak diikuti '!') agar tak jadi positif
# palsu yang mempertahankan link mati. (saran #4)
EXT_LINK_RE = re.compile(r"\[\d+\]'[^'\n]*'!|\[\d+\][^\[\]!,'\"]*!|'\[\d+\][^'\n]*'!")

# Deteksi untuk diagnosa (analisis penyebab lambat/bloat)
VOLATILE_RE = re.compile(
    r'\b(NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|OFFSET|INDIRECT|CELL|INFO)\s*\(', re.I)
WHOLECOL_RE = re.compile(r'(?<![\w.$:])\$?[A-Z]{1,3}:\$?[A-Z]{1,3}(?![\w.$:(])')
SEV_ORDER = {'TINGGI': 0, 'SEDANG': 1, 'RENDAH': 2, 'INFO': 3}


# Literal error Excel yang bisa muncul di "Refers To" sebuah defined name.
NAME_ERR_LITERALS = ('#REF!', '#N/A', '#NAME?', '#VALUE!', '#DIV/0!', '#NULL!',
                     '#NUM!', '#SPILL!', '#CALC!', '#GETTING_DATA', '#FIELD!',
                     '#CONNECT!', '#BLOCKED!', '#UNKNOWN!')
_NAME_EXT_RE = re.compile(r'\[\d+\]')          # rujukan link eksternal [n]
_CELL_A1_RE = re.compile(r'\$?[A-Z]{1,3}\$?\d+')


def _arr_const_junk(su):
    """True bila refers-to berupa konstanta array yang MENGANDUNG string, mis.
    {"Sensitivity",...} atau {"'Sheet'!$A$1"}. Ini hampir selalu sampah: sisa
    link mati, atau definisi Excel 4.0 Macro (Report Manager/Scenario, nama
    wrn.*/rpt.*). Array murni angka {1,2,3} (bisa jadi koefisien sah) TIDAK
    dianggap sampah."""
    return su.startswith('{') and su.endswith('}') and '"' in su


def _name_ref_tokens(v, name_set):
    """Nama lain yang dirujuk oleh sebuah refers-to (buang string, nama sheet,
    rujukan sel A1, kolom, fungsi, dan rujukan tabel berstruktur Table[...])."""
    s = re.sub(r'"[^"]*"', ' ', v)          # string literal
    s = re.sub(r"'[^']*'!", ' ', s)          # 'Nama Sheet'!
    s = re.sub(r"[A-Za-z0-9_.]+!", ' ', s)   # Sheet! polos
    s = _CELL_A1_RE.sub(' ', s)              # $A$1 / A1
    out = set()
    for t in re.findall(r"[A-Za-z_\\][\w.\\?]*", s):
        if t in ('TRUE', 'FALSE'):
            continue
        if len(t) <= 3 and t.isalpha() and t.isupper():
            continue                         # huruf kolom (A, AB, XFD)
        # token diikuti '(' = fungsi, atau '[' = rujukan tabel -> bukan nama yg
        # harus terdefinisi; lewati (arah aman: cenderung MEMPERTAHANKAN).
        after = re.search(re.escape(t) + r'\s*([(\[])', v)
        if after and t not in name_set:
            continue
        out.add(t)
    return out


_HIDDEN_RE = re.compile(r'\bhidden="(?:1|true)"', re.I)


def name_drop_flags(dn, name_of, ext_kept, used_pred=None, drop_hidden=False):
    """Tentukan defined name mana yang dibuang, lewat evaluasi transitif.

    dn: list (attrs, value) urut dokumen (value masih ter-escape XML).
    name_of: fungsi attrs -> nama (string).
    ext_kept: True bila link eksternal benar-benar dipertahankan di output.
    used_pred: fungsi nama -> bool, True bila nama dipakai rumus worksheet
        (dipakai untuk keputusan hidden-name; boleh None bila drop_hidden=False).
    drop_hidden: bila True, hidden defined name (atribut hidden="1", sisa add-in
        /Excel-4 macro seperti @RISK/FactSet) yang TIDAK dipakai rumus DAN tak
        terjangkau dari nama yang dipertahankan ikut dibuang.

    Sebuah nama RUSAK bila nilai (Refers To)-nya:
      - mengandung literal error (#REF!/#NAME?/#N/A/#VALUE!/...), atau
      - berupa =NA(), atau konstanta array sisa link mati {"...!..."}, atau
      - menunjuk link eksternal [n] yang tidak dipertahankan, atau
      - merujuk nama lain yang TIDAK ADA / ikut rusak (transitif -> #NAME?).
    Nama yang menghasilkan nilai nyata (konstanta, rujukan sel/range valid,
    rumus atas nama-nama sehat) DIPERTAHANKAN.

    Mengembalikan (drop_flags, n_rusak, n_hidden): list bool sejajar dn, jumlah
    nama rusak, dan jumlah hidden-name yang dibuang.
    """
    vals = [html.unescape(v).strip() for _, v in dn]
    names = [html.unescape(name_of(a)) for a, _ in dn]
    name_set = set(names)

    def intrinsic_bad(s):
        if any(e in s for e in NAME_ERR_LITERALS):
            return True
        su = s.lstrip('=').strip()
        if su == 'NA()':
            return True
        if _arr_const_junk(su):
            return True
        if not ext_kept and _NAME_EXT_RE.search(s):
            return True
        return False

    good = [not intrinsic_bad(s) for s in vals]
    refs = [_name_ref_tokens(vals[i], name_set) if good[i] else frozenset()
            for i in range(len(dn))]
    # Fixpoint: nama jadi RUSAK bila merujuk nama yang tak ada / tak sehat.
    # Monoton menurun -> pasti berhenti.
    while True:
        good_names = {names[i] for i in range(len(dn)) if good[i]}
        changed = False
        for i in range(len(dn)):
            if good[i] and any(r not in good_names for r in refs[i]):
                good[i] = False
                changed = True
        if not changed:
            break
    drop = [not g for g in good]
    n_rusak = sum(drop)
    n_hidden = 0

    if drop_hidden:
        hidden = [bool(_HIDDEN_RE.search(a)) for a, _ in dn]
        up = used_pred or (lambda nm: False)
        # Nama "akar" yang pasti dipertahankan: tidak rusak DAN (terlihat di Name
        # Manager ATAU dipakai rumus). Semua nama yang terjangkau dari akar lewat
        # rujukan refers-to ikut dipertahankan (agar nama itu tak jadi #NAME?).
        by_name = {}
        for i, nm in enumerate(names):
            by_name.setdefault(nm, []).append(i)
        keep_names = set()
        stack = []
        for i in range(len(dn)):
            if good[i] and ((not hidden[i]) or up(names[i])):
                if names[i] not in keep_names:
                    keep_names.add(names[i])
                    stack.append(names[i])
        while stack:
            nm = stack.pop()
            for i in by_name.get(nm, []):
                if not good[i]:
                    continue
                for r in refs[i]:
                    if r not in keep_names:
                        keep_names.add(r)
                        stack.append(r)
        for i in range(len(dn)):
            if good[i] and hidden[i] and names[i] not in keep_names:
                drop[i] = True
                n_hidden += 1

    return drop, n_rusak, n_hidden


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
        if mm is not None:
            rn = int(mm.group(1))
            if rn > lim_r and not REAL_RE.search(rt):
                removed[0] += len(CELL_RE.findall(rt)) or 1
                return ''
        # baris tanpa atribut r: nomor implisit dari posisi -- jangan buang
        # seluruhnya, cukup rapikan sel format di luar kolom.
        before = removed[0]
        rt2 = CELL_RE.sub(fix_cell, rt)
        if removed[0] != before:
            # hanya baris yang benar-benar berubah yang 'spans'-nya ikut dibuang
            # (bisa jadi usang setelah sel dibuang); baris lain dibiarkan apa adanya.
            rt2 = re.sub(r' spans="[^"]*"', '', rt2, count=1)
        return rt2

    new = ROW_RE.sub(fix_row, xml)
    if not removed[0]:
        return xml, 0
    new = re.sub(r'<dimension ref="[^"]*"\s*/>',
                 '<dimension ref="A1:%s%d"/>' % (n2col(max_c), max_r), new, count=1)
    return new, removed[0]


def build_remap(items, used):
    """items: daftar string elemen (<xf>/<si>) berurut sesuai indeks.
    used: himpunan indeks yang dipakai. Buang yang tak dipakai, gabung yang
    byte-identik. Kembalikan (remap old->new, kept=daftar elemen baru) atau
    (None, None) bila ada indeks di luar jangkauan (file rusak)."""
    remap = {}
    kept = []
    canon = {}
    for old in sorted(used):
        if old < 0 or old >= len(items):
            return None, None
        el = items[old]
        if el in canon:
            remap[old] = canon[el]
        else:
            new = len(kept)
            canon[el] = new
            kept.append(el)
            remap[old] = new
    return remap, kept


def remap_sheet(xml, style_remap, str_remap):
    """Terapkan penomoran ulang indeks style & shared-string pada satu sheet."""
    if style_remap is not None:
        xml = RE_STYLE_REF.sub(
            lambda m: m.group(1) + str(style_remap[int(m.group(2))]) + m.group(3), xml)
        xml = RE_COL_REF.sub(
            lambda m: m.group(1) + str(style_remap[int(m.group(2))]) + m.group(3), xml)
    if str_remap is not None:
        xml = RE_SS_REF.sub(
            lambda m: m.group(1) + str(str_remap[int(m.group(2))]) + m.group(3), xml)
    return xml


def _refs(pattern, xml):
    return [int(m.group(2)) for m in pattern.finditer(xml)]


def remap_resolves_ok(old_xml, new_xml, xfs_old, xfs_new, str_remap_on,
                      si_old, si_new, style_remap_on):
    """Verifikasi: tiap rujukan di new_xml menunjuk ke isi yang sama persis
    seperti rujukan padanannya di old_xml (struktur sheet belum berubah, jadi
    urutan kemunculan sejajar 1:1)."""
    if style_remap_on:
        for pat in (RE_STYLE_REF, RE_COL_REF):
            o, n = _refs(pat, old_xml), _refs(pat, new_xml)
            if len(o) != len(n):
                return False
            for a, b in zip(o, n):
                if a >= len(xfs_old) or b >= len(xfs_new) or xfs_old[a] != xfs_new[b]:
                    return False
    if str_remap_on:
        o, n = _refs(RE_SS_REF, old_xml), _refs(RE_SS_REF, new_xml)
        if len(o) != len(n):
            return False
        for a, b in zip(o, n):
            if a >= len(si_old) or b >= len(si_new) or si_old[a] != si_new[b]:
                return False
    return True


def prune_cellstyles(styles_xml):
    """Buang named cell style non-builtin (gallery sampah dari merge workbook
    asing) beserta catatan cellStyleXfs yang tak dirujuk cellXfs, lalu nomori
    ulang xfId di dalam cellXfs & cellStyles yang tersisa.

    Aman karena: sel merujuk cellXfs (lewat s=), cellXfs merujuk cellStyleXfs
    (lewat xfId); menghapus LABEL named style tidak mengubah catatan style yang
    dipakai sel selama catatan yang DIRUJUK cellXfs tetap dipertahankan. Indeks &
    jumlah cellXfs TIDAK berubah (hanya nilai atribut xfId di dalamnya), jadi
    rujukan s= di sheet tak terpengaruh.

    Kembalikan (styles_xml_baru, (n_csx_lama, n_csx_baru, n_cs_lama, n_cs_baru))
    atau (styles_xml, None) bila tak aman / tak ada penghematan."""
    csx_m = CELLSTYLEXFS_RE.search(styles_xml)
    cs_m = CELLSTYLES_RE.search(styles_xml)
    cx_m = CELLXFS_FULL_RE.search(styles_xml)
    if not (csx_m and cs_m and cx_m):
        return styles_xml, None
    csx = XF_RE.findall(csx_m.group(2))
    cellstyles = CELLSTYLE_RE.findall(cs_m.group(2))
    cellxfs = XF_RE.findall(cx_m.group(2))
    n = len(csx)
    if not n or not cellstyles:
        return styles_xml, None

    # Indeks cellStyleXfs yang harus dipertahankan.
    used = {0}  # indeks 0 (Normal) selalu ada
    cx_xfid = []
    for xf in cellxfs:
        mm = XFID_RE.search(xf)
        k = int(mm.group(1)) if mm else 0  # tanpa atribut xfId -> default 0
        cx_xfid.append(k)
        used.add(k)
    kept_styles, cs_xfid = [], []
    for s in cellstyles:
        if 'builtinId' in s:  # hanya style bawaan yang dipertahankan
            mm = XFID_RE.search(s)
            k = int(mm.group(1)) if mm else 0
            used.add(k)
            kept_styles.append(s)
            cs_xfid.append(k)
    if any(k < 0 or k >= n for k in used):
        return styles_xml, None

    remap, kept = build_remap(csx, used)
    if remap is None:
        return styles_xml, None
    saving = (len(csx) - len(kept)) + (len(cellstyles) - len(kept_styles))
    if saving <= 0:
        return styles_xml, None

    # Verifikasi resolve: tiap xfId baru harus menunjuk catatan byte-identik.
    for xf, k in zip(cellxfs, cx_xfid):
        if csx[k] != kept[remap[k]]:
            return styles_xml, None
    for s, k in zip(kept_styles, cs_xfid):
        if csx[k] != kept[remap[k]]:
            return styles_xml, None

    def _set_xfid(el, newk, force):
        if XFID_RE.search(el):
            return XFID_RE.sub('xfId="%d"' % newk, el, count=1)
        return el  # tanpa xfId berarti 0; remap[0]==0 sehingga tetap benar

    new_cellxfs = [_set_xfid(xf, remap[k], False) for xf, k in zip(cellxfs, cx_xfid)]
    new_cellstyles = [_set_xfid(s, remap[k], True) for s, k in zip(kept_styles, cs_xfid)]

    def _count(open_tag, m):
        return re.sub(r'count="\d+"', 'count="%d"' % m, open_tag, count=1)

    new_csx_block = _count(csx_m.group(1), len(kept)) + ''.join(kept) + csx_m.group(3)
    new_cx_block = cx_m.group(1) + ''.join(new_cellxfs) + cx_m.group(3)
    new_cs_block = _count(cs_m.group(1), len(kept_styles)) + ''.join(new_cellstyles) + cs_m.group(3)

    out = (styles_xml.replace(csx_m.group(0), new_csx_block, 1)
           .replace(cx_m.group(0), new_cx_block, 1)
           .replace(cs_m.group(0), new_cs_block, 1))
    return out, (len(csx), len(kept), len(cellstyles), len(kept_styles))


def process(src, dst, margin, min_size, dry, do_styles=True, do_strings=True,
            do_calcchain=True, do_printer=True, do_hidden=True):
    zin = zipfile.ZipFile(src)
    names = zin.namelist()
    log = []

    wb = zin.read('xl/workbook.xml').decode('utf8')

    sheet_names = [n for n in names if SHEET_RE.match(n)]
    sheets_raw = {n: zin.read(n).decode('utf8') for n in sheet_names}

    # Kumpulkan semua rumus (sheet + chart) untuk cek pemakaian
    all_f = []
    for n in sheet_names:
        all_f.extend(formulas_of(sheets_raw[n]))
    chart_txt = ''
    for n in names:
        if n.startswith('xl/charts/chart') and n.endswith('.xml'):
            chart_txt += zin.read(n).decode('utf8', 'ignore')
    f_text = '\n'.join(all_f)

    dn = NAME_RE.findall(wb)  # daftar (attrs, val) urut dokumen

    # Korpus untuk cek "nama masih dipakai": selain rumus sel, sertakan juga
    # rumus chart dan conditional formatting / data validation (<formula...>),
    # tempat defined name juga bisa dirujuk. Memperluas ke dua sumber ini hanya
    # menambah recall dari sumber rumus yang SAH -> paling banter MEMPERTAHANKAN
    # nama (aman), tak pernah membuat nama terpakai jadi terbuang. (saran #3)
    # CATATAN: nilai antar-defined-name TIDAK disertakan -- ribuan nama "mati"
    # eksternal saling merujuk, sehingga akan salah menyimpulkan link eksternal
    # masih dipakai dan membatalkan pembersihan.
    cf_dv = []
    for sx in sheets_raw.values():
        cf_dv.extend(re.findall(r'<formula[^>]*>([^<]*)</formula[^>]*>', sx))
    name_use_text = '\n'.join([f_text, chart_txt, '\n'.join(cf_dv)])
    # abaikan teks di dalam tanda kutip (string literal & nama sheet) agar tidak salah deteksi
    f_text_names = re.sub(r"&quot;.*?&quot;|\"[^\"\n]*\"|'[^'\n]*'", ' ', name_use_text)

    # ---- link eksternal & defined name (saling terkait) ----
    ext_re = re.compile(r'\[\d+\]')  # untuk cek NILAI defined name (bukan rumus)
    ext_files = [n for n in names if re.match(r'xl/externalLinks/[^/]+\.xml$', n)]
    # Di TEKS RUMUS pakai EXT_LINK_RE agar kolom tabel bernumerik (Table1[2024])
    # tidak dikira pemakaian link eksternal. (saran #4)
    ext_in_formula = bool(EXT_LINK_RE.search(f_text)) or bool(EXT_LINK_RE.search(chart_txt))

    def _name(attrs):
        return re.search(r'name="([^"]+)"', attrs).group(1)

    # Token identifier yang muncul di rumus (sekali jalan) sebagai saringan cepat:
    # mayoritas nama (ratusan ribu nama eksternal unik) langsung ditolak lewat
    # pengecekan keanggotaan O(1). Hanya nama yang benar-benar muncul sebagai token
    # yang dikonfirmasi dengan regex presisi (menghindari salah-cocok dengan
    # referensi kolom/sel untuk nama pendek, mis. "B" pada $B$5 atau B:B).
    formula_tokens = set(re.findall(r"[A-Za-z_\\][\w.\\?]*", f_text_names))

    def _used_in_formula(nm):
        if nm not in formula_tokens:
            return False
        if len(nm) <= 3 and nm.isalpha():
            pat = r'(?<![\w.!\'"$:])' + re.escape(nm) + r'(?![\w.(!\'"$:])'
        else:
            pat = r'(?<![\w.$])' + re.escape(nm) + r'(?![\w.($])'
        return bool(re.search(pat, f_text_names))

    # Kalau ada nama (non-builtin) yang menunjuk [n] DAN benar-benar dipakai rumus,
    # berarti link eksternal itu masih dipakai secara transitif -> jangan dihapus.
    ext_used_transitive = any('_xlnm.' not in a and ext_re.search(v) and _used_in_formula(_name(a))
                              for a, v in dn)
    ext_used = ext_in_formula or ext_used_transitive
    remove_ext = bool(ext_files) and not ext_used
    # Link eksternal BENAR-BENAR ada di output hanya kalau file-nya ada & tidak dihapus.
    ext_kept = bool(ext_files) and not remove_ext
    if ext_files and not remove_ext:
        log.append('PERINGATAN: link eksternal masih dipakai -> link DIPERTAHANKAN.')
    elif ext_files:
        log.append('Link eksternal dihapus: %d' % len(ext_files))

    # Tentukan nama yang dibuang lewat evaluasi TRANSITIF (urut dokumen, sejajar
    # dgn finditer): nama ber-nilai error (#REF!/#NAME?/#N/A/#VALUE!/...), =NA(),
    # konstanta array sisa link mati {"...!..."}, link eksternal [n] tak-dipakai,
    # ATAU yang merujuk nama lain tak-ada/ikut-rusak (-> #NAME?) semuanya dibuang.
    # Nama yang menghasilkan nilai nyata (konstanta, rujukan sel/range valid, rumus
    # atas nama sehat) DIPERTAHANKAN -- termasuk definisi valid yang namanya kebetulan
    # sama dengan nama rusak (resolusi ber-scope menjaga rumus tetap benar).
    # Opsional: hidden defined name (sisa add-in/Excel-4 macro, mis. @RISK/FactSet)
    # yang tak dipakai rumus & tak terjangkau nama dipertahankan ikut dibuang.
    drop_flags, n_rusak, n_hidden = name_drop_flags(
        dn, _name, ext_kept, used_pred=_used_in_formula, drop_hidden=do_hidden)
    n_rm = sum(drop_flags)
    if n_hidden:
        log.append('Defined name: %d -> hapus %d (rusak %d + hidden tak-terpakai %d)'
                   % (len(dn), n_rm, n_rusak, n_hidden))
    else:
        log.append('Defined name: %d -> hapus %d' % (len(dn), n_rm))

    # ---- styles.xml (cellXfs) & sharedStrings.xml : penomoran ulang global
    styles_xml = zin.read('xl/styles.xml').decode('utf8') if 'xl/styles.xml' in names else None
    sst_name = 'xl/sharedStrings.xml'
    sst_xml = zin.read(sst_name).decode('utf8') if sst_name in names else None
    has_pivot = any(n.startswith('xl/pivotCache') for n in names)

    # pemakaian indeks (dari sheet asli, sebelum sel kosong dibuang)
    used_s, used_str = {0}, set()
    for xml in sheets_raw.values():
        for m in RE_STYLE_REF.finditer(xml):
            used_s.add(int(m.group(2)))
        for m in RE_COL_REF.finditer(xml):
            used_s.add(int(m.group(2)))
        for m in RE_SS_REF.finditer(xml):
            used_str.add(int(m.group(2)))

    style_remap = None
    new_styles = None
    xfs_old = xfs_new = []
    if do_styles and styles_xml:
        # (1) Buang named style sampah + cellStyleXfs yatim (remap xfId internal).
        #     cellXfs tetap pada indeks & jumlah yang sama, jadi langkah (2) &
        #     rujukan s= di sheet tak terpengaruh.
        pruned, cs_info = prune_cellstyles(styles_xml)
        if cs_info is not None:
            styles_xml = pruned
            new_styles = pruned  # minimal; bisa ditimpa oleh prune cellXfs di (2)
            log.append('Named style: %d -> %d ; cellStyleXfs: %d -> %d'
                       % (cs_info[2], cs_info[3], cs_info[0], cs_info[1]))
        # (2) Dedup/prune cellXfs + remap rujukan s= di sheet.
        cm = CELLXFS_RE.search(styles_xml)
        if cm and (not used_s or max(used_s) < len(XF_RE.findall(cm.group(0)))):
            xfs_old = XF_RE.findall(cm.group(0))
            if xfs_old:
                sr, kept = build_remap(xfs_old, used_s)
                if sr is not None and len(kept) < len(xfs_old):
                    style_remap, xfs_new = sr, kept
                    new_open = re.sub(r'count="\d+"', 'count="%d"' % len(kept),
                                      CELLXFS_OPEN_RE.match(cm.group(0)).group(0))
                    new_styles = (styles_xml[:cm.start()] + new_open + ''.join(kept)
                                  + '</cellXfs>' + styles_xml[cm.end():])
                    log.append('Style (cellXfs): %d -> %d' % (len(xfs_old), len(kept)))
        elif cm:
            log.append('Style: dilewati (indeks s= di luar jangkauan cellXfs)')

    str_remap = None
    new_sst = None
    si_old = si_new = []
    if do_strings and sst_xml and not has_pivot:
        si_old = SI_RE.findall(sst_xml)
        if si_old and (not used_str or max(used_str) < len(si_old)):
            sr2, kept2 = build_remap(si_old, used_str)
            if sr2 is not None and len(kept2) < len(si_old):
                str_remap, si_new = sr2, kept2
                om = SST_OPEN_RE.search(sst_xml)
                open_tag = re.sub(r'uniqueCount="\d+"', 'uniqueCount="%d"' % len(kept2),
                                  om.group(0))
                new_sst = sst_xml[:om.start()] + open_tag + ''.join(kept2) + '</sst>'
                log.append('Shared strings: %d -> %d' % (len(si_old), len(kept2)))
        elif si_old:
            log.append('Shared strings: dilewati (indeks t="s" di luar jangkauan)')
    elif do_strings and sst_xml and has_pivot:
        log.append('Shared strings: dilewati (ada pivot cache)')

    # ---- bentuk sheet akhir: remap -> verifikasi -> buang sel kosong
    removed_cells = 0
    final_sheets = {}
    for n in sheet_names:
        raw = sheets_raw[n]
        remapped = remap_sheet(raw, style_remap, str_remap)
        if (style_remap is not None or str_remap is not None):
            if not remap_resolves_ok(raw, remapped, xfs_old, xfs_new,
                                     str_remap is not None, si_old, si_new,
                                     style_remap is not None):
                raise ValueError('verifikasi resolve style/shared-string gagal di %s' % n)
        x2, k = clean_sheet(remapped, margin, min_size)
        removed_cells += k
        final_sheets[n] = x2

    # ---- bloat aman lain: calcChain.xml (Excel bangun ulang) & printerSettings
    remove_cc = do_calcchain and 'xl/calcChain.xml' in names
    printer_parts = set(n for n in names if re.match(r'xl/printerSettings/.+\.bin$', n))
    remove_printer = do_printer and bool(printer_parts)
    if remove_printer:
        # lepas atribut r:id (ke printerSettings) HANYA di dalam tag <pageSetup>,
        # jangan sentuh r:id lain (mis. hyperlink / oleObject).
        def _strip_pagesetup_rid(x):
            return re.sub(r'<pageSetup\b[^>]*?/?>',
                          lambda m: re.sub(r'\s+r:id="[^"]*"', '', m.group(0)), x)
        for n in final_sheets:
            final_sheets[n] = _strip_pagesetup_rid(final_sheets[n])
    if remove_cc:
        log.append('calcChain.xml dibuang (Excel membangun ulang saat buka)')
    if remove_printer:
        log.append('printerSettings dibuang: %d berkas' % len(printer_parts))

    # pastikan styles.xml / sharedStrings.xml hasil tetap well-formed
    if new_styles is not None:
        ET.fromstring(new_styles.encode('utf8'))
    if new_sst is not None:
        ET.fromstring(new_sst.encode('utf8'))

    # ---- tulis hasil
    zout = None if dry else zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED, compresslevel=6)
    for it in zin.infolist():
        n = it.filename
        if remove_ext and re.match(r'xl/externalLinks/', n):
            continue
        if remove_cc and n == 'xl/calcChain.xml':
            continue
        if remove_printer and n in printer_parts:
            continue
        data = zin.read(n)
        if n == 'xl/workbook.xml':
            kept = [m.group(0) for m, drop in zip(NAME_RE.finditer(wb), drop_flags)
                    if not drop]
            rep = '<definedNames>' + ''.join(kept) + '</definedNames>' if kept else ''
            w2 = re.sub(r'<definedNames>.*?</definedNames>', lambda m: rep, wb, flags=re.S)
            if remove_ext:
                w2 = re.sub(r'<externalReferences>.*?</externalReferences>', '', w2, flags=re.S)
            if remove_cc:
                # minta Excel hitung ulang saat buka (calcChain tak ada lagi)
                def _fullcalc(m):
                    t = m.group(0)
                    if 'fullCalcOnLoad' in t:
                        return re.sub(r'fullCalcOnLoad="[^"]*"', 'fullCalcOnLoad="1"', t)
                    return (t[:-2] + ' fullCalcOnLoad="1"/>') if t.endswith('/>') \
                        else (t[:-1] + ' fullCalcOnLoad="1">')
                w2 = re.sub(r'<calcPr\b[^>]*?/?>', _fullcalc, w2, count=1)
            # Fix #2: pastikan workbook.xml hasil masih well-formed sebelum ditulis.
            try:
                ET.fromstring(w2.encode('utf8'))
            except ET.ParseError as e:
                raise ValueError('workbook.xml hasil tidak well-formed: %s' % e)
            data = w2.encode('utf8')
        elif n == 'xl/_rels/workbook.xml.rels' and (remove_ext or remove_cc):
            t = data.decode('utf8')
            if remove_ext:
                t = re.sub(r'<Relationship [^>]*externalLink[^>]*/>', '', t)
            if remove_cc:
                t = re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', t)
            data = t.encode('utf8')
        elif n == '[Content_Types].xml' and (remove_ext or remove_cc):
            t = data.decode('utf8')
            if remove_ext:
                t = re.sub(r'<Override [^>]*externalLink[^>]*/>', '', t)
            if remove_cc:
                t = re.sub(r'<Override [^>]*calcChain[^>]*/>', '', t)
            data = t.encode('utf8')
        elif remove_printer and re.match(r'xl/worksheets/_rels/.+\.rels$', n):
            data = re.sub(r'<Relationship [^>]*printerSettings[^>]*/>', '',
                          data.decode('utf8')).encode('utf8')
        elif n == 'xl/styles.xml' and new_styles is not None:
            data = new_styles.encode('utf8')
        elif n == sst_name and new_sst is not None:
            data = new_sst.encode('utf8')
        elif SHEET_RE.match(n):
            data = final_sheets[n].encode('utf8')
        if zout:
            zout.writestr(it, data, compress_type=zipfile.ZIP_DEFLATED)
    if zout:
        zout.close()
    log.append('Sel kosong berformat dibuang: %s' % format(removed_cells, ','))
    return log


def verify(src, dst):
    """Pastikan jumlah isi sel/rumus per sheet sama dengan file asli, dan
    workbook.xml / styles.xml / sharedStrings.xml hasil tetap XML yang valid."""
    a, b = zipfile.ZipFile(src), zipfile.ZipFile(dst)
    if b.testzip() is not None:
        return False, 'ZIP hasil rusak'
    bn = b.namelist()
    for part in ('xl/workbook.xml', 'xl/styles.xml', 'xl/sharedStrings.xml'):
        if part in bn:
            try:
                ET.fromstring(b.read(part))
            except Exception as e:  # noqa
                return False, '%s hasil tidak valid: %s' % (part, e)
    # Penjaga: kalau semua externalLinks dibuang, tidak boleh ada defined name
    # yang masih menunjuk [n] (akan dianggap "named range rusak" oleh Excel).
    if 'xl/workbook.xml' in bn and not any(n.startswith('xl/externalLinks/') for n in bn):
        wbb = b.read('xl/workbook.xml').decode('utf8', 'ignore')
        for m in re.finditer(r'<definedName\b[^>]*>(.*?)</definedName>', wbb, re.S):
            if re.search(r'\[\d+\]', m.group(1)):
                return False, 'defined name masih menunjuk link eksternal terhapus: %s' % m.group(1)[:60]
    # Penjaga: bila calcChain.xml dibuang, tak boleh ada rel/override menggantung.
    if 'xl/calcChain.xml' not in bn:
        if 'xl/_rels/workbook.xml.rels' in bn and \
                b'calcChain' in b.read('xl/_rels/workbook.xml.rels'):
            return False, 'relationship calcChain menggantung (part sudah dibuang)'
        if '[Content_Types].xml' in bn and b'calcChain' in b.read('[Content_Types].xml'):
            return False, 'Override calcChain menggantung di [Content_Types].xml'
    # Penjaga: bila semua printerSettings dibuang, tak boleh ada rel/pageSetup
    # yang masih menunjuk ke printerSettings.
    if not any(re.match(r'xl/printerSettings/.+\.bin$', n) for n in bn):
        for n in bn:
            if re.match(r'xl/worksheets/_rels/.+\.rels$', n) and \
                    b'printerSettings' in b.read(n):
                return False, 'relationship printerSettings menggantung di %s' % n
    for n in a.namelist():
        if SHEET_RE.match(n):
            x, y = a.read(n), b.read(n)
            if x != y:
                ca = len(re.findall(rb'<v>|<f[ >/]|<is>', x))
                cb = len(re.findall(rb'<v>|<f[ >/]|<is>', y))
                if ca != cb:
                    return False, 'isi sel berbeda di %s (%d vs %d)' % (n, ca, cb)
    return True, 'OK (isi sel & rumus identik, XML inti valid)'


def analyze(src, margin=6):
    """Diagnosa read-only: deteksi & klasifikasi penyebab file lambat/berat.
    Kembalikan (findings, components, total_uncompressed).
    findings: daftar dict {sev, kat, detail, fix}.
      sev  : TINGGI/SEDANG/RENDAH/INFO (perkiraan dampak ke kecepatan/ukuran)
      fix  : 'ya' (bisa dibersihkan tool ini) | 'sebagian' | 'belum' (usulan) |
             'tidak' (perlu perbaikan manual di Excel)
    File asli tidak disentuh sama sekali."""
    zin = zipfile.ZipFile(src)
    names = zin.namelist()
    infos = {it.filename: it for it in zin.infolist()}
    total_unc = sum(it.file_size for it in zin.infolist()) or 1
    components = sorted(((it.filename, it.file_size) for it in zin.infolist()),
                        key=lambda t: -t[1])
    findings = []

    def add(sev, kat, detail, fix):
        findings.append({'sev': sev, 'kat': kat, 'detail': detail, 'fix': fix})

    def by_count(n, hi, mid):
        return 'TINGGI' if n > hi else ('SEDANG' if n > mid else 'RENDAH')

    sheet_names = [n for n in names if SHEET_RE.match(n)]
    sheets_raw = {n: zin.read(n).decode('utf8', 'ignore') for n in sheet_names}
    wb = zin.read('xl/workbook.xml').decode('utf8', 'ignore') \
        if 'xl/workbook.xml' in names else ''

    # ---- sel kosong berformat (pakai clean_sheet tanpa gerbang ukuran) ----
    tot_empty = 0
    worst = []
    for n in sheet_names:
        _, k = clean_sheet(sheets_raw[n], margin, 0)
        if k:
            tot_empty += k
            worst.append((k, n))
    if tot_empty:
        worst.sort(reverse=True)
        top = ', '.join('%s (%s sel)' % (os.path.basename(s), format(k, ','))
                        for k, s in worst[:3])
        add(by_count(tot_empty, 100000, 5000), 'Sel kosong berformat',
            'sekitar %s sel kosong berformat di luar area data pada %d sheet. '
            'Terburuk: %s' % (format(tot_empty, ','), len(worst), top), 'ya')

    # ---- pemakaian indeks style & shared-string (untuk hitung sampah) ----
    used_s, used_str = {0}, set()
    for xml in sheets_raw.values():
        for m in RE_STYLE_REF.finditer(xml):
            used_s.add(int(m.group(2)))
        for m in RE_COL_REF.finditer(xml):
            used_s.add(int(m.group(2)))
        for m in RE_SS_REF.finditer(xml):
            used_str.add(int(m.group(2)))

    if 'xl/styles.xml' in names:
        sx = zin.read('xl/styles.xml').decode('utf8', 'ignore')
        cm = CELLXFS_RE.search(sx)
        if cm:
            xfs = XF_RE.findall(cm.group(0))
            us = set(u for u in used_s if 0 <= u < len(xfs))
            _, kept = build_remap(xfs, us)
            waste = (len(xfs) - len(kept)) if kept is not None else 0
            if waste > 0:
                add(by_count(waste, 20000, 1000), 'Style sel (cellXfs)',
                    '%s format sel, hanya %s terpakai -> %s bisa dibuang'
                    % (format(len(xfs), ','), format(len(kept), ','),
                       format(waste, ',')), 'ya')
        # named cell style sampah + cellStyleXfs yatim (sering biang styles.xml besar)
        _, cs_info = prune_cellstyles(sx)
        if cs_info is not None:
            n_csx, k_csx, n_cs, k_cs = cs_info
            buang = (n_csx - k_csx) + (n_cs - k_cs)
            add(by_count(buang, 20000, 1000), 'Named cell style',
                '%s named style & %s cellStyleXfs, hanya style bawaan + yang '
                'dirujuk dipertahankan -> %s entri bisa dibuang'
                % (format(n_cs, ','), format(n_csx, ','), format(buang, ',')), 'ya')

    if 'xl/sharedStrings.xml' in names:
        has_pivot = any(n.startswith('xl/pivotCache') for n in names)
        ss = zin.read('xl/sharedStrings.xml').decode('utf8', 'ignore')
        sis = SI_RE.findall(ss)
        us = set(u for u in used_str if 0 <= u < len(sis))
        _, kept = build_remap(sis, us)
        waste = (len(sis) - len(kept)) if kept is not None else 0
        if waste > 0:
            note = '' if not has_pivot else ' (ADA pivot cache -> dilewati demi aman)'
            add(by_count(waste, 20000, 1000), 'Shared strings',
                '%s entri teks, %s terpakai -> %s bisa dibuang%s'
                % (format(len(sis), ','), format(len(kept), ','),
                   format(waste, ','), note),
                'ya' if not has_pivot else 'tidak')

    # ---- kumpulkan rumus (sheet + chart) untuk cek pemakaian & volatilitas ----
    all_f = []
    for xml in sheets_raw.values():
        all_f.extend(formulas_of(xml))
    chart_txt = ''
    for n in names:
        if n.startswith('xl/charts/chart') and n.endswith('.xml'):
            ct = zin.read(n).decode('utf8', 'ignore')
            chart_txt += ct
            all_f.extend(formulas_of(ct))
    ftext = '\n'.join(all_f)

    # ---- defined name rusak & link eksternal ----
    # Hitung "droppable" PERSIS seperti process() agar angka "bisa dibersihkan"
    # sama dengan yang akan dibuang tombol Bersihkan: nama #REF!/#N/A yang masih
    # dipakai rumus dipertahankan, begitu pula nama ber-[n] bila link eksternal
    # ternyata masih dipakai (ext_kept).
    ext_re = re.compile(r'\[\d+\]')
    ext_files = [n for n in names if re.match(r'xl/externalLinks/[^/]+\.xml$', n)]
    dn = NAME_RE.findall(wb)
    f_names = re.sub(r"&quot;.*?&quot;|\"[^\"\n]*\"|'[^'\n]*'", ' ', ftext)
    tokens = set(re.findall(r"[A-Za-z_\\][\w.\\?]*", f_names))

    def _nm(attrs):
        m = re.search(r'name="([^"]+)"', attrs)
        return m.group(1) if m else ''

    def _used(nm):
        if nm not in tokens:
            return False
        if len(nm) <= 3 and nm.isalpha():
            pat = r'(?<![\w.!\'"$:])' + re.escape(nm) + r'(?![\w.(!\'"$:])'
        else:
            pat = r'(?<![\w.$])' + re.escape(nm) + r'(?![\w.($])'
        return bool(re.search(pat, f_names))

    ext_in_formula = bool(EXT_LINK_RE.search(ftext)) or bool(EXT_LINK_RE.search(chart_txt))
    ext_used_trans = any('_xlnm.' not in a and ext_re.search(v) and _used(_nm(a))
                         for a, v in dn)
    ext_kept = bool(ext_files) and (ext_in_formula or ext_used_trans)

    # Mirror process() PERSIS: evaluasi transitif -- nama ber-nilai error, =NA(),
    # konstanta array sisa link mati, link eksternal [n] tak-dipakai, atau yang
    # merujuk nama tak-ada/ikut-rusak (-> #NAME?) semuanya terhitung droppable.
    # n_hidden = hidden-name tak-terpakai (sisa add-in/Excel-4 macro) yg juga dibuang.
    _flags, droppable, n_hidden = name_drop_flags(
        dn, _nm, ext_kept, used_pred=_used, drop_hidden=True)
    if droppable:
        add(by_count(droppable, 50, 5), 'Defined name rusak',
            '%s dari %s nama ber-nilai error (#REF!/#NAME?/#N/A/...), =NA(), '
            'sisa link mati, atau merujuk nama tak-ada'
            % (format(droppable, ','), format(len(dn), ',')), 'ya')
    if n_hidden:
        add(by_count(n_hidden, 200, 20), 'Hidden defined name',
            '%s nama tersembunyi (tak tampil di Name Manager) sisa add-in/'
            'Excel-4 macro (mis. @RISK/FactSet), tak dipakai rumus'
            % format(n_hidden, ','), 'ya')
    if ext_files:
        sz = sum(infos[n].file_size for n in ext_files)
        state = ('masih dipakai -> DIPERTAHANKAN' if ext_kept
                 else 'tidak dipakai -> akan dibuang')
        add('SEDANG', 'Link eksternal', '%d berkas tautan ke workbook lain, %s (%s)'
            % (len(ext_files), fmt(sz), state), 'tidak' if ext_kept else 'ya')

    vol = VOLATILE_RE.findall(ftext)
    if vol:
        kinds = sorted(set(v.upper() for v in vol))
        add('SEDANG' if len(vol) > 200 else 'RENDAH', 'Rumus volatile',
            '%s rumus (%s) -- dihitung ulang tiap ada perubahan'
            % (format(len(vol), ','), ', '.join(kinds)), 'tidak')
    ncol = len(WHOLECOL_RE.findall(ftext))
    if ncol > 50:
        add('SEDANG' if ncol > 500 else 'RENDAH', 'Referensi seluruh kolom',
            '%s rujukan tipe A:A/B:D di rumus (memindai sejuta baris tiap hitung)'
            % format(ncol, ','), 'tidak')

    # ---- conditional formatting, data validation, merge ----
    cf = dv = mc = 0
    for xml in sheets_raw.values():
        cf += len(re.findall(r'<cfRule\b', xml))
        dv += len(re.findall(r'<dataValidation\b', xml))
        mc += len(re.findall(r'<mergeCell\b', xml))
    if cf > 200:
        add('SEDANG' if cf > 1000 else 'RENDAH', 'Conditional formatting',
            '%s aturan (render & hitung ulang bisa lambat)' % format(cf, ','), 'tidak')
    if dv > 500:
        add('RENDAH', 'Data validation', '%s aturan validasi' % format(dv, ','), 'tidak')
    if mc > 2000:
        add('RENDAH', 'Merge cell', '%s sel gabungan' % format(mc, ','), 'tidak')

    # ---- bloat lain (berbasis ukuran komponen) ----
    if 'xl/calcChain.xml' in names:
        sz = infos['xl/calcChain.xml'].file_size
        add('SEDANG' if sz > 1024 * 1024 else 'RENDAH', 'calcChain.xml',
            '%s -- rantai urutan hitung; Excel membangunnya ulang bila dibuang'
            % fmt(sz), 'ya')
    pcache = [n for n in names if n.startswith('xl/pivotCache')]
    if pcache:
        sz = sum(infos[n].file_size for n in pcache)
        add('SEDANG' if sz > 2 * 1024 * 1024 else 'INFO', 'Pivot cache',
            '%d berkas, %s (menyimpan salinan data sumber pivot)'
            % (len(pcache), fmt(sz)), 'tidak')
    media = [n for n in names if n.startswith('xl/media/')]
    if media:
        sz = sum(infos[n].file_size for n in media)
        add('SEDANG' if sz > 5 * 1024 * 1024 else 'INFO', 'Gambar/media',
            '%d berkas gambar, %s' % (len(media), fmt(sz)), 'tidak')
    printers = [n for n in names if re.match(r'xl/printerSettings/.+\.bin$', n)]
    if printers:
        sz = sum(infos[n].file_size for n in printers)
        if sz > 64 * 1024:
            add('RENDAH', 'printerSettings', '%d berkas pengaturan printer, %s'
                % (len(printers), fmt(sz)), 'ya')

    zin.close()
    return findings, components, total_unc


def _wrap_cell(text, width):
    """Pisah teks jadi baris-baris selebar <= width (patah di spasi; token
    kepanjangan dipotong paksa). Selalu kembalikan minimal satu baris."""
    words, lines, cur = str(text).split(), [], ''
    for w in words:
        while len(w) > width:
            if cur:
                lines.append(cur)
                cur = ''
            lines.append(w[:width])
            w = w[width:]
        if not cur:
            cur = w
        elif len(cur) + 1 + len(w) <= width:
            cur += ' ' + w
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines or ['']


def _render_table(headers, rows, widths, aligns, out):
    """Tambahkan tabel monospace (header + garis + baris, sel membungkus) ke out."""
    def _cell(text, w, a):
        return text.rjust(w) if a == 'r' else text.ljust(w)
    out.append(' | '.join(_cell(h, w, a) for h, w, a in zip(headers, widths, aligns)))
    out.append('-+-'.join('-' * w for w in widths))
    for row in rows:
        cols = [_wrap_cell(c, w) for c, w in zip(row, widths)]
        for i in range(max(len(c) for c in cols)):
            line = ' | '.join(
                _cell(cols[j][i] if i < len(cols[j]) else '', widths[j], aligns[j])
                for j in range(len(widths)))
            out.append(line.rstrip())


def report_lines(src, findings, components, total_unc):
    """Rangkai laporan diagnosa menjadi baris-baris teks (tabel) siap tampil."""
    out = []
    out.append('DIAGNOSA: %s (%s di disk)' % (src, fmt(os.path.getsize(src))))
    out.append('')
    out.append('KOMPONEN INTERNAL TERBESAR (ukuran terurai, total %s)' % fmt(total_unc))
    comp_rows = [[n, fmt(s), '%.1f%%' % (100.0 * s / total_unc if total_unc else 0.0)]
                 for n, s in components[:8]]
    _render_table(['Komponen', 'Ukuran', 'Porsi'], comp_rows,
                  [46, 10, 6], ['l', 'r', 'r'], out)

    findings = sorted(findings, key=lambda f: SEV_ORDER.get(f['sev'], 9))
    out.append('')
    if not findings:
        out.append('Tidak ada indikasi bloat/error yang menonjol. File tampak ramping.')
        return out

    fixshort = {'ya': 'Ya (tool)', 'sebagian': 'Sebagian',
                'belum': 'Belum', 'tidak': 'Manual'}
    out.append('TEMUAN (%d, diurut dampak)' % len(findings))
    rows = [['[%s]' % f['sev'], f['kat'], f['detail'], fixshort.get(f['fix'], f['fix'])]
            for f in findings]
    _render_table(['Dampak', 'Masalah', 'Rincian', 'Dibersihkan?'], rows,
                  [8, 19, 38, 11], ['l', 'l', 'l', 'l'], out)

    nfix = sum(1 for f in findings if f['fix'] in ('ya', 'sebagian'))
    out.append('')
    out.append("Ket. 'Dibersihkan?': Ya (tool) = otomatis via tombol/perintah "
               'Bersihkan; Manual = perbaiki sendiri di Excel; Belum = belum didukung.')
    out.append('Ringkas: %d temuan; %d bisa langsung ditangani "Bersihkan".'
               % (len(findings), nfix))
    return out


def run_analyze(files, margin=6, emit=print):
    """Diagnosa sekumpulan file; laporan dialirkan lewat emit(teks).
    Dipakai bersama oleh CLI (--diagnosa) dan GUI."""
    for f in files:
        emit('=' * 60)
        try:
            findings, components, total = analyze(f, margin)
            for line in report_lines(f, findings, components, total):
                emit(line)
        except Exception as e:  # noqa
            emit('  ! GAGAL menganalisis %s: %s' % (f, e))


def run_files(files, margin=6, min_size=100000, dry=False,
              do_styles=True, do_strings=True, do_calcchain=True, do_printer=True,
              do_hidden=True, timpa=False, emit=print):
    """Proses sekumpulan file; laporan dialirkan lewat emit(teks).
    Dipakai bersama oleh CLI dan GUI."""
    for f in files:
        base, ext = os.path.splitext(f)
        dst = base + '_bersih' + ext
        emit('=' * 60)
        emit('%s (%s)' % (f, fmt(os.path.getsize(f))))
        try:
            log = process(f, dst, margin, min_size, dry, do_styles, do_strings,
                           do_calcchain, do_printer, do_hidden)
            for l in log:
                emit('  - ' + l)
            if dry:
                continue
            ok, msg = verify(f, dst)
            emit('  - Verifikasi: ' + msg)
            if not ok:
                os.remove(dst)
                emit('  ! Hasil dibatalkan, file asli tidak diubah.')
                continue
            emit('  - Hasil: %s (%s)' % (dst, fmt(os.path.getsize(dst))))
            if timpa:
                shutil.copy2(f, f + '.bak')
                shutil.move(dst, f)
                emit('  - File asli ditimpa; backup: %s.bak' % f)
        except Exception as e:  # noqa
            emit('  ! GAGAL: %s' % e)
            if os.path.exists(dst) and not dry:
                try:
                    os.remove(dst)
                except OSError:
                    pass


def collect(paths, recursive, keep_output=False):
    """Kumpulkan file .xlsx/.xlsm/.xltx/.xltm dari file/folder yang diberikan.
    keep_output=True menyertakan file hasil (<nama>_bersih.*) -- dipakai mode
    diagnosa yang memang ingin bisa menelaah file hasil pembersihan.

    File yang DIPILIH EKSPLISIT (argumen/tombol +File, bukan hasil scan folder)
    tidak pernah disaring oleh aturan _bersih: kalau pengguna sengaja memilih
    sebuah file hasil, hormati pilihannya. Penyaringan _bersih hanya berlaku saat
    memindai isi folder, agar output sendiri tak ikut terproses berulang."""
    # path -> explicit? (True bila dipilih langsung). explicit menang bila duplikat.
    seen = {}
    for p in paths:
        if os.path.isdir(p):
            if recursive:
                for r, _, fs in os.walk(p):
                    for f in fs:
                        fp = os.path.join(r, f)
                        seen[fp] = seen.get(fp, False)
            else:
                for f in os.listdir(p):
                    fp = os.path.join(p, f)
                    seen[fp] = seen.get(fp, False)
        else:
            seen[p] = True

    def ok(f, explicit):
        if not f.lower().endswith(('.xlsx', '.xlsm', '.xltx', '.xltm')):
            return False
        if os.path.basename(f).startswith('~$'):
            return False
        if explicit or keep_output:
            return True
        return not os.path.splitext(f)[0].endswith('_bersih')

    return sorted(f for f, explicit in seen.items() if ok(f, explicit))


def main():
    ap = argparse.ArgumentParser(prog='ngresiki_excel',
                                 description='Bersihkan file Excel agar cepat dibuka.')
    ap.add_argument('path', nargs='+', help='file .xlsx/.xlsm atau folder')
    ap.add_argument('-r', '--rekursif', action='store_true', help='ikut subfolder')
    ap.add_argument('--diagnosa', '--analisis', action='store_true', dest='diagnosa',
                    help='hanya diagnosa: rinci & klasifikasi penyebab lambat/bloat, tidak menulis file')
    ap.add_argument('--dry-run', action='store_true', help='hanya laporan, tidak menulis file')
    ap.add_argument('--margin', type=int, default=6, help='cadangan kolom di luar data (default 6)')
    ap.add_argument('--min-ukuran', type=int, default=100000,
                    help='hanya bersihkan sel kosong pada sheet XML lebih besar dari ini, byte (default 100000)')
    ap.add_argument('--tanpa-styles', action='store_true', help='jangan rapikan styles.xml (cellXfs & named style)')
    ap.add_argument('--tanpa-strings', action='store_true', help='jangan rapikan sharedStrings.xml')
    ap.add_argument('--tanpa-calcchain', action='store_true', help='jangan buang calcChain.xml')
    ap.add_argument('--tanpa-printer', action='store_true', help='jangan buang printerSettings')
    ap.add_argument('--tanpa-hidden', action='store_true', help='jangan buang hidden defined name (sisa add-in/Excel-4 macro) yang tak dipakai rumus')
    ap.add_argument('--timpa', action='store_true', help='timpa file asli (backup .bak dibuat)')
    args = ap.parse_args()

    files = collect(args.path, args.rekursif, keep_output=args.diagnosa)
    if not files:
        print('Tidak ada file .xlsx/.xlsm ditemukan.')
        return 1
    if args.diagnosa:
        run_analyze(files, margin=args.margin, emit=print)
        return 0
    run_files(files, margin=args.margin, min_size=args.min_ukuran, dry=args.dry_run,
              do_styles=not args.tanpa_styles, do_strings=not args.tanpa_strings,
              do_calcchain=not args.tanpa_calcchain, do_printer=not args.tanpa_printer,
              do_hidden=not args.tanpa_hidden, timpa=args.timpa, emit=print)
    return 0


if __name__ == '__main__':
    sys.exit(main())
