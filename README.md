# ngresiki_excel

Membersihkan file Excel (`.xlsx` / `.xlsm`) yang berat agar cepat dibuka — tanpa
mengubah isi, rumus, merge, format di area data, atau makro VBA.

Hanya memakai **pustaka standar Python 3.8+** (tanpa `pip install`), berjalan
offline. File asli **tidak diubah**; hasil disimpan sebagai `<nama>_bersih.xlsx`
(atau `.xlsm`).

## Yang dibersihkan

1. **Link eksternal** (`xl/externalLinks`) — dihapus, **kecuali** masih dipakai
   rumus atau chart (dalam hal itu dipertahankan dan diberi peringatan).
2. **Defined name (Name Manager) yang rusak** — `#REF!`, `#N/A`, atau menunjuk ke
   file eksternal — dihapus, **kecuali** masih dipakai rumus. `Print_Area` dsb. aman.
3. **Sel kosong yang hanya berisi format** di luar area data (mis. sampai kolom
   XFD atau ratusan ribu baris kosong) — dibuang.

Setiap hasil diverifikasi: jumlah sel berisi/rumus per sheet harus identik dengan
file asli dan `workbook.xml` harus tetap XML yang valid; kalau tidak, hasil
dibatalkan dan file asli tidak disentuh.

## Pemakaian

```
python ngresiki_excel.py file1.xlsx file2.xlsm
python ngresiki_excel.py D:\Folder\KKP          # semua xlsx/xlsm di folder
python ngresiki_excel.py -r D:\Folder\KKP       # termasuk subfolder
python ngresiki_excel.py file.xlsx --dry-run    # hanya laporan, tidak menulis
python ngresiki_excel.py file.xlsx --margin 10  # cadangan kolom/baris
python ngresiki_excel.py file.xlsx --timpa      # timpa file asli (backup .bak dibuat)
```

Di Windows, bila `python` tidak dikenali, pakai launcher `py`:

```
py ngresiki_excel.py -r D:\Folder\KKP
```

> Tutup file di Excel sebelum dijalankan.

## Opsi

| Opsi | Arti |
|------|------|
| `-r`, `--rekursif` | ikut subfolder |
| `--dry-run` | hanya laporan, tidak menulis file |
| `--margin N` | cadangan kolom di luar data (default 6) |
| `--min-ukuran N` | hanya bersihkan sheet XML lebih besar dari N byte (default 100000) |
| `--timpa` | timpa file asli; backup `.bak` dibuat lebih dulu |

## Catatan

Bloat pada `styles.xml` (ribuan format duplikat) dan `sharedStrings.xml` (string
tak terpakai) **belum** ditangani. Kalau sebuah file masih berat setelah
dibersihkan, sumbernya kemungkinan di situ.
