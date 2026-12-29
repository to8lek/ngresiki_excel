# ngresiki_excel

Membersihkan file Excel (`.xlsx` / `.xlsm`) yang berat agar cepat dibuka — tanpa
mengubah isi, rumus, merge, format di area data, atau makro VBA.

Hanya memakai **pustaka standar Python 3.8+** (tanpa `pip install`), berjalan
offline. File asli **tidak diubah**; hasil disimpan sebagai `<nama>_bersih.xlsx`
(atau `.xlsm`).

## Yang dibersihkan

1. **Link eksternal** (`xl/externalLinks`) — dihapus, **kecuali** masih dipakai
   rumus atau chart (dalam hal itu dipertahankan dan diberi peringatan).
2. **Defined name (Name Manager) yang rusak** — dihapus lewat **evaluasi transitif**:
   nilai error (`#REF!`/`#NAME?`/`#N/A`/`#VALUE!`/…), `=NA()`, konstanta array sisa
   link mati / Excel-4 macro (`{"…"}`), menunjuk link eksternal `[n]` yang tak dipakai,
   atau merujuk nama lain yang tak-ada/ikut-rusak (→ `#NAME?`). Nama yang menghasilkan
   **nilai nyata** (konstanta, rujukan sel/range valid, rumus atas nama sehat)
   **dipertahankan** — termasuk definisi valid yang namanya kebetulan sama dengan nama
   rusak. `Print_Area` dsb. yang masih valid aman. Selain itu, **hidden defined name**
   (tak tampil di Name Manager — sisa add-in seperti @RISK/FactSet & makro lama) yang
   **tidak dipakai rumus** ikut dibuang; matikan dengan `--tanpa-hidden`.
3. **Sel kosong yang hanya berisi format** di luar area data (mis. sampai kolom
   XFD atau ratusan ribu baris kosong) — dibuang.
4. **`styles.xml`** — dua lapis:
   - **cellStyleXfs + named cell style (`cellStyles`)** — named style non-builtin
     (kerap sampah hasil merge banyak workbook asing, mis. ribuan nama seperti
     `Normal 2`, `Comma 3`) dibuang beserta catatan `cellStyleXfs` yang tak
     dirujuk `cellXfs`; `xfId` dinomori ulang. Hanya style **bawaan** (`builtinId`)
     yang dipertahankan.
   - **cellXfs** — format sel kembar (byte-identik) digabung dan yang tak terpakai
     dibuang, lalu rujukan `s=`/`style=` di tiap sheet dinomori ulang.
5. **`sharedStrings.xml`** — string yang tak lagi dipakai dibuang dan string
   kembar digabung, lalu indeks `<v>` pada sel `t="s"` dinomori ulang. Dilewati
   otomatis bila workbook punya **pivot cache** (ada rujukan yang tak dilacak).
6. **Bloat aman lain** — `calcChain.xml` (rantai urutan hitung; Excel membangun
   ulang saat file dibuka) dan `printerSettings` (`*.bin`) dibuang, lengkap dengan
   relationship, `[Content_Types]` override, dan `r:id` pada `<pageSetup>` agar
   tak ada rujukan menggantung. Matikan dengan `--tanpa-calcchain` / `--tanpa-printer`.

Setiap hasil diverifikasi: jumlah sel berisi/rumus per sheet harus identik dengan
file asli, dan `workbook.xml`/`styles.xml`/`sharedStrings.xml` harus tetap XML yang
valid. Khusus #4 dan #5 ada verifikasi **resolve**: tiap rujukan pada hasil harus
menunjuk ke isi `<xf>`/`<si>` yang persis sama seperti aslinya. Kalau salah satu
gagal, hasil dibatalkan dan file asli tidak disentuh.

## Diagnosa (rinci & klasifikasi penyebab lambat)

Sebelum membersihkan, Anda bisa **mendiagnosa** apa yang membuat file berat/lambat.
Mode ini hanya membaca (tidak menulis apa pun) lalu menampilkan:

- **komponen internal terbesar** (sheet/styles/link eksternal/gambar/...), dan
- daftar **temuan terklasifikasi** menurut dampak (`TINGGI`/`SEDANG`/`RENDAH`/`INFO`)
  beserta apakah **bisa dibersihkan tool ini**, perlu **perbaikan manual** di Excel,
  atau **belum didukung**.

```
python ngresiki_excel.py file.xlsx --diagnosa
```

Angka "bisa dibersihkan" mengikuti logika pembersihan yang sama persis, sehingga
cocok dengan yang akan dibuang tombol **Bersihkan**. Yang terdeteksi antara lain:
sel kosong berformat, defined name rusak, link eksternal mati, bloat
`styles.xml`/`sharedStrings.xml`, rumus volatile (`NOW`/`TODAY`/`OFFSET`/`INDIRECT`
dsb.), referensi seluruh kolom (`A:A`), conditional formatting berlebih, merge cell,
`calcChain.xml`, pivot cache, gambar, dan `printerSettings`. Di GUI, tersedia tombol
**Diagnosa** di samping **Bersihkan**.

## Pemakaian

```
python ngresiki_excel.py file1.xlsx file2.xlsm
python ngresiki_excel.py D:\Folder\KKP          # semua xlsx/xlsm di folder
python ngresiki_excel.py -r D:\Folder\KKP       # termasuk subfolder
python ngresiki_excel.py file.xlsx --diagnosa   # rinci & klasifikasi penyebab lambat (read-only)
python ngresiki_excel.py file.xlsx --dry-run    # hanya laporan, tidak menulis
python ngresiki_excel.py file.xlsx --margin 10  # cadangan kolom/baris
python ngresiki_excel.py file.xlsx --timpa      # timpa file asli (backup .bak dibuat)
```

Di Windows, bila `python` tidak dikenali, pakai launcher `py`:

```
py ngresiki_excel.py -r D:\Folder\KKP
```

> Tutup file di Excel sebelum dijalankan.

## GUI (aplikasi berjendela)

Antarmuka grafis minimalist tersedia di `ngresiki_excel_gui.py`:

```
py ngresiki_excel_gui.py
```

Tambahkan file dan/atau folder (tombol **+ File** / **+ Folder**), pilih opsi,
tekan **Bersihkan** atau **Diagnosa**. Pemrosesan berjalan di thread terpisah
sehingga jendela tidak membeku, dan log tampil langsung.

### Membuat .exe

Butuh PyInstaller (`py -m pip install pyinstaller`), lalu:

```
py build_exe.py
```

Hasilnya `dist/NgresikiExcel.exe` — satu file, tanpa konsol, tidak perlu Python
terpasang di komputer tujuan. (Artefak `build/`, `dist/`, dan `*.spec` tidak
ikut di-commit; unduh `.exe` siap-pakai dari halaman **Releases** bila tersedia.)

## Opsi

| Opsi | Arti |
|------|------|
| `-r`, `--rekursif` | ikut subfolder |
| `--diagnosa`, `--analisis` | hanya diagnosa: rinci & klasifikasi penyebab lambat/bloat (read-only) |
| `--dry-run` | hanya laporan, tidak menulis file |
| `--margin N` | cadangan kolom di luar data (default 6) |
| `--min-ukuran N` | hanya bersihkan **sel kosong** pada sheet XML lebih besar dari N byte (default 100000) |
| `--tanpa-styles` | jangan rapikan `styles.xml` (cellXfs & named style) |
| `--tanpa-strings` | jangan rapikan `sharedStrings.xml` |
| `--tanpa-calcchain` | jangan buang `calcChain.xml` |
| `--tanpa-printer` | jangan buang `printerSettings` |
| `--tanpa-hidden` | jangan buang hidden defined name (sisa add-in/makro lama) yang tak dipakai rumus |
| `--timpa` | timpa file asli; backup `.bak` dibuat lebih dulu |

## Catatan

- Pembersihan `styles.xml` dan `sharedStrings.xml` berjalan tanpa melihat
  `--min-ukuran` (bloat keduanya bersifat global, bukan per-sheet).
- Di `styles.xml` yang dirapikan: **cellXfs**, serta **cellStyleXfs + named cell
  style** (hanya style bawaan yang dipertahankan). Untuk konservatif, `fonts`,
  `fills`, `borders`, `numFmts`, dan `dxfs` **tidak** disentuh. Menghapus label
  named style tidak mengubah tampilan sel (sel merujuk `cellXfs`, bukan nama
  style), dan tiap pembersihan diverifikasi resolve byte-identik.
- Bila sebuah file berperilaku aneh, coba `--tanpa-styles` dan/atau
  `--tanpa-strings` untuk mengisolasi.
- Saat **memindai folder**, file hasil (`<nama>_bersih.xlsx`) dilewati agar output
  sendiri tak ikut terproses. Tapi bila Anda **memilih file `_bersih` secara langsung**
  (argumen / tombol **+ File**), file itu tetap diproses (hasilnya `..._bersih_bersih.xlsx`)
  — berguna untuk membersihkan ulang file keluaran versi lama.
