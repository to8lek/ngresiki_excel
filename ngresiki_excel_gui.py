#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ngresiki_excel_gui.py - Antarmuka grafis minimalist untuk ngresiki_excel.

Jalankan: python ngresiki_excel_gui.py
Atau pakai hasil build .exe (lihat build_exe.py).

Hanya pustaka standar Python (tkinter). Logika pembersihan diambil dari
modul ngresiki_excel.
"""
import os
import queue
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, font as tkfont

import ngresiki_excel as core


def resource_path(name):
    """Lokasi file pendamping, baik saat jalan dari sumber maupun dari .exe
    PyInstaller (onefile mengekstrak ke sys._MEIPASS)."""
    base = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)

# ---- Palet minimalist (monokrom + satu aksen gelap) -----------------------
BG = '#FFFFFF'
SURFACE = '#F4F4F5'
SURFACE_HOVER = '#E9E9EB'
BORDER = '#E4E4E7'
TEXT = '#18181B'
MUTED = '#71717A'
ACCENT = '#18181B'
ACCENT_HOVER = '#2F2F33'
ACCENT_FG = '#FFFFFF'
ACCENT_DISABLED = '#A1A1AA'
LOG_BG = '#FAFAFA'
OK = '#15803D'
ERR = '#B91C1C'
WARN = '#B45309'


class FlatButton(tk.Button):
    def __init__(self, master, text, command, primary=False, **kw):
        bg = ACCENT if primary else SURFACE
        fg = ACCENT_FG if primary else TEXT
        hov = ACCENT_HOVER if primary else SURFACE_HOVER
        self._bg, self._hov, self._primary = bg, hov, primary
        super().__init__(master, text=text, command=command, bg=bg, fg=fg,
                         activebackground=hov, activeforeground=fg, bd=0,
                         relief='flat', cursor='hand2', padx=16, pady=9,
                         highlightthickness=0, **kw)
        self.bind('<Enter>', lambda e: self._hover(True))
        self.bind('<Leave>', lambda e: self._hover(False))

    def _hover(self, on):
        if str(self['state']) == 'disabled':
            return
        self.configure(bg=self._hov if on else self._bg)

    def set_enabled(self, on):
        if on:
            self.configure(state='normal', bg=self._bg,
                           fg=ACCENT_FG if self._primary else TEXT)
        else:
            self.configure(state='disabled',
                           bg=ACCENT_DISABLED if self._primary else SURFACE,
                           fg='#FFFFFF' if self._primary else MUTED)


class Tooltip:
    """Keterangan bantu yang muncul saat kursor berhenti di atas widget."""
    def __init__(self, widget, text, delay=400):
        self.widget, self.text, self.delay = widget, text, delay
        self.tip = self.after_id = None
        widget.bind('<Enter>', self._schedule, add='+')
        widget.bind('<Leave>', self._hide, add='+')
        widget.bind('<ButtonPress>', self._hide, add='+')

    def _schedule(self, _=None):
        self._cancel()
        self.after_id = self.widget.after(self.delay, self._show)

    def _cancel(self):
        if self.after_id:
            self.widget.after_cancel(self.after_id)
            self.after_id = None

    def _show(self):
        if self.tip or not self.text:
            return
        x = self.widget.winfo_rootx() + 18
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
        self.tip = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry('+%d+%d' % (x, y))
        tk.Label(tw, text=self.text, justify='left', bg=ACCENT, fg=ACCENT_FG,
                 font=('Segoe UI', 9), padx=10, pady=6, wraplength=330,
                 bd=0).pack()

    def _hide(self, _=None):
        self._cancel()
        if self.tip:
            self.tip.destroy()
            self.tip = None


class App:
    def __init__(self, root):
        self.root = root
        self.items = []          # file / folder yang dipilih
        self.q = queue.Queue()
        self.running = False

        root.title('Ngresiki Excel')
        root.configure(bg=BG)
        root.minsize(680, 560)
        root.geometry('760x640')
        self._set_icon(root)

        base = tkfont.nametofont('TkDefaultFont')
        base.configure(family='Segoe UI', size=10)
        self.f_title = tkfont.Font(family='Segoe UI Semibold', size=18)
        self.f_sub = tkfont.Font(family='Segoe UI', size=10)
        self.f_lbl = tkfont.Font(family='Segoe UI Semibold', size=9)
        self.f_mono = tkfont.Font(family='Consolas', size=9)

        pad = 28
        wrap = tk.Frame(root, bg=BG)
        wrap.pack(fill='both', expand=True, padx=pad, pady=(pad, 0))

        # Header
        tk.Label(wrap, text='Ngresiki Excel', font=self.f_title,
                 bg=BG, fg=TEXT, anchor='w').pack(fill='x')
        tk.Label(wrap, text='Rampingkan file Excel yang berat agar cepat dibuka.',
                 font=self.f_sub, bg=BG, fg=MUTED, anchor='w').pack(fill='x', pady=(2, 20))

        # Target
        self._caption(wrap, 'TARGET')
        card = tk.Frame(wrap, bg=SURFACE, highlightbackground=BORDER,
                        highlightthickness=1)
        card.pack(fill='x', pady=(6, 14))
        lst_wrap = tk.Frame(card, bg=SURFACE)
        lst_wrap.pack(fill='x', padx=10, pady=10)
        self.listbox = tk.Listbox(lst_wrap, height=4, bd=0, bg=BG, fg=TEXT,
                                  highlightthickness=1, highlightbackground=BORDER,
                                  selectbackground=SURFACE_HOVER, selectforeground=TEXT,
                                  activestyle='none', font=self.f_sub)
        self.listbox.pack(side='left', fill='both', expand=True)
        sb = tk.Scrollbar(lst_wrap, command=self.listbox.yview, width=12,
                          troughcolor=SURFACE, bd=0, highlightthickness=0)
        sb.pack(side='right', fill='y')
        self.listbox.config(yscrollcommand=sb.set)

        row = tk.Frame(card, bg=SURFACE)
        row.pack(fill='x', padx=10, pady=(0, 10))
        FlatButton(row, '+ File', self.add_files).pack(side='left')
        FlatButton(row, '+ Folder', self.add_folder).pack(side='left', padx=(8, 0))
        FlatButton(row, 'Kosongkan', self.clear_items).pack(side='left', padx=(8, 0))

        # Opsi
        self._caption(wrap, 'OPSI')
        opt = tk.Frame(wrap, bg=BG)
        opt.pack(fill='x', pady=(6, 14))
        self.v_rek = tk.BooleanVar(value=True)
        self.v_styles = tk.BooleanVar(value=True)
        self.v_strings = tk.BooleanVar(value=True)
        self.v_calcchain = tk.BooleanVar(value=True)
        self.v_printer = tk.BooleanVar(value=True)
        self.v_hidden = tk.BooleanVar(value=True)
        self.v_dry = tk.BooleanVar(value=False)
        self.v_timpa = tk.BooleanVar(value=False)
        self._check(opt, 'Termasuk subfolder', self.v_rek, 0, 0,
                    tip='Saat Anda menambah folder, ikut memproses file Excel di '
                        'dalam subfoldernya juga.')
        self._check(opt, 'Rapikan styles', self.v_styles, 0, 1,
                    tip='Buang format sel yang kembar / tidak terpakai dan "named '
                        'style" sampah (sering jadi biang file besar). Tampilan sel '
                        'TIDAK berubah.')
        self._check(opt, 'Rapikan strings', self.v_strings, 0, 2,
                    tip='Buang teks duplikat / tak terpakai di penyimpanan teks '
                        'bersama. Isi sel TIDAK berubah. (Dilewati otomatis bila '
                        'ada pivot.)')
        self._check(opt, 'Buang calcChain', self.v_calcchain, 1, 0,
                    tip='Hapus berkas urutan hitung (calcChain). Aman — Excel '
                        'membangunnya ulang otomatis saat file dibuka.')
        self._check(opt, 'Buang printerSettings', self.v_printer, 1, 1,
                    tip='Hapus pengaturan printer tersimpan (printer mana, dupleks, '
                        'dll). Orientasi & ukuran kertas tetap. Matikan bila Anda '
                        'perlu binding printer tertentu.')
        self._check(opt, 'Buang hidden names', self.v_hidden, 1, 2,
                    tip='Hapus "defined name" tersembunyi yang tak tampil di Name '
                        'Manager — sisa add-in (mis. @RISK/FactSet) & makro lama — '
                        'yang tidak dipakai rumus. Nama yang dipakai rumus tetap aman.')
        self._check(opt, 'Uji coba (tidak menulis)', self.v_dry, 2, 0,
                    tip='Hanya tampilkan laporan apa yang AKAN dibersihkan, tanpa '
                        'membuat file hasil apa pun.')
        self._check(opt, 'Timpa file asli (buat .bak)', self.v_timpa, 2, 1, span=2,
                    tip='HATI-HATI: ganti file asli dengan hasil bersih. Cadangan '
                        '".bak" dibuat otomatis lebih dulu. Bila mati, hasil disimpan '
                        'sebagai <nama>_bersih.xlsx dan file asli tak disentuh.')

        # Aksi
        act = tk.Frame(wrap, bg=BG)
        act.pack(fill='x', pady=(0, 14))
        self.btn_run = FlatButton(act, 'Bersihkan', self.start, primary=True)
        self.btn_run.pack(side='left')
        Tooltip(self.btn_run, 'Buat file hasil ramping "<nama>_bersih.xlsx". File '
                'asli tidak diubah (kecuali opsi "Timpa file asli" dinyalakan).')
        self.btn_diag = FlatButton(act, 'Diagnosa', self.start_diag)
        self.btn_diag.pack(side='left', padx=(8, 0))
        Tooltip(self.btn_diag, 'Hanya menganalisis: tampilkan penyebab file '
                'lambat/berat dalam bentuk tabel, tanpa mengubah apa pun.')
        self.btn_clearlog = FlatButton(act, 'Bersihkan Log', self.clear_log)
        self.btn_clearlog.pack(side='right')
        Tooltip(self.btn_clearlog, 'Kosongkan isi panel Log di bawah.')

        # Log
        self._caption(wrap, 'LOG')
        logframe = tk.Frame(wrap, bg=BORDER)
        logframe.pack(fill='both', expand=True, pady=(6, 0))
        self.log = tk.Text(logframe, bg=LOG_BG, fg=TEXT, bd=0, relief='flat',
                           font=self.f_mono, wrap='word', padx=12, pady=10,
                           highlightthickness=0, state='disabled')
        self.log.pack(side='left', fill='both', expand=True, padx=1, pady=1)
        lsb = tk.Scrollbar(logframe, command=self.log.yview, width=12,
                           troughcolor=LOG_BG, bd=0, highlightthickness=0)
        lsb.pack(side='right', fill='y')
        self.log.config(yscrollcommand=lsb.set)
        self.log.tag_config('ok', foreground=OK)
        self.log.tag_config('err', foreground=ERR)
        self.log.tag_config('warn', foreground=WARN)
        self.log.tag_config('muted', foreground=MUTED)

        # Status bar
        self.status = tk.Label(root, text='Siap.', font=self.f_sub, bg=SURFACE,
                               fg=MUTED, anchor='w', padx=pad, pady=7)
        self.status.pack(fill='x', side='bottom', pady=(pad, 0))

        self.root.after(80, self._drain)

    def _set_icon(self, root):
        try:
            ico = resource_path('icon.ico')
            if os.path.exists(ico):
                root.iconbitmap(ico)
                return
        except tk.TclError:
            pass
        try:
            png = resource_path('icon.png')
            if os.path.exists(png):
                self._icon_img = tk.PhotoImage(file=png)
                root.iconphoto(True, self._icon_img)
        except tk.TclError:
            pass

    # ---- helper UI --------------------------------------------------------
    def _caption(self, parent, text):
        tk.Label(parent, text=text, font=self.f_lbl, bg=BG, fg=MUTED,
                 anchor='w').pack(fill='x')

    def _check(self, parent, text, var, r, c, span=1, tip=None):
        cb = tk.Checkbutton(parent, text=text, variable=var, bg=BG, fg=TEXT,
                            activebackground=BG, activeforeground=TEXT,
                            selectcolor=BG, bd=0, highlightthickness=0,
                            font=self.f_sub, cursor='hand2', anchor='w')
        cb.grid(row=r, column=c, columnspan=span, sticky='w', padx=(0, 22), pady=3)
        if tip:
            Tooltip(cb, tip)

    # ---- aksi -------------------------------------------------------------
    def add_files(self):
        fs = filedialog.askopenfilenames(
            title='Pilih file Excel',
            filetypes=[('Excel', '*.xlsx *.xlsm *.xltx *.xltm'), ('Semua', '*.*')])
        for f in fs:
            if f not in self.items:
                self.items.append(f)
        self._refresh()

    def add_folder(self):
        d = filedialog.askdirectory(title='Pilih folder')
        if d and d not in self.items:
            self.items.append(d)
        self._refresh()

    def clear_items(self):
        self.items.clear()
        self._refresh()

    def _refresh(self):
        self.listbox.delete(0, 'end')
        for it in self.items:
            tag = '[folder] ' if os.path.isdir(it) else ''
            self.listbox.insert('end', '  ' + tag + it)
        n = len(self.items)
        self.status.config(text='%d item dipilih.' % n if n else 'Siap.')

    def clear_log(self):
        self.log.config(state='normal')
        self.log.delete('1.0', 'end')
        self.log.config(state='disabled')

    def emit(self, text):
        self.q.put(text)

    def _append(self, text):
        tag = ()
        if text.lstrip().startswith('!') or 'GAGAL' in text or 'dibatalkan' in text \
                or '[TINGGI]' in text:
            tag = ('err',)
        elif '[SEDANG]' in text:
            tag = ('warn',)
        elif 'Verifikasi: OK' in text or text.strip().startswith('Hasil:') \
                or 'Hasil:' in text:
            tag = ('ok',)
        elif text.startswith('=') or text.startswith('DIAGNOSA:'):
            tag = ('muted',)
        self.log.config(state='normal')
        self.log.insert('end', text + '\n', tag)
        self.log.see('end')
        self.log.config(state='disabled')

    def _drain(self):
        try:
            while True:
                item = self.q.get_nowait()
                if item == '__DONE__':
                    self._finish()
                else:
                    self._append(item)
        except queue.Empty:
            pass
        self.root.after(80, self._drain)

    def start(self):
        self._launch(diagnose=False)

    def start_diag(self):
        self._launch(diagnose=True)

    def _launch(self, diagnose):
        if self.running:
            return
        if not self.items:
            messagebox.showinfo('Ngresiki Excel', 'Tambahkan file atau folder dulu.')
            return
        files = core.collect(self.items, self.v_rek.get(), keep_output=diagnose)
        if not files:
            messagebox.showinfo('Ngresiki Excel',
                                'Tidak ada file .xlsx/.xlsm pada pilihan itu.')
            return
        if not diagnose and self.v_timpa.get():
            if not messagebox.askyesno(
                    'Konfirmasi timpa',
                    'Mode "Timpa file asli" akan menimpa %d file asli '
                    '(backup .bak dibuat).\n\nLanjutkan?' % len(files)):
                return

        self.running = True
        self._set_controls(False)
        if diagnose:
            self.status.config(text='Mendiagnosa %d file...' % len(files))
            t = threading.Thread(target=self._worker_diag, args=(files,), daemon=True)
        else:
            self.status.config(text='Memproses %d file...' % len(files))
            opts = dict(margin=6, min_size=100000, dry=self.v_dry.get(),
                        do_styles=self.v_styles.get(), do_strings=self.v_strings.get(),
                        do_calcchain=self.v_calcchain.get(), do_printer=self.v_printer.get(),
                        do_hidden=self.v_hidden.get(), timpa=self.v_timpa.get())
            t = threading.Thread(target=self._worker, args=(files, opts), daemon=True)
        t.start()

    def _worker(self, files, opts):
        try:
            core.run_files(files, emit=self.emit, **opts)
        except Exception as e:  # noqa
            self.emit('  ! GAGAL (tak terduga): %s' % e)
        finally:
            self.emit('=' * 60)
            self.emit('Selesai.')
            self.q.put('__DONE__')

    def _worker_diag(self, files):
        try:
            core.run_analyze(files, emit=self.emit)
        except Exception as e:  # noqa
            self.emit('  ! GAGAL (tak terduga): %s' % e)
        finally:
            self.emit('=' * 60)
            self.emit('Diagnosa selesai.')
            self.q.put('__DONE__')

    def _finish(self):
        self.running = False
        self._set_controls(True)
        self.status.config(text='Selesai.')

    def _set_controls(self, on):
        self.btn_run.set_enabled(on)
        self.btn_diag.set_enabled(on)


def main():
    root = tk.Tk()
    try:
        root.tk.call('tk', 'scaling', 1.2)
    except tk.TclError:
        pass
    App(root)
    root.mainloop()


if __name__ == '__main__':
    main()
