# -*- coding: utf-8 -*-
"""Messprotokoll – Programmfenster (wird zur Mac-App / Windows-EXE gebaut, braucht dann kein Python)."""
import os, sys, io, subprocess, threading, traceback
import tkinter as tk
from tkinter import scrolledtext, messagebox
import messprotokoll as mp
import unterschrift


def open_path(p):
    if sys.platform.startswith('win'): os.startfile(p)
    elif sys.platform == 'darwin': subprocess.Popen(['open', p])
    else: subprocess.Popen(['xdg-open', p])


class Out(io.TextIOBase):
    def __init__(self, widget, root): self.w, self.root = widget, root
    def write(self, s):
        self.root.after(0, lambda: (self.w.insert('end', s), self.w.see('end')))
        return len(s)


def main():
    root = tk.Tk(); root.title('Messprotokoll ZTV 43')
    os.makedirs(mp.DATEN, exist_ok=True); os.makedirs(mp.ERGEBNIS, exist_ok=True)
    tk.Label(root, text='1. TRC-/PDF-Dateien in den Ordner „Messdaten“ legen\n2. „Protokoll erstellen“ – fertige Datei liegt im Ordner „Ergebnis“',
             justify='left').pack(anchor='w', padx=12, pady=(12, 4))
    bar = tk.Frame(root); bar.pack(fill='x', padx=12, pady=4)
    log = scrolledtext.ScrolledText(root, width=96, height=22, font=('Courier', 11)); 
    btns = {}

    def run():
        btns['run'].config(state='disabled'); log.delete('1.0', 'end')
        def work():
            old = sys.stdout; sys.stdout = Out(log, root)
            try:
                sys.argv = ['messprotokoll']
                code = mp.main()
                print('\n--- fertig ---' if code == 0 else '\n--- nicht erstellt ---')
            except SystemExit as e:
                print('\nAbbruch:', e)
            except Exception:
                print('\nFEHLER:\n' + traceback.format_exc())
            finally:
                sys.stdout = old
                root.after(0, lambda: btns['run'].config(state='normal'))
        threading.Thread(target=work, daemon=True).start()

    def sign():
        if unterschrift.main(root) not in (0, None):
            messagebox.showinfo('Unterschrift', 'Unterschrift-Fenster nicht verfügbar.')

    def b(text, cmd, key=None):
        x = tk.Button(bar, text=text, command=cmd); x.pack(side='left', padx=4, pady=2)
        if key: btns[key] = x
    b('Messdaten-Ordner', lambda: open_path(mp.DATEN))
    b('Eingabe-Vorlage (Excel)', lambda: open_path(mp.VORLAGE))
    b('Unterschrift zeichnen', sign)
    b('Protokoll erstellen', run, 'run')
    b('Ergebnis-Ordner', lambda: open_path(mp.ERGEBNIS))
    log.pack(padx=12, pady=(4, 12), fill='both', expand=True)
    root.mainloop()


if __name__ == '__main__':
    main()
