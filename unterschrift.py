# -*- coding: utf-8 -*-
"""Unterschrift mit der Maus zeichnen -> Unterschrift.png (transparent) neben messprotokoll.py.
Das Messprotokoll-Programm setzt die Datei automatisch in das Feld "Unterschrift" jedes Blattes.
Start: UNTERSCHRIFT.command (Mac) bzw. UNTERSCHRIFT.bat (Windows). Nur Python-Standardbibliothek (tkinter)."""
import os, sys, struct, zlib, math

def _base_dir():
    if getattr(sys, 'frozen', False):
        p = os.path.dirname(os.path.abspath(sys.executable))
        if sys.platform == 'darwin' and '.app/Contents/MacOS' in p:
            p = os.path.dirname(os.path.dirname(os.path.dirname(p)))
        return p
    return os.path.dirname(os.path.abspath(__file__))

HERE = _base_dir()
OUT = os.path.join(HERE, 'Unterschrift.png')
CW, CH = 700, 240          # Zeichenfläche
SCALE = 2                  # Ausgabe in doppelter Auflösung
PEN = 2.2                  # Stiftradius (Ausgabe-Pixel = PEN*SCALE/2...)


def write_png(path, w, h, rgba_rows):
    def chunk(t, d):
        c = struct.pack('>I', len(d)) + t + d
        return c + struct.pack('>I', zlib.crc32(t + d) & 0xffffffff)
    raw = b''.join(b'\x00' + bytes(r) for r in rgba_rows)
    png = b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 6, 0, 0, 0)) \
        + chunk(b'IDAT', zlib.compress(raw, 9)) + chunk(b'IEND', b'')
    open(path, 'wb').write(png)


def render(strokes, color=(15, 20, 110), radius=2.4 * SCALE / 2 + 1.0, margin=8):
    """strokes: Liste von Punktlisten [(x, y), ...] in Zeichenflächen-Koordinaten -> (breite, hoehe, rows) oder None"""
    pts = [p for s in strokes for p in s]
    if not pts: return None
    xs = [p[0] * SCALE for p in pts]; ys = [p[1] * SCALE for p in pts]
    x0, y0 = min(xs) - radius - margin, min(ys) - radius - margin
    w = int(max(xs) + radius + margin - x0) + 1
    h = int(max(ys) + radius + margin - y0) + 1
    alpha = [[0] * w for _ in range(h)]

    def stamp(cx, cy):
        for yy in range(int(cy - radius - 1), int(cy + radius + 2)):
            if not 0 <= yy < h: continue
            for xx in range(int(cx - radius - 1), int(cx + radius + 2)):
                if not 0 <= xx < w: continue
                d = math.hypot(xx + 0.5 - cx, yy + 0.5 - cy)
                a = int(max(0.0, min(1.0, radius + 0.5 - d)) * 255)
                if a > alpha[yy][xx]: alpha[yy][xx] = a

    for s in strokes:
        P = [((x * SCALE) - x0, (y * SCALE) - y0) for x, y in s]
        if len(P) == 1: stamp(*P[0])
        for (ax, ay), (bx, by) in zip(P, P[1:]):
            n = max(1, int(math.hypot(bx - ax, by - ay)))
            for i in range(n + 1):
                stamp(ax + (bx - ax) * i / n, ay + (by - ay) * i / n)
    rows = []
    for y in range(h):
        r = []
        for x in range(w): r += [color[0], color[1], color[2], alpha[y][x]]
        rows.append(r)
    return w, h, rows


def main(parent=None):
    try:
        import tkinter as tk
    except Exception:
        print('tkinter (Fenster-Bibliothek) fehlt in diesem Python.')
        print('Alternative: Unterschrift auf Papier mit schwarzem Stift schreiben, fotografieren/scannen,')
        print('freistellen und als "Unterschrift.png" (transparent) neben messprotokoll.py legen.')
        return 1
    root = tk.Toplevel(parent) if parent is not None else tk.Tk()
    root.title('Unterschrift zeichnen')
    tk.Label(root, text='Mit gedrückter Maustaste unterschreiben, dann "Speichern".').pack(padx=10, pady=(10, 4))
    cv = tk.Canvas(root, width=CW, height=CH, bg='white', highlightthickness=1, highlightbackground='#888', cursor='pencil')
    cv.pack(padx=10, pady=4)
    cv.create_line(20, CH - 50, CW - 20, CH - 50, fill='#ddd')
    strokes, cur = [], []

    def down(e):
        cur.clear(); cur.append((e.x, e.y)); strokes.append(cur[:]); 
    def move(e):
        if not strokes: return
        x0, y0 = strokes[-1][-1]
        strokes[-1].append((e.x, e.y))
        cv.create_line(x0, y0, e.x, e.y, width=2.5, capstyle='round', fill='#0f146e', tags='ink')
    cv.bind('<ButtonPress-1>', down); cv.bind('<B1-Motion>', move)

    def clear():
        strokes.clear(); cv.delete('ink')
    def save():
        res = render(strokes)
        if res is None:
            from tkinter import messagebox; messagebox.showwarning('Unterschrift', 'Noch nichts gezeichnet.'); return
        w, h, rows = res
        write_png(OUT, w, h, rows)
        from tkinter import messagebox
        messagebox.showinfo('Unterschrift', 'Gespeichert:\n' + OUT + '\n\nDas Messprotokoll-Programm setzt sie automatisch ein.')
        root.destroy()
    bar = tk.Frame(root); bar.pack(pady=(4, 10))
    tk.Button(bar, text='Löschen', command=clear, width=12).pack(side='left', padx=6)
    tk.Button(bar, text='Speichern', command=save, width=12).pack(side='left', padx=6)
    tk.Button(bar, text='Abbrechen', command=root.destroy, width=12).pack(side='left', padx=6)
    if parent is not None:
        root.grab_set(); parent.wait_window(root)
    else:
        root.mainloop()
    return 0


if __name__ == '__main__':
    sys.exit(main())
