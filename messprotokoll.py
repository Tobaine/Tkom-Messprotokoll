#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Messprotokoll-Generator (ZTV 43, Hauptkabel)

Liest OTDR-Messdateien (TRC / SOR / PDF / Ereignistabelle als xlsx|csv) aus dem Ordner "Messdaten",
legt in fortlaufender Faser-Nr. bei jedem Längensprung (> Toleranz, Standard 10 m) ein neues Blatt an, prüft die Faserpaare
(ungerade/gerade, z. B. 7+8) und erzeugt aus "Vorlage_Messprotokoll.xlsx" ein fertiges Protokoll.

Aufruf:  py messprotokoll.py                 (nimmt alle Dateien aus .\\Messdaten)
         py messprotokoll.py datei1.trc ...  (nimmt genau diese Dateien)
"""
import base64, os, re, sys, struct, glob, csv, datetime, statistics, traceback, collections
from dataclasses import dataclass
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule

def _base_dir():
    """Arbeitsordner des Benutzers: neben dem Skript bzw. neben der EXE / neben der .app."""
    if getattr(sys, 'frozen', False):
        p = os.path.dirname(os.path.abspath(sys.executable))
        if sys.platform == 'darwin' and '.app/Contents/MacOS' in p:
            p = os.path.dirname(os.path.dirname(os.path.dirname(p)))      # Ordner, in dem die .app liegt
        return p
    return os.path.dirname(os.path.abspath(__file__))

HERE = _base_dir()
RES = getattr(sys, '_MEIPASS', HERE)        # eingebaute Dateien der App (Vorlage, Logo)
VORLAGE = os.path.join(HERE, 'Vorlage_Messprotokoll.xlsx')
if not os.path.exists(VORLAGE) and os.path.exists(os.path.join(RES, 'Vorlage_Messprotokoll.xlsx')):
    import shutil
    shutil.copy(os.path.join(RES, 'Vorlage_Messprotokoll.xlsx'), VORLAGE)   # erste Benutzung der App: Vorlage ablegen
DATEN = os.path.join(HERE, 'Messdaten')
ERGEBNIS = os.path.join(HERE, 'Ergebnis')

WAVELENGTHS = [1310, 1383, 1550, 1625]
# Spalten im Blatt: (Faser-Nr., {Wellenlänge: Spalte}) – links und rechts je 12 Zeilen (35..46)
BLOCKS = [('B',  {1310: 'H',  1383: 'O',  1550: 'V',  1625: 'AC'}),
          ('AJ', {1310: 'AP', 1383: 'AW', 1550: 'BD', 1625: 'BK'})]
ROW0, ROWS = 35, 12
PER_SHEET = ROWS * len(BLOCKS)           # 24 Fasern je Blatt
SOLL_CELL = {1310: 'AN24', 1383: 'BF24', 1550: 'AN26', 1625: 'BF26'}
COEFF_CELL = {1310: 'J22', 1383: 'J24', 1550: 'Y22', 1625: 'Y24'}

RED = PatternFill('solid', fgColor='FFC7CE')
ORANGE = PatternFill('solid', fgColor='FFD966')


@dataclass
class Meas:
    fiber: int
    wl: int            # nm (auf Standardwellenlänge gerundet)
    loss: float        # dB (Gesamtverlust)
    length_m: float    # m
    src: str           # Dateiname
    ior: float = None  # Brechungsindex aus der Messdatei (falls vorhanden)
    model: str = None  # OTDR-Modell aus der Messdatei
    serial: str = None # OTDR-Seriennummer aus der Messdatei
    date: str = None   # Messdatum TT.MM.JJJJ aus der Messdatei
    pulse: float = None  # Impulsbreite in ns


# --------------------------------------------------------------------------- Hilfsfunktionen
def norm_wl(x):
    """Wellenlänge (nm, evtl. Dezimal) auf 1310/1383/1490/1550/1625 abbilden."""
    if x is None: return None
    for s in (1310, 1383, 1490, 1550, 1625):
        if abs(x - s) <= 30: return s
    return int(round(x))

def fnum(s):
    return float(str(s).replace(',', '.'))

def fiber_from_name(name):
    base = os.path.splitext(os.path.basename(name))[0]
    m = re.search(r'(?:fiber|faser|fibre|fas|fa|f)[\s_\-\.]*0*(\d+)', base, re.I)
    if m: return int(m.group(1))
    nums = [int(n) for n in re.findall(r'\d+', base) if int(n) not in (1310, 1383, 1490, 1550, 1625)]
    return nums[0] if nums else None

def wl_from_name(name):
    m = re.search(r'(1310|1383|1490|1550|1625)', os.path.basename(name))
    return int(m.group(1)) if m else None


# --------------------------------------------------------------------------- Parser: SOR (Telcordia SR-4731)
C_LIGHT = 299792458.0

def parse_sor_bytes(data, name):
    if not data.startswith(b'Map\x00'):
        raise ValueError('kein SOR/SR-4731-Format')
    pos = 4
    _ver, mapsize, nb = struct.unpack_from('<HiH', data, pos); pos += 8
    blocks = []
    for _ in range(nb - 1):
        end = data.index(b'\x00', pos)
        bname = data[pos:end].decode('ascii', 'replace'); pos = end + 1
        bver, bsize = struct.unpack_from('<Hi', data, pos); pos += 6
        blocks.append((bname, bver, bsize))
    off, where = mapsize, {}
    for bname, bver, bsize in blocks:
        where[bname] = (off, bver, bsize); off += bsize

    def body(bname):
        o, v, s = where[bname]
        tag = bname.encode() + b'\x00'
        if data[o:o + len(tag)] == tag: o += len(tag)
        return o, v

    # GenParams -> Faser-ID
    fiber_id = None
    if 'GenParams' in where:
        o, v = body('GenParams')
        try:
            o += 2                                           # Sprachcode
            e = data.index(b'\x00', o); o = e + 1            # Kabel-ID
            e = data.index(b'\x00', o); fiber_id = data[o:e].decode('latin1')
        except Exception:
            pass
    # FxdParams -> Wellenlänge, Brechzahl
    o, v = body('FxdParams')
    wl = struct.unpack_from('<H', data, o + 6)[0] / 10.0
    ior = None
    try:
        p = o + 8 + 4 + (4 if v >= 200 else 0)
        npw = struct.unpack_from('<H', data, p)[0]; p += 2
        p += 2 * npw + 4 * npw + 4 * npw
        ior = struct.unpack_from('<I', data, p)[0] / 100000.0
        if not 1.3 < ior < 1.6: ior = None
    except Exception:
        pass
    # KeyEvents -> Länge (letztes Ereignis) und Gesamtverlust
    o, v = body('KeyEvents')
    n = struct.unpack_from('<H', data, o)[0]; p = o + 2
    last_t = 0
    for _ in range(n):
        t = struct.unpack_from('<i', data, p + 2)[0]
        last_t = max(last_t, t)
        p += 2 + 4 + 2 + 2 + 4 + 8 + 20
        if v >= 200:
            p = data.index(b'\x00', p) + 1
    total_loss = struct.unpack_from('<i', data, p)[0] / 1000.0
    ior_file = ior
    ior = ior or 1.4677
    length_m = last_t * 1e-10 * C_LIGHT / ior / 2.0
    fiber = fiber_from_name(name)
    if fiber is None and fiber_id:
        m = re.search(r'\d+', fiber_id); fiber = int(m.group()) if m else None
    return [Meas(fiber, norm_wl(wl) or wl_from_name(name), total_loss, length_m, os.path.basename(name), ior_file)]


# --------------------------------------------------------------------------- Parser: TRC
def parse_exfo_trc(data, path):
    """EXFO-TRC: zlib-komprimierte Blöcke mit Schlüssel/Wert-Paaren (Name\\0 + 8 Byte double)."""
    import zlib, math
    out, i = b'', 0
    while i < len(data) - 2:
        if data[i] == 0x78 and data[i + 1] in (0x01, 0x5e, 0x9c, 0xda):
            try:
                o = zlib.decompressobj()
                x = o.decompress(data[i:])
                used = len(data) - i - len(o.unused_data)
                if used > 2:
                    out += x; i += used; continue
            except Exception:
                pass
        i += 1
    if not out:
        raise ValueError('TRC enthält keine lesbaren Datenblöcke')

    def dbl(name, lo, hi):
        for m in re.finditer(rb'(?<![A-Za-z0-9])' + name + rb'\x00(.{8})', out, re.S):
            v = struct.unpack('<d', m.group(1))[0]
            if math.isfinite(v) and lo <= v <= hi:
                return v
        return None

    wl = dbl(b'Wavelength', 1e-7, 1e-5)                 # in Metern
    wl_nm = wl * 1e9 if wl else None
    loss = dbl(b'SpansLoss', -5.0, 200.0)                # Abschnittsverlust dB
    length = dbl(b'SpansLength', 1.0, 1e6)               # Abschnittslänge m
    ior = dbl(b'Ior', 1.3, 1.6)
    if wl_nm is None:
        wl_nm = wl_from_name(path)
    if loss is None or length is None:
        raise ValueError('Abschnittsverlust/-länge fehlt in der TRC (in der Messung Marker/Abschnitt setzen oder PDF verwenden)')
    fiber = fiber_from_name(path)
    if fiber is None:
        m = re.search(rb'F\x00i\x00b\x00e\x00r\x00(?:[ _\-]\x00)*((?:\d\x00)+)', out)
        if m: fiber = int(m.group(1).decode('utf-16le'))
    trc_date = None
    p = dbl(b'Pulse', 1e-10, 1e-3)
    trc_pulse = round(p * 1e9, 1) if p else None
    m = re.search(rb'(?<![A-Za-z])Date\x00((?:[\x20-\x7e]\x00)+)', out)
    if m:
        mm = re.match(r'(\d{4})-(\d\d)-(\d\d)', m.group(1).decode('utf-16le'))
        if mm: trc_date = f'{mm.group(3)}.{mm.group(2)}.{mm.group(1)}'

    def u16(key):
        m = re.search(key + rb'\x00((?:[\x20-\x7e]\x00)+)', out)
        return m.group(1).decode('utf-16le').strip() if m else None
    return Meas(fiber, norm_wl(wl_nm), loss, length, os.path.basename(path), ior, u16(b'ModelName'), u16(b'SerialNumber'), trc_date, trc_pulse)


def parse_trc(path):
    data = open(path, 'rb').read()
    if data.startswith(b'Map\x00'):                       # Telcordia SR-4731
        return parse_sor_bytes(data, path)
    if data.startswith(b'AppReg Format') or b'\x78\xda' in data[:200]:
        return [parse_exfo_trc(data, path)]
    # Text-TRC (Schlüssel/Wert-Zeilen)
    txt = None
    for enc in ('utf-8', 'cp1252', 'utf-16'):
        try:
            txt = data.decode(enc); break
        except Exception:
            pass
    if txt and sum(c.isprintable() or c in '\r\n\t' for c in txt[:2000]) > 0.95 * len(txt[:2000]):
        return [parse_text_report(txt, path)]
    dump_diag(path, data)
    raise ValueError('TRC-Format unbekannt – siehe diagnose.txt (bitte an den Ersteller schicken)')

def dump_diag(path, data):
    with open(os.path.join(HERE, 'diagnose.txt'), 'a', encoding='utf-8') as f:
        f.write(f'==== {os.path.basename(path)}  ({len(data)} Bytes)\n')
        f.write('Erste 256 Bytes (hex): ' + data[:256].hex(' ') + '\n')
        f.write('Lesbare Textstellen: ' + ' | '.join(
            s.decode('latin1') for s in re.findall(rb'[ -~]{5,}', data)[:60]) + '\n\n')


# --------------------------------------------------------------------------- Parser: Text / PDF
def parse_text_report(txt, path):
    wl = None
    m = re.search(r'(1310|1383|1490|1550|1625)\s*nm', txt) or re.search(r'(?:Wellenl\w+|Wavelength)\D{0,12}(\d{4}(?:[.,]\d+)?)', txt, re.I)
    if m: wl = norm_wl(fnum(m.group(1)))
    wl = wl or wl_from_name(path)
    fiber = fiber_from_name(path)
    if fiber is None:
        m = re.search(r'(?:Fiber|Faser|Fibre)\s*(?:Nr\.?|No\.?|#|:)?\s*(\d+)', txt, re.I)
        fiber = int(m.group(1)) if m else None
    loss = None
    DB = r'(-?\d+[.,]\d+)\s*dB(?!\s*/)'            # nur dB, nie dB/km (= Durchschnittsdämpfung)
    for pat in (r'(?:Abschnittsverlust|Streckenverlust|Section\s*loss|Span\s*loss)[^\n\d\-]{0,25}?' + DB,
                r'(?:Gesamt\w*|Total|End[\s\-]*to[\s\-]*end)[^\n\d\-]{0,40}?(?:Verlust|Loss|D[aä]mpfung)?[^\n\d\-]{0,25}?' + DB,
                r'(?<!Durchschnitt)(?<!Average)(?:Verlust|Loss)[^\n\d\-]{0,25}?' + DB):
        m = re.search(pat, txt, re.I)
        if m: loss = fnum(m.group(1)); break
    ior = None
    m = re.search(r'(?:Brechungsindex|Refractive\s*index|Group\s*index|IOR)[^\d\n]{0,80}(1[.,]\d+)', txt, re.I)
    if m: ior = fnum(m.group(1))
    length = None
    for pat in (r'Abschnittsl[aä]nge[^\n\d]{0,40}?(\d+[.,]?\d*)\s*(km|m)\b',
                r'(?:Section\s*length|Span\s*length|L[aä]nge|Length)[^\n\d]{0,40}?(\d+[.,]?\d*)\s*(km|m)\b'):
        m = re.search(pat, txt, re.I)
        if m:
            length = fnum(m.group(1)) * (1000 if m.group(2).lower() == 'km' else 1)
            break
    if None in (fiber, wl, loss, length):
        raise ValueError(f'nicht erkannt: Faser={fiber} λ={wl} Verlust={loss} Länge={length}')
    model = serial = None
    m = re.search(r'^[ \t]*(?:Modell|Model)[ \t:]+(\S[^\n]*?)[ \t]*$', txt, re.I | re.M)
    if m: model = m.group(1)
    m = re.search(r'^[ \t]*(?:Seriennummer|Serial\s*(?:No\.?|number)?)[ \t:]+([A-Za-z0-9\-]+)', txt, re.I | re.M)
    if m: serial = m.group(1)
    pulse_ns = None
    m = re.search(r'(?:Impuls(?:breite)?|Pulse(?:\s*width)?)\s*\(ns\)\s*[:=]?\s*(\d+(?:[.,]\d+)?)', txt, re.I)
    if m: pulse_ns = fnum(m.group(1))
    pdate = None
    m = re.search(r'(?:Testdatum|Test\s*date|Datum|Date)[ \t:]+(\d{2})\.(\d{2})\.(\d{4})', txt, re.I)
    if m: pdate = f'{m.group(1)}.{m.group(2)}.{m.group(3)}'
    return Meas(fiber, wl, loss, length, os.path.basename(path), ior, model, serial, pdate, pulse_ns)

def parse_pdf(path):
    from pypdf import PdfReader
    rd = PdfReader(path)
    txt = '\n'.join((p.extract_text() or '') for p in rd.pages)
    if not txt.strip():
        raise ValueError('PDF enthält keinen Text (Scan?)')
    return [parse_text_report(txt, path)]


# --------------------------------------------------------------------------- Parser: Ereignistabelle (xlsx/csv)
def parse_table(path):
    rows = []
    if path.lower().endswith('.csv'):
        with open(path, newline='', encoding='utf-8-sig') as f:
            sample = f.read(2048); f.seek(0)
            dialect = csv.Sniffer().sniff(sample, delimiters=';,\t')
            rows = list(csv.reader(f, dialect))
    else:
        wb = openpyxl.load_workbook(path, data_only=True)
        for ws in wb:
            rows = [[c for c in r] for r in ws.iter_rows(values_only=True)]
            if any('Verlust' in str(c) for r in rows[:15] for c in r if c): break
    hdr = None
    for i, r in enumerate(rows):
        s = [str(c or '') for c in r]
        if any('Faser' in x for x in s) and any('Verlust' in x for x in s):
            hdr = i; break
    if hdr is None: raise ValueError('Tabelle ohne Spalten „Faser“/„Verlust“')
    h = [str(c or '') for c in rows[hdr]]
    ix = lambda key: next(j for j, x in enumerate(h) if x.lower().startswith(key.lower()))
    cf, cw, cv = ix('Faser'), ix('Wellen'), ix('Verlust')
    cl = ix('Länge') if any(x.lower().startswith('länge') for x in h) else ix('Length')
    out = []
    for r in rows[hdr + 1:]:
        if not r or r[cf] in (None, ''): continue
        name = str(r[ix('Datei')]) if any(x.startswith('Datei') for x in h) else str(r[cf])
        out.append(Meas(fiber_from_name(str(r[cf])), norm_wl(fnum(r[cw])), fnum(r[cv]), fnum(r[cl]) * 1000.0, name))
    return out


def read_file(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.trc',):          return parse_trc(path)
    if ext in ('.sor',):          return parse_sor_bytes(open(path, 'rb').read(), path)
    if ext == '.pdf':             return parse_pdf(path)
    if ext in ('.csv', '.xlsx'):  return parse_table(path)
    raise ValueError('Dateityp nicht unterstützt')


# --------------------------------------------------------------------------- Auswertung
def analyse(meas, tol):
    warns = []                    # (Faser oder None, Text)
    fibers = {}                   # nr -> {'wl': {wl: Meas}, 'len': float}
    stem = lambda n: os.path.splitext(n)[0].lower()
    for m in meas:
        f = fibers.setdefault(m.fiber, {'wl': {}, 'lens': []})
        old = f['wl'].get(m.wl)
        if old is not None:
            if stem(old.src) == stem(m.src):                # dieselbe Messung als TRC und PDF
                if abs(old.loss - m.loss) > 0.0015 or abs(old.length_m - m.length_m) > 1.0:
                    warns.append((m.fiber, f'Faser {m.fiber} / {m.wl} nm: {old.src} und {m.src} weichen ab '
                                           f'(Verlust {old.loss:.3f} / {m.loss:.3f} dB, Länge {old.length_m:.1f} / {m.length_m:.1f} m) – TRC-Wert verwendet'))
                if m.src.lower().endswith('.trc'):
                    f['wl'][m.wl] = m
                continue
            warns.append((m.fiber, f'Faser {m.fiber} / {m.wl} nm doppelt vorhanden ({old.src} und {m.src}) – letzte Datei verwendet'))
        f['wl'][m.wl] = m
    for f in fibers.values():
        f['lens'] = [x.length_m for x in f['wl'].values()]
    for nr, f in fibers.items():
        f['len'] = statistics.mean(f['lens'])
        if max(f['lens']) - min(f['lens']) > tol:
            warns.append((nr, f'Faser {nr}: Länge je Wellenlänge weicht um {max(f["lens"]) - min(f["lens"]):.1f} m ab'))
        for wl in f['wl']:
            if wl not in WAVELENGTHS:
                warns.append((nr, f'Faser {nr}: Wellenlänge {wl} nm hat keine Spalte im Protokoll – nicht eingetragen'))
    used = sorted({wl for f in fibers.values() for wl in f['wl'] if wl in WAVELENGTHS})
    for nr, f in sorted(fibers.items()):
        for wl in used:
            if wl not in f['wl']:
                warns.append((nr, f'Faser {nr}: Messung bei {wl} nm fehlt'))
    # Paarprüfung  (1/2, 3/4, ... = ungerade/gerade)
    done = set()
    for nr in sorted(fibers):
        if nr in done: continue
        partner = nr + 1 if nr % 2 else nr - 1
        if partner not in fibers:
            warns.append((nr, f'Faser {nr}: Partnerfaser {partner} fehlt (immer Paare ungerade/gerade)'))
            continue
        done.update((nr, partner))
        a, b = fibers[nr]['len'], fibers[partner]['len']
        if abs(a - b) > tol:
            lo, hi = sorted((nr, partner))
            warns.append((lo, f'Fasern {lo}/{hi}: Längen UNGLEICH ({fibers[lo]["len"]:.1f} m / {fibers[hi]["len"]:.1f} m, Δ {abs(a-b):.1f} m) – Vertauschung oder Fehlmessung?'))
            warns.append((hi, ''))
    # Gruppen: in fortlaufender Faser-Nr.-Reihenfolge; bei jedem Längensprung neues Blatt
    # (auch wenn spätere Fasern wieder die Länge früherer Blätter haben)
    order = sorted(fibers)
    groups = []
    for n in order:
        if groups and abs(fibers[n]['len'] - fibers[groups[-1][-1]]['len']) <= tol:
            groups[-1].append(n)
        else:
            groups.append([n])
    pages = []
    for g in groups:
        g = sorted(g)
        units, i = [], 0
        while i < len(g):
            if g[i] % 2 and i + 1 < len(g) and g[i + 1] == g[i] + 1:
                units.append([g[i], g[i + 1]]); i += 2
            else:
                units.append([g[i]]); i += 1
        cur = []
        for u in units:
            if len(cur) + len(u) > PER_SHEET:
                pages.append(cur); cur = []
            cur += u
        if cur: pages.append(cur)
    return fibers, pages, warns, used


# --------------------------------------------------------------------------- Excel schreiben
GREEN = PatternFill('solid', fgColor='C6EFCE')
BADV = PatternFill('solid', fgColor='FFC7CE')

# (Label in "Eingabe", Blatt-Zellen, Art)
FIELDS = [
 ('Bezeichnung der Maßnahme',        ['D7'],  'text'),
 ('DT-Technik GmbH Auftrags-Nr.',    ['AP7'], 'id'),
 ('ONKZ',                            ['H11'], 'id'),
 ('AsB',                             ['Q11'], 'id'),
 ('Gf-Hk',                           ['Y11'], 'id'),
 ('Gemessen vom: Gf-HVt',            ['AR11'],'text'),
 ('bis: NVt  V',                     ['BK11'],'id'),
 ('OTDR Geräte-Typ',                 ['S15'], 'text'),
 ('Gerät Nr.',                       ['AK15'],'id'),
 ('Kalibriert bis',                  ['BC15'],'date'),
 ('Impulsbreite (ns)',               ['J30'], 'num'),
 ('Ref-Index 1310 nm',               ['Y30'], 'ref'),
 ('Ref-Index 1383 nm',               ['AJ30'],'ref'),
 ('Ref-Index 1550 nm',               ['AU30'],'ref'),
 ('Ref-Index 1625 nm',               ['BF30'],'ref'),
 ('Name (Messender)',                ['H51'], 'text'),
 ('Datum der Messung',               ['Z51'], 'date'),
 ('Gemessen von Auftragnehmerfirma', ['W54'], 'text'),
]
REF_LABEL = {1310: 'Ref-Index 1310 nm', 1383: 'Ref-Index 1383 nm', 1550: 'Ref-Index 1550 nm', 1625: 'Ref-Index 1625 nm'}

def empty(v):
    return v is None or (isinstance(v, str) and not v.strip())

def convert(v, kind):
    """Eingabe (aus Excel oder Tastatur) in den richtigen Typ bringen; ValueError bei Unsinn."""
    if kind == 'text': return str(v).strip()
    if kind == 'date':
        if isinstance(v, datetime.datetime): return v
        if isinstance(v, datetime.date): return datetime.datetime(v.year, v.month, v.day)
        return datetime.datetime.strptime(str(v).strip(), '%d.%m.%Y')
    if kind == 'id':
        t = str(v).strip()
        if isinstance(v, float) and v.is_integer(): return int(v)
        return int(t) if t.isdigit() else t
    if kind == 'num': return fnum(v)
    if kind == 'ref':
        r = round(fnum(v), 4)            # auf 4 Nachkommastellen gekürzt
        if not 1.3 < r < 1.6: raise ValueError('Brechungsindex muss zwischen 1,3 und 1,6 liegen')
        return r
    if kind == 'int':
        n = int(fnum(v))
        if n < 0: raise ValueError('muss >= 0 sein')
        return n

def ask(label, kind, hint=''):
    while True:
        try:
            raw = input(f'  {label}{hint}: ').strip()
        except EOFError:
            raise SystemExit('\nAbbruch: Pflichtfeld "%s" ist nicht ausgefüllt (Blatt "Eingabe" ausfüllen und speichern).' % label)
        if not raw:
            print('     -> Pflichtfeld, darf nicht leer bleiben.'); continue
        try:
            return convert(raw, kind)
        except Exception as e:
            print('     -> ungültig (%s)' % (e if str(e) and 'strptime' not in str(e) and 'invalid' not in str(e) else 'Datum bitte als TT.MM.JJJJ'))

WHITE = PatternFill('solid', fgColor='FFFFFF')

def _rect(ws, r1, r2, c1, c2):
    """Bereich weiß füllen, innen keine Linien, außen mittelstarker Rahmen."""
    from openpyxl.styles import Border, Side
    med = Side(style='medium')
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            try:
                cell.fill = WHITE
            except Exception:
                pass
            cell.border = Border(left=med if c == c1 else None, right=med if c == c2 else None,
                                 top=med if r == r1 else None, bottom=med if r == r2 else None)

def frame_empty(ws, page, used):
    from openpyxl.utils import column_index_from_string as ci
    ends = {0: 'AI', 1: 'BQ'}
    for blk, (fcol, wcols) in enumerate(BLOCKS):
        n_fib = max(0, min(ROWS, len(page) - blk * ROWS))
        starts = [(fcol, None)] + [(wcols[w], w) for w in WAVELENGTHS]
        first, last = ci(fcol), ci(ends[blk])
        r_end = ROW0 + ROWS - 1
        for k, (col, wl) in enumerate(starts):
            c1 = ci(col)
            c2 = ci(starts[k + 1][0]) - 1 if k + 1 < len(starts) else last
            if wl is not None and wl not in used and n_fib:
                _rect(ws, ROW0, ROW0 + n_fib - 1, c1, c2)
        if n_fib < ROWS:                                   # leere Zeilen unten über die ganze Blockbreite
            _rect(ws, ROW0 + n_fib, r_end, first, last)
        if n_fib == 0:
            pass

CHECK_CELLS = [('D7', 'Bezeichnung der Maßnahme'), ('AP7', 'Auftrags-Nr.'), ('H11', 'ONKZ'), ('Q11', 'AsB'), ('Y11', 'Gf-Hk'),
               ('AR11', 'Gemessen vom (Gf-HVt)'), ('BK11', 'bis NVt V'), ('S15', 'Geräte-Typ'), ('AK15', 'Gerät Nr.'),
               ('BC15', 'Kalibriert bis'), ('BG19', 'Spleiße nS'), ('J30', 'Impulsbreite'), ('H51', 'Name'),
               ('Z51', 'Datum'), ('W54', 'Firma')]
REFC = {1310: 'Y30', 1383: 'AJ30', 1550: 'AU30', 1625: 'BF30'}

def add_check(ws, used):
    """Fehlende Pflichtfelder werden rot hinterlegt (Excel prüft bei jeder Änderung neu)."""
    cells = CHECK_CELLS + [(REFC[wl], f'Ref-Index {wl} nm') for wl in used]
    for c, _ in cells:
        ws.conditional_formatting.add(c, FormulaRule(formula=[f'LEN({c})=0'], fill=PatternFill('solid', bgColor='FF6666', fgColor='FF6666')))

LOGO_B64 = "iVBORw0KGgoAAAANSUhEUgAAAjsAAAKpCAYAAABaeO0TAAAKtGlDQ1BJQ0MgUHJvZmlsZQAAeJyVlwdQU+kWx8+9N52EAIFQpITeBOkEkF4DKL2KSkhCCIQQQwKKXVlcwbUgIoJlRVdFFFwLIGvFghXFhn1BFgX1uViw4eobYAhb5r0378zc+/3m3HP/55xv7jdzLgCNxZVKxagaQK5ELosNDWAlp6SyiM+BDDQgAgCFy8uX+kdHRwIAjK9/tfd3ABlZb9qNaP3z+X81db4gnweARANABj+flwuAHAZAPvOkMjkAdgAATAvl0hG+BQCasuSUVACsf4SFY/xlhDNGGac2GhMfGwiAMwMgUblcmRCA6gAArAKeUA5AHcnlIOGLJADUJQDgk5ubxwegngIAqwKeUApAHdFnZ/xJR/gXzQylJpcrVPJYL6NGChLlS8Xcef/ndvxvyxUrxnNYAgA1SxYWCwBMAOS3nLwIJUsypkeNs4g/Gj/KWYqwhHHm5QemjnO+OI4zznxuUIRSRzw9cpwzRSHKGJGcEz/OgvzguHGW5cUq82bKAv3HmSubqEGRk6D0Zwk4Sv2irPikcS4QJU5X1pYTFzERE6j0yxSxyl4EktCAibwhyn3Izf9T7yKO8l15VnyYch+4E/ULJP4TmvnJytr4gqDgiZgEZbxUHqDMJRVHK+MF4lClP78gTvmuXBY/ES+PVu5hNjc8epwhEkKBBWEQBLHAgiSIGWWQC+bKR5oJzJPOk4mEWXKWv1QqFrA4Ep79ZJaTg5MbwMj5Hfs83saOnkuEeWLCl7cTgP0eAFs34cuoAGguAdC5P+Ez2wpALwZoauMpZAVjPtzIDQ8UoIMm6IIhmIIV2IETuIEX+EEwhEMUxEMKzAIeZEEuyKAQFsBSKIEyWAsboBq2wQ7YA/vhIDTDMTgN5+EyXIfb8AC6oQ9ewCC8h2EEQYgIDWEguogRYo7YIk4IG/FBgpFIJBZJQdIRISJBFMgCZDlShpQj1ch2pA75GTmKnEYuIp3IPaQHGUDeIJ9RDKWimqgBaoFOQdmoPxqBxqMzUSE6By1Ci9HVaBVai+5Dm9DT6GX0NtqNvkCHMMBUMCZmjNlhbCwQi8JSsUxMhi3CSrFKrBZrwFqxduwm1o29xD7hCDgGjoWzw3nhwnAJOB5uDm4RbhWuGrcH14Q7i7uJ68EN4r7iaXh9vC3eE8/BJ+OF+EJ8Cb4Svwt/BH8Ofxvfh39PIBCYBEuCOyGMkELIJswnrCJsITQSThE6Cb2EISKRqEu0JXoTo4hcopxYQtxE3Ec8SbxB7CN+JKmQjEhOpBBSKklCWkaqJO0lnSDdID0jDZPVyOZkT3IUmU+eR15D3kluJV8j95GHKeoUS4o3JZ6STVlKqaI0UM5RHlLeqqiomKh4qMSoiFSWqFSpHFC5oNKj8omqQbWhBlLTqArqaupu6inqPepbGo1mQfOjpdLktNW0OtoZ2mPaR1WGqr0qR5Wvuli1RrVJ9YbqKzqZbk73p8+iF9Er6Yfo1+gv1chqFmqBaly1RWo1akfVutSG1BnqjupR6rnqq9T3ql9U79cgalhoBGvwNYo1dmic0ehlYAxTRiCDx1jO2Mk4x+jTJGhaanI0szXLNPdrdmgOamlouWglas3VqtE6rtXNxJgWTA5TzFzDPMi8w/ysbaDtry3QXqndoH1D+4POJB0/HYFOqU6jzm2dz7os3WDdHN11us26j/RwejZ6MXqFelv1zum9nKQ5yWsSb1LppIOT7uuj+jb6sfrz9XfoX9EfMjA0CDWQGmwyOGPw0pBp6GeYbVhheMJwwIhh5GMkMqowOmn0nKXF8meJWVWss6xBY33jMGOF8XbjDuNhE0uTBJNlJo0mj0wppmzTTNMK0zbTQTMjs2lmC8zqze6bk83Z5lnmG83bzT9YWFokWaywaLbot9Sx5FgWWdZbPrSiWflazbGqtbplTbBmW+dYb7G+boPauNpk2dTYXLNFbd1sRbZbbDsn4yd7TJZMrp3cZUe187crsKu367Fn2kfaL7Nvtn81xWxK6pR1U9qnfHVwdRA77HR44KjhGO64zLHV8Y2TjRPPqcbpljPNOcR5sXOL82sXWxeBy1aXu64M12muK1zbXP9wc3eTuTW4Dbibuae7b3bvYmuyo9mr2Bc88B4BHos9jnl88nTzlHse9Pzdy84rx2uvV/9Uy6mCqTun9nqbeHO9t3t3+7B80n1+9On2Nfbl+tb6PvEz9eP77fJ75m/tn+2/z/9VgEOALOBIwIdAz8CFgaeCsKDQoNKgjmCN4ITg6uDHISYhwpD6kMFQ19D5oafC8GERYevCujgGHB6njjMY7h6+MPxsBDUiLqI64kmkTaQssnUaOi182vppD6ebT5dMb46CKE7U+qhH0ZbRc6J/iSHERMfUxDyNdYxdENsex4ibHbc37n18QPya+AcJVgmKhLZEemJaYl3ih6SgpPKk7uQpyQuTL6fopYhSWlKJqYmpu1KHZgTP2DCjL801rSTtzkzLmXNnXpylN0s86/hs+mzu7EPp+PSk9L3pX7hR3FruUAYnY3PGIC+Qt5H3gu/Hr+APCLwF5YJnmd6Z5Zn9Qm/heuFAlm9WZdZLUaCoWvQ6Oyx7W/aHnKic3TnfxEnixlxSbnruUYmGJEdyNs8wb25ep9RWWiLtnuM5Z8OcQVmEbFc+kj8zv0WuKZfKryisFN8pegp8CmoKPhYmFh6aqz5XMvfKPJt5K+c9Kwop+mk+bj5vftsC4wVLF/Qs9F+4fRGyKGNR22LTxcWL+5aELtmzlLI0Z+nVZQ7Lype9W560vLXYoHhJce93od/Vl6iWyEq6Vnit2PY97nvR9x0rnVduWvm1lF96qcyhrLLsyyreqks/OP5Q9cO31ZmrO9a4rdm6lrBWsvbOOt91e8rVy4vKe9dPW99UwaoorXi3YfaGi5Uulds2UjYqNnZXRVa1bDLbtHbTl+qs6ts1ATWNm/U3r9z8YQt/y42tflsbthlsK9v2+UfRj3e3h25vqrWordxB2FGw4+nOxJ3tP7F/qtult6ts1x+7Jbu798TuOVvnXle3V3/vmnq0XlE/sC9t3/X9QftbGuwatjcyG8sOwAHFgec/p/9852DEwbZD7EMNh80Pbz7COFLahDTNaxpszmrubklp6TwafrSt1av1yC/2v+w+Znys5rjW8TUnKCeKT3w7WXRy6JT01MvTwtO9bbPbHpxJPnPrbMzZjnMR5y6cDzl/pt2//eQF7wvHLnpePHqJfan5stvlpiuuV45cdb16pMOto+ma+7WW6x7XWzundp644Xvj9M2gm+dvcW5dvj39duedhDt3u9K6uu/y7/bfE997fb/g/vCDJQ/xD0sfqT2qfKz/uPZX618bu926j/cE9Vx5EvfkQS+v98Vv+b996St+Snta+czoWV2/U/+xgZCB689nPO97IX0x/LLkX+r/2vzK6tXh3/1+vzKYPNj3Wvb625tVb3Xf7n7n8q5tKHro8fvc98MfSj/qftzzif2p/XPS52fDhV+IX6r+sP6j9WvE14ffcr99k3Jl3NFRAAMANDMT4M1uAFoKAOM6AGXG2Hw9asjYP8EowX/isRl81NwAdnQBxM8HiLwKsKkawCITgJ4GEE0HiPcC1NlZeY3PwqNz+4gZ5gIUagOaxrmrCPvHzDw20/+p7r+vMKLqAn9f/w3Mggv9/V+uRQAAJWxJREFUeF7t3QmUZXV94PH/fVvt1VVdXb0CDd3NIsi+g2yCiCi44b4nqLhviZlJjGMy42QxxuSMSVyymagxcXIct4gLKhhl0YCouAKCCEKz9V5d65tzCzVAQLqrX7137+99Puf0KWy63l1eyfv2/977/2d3nPaXzclLb0wAABFVIh4UAMAviB0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQquFPjrYHZUsZX31lPXnvxqpkn+d/9+NX/7eL/5d/rVyvz97/9+f//N9tZRVH/nvEts/fE3a/v4rd2cvKanh3zkz9Z61/yPufXNmLjV3TKXmxMx9X3dM//Lr3C/+90T+e//5+7/4c/P//v7/bmImpWbzEbcJ0YkdukMlS9UVQ6m6ZjhV1yxJ1b2WPOBrLf+9fUezrKe9/5eYvPxmn0Rdov6o5ann9PVZOw83D6KZm+5pzt66Oc3+dHOa/3rrljT7003zX2du3Zzm7twuiAivvf9lh0WUNaqpuu/SVNswlmrrx1Jtw7JU37Bs/p+r+y3N8n8P3SQfcawfvCKrH7ziYQ87HwmaufGe5swNd6WZ6+9OM9fflWZuyL/enWZ+cm9KM3PddMoISuxQSpWRvtQ4eq/UOGavVD98VaoftjrVDxzPUu2RLx0B/ym/VFs/ZEVWP+S/BlFzcibNfG9jc+pbP0vT37wtTX3jljR1zW2puW3SKaRUxA6Fl4/I1A9fnRrH7Z0ax++Teo7bJ9UOWJalrK1XBKDr5Jd160eszupHrE7phUffd/yzc2n6u3c0p678SZq86pY0ddUtafo7t8//PhSV2KFwKssHU8+Ja1PPSfumxklrU+OYvbOs148qFEK1kuqHrsrqh65KAxceP79L+UjP5FW3NKe+dlOa/NrNaerym9PcpolC7C7kfILQcdV9RlLPqevmf/Weus6oDZRMNtiTeh+7Iet97Ib79nyumY/2NCcvuzFNXnpjmvzKj9PsHVtLdlREInZou8r4QOo9Y0PqOXND6j1z//wGYtejIJJKluqHrcrqh61Kg68+ef5pr+nvbmxOfvH6tPOSH6XJL9+Q5jbvjHTEFJzYYfHVKqnn+H1S7xMOSr3nHJgaR67J8v8YAl0iy355E/Tga06ef8Jr8sqfNHd+5vtp58U/SFPX3Do/GgSLReywKOaHtR9/QOp78iGp74mPSpWl/eoGuE/+F6CT9816Tt43Lflf56TZn21pTnzyu2ni49elfPSnuXPGmaKlxA4tkw00Ut+THpX6n3VEPorjpmJgl1RXDWeDLzsh5b+aWyfTxCeua+7452vTzs/9cP7xd9hTYoc9k2Wp57R1aeDFx6T+px+a5SM6AAuVDfWk/ucdlfU/76g0d8+O5o6PfDNt//tvpKmv37LQlwSxw8Lkk/rlgTP4ypNSbf9lLlEBLZdf/s7/G5P/mv7mbc2tf/G1tOPDV88vgwG7w8gOuyWftXjwFSem/uccmeVT0QO0Qz654dL3X5BG3vHE5vYPfCNtf88Vafr7G9uxaQIQOzyifAbjvmccnoZefVJqnLDWKA7QMZWRvmzodaekodc+Ju285Prmtnd/NU186ntmcOZXEjs8rHyV8IGLTkiDF52YqiuHRA5QHFmWes/aP+s9a/808+N75qNn+99cZf4eHpLY4b/IFwQcesOpqf/5R2X52jgARVbbb2k28s7z0pK3nZ22/c1VzW1//pU0c9O9Rd5l2swnGb+UL9cw9ObTU9+5B1lkEyid/Emuodefkg29+uS046PXNre+49L7Jiyk64mdbpcPBZ97UBr+7cfmC2+6VAWUX60y/xBF/3OOzGdobm7535fMr89F9xI73SrLUt9TDknDv3vWfcs3AATUe86BWb5MzeRlNza3/P4X5tfmovuInW6TR875B6clv3d2qh++WuQAXaHn1HXZ+Bdelo/wNDe/9bPzi5HSPcROF8mfWljy9iekxnF7ixygK/Wcsl+2/EsXpZ1f+FFz829/xszMXULsdIH6EavTyB8/MfU+7gCRA5DSfY+tn7kh7fjot5qbf+fiNHP9Xc5LYGInsOqq4bTk7eekgRcdk6WKzgF4gCxL/c88POt7yqPTtnd/tbnlf34hzW2acJICqgQ8pq6Xz3icP0K+6gdvzgZecqzQAfgV5v+b+cZTs1U//K008NLjk78cxiN2guk5Y31ace0b08gfPTHL55wAYNdUxgeype+7IFtx+WtS46g1u/ZNlILYCaKytD8t/btnpeWXvDyrH7TcNSuABcof4lhx1WuzkT95UrLgcQxiJ4D8evPK634jDbz4GDMfA7RCtZKG3nRatvJbb5qfXZ5yEzslVhntS2P/+Jy07GMvyizUCdB6tfVj+aPq2ci7zk9ZX731G6AtxE5J5TOCrvz2m+YX6yzpIQCUQyWbX3Nr5TVvSI3j9ynHPvMAYqdk8uvHo3/x1DT+b7+eVdcsEToAbVI7cDxb8e+vyvIZ6PP1tygP71aJ5E8HrPiP16fBV57k3hyATqhV0vBbH5dHT6ptWNaJPWABxE4ZZFl+o1xafvlrPGkFUACN4/fJVl79+mzghUcXYG94JGKn4CrjA2n807+WRv7kSVk+8RUAxZDPZbb0A8/Olv7Ds1M2aF6zIhM7BZY/7rjym29MvU84yL05AAU18IKjsxVff22qH7qqoHuI2Cmi/LLVm0+fnyCwunpY6AAUXD6Z64orXpMNvOiYgu9pdxI7BVMZ7k3L/vWF88s9uNsfoDzyp2WX/v2zstH3PD1lPdbZLhKxUyC1A8fT8itfk/qe+mijOQAlNfjyE7LlX74oVVcPl/QI4hE7BdF77kFpxZWvnR8KLcguAbBAjRPWZiu+/jqTEBaE2CmAoTeemsY/8ZKssqRX6AAEkd9zufzLr8j6n3tkkCMqL7HTQVm9mkbfd0Eaeed5Wb7oHACxZL21NPbB52RL3nZ2yh8+oTN8wnZIPj/Dsk++JA2+9Hg//QCRZVka/h+Py5Z+4FnJfGmdIXY6oLpyKC2/9BWp9/EHCh2ALpHPx7Ps078+/9Qt7SV22qy2fiwt/+qrUuPINUIHoMv0nrV/Nv6li1Jl+WCXHXlniZ02ymfXXJ4vHrduTOgAdKnGUWuyFZe9MlX3HunSM9B+YqdNGsfslZZ/6aL8EpbQAehytQPHs+VfeeX8aD+LT+y0QeO4vdP451+WKmP9QgeAebW1o/mj6am2/zJnZJGJnUXWOHbvNP65l6XKSJ/QAeABqnstyfJR/9oGwbOYxM4iqh+xOo1/9qXJZIEAPJzqmiXZ8ktenqprR52kRSJ2Fkn94BVpeT6iM2pEB4BfrbrPyH3BYz2tRSF2FkFt3dh99+iMD7h0BcAuqa0fy+Y/O5YN7NKfZ9eJnRarrhpO459/6fyaKC1+aQCCqx+8Ihv/zIXzs+zTOmKnhSojfWn84gvNowPAgjWO2Stb9v9enLKe2oJfgwcSOy2SL/a27OMvTvXDVhnRAWCP9D52Q7b0H5+TUsVHSiuInVaoZGnsg89NPaeu81MJQEv0P+OwbORPz2vJa3U7sdMCI+88L/U9/VChA0BLDb3ulGzojae29DW7kdjZQ4OvOTkNvf4UoQPAohh5x5Oyvqc+elFeu1uInT3Qe+5BafRd5wsdABbPfbdKZPkaiyyM2Fmg+iEr0tg/PS9LVacQgMWV9ddT/oSWSQcXxif1AlTG+tOyT7wkVYZ7F/DdALD78mUl5h9J7/VI+u4SO7urVkljH3m+uXQAaLvGsXtno++9oO3bLTuxs5tG/uDc1HvW/u7TAaAjBl54dDb42sd0ZNtlJXZ2Q/8Fh6WhN50qdADoqJE/eVLWc/K+Hd2HMhE7u6h2wHga/ZtnZCnTOgB0VlavprF/fn6qLB/s7I6UhNjZBVlfPS37l+e7IRmAwshvWB77oCUldoXY2QX5dN31w1cb0gGgUHofd0A2/N8eW6h9KiKx8wj6nnZoGrzoRKEDQCEt+b2zs8YJawu5b0Uhdn6F6polaen7PeIHQIHlU6J86DkpG+op8E52lth5OFmWlv7dM1Nlab9RHQAKrbZuLBv9sycXeh87Sew8jMFXnjh/LbSTbw4A7KqBXzs26zv/kF39411F7DyE2rqxNPJHTxQ6AJTK6Hufnl+RKNU+t4PYebD88tVfPyNlA412nH8AaJnqyqFs5M/Ob9nrRSF2HmTgwuNSzxnrjeoAUEoDLzg66338gaXc98Uidu6numIov3y1WOcaANpi9K+elrL+elu2VQZi537yyQMro31GdQAotdp+S7Phtz6u1MfQSmLn53rP3D/1P/dIoQNACENvPDWrH7IixLHsKbGTUsoa1TTy7qfs6bkEgMLIFwsdffdTkwWsk9jJDb7+lFQ/aLlRHQBC6Tl9fdb/7CNCHdNCdP3ITnX1cFrylrOEDgAhjbzjiV0/nUrXx86SPzjXeiIAhFVdsyQb/u/dvTJ6V8dO49i908ALjjKqA0Bo+c3K1bWjoY/xV+nq2MkfNXfjFgDRZX31NPIHT4h+mA+ra2On72mHpp7H7GdUB4Cu0P/sI7LGcXt3xbE+WHfGTq3S1YULQBfKsjTyx0/qwgPv0kfPB3/9uFQ7YNyoDgBdpee0dVnvuQd11THnum5kJ79uaQptALrVyNufkFKlu/6+33WxM/jKk/K5dbrrXQaAn6sfsTrrv+CwrjofXRU72WBPGv6tM7rqDQaABxt+29kpVbsnAbrnSFNKQ686KVXGB4zqANDV6o9anvU/6/CuOQddEzvZQCMNvem0rnljAeBXGX7LWV1z707XxM7gy08wqgMAPzc/uvP0Q7vifHRF7GQ9NaM6APAgQ/maWVn8uzu6Inb6X3C0J7AA4EEaR67Jes8+IPx5iR87lSwN/4Z7dQDgoQz9ZvzPyPCx0/ekg1PtQLMlA8BD6T1z/6xx5JrQJyd87Ay94ZTQbyAA7KnB18f+rAwdO/XDV6ee09fHv/MKAPZAviJ6deXQHrxCsYWOnaFXn1Tssw8ABZA1qmngZScUYE8WR9jYqYz2pf7nHmVUBwB2weDLjk+pFjMLYh5VSmnghUenrL++C28vAFBdsyTrO+/gkCcibuwEHo4DgMWQrzYQUcjY6Tlp31Q/eIVLWACwG3ofd0BWXTu6G99RDiFjZ+Alx5Tj7ANAkVSyNPCieJ+h4WInv0+n75mHG9UBgAUYeNHR4dbLChc7+c1VleHeBby9AEBt3VjWc+LaUCciXOz0P/fIUG8QALRbtM/SULGTz63Te85BLmEBwB7ou+DQlKpxEiHOkaSU+p7y6PlZIAGAhauuGMp6z1i/8BcomFCx0//Mwwt2egGgnPqecVg5d/whhImd/BJWz5kbXMICgBbof+qhYZaPCBM7fecfkrK6S1gA0AqV8YGs55T9WvFSHRcndp766I6fTACIpP9ph4Y4nBCxkw00Uu/ZB7iEBQAt1PfkQ0JMMBgidnofd0DK+qxwDgCtVN17JGsctaaVL9kRIWKn7/yYS9IDQKflKxOUXfljp5Kl3nMPKvv7AACF1Ct2Oq9xzF7zkx91fk8AIJ7Gkauz6urhUh9Y6Ud2ep9gVAcAFk2Wpd5zDly0l2+H0sdOn9gBgEXVe065BxZKHTuVpf35ZSyXsABgEfWetX+pFwYtdez0nrmh1CcfAMqgMtqXNY7duwy7+pBKHTs9eWkCAItufnSnpEodO71nlvfEA0CZzF9NKanSxk517WiqrR9zvw4AtEHjhLVZWVcrKG3s9J6+vg1vLQCQy3prqXHCPqU8GaWNnZ5T15XyhANAWfWeVs6BhhLHzn5l/VkBgFIq60BDKWOnunIo1TYsc78OALRR4/h9sqxebeMWW6OUsdM4ed/WHD0AsMuy/nqqH7l6l/98UZQydnpOXFuU8wcAXaWMn8GljJ2G2AGAjmicUL4Bh9LFTn6tsHHkGvfrAEAHNI4v3+PnpYud+qErU1knNQKAsqvttzSrjA+U6jBKFzuNY8q7EBkARFC2z+LSxU796DURfk4AoLQaR+9Vqn0vXew0jhQ7ANBJjZI9fl6u2KlVUv3QVW5OBoAOqh9Rrrl2ShU79QPG5xciAwA6Z/4m5eHezu3AbipX7By2ajcPDwBouSxL9UevbPnLLpZyxU6JTiwARJZPBVMW5YqdQ1aU5bwCQGi1g8vzmVyu2HlUeU4sAERWFzutlzWqqbZ+zJNYAFAA9YOWF2Avdk1pRnZq68ZS/ug5ANB51TXDWTbY0/kd2QWlqYfa/st24XAAgLbIslTbMNaWTe0psQMALEh9QzkGIsoTO/llLACgMGrry/HZXKLYWVqYNxcASKm6Xzk+m0sTO9V9y3FCAaBb1MROa9X2GfHYOQAUSHWfkQLtzcMrxchOZaw/ZQONUpxQAOgWtb3LMRBRitip7lWOcgSAbpIPRFSW9hf+kMsRO2uGC38iAaAbVdcsKfxhlyN2VokdACii6qqhIu7WA5QjdlYW/0QCQDcqw2d0OWJnhdgBgCKqlOAzuhSxU1k+WMT3FwC6XnV8oPDnoByxs6z4d3oDQDeqLBM7LVGGx9oAoBvlc+EVXTlGdkrwDD8AdKPKqNhpicpIX0teBwBorcpo8T+jiz+yU8lSZajHulgAUECV4d4C7tUDFT525tfEqmgdACiibLiniLv1AIWPncpg8U8iAHSrymDxr74UPnasdg4ABVarpKxRLfAOphLETl+90CcQALpd1t8o9Cko/shOb63QJxAAul3RP6uLHzs9YgcACq3gn9WFj51UL/4uAkA3y+ru2dkjWa3YJxAAul1WK/bARLH3Llc1xw4AFFrBP6uLHzuZ2AGAQiv4Z3XxYwcAYA8UP3aazT04PABg0RX8s7r4sTMndgCg0GaL/Vld/Ngp9vkDgK7XNLIDANA5xR/ZAQDYA2IHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEFpt/DMXZml2rrgHWdVjAFBkK69+Q5bmitsStayvXuTzBwAUXNZf7JYwbAIAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKHVmtunUpqdC32QLFw21JNSli38BQDaYXYuzX+ewUOobXz8+5tTX73JyeEhrb71d1N19bDaAQpt8vKbmxtP+ctC7yOd4zIWABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhFYb/dPz0ty9E6EPkoWrjvVnC/9ugPaoH7IyjV98YXs2RunUGsft48MMgFKrjPZlvY8/sNTHwOJxGQsACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR3opCzr5NYBuoLYgQ7KKmKna3ivoWPEDkA7GMWDjhE70EHNuWYHt05bea+hY8QOdNLMbCe3Ths1p73X0CliBzqoOekDsFs0p7zX0CliBzqoOTHdwa3TTt5r6ByxAx3U3D7Vwa3TTs1tk+3cHHA/Ygc6aG7Lzg5unXZqbhE70CliBzpo7t6JDm6ddprb5L2GThE70EFz9+zo4NZpp7m7vdfQKWIHOmhu47YObp12mr3Tew2dInagg2bv2NrBrdNOs7d7r6FTxA50yNymiWZzh0fPu8XsbVu65VChcMQOdMjsLZs6tGU6obl1cj5wO7Ft6HZiBzpk5max021mb7632w4ZCkHsQIfM/vieDm2ZTpnxnkNHiB3okOnr7+rQlumUmevv7tSmoauJHeiQmR/e2aEt0ynT3nPoCLEDHTL9vY0d2jKdMvN97zl0gtiBDsifzJn9iRuUu830dXd02yFDIYgd6IDp79zeTE1PIXebfHmQ2Z9u9sZDm4kd6ICpb97Wga1SBN57aD+xAx0w9R8/7cBWKYLpq7330G5iBzpg6hs+8LrV1Ndv6dZDh44RO9BmzW2T+T07bd4qRTF55U+KsivQNcQOtNnkVbc00+xcm7dKUczduT3N/OguNylDG4kdaLOpf/9xm7dI0Uz6GYC2EjvQZjsvvbHNW6RoJi/zMwDtJHagjZqTM2nq8pvbuEWKaOeXbijibkFYYgfaaPKrNzWbE9Nt3CJFNHvzvWnmevftQLuIHWijyc//sI1bo8h2fs7PArSL2IE2mvjMD9q4NYps58V+FqBdxA60Sb4m0vS3ftamrVF0O794fWrunCn6bkIIYgfaZOLT30sW/+QXmtun0uQXrzffDrSB2IE2mfjkd9u0JcrCzwS0h9iBNmhunUyTl/yoDVuiTCY+cV1KcwZ3YLGJHWiDiY9f13R/Bg82e9uWfDZltQOLTOxAG2z/4NVt2Apl5GcDFp/YgUU2e8um5s4vuITFQ5v452vnb1YGFo/YgUW27a+vSlY55+HMbdmZdvzTNS5lwSISO7CI8rWwtr/vikXcAhFsfffXIhwGFJbYgUW048PXNGdv37qIWyCC6WtvSzu/8COjO7BIxA4slrlm2vrHX16sVyeYrX/4pWBHBMUhdmCR7Pjot5rT39+4SK9ONDsv+VGa/NpNRndgEYgdWAyzc2nL2z63GK9MYJt/97OBjw46R+zAItj+d183qsNum/zi9WnnZ39gdAdaTOxAi+VLQ2x+q1EdFmbTb37aVAXQYmIHWmzL2y9pzv5sS4tflW4x/e2fpW3vvcLoDrSQ2IEWmv7+xubWd13WwlekG21+y8VpduM2wQMtInagVZrNdO9F/5qaU7OtekW61Ny9E2nTGz/ZpUcPrSd2oEW2ve/K5uSlN7bo1eh2Oz50ddr5b983ugMtIHagBWZuure56Tc/1YJXgv90z8v+bz7KI3hgD4kd2FNzzXTPiz4y/xQWtNLsrZvTva/6WCtfErqS2IE9tOUPv9icvMzlKxbHjn+6Ju344NVGd2APZM2m/w/BQk1+9abmxtP/KqWZuYW+BDyibKgnrfzG61LtgPHsEf8w8F8Y2YEFmrtze/Pu53xI6LDo8kukdz3zg6k5Mb3o24KIxA4sxOxcuvu5H0qzt2xayHfDbpu+9rZ8agND8bAAYgcWYNNv/Vtz5xd+tIDvhIXb/g//kbb++VcED+wmsQO7afsHvtHc+s5Ld/O7oDU2/can0s7P/1DwwG4QO7AbJi+7sXnvy/91N74DWmxmLt39zA+m6e/eIXhgF4kd2EXT3/5Z866n/H1qTs7s4nfA4pjbNJHufMJf5/eMCR7YBWIHdkG+wOedZ79/fs0iKILZn2xKG896X5r92RbBA49A7MAjmP7O7c07z3hPmr196yP9UWirmR/emTae/h4jPPAITCoIv8LU5Tc37zzvb9Pc3TucJwqrunY0jV98YaoftNykg/AQxA48jImPfad59/M/nJo7TORG8VXG+tOyj7049Zyyn+CBBxE78GDNZtryh19qbn7LxSlf5BPKIuuppdG/eloaeMmxggfuR+zA/TS3TaZ7fu1fmjs++i3nhdIafPXJaeSd52VZo1raY4BWEjvwc/mj5fPzl3x/o3NC6TVOWJvGPvK8VFs7apSHrid2oNlM295zRXPTmz5poUVCqYz2pdH3XZD6LzhM8NDVxA5dbfb2rc17X/rRNPGp73X1eSC2gRcfk0b+/MlZZbg39oHCwxA7dK0dH7q6ee/rP5Hm7treteeA7lHdZyQtfe8FqfecA43y0HXEDl0nnw1502s/ni+m2HXHDv3PPDy/eTlV91oieugaYoeuMbtxW3PL738+bX/flak5Pds1xw0PlvXX09AbTk1Dbz7dpS26gtghvLm7dzS3vvPStPX/fHX+0XLgPpVlA2noTaeloVeflGWDPU4LYYkdwpr96ebm1nddlrblIzkiBx5WPvvy0GseMz8/T2Ws3+UtwhE7hDP1jZ82t/7ZV9LER69NzSmXq2BXZQONNPCCo9Pg6x5jnS1CETuE0JyYTjv+5drmtvdckaauuDnEMUHHZFnqPXNDGnzFianv/EOyVKt0bFegFcQOpTZ1za3N7X/79bTjw9ekuXusTA6tVl01nAZeeHS+3laqHTjuEhelJHYol9m5NHn5zc2JT3w3TXziujTzgzvLtf9QYvUjVucjPanv/INT46g1WT4CBGUgdii2ZjNNf/v25s4v35Amv3RDmrz0hjR370Sx9xm6QHXFUOo5fV3qOWND6j1jfaodYNSH4hI7FMrcPTuaU1fdkiavuDlNXfmTlP+zy1NQfHn8NI7fJzVO2Gf+a8+xe2fZkMfZKQaxQ0c0J2fSzA13N/PLUNPfuyNNX3Nbmrr61jTz43tSPpoDlFwlS/UDxlP9qDWpccTqVDtoeaofOJ5q68bc8EzbiR323Oxcmts21cznsmlum0pz9/s6d+f2NHvr5p//2pJmb8v/eUuavWNrSnOiBrpOrZKqK4dSdc2SVF09fN/X+V/DqTo2kLLBRsonOKzkX4fyrz1Z/kh8Hk+wUGKnZCY+fl3zngs/2tm9zkdeZubml1yYn8dmZq6z+wOEl9WrKdUr933NH4Xv8M3R45+5MDWO2UuBlUStJPvJz+VxYZVuoNvMr2eX/wUrTRfj0GdMWFomZooCAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCEJnYAgNDEDgAQmtgBAEITOwBAaGIHAAhN7AAAoYkdACA0sQMAhCZ2AIDQxA4AEJrYAQBCEzsAQGhiBwAITewAAKGJHQAgNLEDAIQmdgCA0MQOABCa2AEAQhM7AEBoYgcACE3sAAChiR0AIDSxAwCE9v8BjXGyQpDLcNcAAAAASUVORK5CYII="

def _logo_bytes():
    for d in (HERE, RES):
        for n in ('Logo.png', 'logo.png'):
            p = os.path.join(d, n)
            if os.path.exists(p):
                return open(p, 'rb').read()
    return base64.b64decode(LOGO_B64)          # eingebautes Logo, falls keine Logo.png daneben liegt

def tidy_table_borders(ws):
    """Einheitliche Linienstärken in der Messwerttabelle: außen/Trennung Faser-Nr. mittel, innen dünn."""
    from openpyxl.styles import Border, Side
    from openpyxl.utils import column_index_from_string as ci
    med, thin = Side(style='medium', color='000000'), Side(style='thin', color='000000')
    for starts, last in ((['B', 'H', 'O', 'V', 'AC'], 'AI'), (['AJ', 'AP', 'AW', 'BD', 'BK'], 'BQ')):
        idx = [ci(c) for c in starts] + [ci(last) + 1]
        for g in range(5):
            c1, c2 = idx[g], idx[g + 1] - 1
            for r in range(ROW0, ROW0 + ROWS):
                ws.cell(r, c1).alignment = Alignment(horizontal='center', vertical='center')
                for c in range(c1, c2 + 1):
                    ws.cell(r, c).border = Border(
                        left=(med if g <= 1 else thin) if c == c1 else None,
                        right=(med if g in (0, 4) else thin) if c == c2 else None,
                        top=med if r == ROW0 else thin,
                        bottom=med if r == ROW0 + ROWS - 1 else thin)

def add_logo(ws):
    ws['BH2'].value = None                      # statt des Schriftzeichens "TeleLogo" (!"§§§)

def inject_logo(path):
    """Logo oben rechts in jedes Blatt einbauen – ohne Pillow (direkt im xlsx-Archiv)."""
    import zipfile, shutil
    data = _logo_bytes()
    w, h = struct.unpack('>II', data[16:24])
    cy = 52 * 12700                              # 52 pt hoch, Seitenverhältnis bleibt
    cx = int(cy * w / h)
    wbx = {}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist(): wbx[n] = z.read(n)
    wbxml = wbx['xl/workbook.xml'].decode('utf-8')
    rels = wbx['xl/_rels/workbook.xml.rels'].decode('utf-8')
    rid2t = {}
    for m in re.finditer(r'<Relationship\b[^>]*>', rels):
        t = m.group(0)
        i = re.search(r'\bId="([^"]+)"', t); g = re.search(r'\bTarget="([^"]+)"', t)
        if i and g: rid2t[i.group(1)] = g.group(1)
    sheets = []
    for m in re.finditer(r'<sheet\b[^>]*>', wbxml):
        t = m.group(0)
        nm = re.search(r'\bname="([^"]+)"', t).group(1)
        rid = re.search(r'\br:id="([^"]+)"', t) or re.search(r'\bid="([^"]+)"', t)
        if nm.startswith('Blatt (') and rid:
            tgt = rid2t[rid.group(1)].lstrip('/')
            sheets.append(tgt if tgt.startswith('xl/') else 'xl/' + tgt)
    if not sheets: return
    pics = [('logo.png', data, 62, 1, 50800, cx, cy)]
    sigp = os.path.join(HERE, 'Unterschrift.png')
    if os.path.exists(sigp):
        sd = open(sigp, 'rb').read()
        sw, sh = struct.unpack('>II', sd[16:24])
        scy = 22 * 12700
        pics.append(('signature.png', sd, 44, 50, 19050, int(scy * sw / sh), scy))
    for n_, d_, *_r in pics: wbx['xl/media/' + n_] = d_
    ct = wbx['[Content_Types].xml'].decode('utf-8')
    if 'Extension="png"' not in ct:
        ct = ct.replace('<Override', '<Default Extension="png" ContentType="image/png"/><Override', 1)
    DNS = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    for k, sp in enumerate(sheets, 1):
        dname = f'xl/drawings/logoDrawing{k}.xml'
        anchors, relx = '', ''
        for j, (n_, d_, col_, row_, roff_, pcx, pcy) in enumerate(pics, 1):
            anchors += (f'<xdr:oneCellAnchor><xdr:from><xdr:col>{col_}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row_}</xdr:row><xdr:rowOff>{roff_}</xdr:rowOff></xdr:from>'
                        f'<xdr:ext cx="{pcx}" cy="{pcy}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{k * 10 + j}" name="{n_}"/><xdr:cNvPicPr/></xdr:nvPicPr>'
                        f'<xdr:blipFill><a:blip r:embed="rId{j}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
                        f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{pcx}" cy="{pcy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
                        f'</xdr:pic><xdr:clientData/></xdr:oneCellAnchor>')
            relx += f'<Relationship Id="rId{j}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{n_}"/>'
        wbx[dname] = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr {DNS}>{anchors}</xdr:wsDr>').encode('utf-8')
        wbx[f'xl/drawings/_rels/logoDrawing{k}.xml.rels'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + relx + '</Relationships>').encode('utf-8')
        ct = ct.replace('</Types>', f'<Override PartName="/{dname}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
        rp = os.path.dirname(sp) + '/_rels/' + os.path.basename(sp) + '.rels'
        newrel = f'<Relationship Id="rIdLogo1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="/{dname}"/>'
        if rp in wbx:
            wbx[rp] = wbx[rp].decode('utf-8').replace('</Relationships>', newrel + '</Relationships>').encode('utf-8')
        else:
            wbx[rp] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + newrel + '</Relationships>').encode('utf-8')
        sx = wbx[sp].decode('utf-8')
        tag = '<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdLogo1"/>'
        for anchor in ('<legacyDrawing', '<tableParts', '<extLst', '</worksheet>'):
            if anchor in sx:
                sx = sx.replace(anchor, tag + anchor, 1); break
        wbx[sp] = sx.encode('utf-8')
    wbx['[Content_Types].xml'] = ct.encode('utf-8')
    tmp = path + '.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', wbx.pop('[Content_Types].xml'))
        for n, d in wbx.items(): z.writestr(n, d)
    shutil.move(tmp, path)

def collect_inputs(vals, used):
    """Eingaben übernehmen. Fehlendes wird NICHT abgefragt, sondern in Excel rot markiert und dort geprüft."""
    out, missing = {}, []
    for label, cells, kind in FIELDS:
        if kind == 'ref':
            wl = int(label.split()[1])
            if wl not in used: continue
        v = vals.get(label)
        if not empty(v):
            try:
                out[label] = convert(v, kind); continue
            except Exception:
                print(f'  Feld "{label}" in der Vorlage ist ungültig: {v!r}')
        missing.append(label)
    if missing:
        print('\nHinweis: Folgende Angaben fehlen noch und werden in der Excel-Datei ROT markiert (dort ausfüllen):')
        for l in missing: print(f'   - {l}')
    return out

def read_input(wb):
    ws = wb['Eingabe']
    vals = {}
    for r in range(1, ws.max_row + 1):
        k = ws.cell(r, 2).value
        if k: vals[str(k).strip()] = ws.cell(r, 3).value
    return vals

def build(meas, vals, outfile, read_errors, tol, spl_default):
    fibers, pages, warns, used = analyse(meas, tol)
    vals = dict(vals)
    # --- automatisch aus den Messdateien (Kalibrierdatum bewusst NICHT: bleibt manuell)
    def common(attr):
        c = collections.Counter(getattr(x, attr) for x in meas if getattr(x, attr))
        if len(c) > 1:
            warns.append((None, f'Messdateien enthalten verschiedene {attr}-Werte: {dict(c)} – häufigster Wert verwendet'))
        return c.most_common(1)[0][0] if c else None
    mod, ser = common('model'), common('serial')
    if mod: vals['OTDR Geräte-Typ'] = mod
    if ser: vals['Gerät Nr.'] = ser
    ps = sorted({x.pulse for x in meas if x.pulse})
    if ps:
        vals['Impulsbreite (ns)'] = ps[-1] if len(ps) == 1 else ps[-1]
        if len(ps) > 1:
            warns.append((None, f'Verschiedene Impulsbreiten in den Messdateien: {ps} ns – größte eingetragen'))
    ds = sorted({x.date for x in meas if x.date}, key=lambda t: datetime.datetime.strptime(t, '%d.%m.%Y'))
    if ds:
        vals['Datum der Messung'] = ds[-1]
        if len(ds) > 1:
            warns.append((None, f'Messungen an mehreren Tagen ({", ".join(ds)}) – letztes Datum {ds[-1]} eingetragen'))
    for wl in used:
        iors = [x.ior for f in fibers.values() for x in f['wl'].values() if x.wl == wl and x.ior]
        if iors:
            if max(iors) - min(iors) > 0.0005:
                warns.append((None, f'Brechungsindex bei {wl} nm schwankt zwischen {min(iors):.6f} und {max(iors):.6f} – Mittelwert verwendet'))
            vals[REF_LABEL[wl]] = round(statistics.mean(iors), 4)
    vals = collect_inputs(vals, used)
    if ser: vals['Gerät Nr.'] = str(ser)          # als Text, damit führende Nullen erhalten bleiben

    wb = openpyxl.load_workbook(VORLAGE)
    tmpl = wb['Blattvorlage']
    coeff = {wl: float(tmpl[COEFF_CELL[wl]].value) for wl in WAVELENGTHS}   # Faser-Dämpfungskoeffizienten aus der Vorlage
    n_pages = len(pages)
    badfib = {}
    for nr, t in warns:
        if nr is not None: badfib.setdefault(nr, []).append(t)

    # Spleißanzahl je Blatt (Pflicht)
    page_info = []
    print()
    for i, page in enumerate(pages, 1):
        length = round(fibers[page[0]]['len'])
        ns = convert(spl_default, 'int') if not empty(spl_default) else None
        alpha_s = 0.2 if length <= 5000 else 0.1
        soll = {wl: round(coeff[wl] * length / 1000.0 + ns * alpha_s, 3) for wl in used} if ns is not None else {}
        page_info.append({'len': length, 'ns': ns, 'alpha_s': alpha_s, 'soll': soll})

    loc = {}
    over = []                                   # Messwerte über Sollwert
    for i, page in enumerate(pages, 1):
        pi = page_info[i - 1]
        ws = wb.copy_worksheet(tmpl)
        ws.title = f'Blatt ({i})'
        ws.print_area = 'B2:BQ56'
        ws.page_setup.orientation = 'portrait'
        ws.sheet_properties.pageSetUpPr = tmpl.sheet_properties.pageSetUpPr
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 1
        # Kopf-/Fußfelder als feste Werte (keine Formeln -> auch in der Mac-Vorschau sichtbar)
        for label, cells, kind in FIELDS:
            if label not in vals: 
                for c in cells: ws[c].value = None
                continue
            for c in cells:
                ws[c].value = vals[label]
                if kind == 'date': ws[c].number_format = 'DD.MM.YYYY'
                elif kind == 'ref': ws[c].number_format = '0.0000'
                elif kind == 'num': ws[c].number_format = '0'
        if i > 1:                                 # Kalibriert bis: nur auf Blatt 1 eingeben, übrige Blätter übernehmen es
            ws['BC15'] = '=IF(\'Blatt (1)\'!BC15="","",\'Blatt (1)\'!BC15)'
            ws['BC15'].number_format = 'DD.MM.YYYY'
        for wl in WAVELENGTHS:                    # nicht gemessene Ref-Index-Felder leer lassen
            if wl not in used: ws[{1310:'Y30',1383:'AJ30',1550:'AU30',1625:'BF30'}[wl]].value = None
        ws['AS51'].value = None                  # Unterschrift bleibt leer (oder Unterschrift.png wird eingesetzt)
        ws['BI7'] = i
        ws['BN7'] = n_pages
        ws['AR19'] = pi['len']; ws['AR19'].number_format = '0'
        ws['BG19'] = pi['ns']; ws['BG19'].number_format = '0'
        for wl in WAVELENGTHS:
            ws[COEFF_CELL[wl]].number_format = '0.00'
        for wl in WAVELENGTHS:                    # Sollwert für alle vier Wellenlängen (Formel in Excel)
            c = ws[SOLL_CELL[wl]]
            c.value = (f'=IF(ISNUMBER($BG$19),ROUND({COEFF_CELL[wl]}*$AR$19/1000+$BG$19*IF($AR$19<=5000,0.2,0.1),3),"")')
            c.number_format = '0.000'
        for idx, nr in enumerate(page):
            blk, row = divmod(idx, ROWS)
            fcol, wcols = BLOCKS[blk]
            r = ROW0 + row
            ws[f'{fcol}{r}'] = nr
            ws[f'{fcol}{r}'].alignment = Alignment(horizontal='center')
            loc[nr] = i
            for wl, m in fibers[nr]['wl'].items():
                if wl in wcols:
                    c = ws[f'{wcols[wl]}{r}']
                    c.value = round(m.loss, 3); c.number_format = '0.000'
                    if wl in pi['soll']:
                        ok = round(m.loss, 3) <= pi['soll'][wl]
                        c.fill = GREEN if ok else BADV
                        if not ok: over.append((nr, wl, round(m.loss, 3), pi['soll'][wl], i))
            if nr in badfib:
                ws[f'{fcol}{r}'].fill = RED
                txt = ' | '.join(t for t in badfib[nr] if t)
                if txt: ws[f'{fcol}{r}'].comment = Comment(txt, 'Messprotokoll-Tool')
        ws.sheet_view.showGridLines = False            # wie im Original: keine Hintergrund-Kästchen
        add_check(ws, used)
        tidy_table_borders(ws)
        add_logo(ws)
        # Bedingte Formatierung: färbt auch nach manuellem Ändern von Messwert/Spleißen neu
        for wl in used:
            sc = re.match(r'([A-Z]+)(\d+)', SOLL_CELL[wl]); sref = f'${sc.group(1)}${sc.group(2)}'
            for _, wcols in BLOCKS:
                c = wcols[wl]
                rng = f'{c}{ROW0}:{c}{ROW0 + ROWS - 1}'
                ws.conditional_formatting.add(rng, FormulaRule(
                    formula=[f'AND(ISNUMBER({c}{ROW0}),ISNUMBER({sref}),{c}{ROW0}<={sref})'], fill=GREEN, stopIfTrue=True))
                ws.conditional_formatting.add(rng, FormulaRule(
                    formula=[f'AND(ISNUMBER({c}{ROW0}),ISNUMBER({sref}),{c}{ROW0}>{sref})'], fill=BADV, stopIfTrue=True))
    del wb['Blattvorlage']
    del wb['Eingabe']                           # alle Werte stehen fest auf den Blättern

    # ---------------- Prüfbericht
    pr = wb.create_sheet('Prüfbericht')
    for col, w in zip('ABCDEFGHI', (30, 10, 8, 8, 20, 18, 16, 14, 16)):
        pr.column_dimensions[col].width = w
    pr['A1'] = 'Prüfbericht'; pr['A1'].font = Font(bold=True, size=14)
    all_warn = [t for _, t in warns if t] + [f'Datei {n}: {e}' for n, e in read_errors]
    for nr, wl, v, so, bl in over:
        all_warn.append(f'Faser {nr} @ {wl} nm (Blatt {bl}): Abschnittsverlust {v:.3f} dB ÜBER Sollwert {so:.3f} dB')
    r = 3
    pr[f'A{r}'] = 'WARNUNGEN' if all_warn else 'Keine Warnungen – Paare plausibel, alle Messwerte innerhalb Sollwert.'
    pr[f'A{r}'].font = Font(bold=True, color='C00000' if all_warn else '007A33')
    for t in all_warn:
        r += 1; pr[f'A{r}'] = '⚠ ' + t; pr[f'A{r}'].fill = ORANGE
    r += 2
    pr[f'A{r}'] = 'Blattaufteilung'; pr[f'A{r}'].font = Font(bold=True)
    for j, h in enumerate(('Blatt', 'Länge m', 'nS', 'αS dB', 'Fasern')):
        pr.cell(r + 1, j + 1, h).font = Font(bold=True)
    r += 1
    for i, page in enumerate(pages, 1):
        r += 1; pi = page_info[i - 1]
        for j, v in enumerate((f'Blatt ({i})', pi['len'], pi['ns'], pi['alpha_s'], ', '.join(map(str, page)))):
            pr.cell(r, j + 1, v)
    r += 2
    pr[f'A{r}'] = 'Gelesene Messungen'; pr[f'A{r}'].font = Font(bold=True)
    r += 1
    for j, h in enumerate(('Datei', 'Faser', 'λ nm', 'Blatt', 'Abschnittsverlust dB', 'Abschnittslänge km', 'Brechungsindex', 'Sollwert dB', 'Ergebnis')):
        pr.cell(r, j + 1, h).font = Font(bold=True)
    used_meas = [x for f in fibers.values() for x in f['wl'].values()]
    for m in sorted(used_meas, key=lambda m: (m.fiber, m.wl)):
        r += 1
        bl = loc.get(m.fiber); so = page_info[bl - 1]['soll'].get(m.wl) if bl else None   # None, solange nS fehlt
        vals_row = [m.src, m.fiber, m.wl, bl, round(m.loss, 3), round(m.length_m / 1000.0, 4),
                    round(m.ior, 4) if m.ior else None, so, None]
        for j, v in enumerate(vals_row):
            pr.cell(r, j + 1, v)
        pr.cell(r, 5).number_format = '0.000'; pr.cell(r, 6).number_format = '0.0000'
        pr.cell(r, 7).number_format = '0.0000'; pr.cell(r, 8).number_format = '0.000'
        if so is not None:
            ok = round(m.loss, 3) <= so
            pr.cell(r, 9, 'OK' if ok else 'ÜBER SOLLWERT')
            for cc in (5, 9): pr.cell(r, cc).fill = GREEN if ok else BADV
    pr.page_setup.orientation = 'landscape'; pr.page_setup.fitToWidth = 1; pr.page_setup.fitToHeight = 0
    pr.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    wb.calculation.fullCalcOnLoad = True
    if 'Erläuterungen' in wb.sheetnames: del wb['Erläuterungen']
    del wb['Prüfbericht']                                         # kein Prüfbericht-Blatt: Warnungen stehen in der Konsole, Prüfung per Rot/Grün im Blatt
    wb.active = 0
    wb.save(outfile)
    inject_logo(outfile)
    return all_warn, pages, fibers


def main():
    os.makedirs(DATEN, exist_ok=True); os.makedirs(ERGEBNIS, exist_ok=True)
    files = sys.argv[1:] or sorted(
        p for p in glob.glob(os.path.join(DATEN, '*'))
        if os.path.splitext(p)[1].lower() in ('.trc', '.sor', '.pdf', '.csv', '.xlsx') and not os.path.basename(p).startswith('~$'))
    if not files:
        print('Keine Dateien gefunden. Bitte TRC-/PDF-Dateien in den Ordner "Messdaten" legen.'); return 1
    if not os.path.exists(VORLAGE):
        print('Vorlage_Messprotokoll.xlsx fehlt neben dem Programm.'); return 1
    meas, errs = [], []
    for p in files:
        try:
            got = read_file(p)
            for m in got:
                if m.fiber is None or m.wl is None:
                    raise ValueError(f'Faser-Nr. oder Wellenlänge nicht erkannt (Faser={m.fiber}, λ={m.wl})')
            meas += got
            print(f'  gelesen: {os.path.basename(p)}')
        except Exception as e:
            errs.append((os.path.basename(p), str(e)))
            print(f'  FEHLER:  {os.path.basename(p)}: {e}')
            if os.environ.get('MP_DEBUG'): traceback.print_exc()
    if not meas:
        print('Keine Messung konnte gelesen werden.'); return 1
    vals = read_input(openpyxl.load_workbook(VORLAGE))
    tol = float(vals.get('Längentoleranz (m)') or 10)
    spl = vals.get('Spleiße je Blatt (Standardwert)')
    nm = vals.get('Bezeichnung der Maßnahme')
    name = re.sub(r'[^\w\-]+', '_', str(nm)).strip('_') if not empty(nm) else datetime.datetime.now().strftime('%Y-%m-%d_%H%M')
    out = os.path.join(ERGEBNIS, f'Messprotokoll_{name}.xlsx')
    warns, pages, fibers = build(meas, vals, out, errs, tol, spl)
    print(f'\n{sum(len(f["wl"]) for f in fibers.values())} Messungen, {len(fibers)} Fasern, {len(pages)} Blatt/Blätter -> {out}')
    if warns:
        print('\n*** WARNUNGEN ***')
        for w in warns: print('  ! ' + w)
    else:
        print('Keine Warnungen.')
    return 0


if __name__ == '__main__':
    code = main()
    if os.name == 'nt' and not os.environ.get('MP_NOPAUSE'):
        input('\nEnter zum Beenden ...')
    sys.exit(code)
