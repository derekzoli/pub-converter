"""Legge un .pub senza Publisher, per quando Publisher non e' (piu') installato.

Restituisce la stessa struttura di pub2sla.leggi_pub. Il .pub e' un file composto OLE:
    Contents                 pagine, dimensioni, tavolozza, collegamenti fra le caselle
    Escher/EscherStm         forme: posizione, colori, bordi, scontorni
    Escher/EscherDelayStm    immagini originali
    Quill/QuillSub/CONTENTS  testo e formattazione

A differenza di Publisher non si conosce la posizione delle righe: gli a capo li decide il
programma che apre il documento.
"""
import io
import math
import re
import struct
from pathlib import Path

import pythoncom
import win32timezone  # noqa: F401 - serve a leggere le date: cosi' entra anche nell'eseguibile
from PIL import Image, ImageDraw, ImageFont
from win32com import storagecon

from pub2idml import motivo_tratto
from raccogli_font import file_della_famiglia

EMU = 12700
CORPO_BASE = 10
RIGA_SINGOLA = 96 * EMU  # interlinea "1"
ELENCO_PUNTATO = 23
PASSO_TAB = 359410
AUTOMATICO = 0xFFFFFFFE
# blocchi (numero, tipo, valore): lunghezza del valore per tipo; gli altri dichiarano la propria
FISSI = {0x78: 0, 0x05: 0, 0x08: 0, 0x0A: 0, 0x00: 0, 0x10: 2, 0x12: 2, 0x18: 2, 0x1A: 2, 0x07: 2,
         0x20: 4, 0x22: 4, 0x58: 4, 0x68: 4, 0x70: 4, 0xB8: 4, 0x28: 8, 0x38: 16, 0x48: 24}
PEZZO_DOCUMENTO, PEZZO_PAGINA, PEZZO_TAVOLOZZA, PEZZO_TABELLA = 0x44, 0x43, 0x5C, 0x10
RETTANGOLO, ARROTONDATO, OVALE, LINEA, FOTO, CONNETTORE, WORDART, CASELLA = 1, 2, 3, 20, 75, 32, range(136, 176), 202
DASH_MSO = {1: 2, 2: 3, 3: 5, 4: 6, 5: 3, 6: 4, 7: 7, 8: 5, 9: 8, 10: 9}  # tratteggi del file -> stili di Publisher
DASH_SLA = {2: 3, 3: 3, 4: 2, 5: 4, 6: 5, 7: 2, 8: 4, 9: 5}
FORMATI = {0xF01A: "emf", 0xF01B: "wmf", 0xF01C: "pict", 0xF01D: "jpg", 0xF01E: "png", 0xF01F: "dib",
           0xF029: "tiff", 0xF02A: "jpg"}
DUE_IMPRONTE = {0x3D5, 0x217, 0x543, 0x46B, 0x6E3, 0x6E1, 0x7A9, 0x6E5}
PIXEL_MASSIMI = 40_000_000
CORPO_MISURA = 400
ITALIANO = 1040
ZONA_SILLABAZIONE = 18
SIMBOLO = 20
STRISCIA_MINIMA = 40  # piu' stretto di cosi' Publisher non mette testo accanto a un ostacolo


class NonLeggibile(Exception):
    """Il file non ha la struttura attesa: di solito e' di un Publisher molto vecchio."""


def u16(b, i):
    return struct.unpack_from("<H", b, i)[0]


def u32(b, i):
    return struct.unpack_from("<I", b, i)[0]


def fisso(v) -> float:
    """Numero 16.16 con segno."""
    return (v - (1 << 32) if v & 0x80000000 else v) / 65536


def segno(v) -> int:
    return v - (1 << 32) if v & 0x80000000 else v


def flussi(st, pref=""):
    out, modo = {}, storagecon.STGM_READ | storagecon.STGM_SHARE_EXCLUSIVE
    for e in st.EnumElements():
        if e[1] == storagecon.STGTY_STREAM:
            s = st.OpenStream(e[0], None, modo, 0)
            n = s.Stat()[2]
            out[pref + e[0]] = s.Read(n) if n else b""
        else:
            out.update(flussi(st.OpenStorage(e[0], None, modo, None, 0), pref + e[0] + "/"))
    return out


def blocchi(b, i, fine) -> list:
    out = []
    while i + 2 <= fine:
        num, tipo = b[i], b[i + 1]
        i += 2
        if tipo in FISSI:
            n = FISSI[tipo]
            if i + n > fine:
                break
            out.append((num, tipo, int.from_bytes(b[i:i + n], "little") if n in (2, 4) else b[i:i + n]))
            i += n
        elif tipo & 0x80 and i + 4 <= fine and 4 <= u32(b, i) <= fine - i:
            out.append((num, tipo, (i + 4, i + u32(b, i))))
            i += u32(b, i)
        else:
            break
    return out


def campi(b, i, fine) -> dict:
    return {num: v for num, _, v in blocchi(b, i, fine)}


def dimensioni(b, v):
    d = campi(b, *v)
    return d.get(1, 0) / EMU, d.get(2, 0) / EMU


# ---------------------------------------------------------------- testo

class Testo:
    """Il flusso Quill: testo, font, colori e formattazione."""

    def __init__(self, q, tavolozza):
        self.q, self.tavolozza, self.pezzi = q, tavolozza, {}
        prossimo, visti = 0x18, set()
        while prossimo and prossimo + 8 <= len(q) and prossimo not in visti:
            visti.add(prossimo)
            for k in range(u16(q, prossimo + 2)):
                o = prossimo + 8 + 24 * k
                if o + 24 <= len(q):
                    nome = q[o + 2:o + 6].decode("latin1").strip()
                    self.pezzi.setdefault(nome, []).append((u16(q, o + 6), u32(q, o + 16), u32(q, o + 20)))
            prossimo = u32(q, prossimo + 4)
        sgp = self.dati("SGP")
        self.passo_tab = (campi(sgp, 4, len(sgp)).get(0) or PASSO_TAB) / EMU
        self.tab_ignorate = False
        self.font = self.elenco_font()
        self.colori = self.elenco_colori()
        self.caratteri = self.formattazione("FDPC")
        self.paragrafi = self.formattazione("FDPP")
        self.stili = self.elenco_stili()
        self.storie = self.elenco_storie()

    def dati(self, nome, numero=0):
        for k, o, n in self.pezzi.get(nome, []):
            if k == numero:
                return self.q[o:o + n]
        return b""

    def elenco_font(self) -> list:
        b, out = self.dati("FONT"), []
        if len(b) < 20:
            return ["Arial"]
        for k in range(u32(b, 4)):
            o = 20 + u32(b, 20 + 4 * k)
            out.append(b[o + 2:o + 2 + 2 * u16(b, o)].decode("utf-16le", "replace"))
        return out

    def elenco_colori(self) -> list:
        b, out = self.dati("PL"), []
        if len(b) < 12:
            return out
        i = 12
        for _ in range(u32(b, 0)):
            if i + 4 > len(b) or not 4 <= u32(b, i) <= len(b) - i:
                break
            out.append(campi(b, i + 4, i + u32(b, i)).get(1, 0))
            i += u32(b, i)
        return out

    def formattazione(self, nome) -> list:
        """[(fine nel flusso, campi)] in ordine di testo."""
        q, out = self.q, []
        for _, o, _ in self.pezzi.get(nome, []):
            n = u16(q, o)
            for k in range(n):
                fine, s = u32(q, o + 8 + 4 * k), u16(q, o + 8 + 4 * n + 2 * k)
                out.append((fine, campi(q, o + s + 4, o + s + u32(q, o + s)) if s else {}))
        out.sort(key=lambda x: x[0])
        return out

    def elenco_stili(self) -> list:
        """[(campi carattere, campi paragrafo)]: nel file si alternano."""
        b, singoli = self.dati("STSH", 1), []
        if len(b) < 20:
            return []
        for k in range(u32(b, 4)):
            o = 20 + u32(b, 20 + 4 * k)
            if o + 6 <= len(b) and 4 <= u32(b, o + 2) <= len(b) - o - 2:
                singoli.append(campi(b, o + 6, o + 2 + u32(b, o + 2)))
            else:
                singoli.append({})
        return list(zip(singoli[::2], singoli[1::2]))

    def elenco_storie(self) -> dict:
        """id del testo -> (inizio, fine) nel flusso."""
        testi, ids, lung = self.pezzi.get("TEXT", []), self.dati("SYID"), self.dati("STRS")
        if not testi or len(ids) < 8:
            return {}
        _, inizio, tutto = testi[0]
        n = u32(ids, 4)
        chiavi = struct.unpack_from(f"<{n}I", ids, 8)
        if len(lung) >= 12 + 4 * n:
            misure = struct.unpack_from(f"<{n}I", lung, 12)
        else:  # un testo solo: le lunghezze non vengono scritte
            misure = (tutto // 2,) * min(n, 1)
        out, i = {}, inizio
        for k, m in zip(chiavi, misure):
            out[k] = (i, i + 2 * m)
            i += 2 * m
        return out

    def rgb(self, v) -> str:
        if v >> 24 == 0x08:
            k = v & 0xFFFFFF
            v = self.tavolozza[k] if k < len(self.tavolozza) else 0
        elif v >> 24:
            v = 0
        return f"{v & 255:02x}{(v >> 8) & 255:02x}{(v >> 16) & 255:02x}"

    def carattere(self, d, stile) -> dict:
        v = {**stile, **d}
        nome = None
        if isinstance(v.get(0x24), tuple):
            # un font per ogni gruppo di scritture: il primo presente e' quello latino
            voce = next(iter(campi(self.q if 0x24 in d else self.dati("STSH", 1), *v[0x24]).values()), None)
            if isinstance(voce, tuple):
                k = campi(self.q if 0x24 in d else self.dati("STSH", 1), *voce).get(0, 0)
                nome = self.font[k] if k < len(self.font) else None
        tinta = "000000"
        if isinstance(v.get(0x44), tuple):
            k = campi(self.q if 0x44 in d else self.dati("STSH", 1), *v[0x44]).get(0, AUTOMATICO)
            if k < len(self.colori):
                tinta = self.rgb(self.colori[k])
        return {"font": nome or (self.font[0] if self.font else "Arial"), "size": round(v.get(0x0C, CORPO_BASE * EMU) / EMU, 2),
                "b": 0x02 in v, "i": 0x03 in v, "u": bool(v.get(0x1E, 0)) if isinstance(v.get(0x1E, 0), int) else False,
                "color": tinta, "scala": 100, "lingua": v.get(0x12, 0)}

    def paragrafi_storia(self, id_testo) -> list:
        a, z = self.storie[id_testo]
        out, i = [], a
        while i < z:
            fine, dp = next(((f, d) for f, d in self.paragrafi if f > i), (z, {}))
            j = i
            while j < z and self.q[j:j + 2] != b"\r\x00":
                j += 2
            fine = min(j + 2, z)
            out.append(self.paragrafo(i, fine, dp))
            i = fine
        # come Publisher: gli a capo in fondo alla casella non sono paragrafi
        while len(out) > 1 and not any(r["t"].strip() for r in out[-1]["runs"]):
            out.pop()
        return out

    def paragrafo(self, a, z, d) -> dict:
        k = d.get(0x19, 0)
        car, par = self.stili[k] if isinstance(k, int) and k < len(self.stili) else ({}, {})
        runs, i, corpo_fine = [], a, None
        while i < z:
            fine, dc = next(((f, x) for f, x in self.caratteri if f > i), (z, {}))
            fine = min(fine, z)
            r = self.carattere(dc, car)
            corpo_fine = r["size"]
            r["t"] = self.q[i:fine].decode("utf-16le", "replace")
            if runs and all(runs[-1][c] == r[c] for c in ("font", "size", "b", "i", "u", "color")):
                runs[-1]["t"] += r["t"]
            else:
                runs.append(r)
            i = fine
        # un a capo forzato chiude la riga prima: con il font di quella dopo ne cambierebbe l'altezza
        for prec, r in zip(runs, runs[1:]):
            while r["t"][:1] in ("\n", "\x0b") and prec["t"].strip():
                prec["t"], r["t"] = prec["t"] + r["t"][0], r["t"][1:]
        runs = [r for r in runs if r["t"]]
        # il segno di paragrafo puo' avere un corpo diverso: non deve cambiare la riga
        if len(runs) > 1 and not runs[-1]["t"].strip("\r"):
            runs[-2]["t"] += runs.pop()["t"]
        v = {**par, **d}
        size = max((r["size"] for r in runs if r["t"].strip()), default=corpo_fine or CORPO_BASE)
        spazio = v.get(0x34, 0)
        regola, valore = 5, 1.0
        if spazio & 3 == 2:
            valore = (spazio >> 2 << 2) / RIGA_SINGOLA
        elif spazio:
            regola, valore = 4, (spazio >> 2 << 2) / EMU
        ls = valore if regola == 4 else self.interlinea(runs, size) * valore
        allinea = {0: 0, 1: 2, 2: 1}.get(v.get(0x04, 0) & 0xFF, 3)
        self.tab_ignorate |= 0x32 in v
        elenco, bullet = v.get(0x57), ""
        if isinstance(elenco, tuple):
            e = campi(self.q if 0x57 in d else self.dati("STSH", 1), *elenco)
            if e.get(0) == ELENCO_PUNTATO:
                bullet = chr(e.get(1, 0xB7) & 0xFFFF)
        for r in runs:  # nello stesso paragrafo ci possono essere righe di font diversi
            r["ls"] = round(valore if regola == 4 else self.interlinea([r], r["size"]) * valore, 3)
            if not r["t"].strip():
                r["ls"] = min(r["ls"], ls)
        return {"align": allinea, "first": segno(v.get(0x0C, 0)) / EMU, "left": segno(v.get(0x0D, 0)) / EMU,
                "right": segno(v.get(0x0E, 0)) / EMU, "prima": v.get(0x12, 0) / EMU, "dopo": v.get(0x13, 0) / EMU,
                "ls": round(ls, 3), "regola": regola, "valore": valore, "tabs": [], "bullet": bullet, "runs": runs, "size": size}

    @staticmethod
    def interlinea(runs, size) -> float:
        """Altezza di una riga singola: quella del font piu' alto."""
        return max((r["size"] * altezza_riga(r["font"]) for r in runs if r["t"].strip()), default=size * 1.2)


# ---------------------------------------------------------------- forme

def record(b, i, fine):
    while i + 8 <= fine:
        vi, t, n = struct.unpack_from("<HHI", b, i)
        if t < 0xF000 or i + 8 + n > fine:
            return
        yield t, vi, i + 8, i + 8 + n
        i += 8 + n + (4 if t in (0xF000, 0xF002) else 0)  # Publisher lascia 4 byte dopo questi contenitori


def ancora(d):
    """Lati in punti dal centro della pagina."""
    v = campi(d, 4, len(d))
    if not v:
        return None
    return [segno(v.get(k, 0)) / EMU for k in (1, 2, 3, 4)]  # le coordinate a zero non vengono scritte


class Forme:
    def __init__(self, b, ritardo):
        self.b, self.ritardo, self.immagini, self.tutte = b, ritardo, [], []
        for t, _, a, z in record(b, 0, len(b)):
            if t == 0xF000:
                for t2, _, a2, z2 in record(b, a, z):
                    if t2 == 0xF001:
                        self.immagini = [u32(b, x + 28) for t3, _, x, _ in record(b, a2, z2) if t3 == 0xF007]
            elif t == 0xF002:
                for t2, _, a2, z2 in record(b, a, z):
                    if t2 == 0xF003:
                        self.gruppo(a2, z2, None, None, True)
                    elif t2 == 0xF004:
                        self.tutte.append(self.leggi(a2, z2))

    def leggi(self, i, fine) -> dict:
        b, s = self.b, {"p": {}, "q": {}, "c": {}, "tipo": 0, "id": 0, "flag": 0, "seq": None, "rett": None}
        for t, vi, a, z in record(b, i, fine):
            if t == 0xF00A:
                s["tipo"], s["id"], s["flag"] = vi >> 4, u32(b, a), u32(b, a + 4)
            elif t in (0xF00B, 0xF122):  # la seconda tabella usa gli stessi numeri con altri significati
                tabella = s["p" if t == 0xF00B else "q"]
                dopo = a + 6 * (vi >> 4)
                for k in range(vi >> 4):
                    codice, v = u16(b, a + 6 * k), u32(b, a + 6 * k + 2)
                    tabella[codice & 0x3FFF] = v
                    if codice & 0x8000 and t == 0xF00B:  # il valore e' la lunghezza di dati messi in coda
                        s["c"][codice & 0x3FFF] = b[dopo:dopo + v]
                        dopo += v
            elif t == 0xF010:
                s["rett"] = ancora(b[a:z])
            elif t == 0xF00F and z - a >= 16:
                s["figlio"] = struct.unpack_from("<4i", b, a)
            elif t == 0xF009:
                s["griglia"] = struct.unpack_from("<4i", b, a)
            elif t == 0xF011:
                s["seq"] = campi(b[a:z], 4, z - a).get(1)
        return s

    def gruppo(self, i, fine, trasf, seq, radice):
        prima = True
        for t, _, a, z in record(self.b, i, fine):
            if t == 0xF003:
                self.gruppo(a, z, trasf, seq, False)
            elif t == 0xF004:
                s = self.leggi(a, z)
                if s["rett"] is None and "figlio" in s and trasf:
                    g, d = trasf
                    fx, fy = (d[2] - d[0]) / ((g[2] - g[0]) or 1), (d[3] - d[1]) / ((g[3] - g[1]) or 1)
                    c = s["figlio"]
                    s["rett"] = [d[0] + (c[0] - g[0]) * fx, d[1] + (c[1] - g[1]) * fy,
                                 d[0] + (c[2] - g[0]) * fx, d[1] + (c[3] - g[1]) * fy]
                s["seq_gruppo"] = seq
                if prima and not radice:
                    seq = seq or s["seq"]
                    if s["rett"] and "griglia" in s:
                        trasf = (s["griglia"], s["rett"])
                elif s["rett"]:
                    self.tutte.append(s)
            prima = False

    def immagine(self, numero):
        """(formato, byte) dell'immagine originale, numerata da 1."""
        if not 0 < numero <= len(self.immagini):
            return None
        b, i = self.ritardo, self.immagini[numero - 1]
        if i + 8 > len(b):
            return None
        vi, t, n = struct.unpack_from("<HHI", b, i)
        formato = FORMATI.get(t)
        if not formato or i + 8 + n > len(b):
            return None
        a, z = i + 8 + (32 if vi >> 4 in DUE_IMPRONTE else 16), i + 8 + n
        if formato in ("emf", "wmf", "pict"):
            import zlib
            compresso = b[a + 32] == 0
            dati = zlib.decompress(b[a + 34:z]) if compresso else b[a + 34:z]
            if formato == "wmf":  # senza l'intestazione "placeable" non si conosce la misura
                l, t0, r, g = struct.unpack_from("<4i", b, a + 4)
                testa = struct.pack("<IHhhhhHI", 0x9AC6CDD7, 0, l, t0, r, g, 1440, 0)
                somma = 0
                for k in range(0, 20, 2):
                    somma ^= u16(testa, k)
                dati = testa + struct.pack("<H", somma) + dati
            return formato, dati
        return formato, b[a + 1:z]


def apri_immagine(formato, dati) -> Image.Image:
    if formato == "dib":
        testa, bit, colori = u32(dati, 0), u16(dati, 14), u32(dati, 32)
        tavola = 4 * (colori or (1 << bit if bit <= 8 else 0))
        dati = b"BM" + struct.pack("<IHHI", 14 + len(dati), 0, 0, 14 + testa + tavola) + dati
    im = Image.open(io.BytesIO(dati))
    if formato in ("emf", "wmf"):
        im.load(dpi=300)
    im.load()
    return im


# ---------------------------------------------------------------- documento

class LettoreDiretto:
    def __init__(self, f, immagini: Path):
        self.c, self.cartella, self.avvisi, self.n = f["Contents"], immagini, [], 0
        self.voci = self.indice()
        self.doc = next((self.pezzo(k) for k, v in self.voci.items() if v.get(2) == PEZZO_DOCUMENTO), None)
        if not self.doc or not isinstance(self.doc.get(0x12), tuple):
            raise NonLeggibile("pagine non trovate")
        self.w, self.h = dimensioni(self.c, self.doc[0x12])
        self.tavolozza = self.leggi_tavolozza()
        self.testo = Testo(f["Quill/QuillSub/CONTENTS"], self.tavolozza)
        self.forme = Forme(f["Escher/EscherStm"], f.get("Escher/EscherDelayStm", b""))
        self.per_testo = {}
        for s in self.forme.tutte:
            if 128 in s["p"] and self.pagina_di(s["seq"]):
                self.per_testo.setdefault(s["p"][128], []).append(s)
        self.per_seq = {s["seq"]: s for s in self.forme.tutte if s["seq"] is not None}

    def indice(self) -> dict:
        """numero -> campi (2 tipo, 4 posizione, 5 padre) di ogni pezzo di Contents."""
        c, out = self.c, {}
        coda = u32(c, 0x1A)
        if coda + 4 > len(c):
            raise NonLeggibile("indice non trovato")
        for _, tipo, v in blocchi(c, coda + 4, coda + u32(c, coda)):
            if tipo == 0x90:
                for k, (_, _, vv) in enumerate(blocchi(c, *v)):
                    if isinstance(vv, tuple):
                        out[k] = campi(c, *vv)
        return out

    def pezzo(self, k) -> dict:
        i = self.voci.get(k, {}).get(4)
        return campi(self.c, i + 4, i + u32(self.c, i)) if i else {}

    def leggi_tavolozza(self) -> list:
        for k, v in self.voci.items():
            if v.get(2) == PEZZO_TAVOLOZZA:
                e = self.pezzo(k).get(2)
                if isinstance(e, tuple):
                    return [campi(self.c, *vv).get(1, 0) if isinstance(vv, tuple) else 0 for _, _, vv in blocchi(self.c, *e)]
        return []

    def pagina_di(self, seq):
        """La pagina di una forma: si risale dal gruppo fino alla pagina."""
        for _ in range(20):
            v = self.voci.get(seq)
            if v is None:
                return None
            if v.get(2) == PEZZO_PAGINA:
                return seq
            seq = v.get(5)
        return None

    def pagine(self) -> list:
        elenco = [v for _, _, v in blocchi(self.c, *self.doc[2]) if isinstance(v, int)] if isinstance(self.doc.get(2), tuple) else []
        vere = [k for k in elenco if isinstance(self.pezzo(k).get(6), bytes) and u32(self.pezzo(k)[6], 0) == 2]
        if not vere:
            raise NonLeggibile("nessuna pagina riconosciuta")
        per_pagina = {}
        for s in self.forme.tutte:
            per_pagina.setdefault(self.pagina_di(s["seq"]) or self.pagina_di(s.get("seq_gruppo")), []).append(s)
        out = []
        for k in vere:
            p, oggetti = self.pezzo(k), []
            self.sfondo(p, oggetti)
            sfondi = {p.get(0x0A)}
            master = p.get(0x0D)
            sfondi.add(self.pezzo(master).get(0x0A))
            for s in [*per_pagina.get(master, []), *per_pagina.get(k, [])]:
                if s["seq"] not in sfondi or s["seq"] is None:
                    self.forma(s, oggetti)
            out.append({"w": self.w, "h": self.h, "oggetti": oggetti})
        self.collega(out)
        self.disponi(out)
        if self.testo.tab_ignorate:
            self.avvisi.append("tabulazioni personalizzate non importate: controllare gli allineamenti")
        return out

    def collega(self, pagine):
        """Caselle collegate: hanno lo stesso testo, che sta nella prima; le altre lo proseguono."""
        catene = {}
        for p in pagine:
            for o in p["oggetti"]:
                if o["tipo"] == "testo" and o.get("testo"):
                    catene.setdefault(o["testo"]["id"], []).append(o)
        for catena in catene.values():
            catena.sort(key=lambda o: o["testo"]["posto"])
            for a, b in zip(catena, catena[1:]):
                a["successivo"], b["precedente"] = b["id_pub"], a["id_pub"]
                b["testo"]["paras"] = None

    @staticmethod
    def disponi(pagine):
        """Rientri, sillabazione e altezze che dipendono dalla forma delle caselle e da cio' che le copre."""
        colonne, per_id = {}, {}
        for p in pagine:
            for j, o in enumerate(p["oggetti"]):
                if o["tipo"] == "testo" and o.get("testo"):
                    sopra = [x for x in p["oggetti"][j + 1:] if x["wrap"][0]]
                    per_id[o["id_pub"]], colonne[o["id_pub"]] = o, colonne_di(o, sopra)
        for p in pagine:
            for x in p["oggetti"]:
                if x["wrap"][0] and max(x["w"], x["h"]) < SIMBOLO:  # iconcina in mezzo a una riga
                    x["wrap"][1:] = 0, 0, 0, 0
        for o in per_id.values():
            if not o["testo"]["paras"]:
                continue
            catena = [o]
            while "successivo" in catena[-1]:
                catena.append(per_id[catena[-1]["successivo"]])
            alto = scorri(o["testo"]["paras"], [c for x in catena for c in colonne[x["id_pub"]]])
            if len(catena) == 1 and o["testo"]["cols"] == 1:
                fai_entrare(o, alto)
        for p in pagine:
            for x in p["oggetti"]:
                x["wrap"][4] += x.pop("sotto", 0)

    # ------------------------------------------------------------ una forma

    def colore(self, v) -> str:
        return self.testo.rgb(v)

    def base(self, s) -> dict:
        p, r = s["p"], s["rett"]
        rot = fisso(p.get(4, 0)) % 360
        x, y, w, h = r[0] + self.w / 2, r[1] + self.h / 2, r[2] - r[0], r[3] - r[1]
        if 45 <= rot < 135 or 225 <= rot < 315:  # il file salva l'ingombro come se fosse coricato
            x, y, w, h = x + w / 2 - h / 2, y + h / 2 - w / 2, h, w
        o = {"nome": f"Forma {s['id'] & 1023}", "id_pub": s["id"], "x": x, "y": y, "w": w, "h": h, "rot": rot,
             "flip_h": bool(s["flag"] & 0x40), "flip_v": bool(s["flag"] & 0x80), "wrap": self.scontorno(s)}
        if p.get(447, 0) & 0x10 and 385 in p:
            o["fill"], o["fill_t"] = self.colore(p[385]), 1 - p.get(386, 65536) / 65536
        spessore = p.get(459, 9525) / EMU
        if p.get(511, 0) & 0x8 and spessore > 0:
            o["line"], o["line_w"], o["line_t"] = self.colore(p.get(448, 0)), spessore, 1 - p.get(449, 65536) / 65536
            stile = DASH_MSO.get(p.get(462, 0))
            o["dash"], o["motivo"] = DASH_SLA.get(stile, 1), motivo_tratto(stile, spessore)
        if p.get(575, 0) & 0x2:
            o["ombra"] = {"x": segno(p.get(517, 25400)) / EMU, "y": segno(p.get(518, 25400)) / EMU, "blur": p.get(540, 0) / EMU,
                          "t": 1 - p.get(516, 65536) / 65536, "c": self.colore(p.get(513, 0x808080))}
        return o

    def scontorno(self, s) -> list:
        p = s["p"]
        # senza il campo 4 il testo gira attorno all'oggetto
        tipo = 1 if self.pezzo(s["seq"]).get(4) is None else 0
        return [tipo, *(p.get(k, 0) / EMU for k in (900, 901, 902, 903))]

    def sfondo(self, p, oggetti):
        for origine in (p, self.pezzo(p.get(0x0D))):
            s = self.per_seq.get(origine.get(0x0A))
            if s and s["p"].get(447, 0) & 0x10 and 385 in s["p"]:
                oggetti.append({"nome": "Sfondo pagina", "id_pub": -1, "x": 0, "y": 0, "w": self.w, "h": self.h, "rot": 0,
                                "flip_h": False, "flip_v": False, "wrap": [0, 0, 0, 0, 0], "tipo": "forma", "auto": 1,
                                "fill": self.colore(s["p"][385])})
                return

    def forma(self, s, oggetti):
        p, tipo = s["p"], s["tipo"]
        o = self.base(s)
        if p.get(260):
            o["nome"] = f"Immagine {s['id'] & 1023}"
            if self.foto(s, o):
                oggetti.append(o)
        elif tipo in WORDART:
            o["nome"] = f"WordArt {s['id'] & 1023}"
            if self.wordart(s, o):
                oggetti.append(o)
        elif tipo in (LINEA, CONNETTORE):
            if (o["w"] or o["h"]) and "line" in o:
                o["tipo"], o["nome"] = "linea", f"Linea {s['id'] & 1023}"
                oggetti.append(o)
        elif p.get(128) in self.testo.storie and p[128] in self.per_testo:
            self.casella(s, o, oggetti)
        elif tipo in (RETTANGOLO, ARROTONDATO, OVALE, CASELLA):
            o["tipo"], o["auto"] = "forma", {ARROTONDATO: 5, OVALE: 9}.get(tipo, 1)
            if tipo == ARROTONDATO:
                o["raggio"] = p.get(327, 5400) / 21600 * min(o["w"], o["h"])
            if "fill" in o or "line" in o:
                oggetti.append(o)
        elif self.voci.get(s["seq"], {}).get(2) == PEZZO_TABELLA:
            self.avvisi.append(f"{o['nome']}: tabella non importata, serve Publisher")
        elif "fill" in o or "line" in o:
            self.libera(s, o)
            oggetti.append(o)

    def casella(self, s, o, oggetti):
        p = s["p"]
        o["tipo"], o["nome"] = "testo", f"Testo {s['id'] & 1023}"
        if s["tipo"] == ARROTONDATO:
            o["raggio"] = p.get(327, 5400) / 21600 * min(o["w"], o["h"])
        dati = self.pezzo(s["seq"])
        paras = self.testo.paragrafi_storia(p[128])
        collegata = len(self.per_testo[p[128]]) > 1
        if not collegata and not any(r["t"].strip() for q in paras for r in q["runs"]):
            o["testo"] = None
            if "fill" in o or "line" in o:
                oggetti.append(o)
            return
        o["testo"] = {"id": p[128], "posto": dati.get(0x28, 0), "cols": max(1, s["q"].get(140, 1)),
                      "gap": s["q"].get(141, 0) / EMU, "valign": dati.get(0x35, 0) % 3,
                      "m": [p.get(k, 36576) / EMU for k in (129, 130, 131, 132)],
                      "paras": paras, "ingombri": [], "basi": [],
                      "prima_base": prima_base(paras[0], paras[0]["runs"][0])}
        for q in paras:
            fermate_tab(q, self.testo.passo_tab)
        oggetti.append(o)

    # ------------------------------------------------------------ immagini

    def salva(self, im, o):
        self.n += 1
        file = self.cartella / f"{self.n:03d}_{o['nome'].replace(' ', '_')}.png"
        im.save(file)
        o.update(tipo="immagine", file=file.name)

    def orienta(self, im, o) -> Image.Image:
        """L'immagine salvata e' gia' specchiata e ruotata, come quelle salvate da Publisher."""
        if o["flip_h"]:
            im = im.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
        if o["flip_v"]:
            im = im.transpose(Image.Transpose.FLIP_TOP_BOTTOM)
        if o["rot"]:
            # la rotazione e' in punti: prima i pixel devono avere le stesse proporzioni della cornice
            lato = max(im.width / o["w"], im.height / o["h"]) if o["w"] and o["h"] else 1
            misura = max(1, round(o["w"] * lato)), max(1, round(o["h"] * lato))
            im = im.convert("RGBA")
            im = im.resize(misura, Image.Resampling.LANCZOS) if misura != im.size else im
            im = im.rotate(-o["rot"], Image.Resampling.BICUBIC, expand=True)
        return im

    def foto(self, s, o) -> bool:
        p = s["p"]
        try:
            dati = self.forme.immagine(p[260])
            if dati is None:
                raise ValueError("dati mancanti")
            im = apri_immagine(*dati)
        except Exception as e:
            self.avvisi.append(f"{o['nome']}: immagine non leggibile ({e})")
            return False
        sopra, sotto, sinistra, destra = (fisso(p.get(k, 0)) for k in (256, 257, 258, 259))
        if any((sopra, sotto, sinistra, destra)):
            riquadro = (round(im.width * sinistra), round(im.height * sopra),
                        round(im.width * (1 - destra)), round(im.height * (1 - sotto)))
            if riquadro[2] > riquadro[0] and riquadro[3] > riquadro[1]:
                im = (im.convert("RGBA") if min(sopra, sotto, sinistra, destra) < 0 else im).crop(riquadro)
        if im.mode not in ("RGB", "RGBA", "L", "LA", "P", "1"):
            im = im.convert("RGB")
        if im.width * im.height > PIXEL_MASSIMI:
            k = math.sqrt(PIXEL_MASSIMI / (im.width * im.height))
            im = im.resize((round(im.width * k), round(im.height * k)), Image.Resampling.LANCZOS)
        if "fill" in o:  # lo sfondo di una foto trasparente
            sotto_ = Image.new("RGBA", im.size, "#" + o["fill"])
            sotto_.alpha_composite(im.convert("RGBA"))
            im = sotto_
        self.salva(self.orienta(im, o), o)
        for chiave in ("fill", "fill_t", "ombra"):
            o.pop(chiave, None)
        return True

    def tela(self, o):
        scala = min(4, 4000 / max(o["w"], o["h"], 1))
        return Image.new("RGBA", (max(1, round(o["w"] * scala)), max(1, round(o["h"] * scala)))), scala

    def wordart(self, s, o) -> bool:
        testo = s["c"].get(192, b"").decode("utf-16le", "replace").strip("\0")
        nome = s["c"].get(197, b"").decode("utf-16le", "replace").strip("\0")
        if not testo or not o["w"] or not o["h"]:
            return False
        im, _ = self.tela(o)
        font = trova_font(nome, bool(s["p"].get(255, 0) & 0x20), bool(s["p"].get(255, 0) & 0x10))
        righe = [q for q in re.split(r"[\r\n\x0b]+", testo) if q.strip()]
        ingombri = [font.getbbox(q) for q in righe]
        sopra, sotto = min(q[1] for q in ingombri), max(q[3] for q in ingombri)
        larga, passo = max(q[2] - q[0] for q in ingombri), sotto - sopra
        contorno = round(o.get("line_w", 0) * passo * len(righe) / o["h"])
        grande = Image.new("RGBA", (larga + 2 * contorno, passo * len(righe) + 2 * contorno))
        for k, (q, g) in enumerate(zip(righe, ingombri)):
            ImageDraw.Draw(grande).text((contorno + (larga - g[2] + g[0]) / 2 - g[0], contorno + k * passo - sopra), q, font=font,
                                        fill="#" + o.get("fill", "000000"), stroke_width=contorno,
                                        stroke_fill="#" + o["line"] if "line" in o else None)
        im = grande.resize(im.size, Image.Resampling.LANCZOS)
        self.salva(self.orienta(im, o), o)
        for chiave in ("fill", "fill_t", "ombra", "line", "line_w", "line_t", "dash", "motivo"):
            o.pop(chiave, None)
        self.avvisi.append(f"{o['nome']}: WordArt importato come immagine")
        return True

    def libera(self, s, o):
        """Forma libera: i punti sono nel file; le altre forme diventano il loro ingombro."""
        punti, p = [], s["p"]
        d = s["c"].get(325, b"")
        if len(d) > 6:
            n, passo = u16(d, 0), u16(d, 4)
            formato, passo = ("<2h", 4) if passo == 0xFFF0 else ("<2i", 8)
            punti = [struct.unpack_from(formato, d, 6 + passo * k) for k in range(n) if 6 + passo * (k + 1) <= len(d)]
        if len(punti) < 3 or not o["w"] or not o["h"]:
            o["tipo"], o["auto"], o["nome"] = "forma", 1, f"Forma {s['id'] & 1023}"
            self.avvisi.append(f"{o['nome']}: forma complessa importata come rettangolo")
            return
        im, scala = self.tela(o)
        x0, y0, x1, y1 = segno(p.get(320, 0)), segno(p.get(321, 0)), p.get(322, 21600), p.get(323, 21600)
        fx, fy = (im.width - 1) / ((x1 - x0) or 1), (im.height - 1) / ((y1 - y0) or 1)
        punti = [((x - x0) * fx, (y - y0) * fy) for x, y in punti]
        linea = spiana(punti, s["c"].get(326, b""))
        disegno = ImageDraw.Draw(im)
        if "fill" in o:
            disegno.polygon(linea, fill="#" + o["fill"])
        if "line" in o:
            disegno.line([*linea, linea[0]] if "fill" in o else linea, fill="#" + o["line"], width=max(1, round(o["line_w"] * scala)))
        self.salva(self.orienta(im, o), o)
        for chiave in ("fill", "fill_t", "ombra", "line", "line_w", "line_t", "dash", "motivo"):
            o.pop(chiave, None)
        self.avvisi.append(f"{o['nome']}: forma libera importata come immagine")


# misurate sui PDF di Publisher: per questi font non usa le altezze scritte nel file del font
ALTEZZE_MISURATE = {"arial": 1.09, "verdana": 1.065}
SALITE_MISURATE = {"arial": 0.86, "verdana": 0.85, "abadi extra light": 0.88}
_misure = {}


def misure_font(nome):
    """Quanto sale e quanto scende il font installato, in rapporto al corpo."""
    nome = "Tahoma" if nome.startswith("MS Shell Dlg") else nome
    if nome not in _misure:
        _misure[nome] = 0.93, 0.22  # font non installato: valori medi
        try:
            b = Path(file_della_famiglia(nome)[0][0]).read_bytes()
            o = struct.unpack_from(">I", b, 12)[0] if b[:4] == b"ttcf" else 0
            tabelle = {b[k:k + 4]: struct.unpack_from(">I", b, k + 8)[0]
                       for k in range(o + 12, o + 12 + 16 * struct.unpack_from(">H", b, o + 4)[0], 16)}
            corpo = struct.unpack_from(">H", b, tabelle[b"head"] + 18)[0]
            sale, scende = struct.unpack_from(">2h", b, tabelle[b"hhea"] + 4)
            _misure[nome] = sale / corpo, -scende / corpo
        except (IndexError, KeyError, OSError, struct.error):
            pass
    return _misure[nome]


def altezza_riga(nome) -> float:
    """Altezza della riga singola in rapporto al corpo."""
    return ALTEZZE_MISURATE.get(nome.lower()) or sum(misure_font(nome))


_font = {}


def trova_font(nome, grassetto, corsivo):
    """Il font installato, grande abbastanza da misurarci i testi."""
    nome = "Tahoma" if nome.startswith("MS Shell Dlg") else nome
    chiave = nome.lower(), grassetto, corsivo
    if chiave in _font:
        return _font[chiave]
    candidati = []
    for f in dict.fromkeys(f for f, _ in file_della_famiglia(nome)):
        try:
            font = ImageFont.truetype(str(f), CORPO_MISURA)
        except OSError:
            continue
        stile = font.getname()[1].lower()
        inclinato = "italic" in stile or "oblique" in stile
        candidati.append(((("bold" in stile) != grassetto) + (inclinato != corsivo), len(candidati), font))
    if candidati:
        _font[chiave] = min(candidati)[2]
    else:
        _font[chiave] = ImageFont.truetype("arialbd.ttf" if grassetto else "arial.ttf", CORPO_MISURA)
    return _font[chiave]


def larghezza(testo, r) -> float:
    return trova_font(r["font"], r["b"], r["i"]).getlength(testo) * r["size"] / CORPO_MISURA


def fermate_tab(p, passo):
    """Chi scrive il documento unisce i tab di fila in uno solo: qui si calcola dove arriva."""
    x, fermate, in_tab = p["left"] + p["first"], set(), False
    for r in p["runs"]:
        for pezzo in re.split(r"([\t\n\x0b])", r["t"].replace("\r", "")):
            if pezzo == "\t":
                x, in_tab = (math.floor((x + 1) / passo) + 1) * passo, True
            elif pezzo:
                if in_tab:
                    fermate.add(round(x, 2))
                in_tab = False
                x = p["left"] if pezzo in "\n\x0b" else x + larghezza(pezzo, r)
    p["tabs"] = [(v, 0) for v in sorted(fermate)]


def prima_base(p, r) -> float:
    """Distanza della prima linea di base dal margine: Publisher stringe la prima riga se l'interlinea
    e' meno di 1, ma non la allarga se e' di piu'."""
    sopra = SALITE_MISURATE.get(r["font"].lower()) or misure_font(r["font"])[0]
    return sopra * r["size"] * (min(p["valore"], 1) if p["regola"] == 5 else 1)


VOCALI = "aeiouàèéìíòóùú"
ATTACCO = re.compile(r"(?:s?[bcdfgptv][lr]|s?[cg]h[lr]?|gn|gl|qu|s[bcdfgmnpqtv]|[^\W\d_])$")


def sillabe(parola) -> list:
    """Punti in cui una parola italiana puo' andare a capo."""
    out, m = [], parola.lower()
    for gruppo in re.finditer(r"[^\W\d_]+", m):
        a, z = gruppo.span()
        for k in range(a + 2, z - 1):
            j = k
            while j < z and m[j] not in VOCALI:
                j += 1
            if k < j < z and any(c in VOCALI for c in m[a:k]):
                prima = k
                while m[prima - 1] not in VOCALI:
                    prima -= 1
                # k apre la sillaba se le consonanti da li' alla vocale sono il gruppo piu' lungo possibile
                if ATTACCO.match(m[k:j]) and (k == prima or not ATTACCO.match(m[k - 1:j])):
                    out.append(k)
    return out


def colonne_di(o, ostacoli) -> list:
    """(casella, inizio, larghezza, cima, altezza, ostacoli) di ogni colonna."""
    t = o["testo"]
    larga = (o["w"] - t["m"][0] - t["m"][2] - t["gap"] * (t["cols"] - 1)) / t["cols"]
    return [(o, o["x"] + t["m"][0] + k * (larga + t["gap"]), larga, o["y"] + t["m"][1],
             o["h"] - t["m"][1] - t["m"][3], ostacoli) for k in range(t["cols"])]


def scorri(paras, colonne) -> float:
    """Dispone il testo nelle colonne come farebbe Publisher; restituisce l'altezza occupata nell'ultima.

    Segna nel testo i punti di sillabazione usati, toglie il rientro della prima riga accanto a un ostacolo
    (Publisher lo ignora) e annota l'altezza della prima riga delle caselle collegate."""
    k, y = 0, 0.0

    def spazio(p, r):
        """Rientro e larghezza della riga a y. Sotto un ostacolo che non lascia posto Publisher scende
        a passi interi di riga: lo scontorno si allunga perche' gli altri programmi facciano lo stesso."""
        nonlocal k, y
        ultimo = None
        while True:
            if y + r["ls"] > colonne[k][4] + r["ls"] / 2 and k < len(colonne) - 1:
                k, y, ultimo = k + 1, 0.0, None
                if colonne[k][0] is not colonne[k - 1][0]:
                    colonne[k][0]["testo"]["prima_base"] = prima_base(p, r)
            _, inizio, larga, cima, _, ostacoli = colonne[k]
            sx, dx, su, giu = inizio, inizio + larga, cima + y, []
            for x in ostacoli:
                x0, y0, x1, y1 = (x["x"] - x["wrap"][1], x["y"] - x["wrap"][2], x["x"] + x["w"] + x["wrap"][3],
                                  x["y"] + x["h"] + x["wrap"][4])
                if x0 < inizio + larga and x1 > inizio and y0 < su + r["ls"] and y1 > su:
                    giu.append((y1, x))
                    if x0 - inizio >= inizio + larga - x1:
                        dx = min(dx, x0)
                    else:
                        sx = max(sx, x1)
            if not giu or dx - sx >= STRISCIA_MINIMA:
                if ultimo:
                    fondo, x = ultimo
                    salita = misure_font(r["font"])[0] * r["size"]
                    resto = max(0, su + prima_base(p, r) - salita - fondo)
                    x.setdefault("sotto", resto)
                return sx - inizio, dx - sx - p["left"] - p["right"]
            ultimo = max(giu, key=lambda g: g[0])
            y += r["ls"]

    for p in paras:
        y += p["prima"]
        salto, fine = spazio(p, p["runs"][0])
        if salto > 1 and p["first"] > 0:
            p["first"] = 0
        x, alta = p["first"], 0
        for r in p["runs"]:
            pezzi = re.findall(r"[\n\x0b]|\t|[^\S\n\x0b\t]+|\S+|\r", r["t"])
            for i, pezzo in enumerate(pezzi):
                if pezzo == "\r":
                    continue
                if pezzo in "\n\x0b":
                    y, x, alta = y + max(alta, r["ls"]), 0, 0
                    fine = spazio(p, r)[1]
                    continue
                if pezzo == "\t":
                    x = min((v - p["left"] for v, _ in p["tabs"] if v - p["left"] > x), default=x)
                    continue
                w = larghezza(pezzo, r)
                if x and x + w > fine and not pezzo.isspace():
                    if r.get("lingua") == ITALIANO and fine - x > ZONA_SILLABAZIONE:
                        taglio = max((q for q in sillabe(pezzo) if x + larghezza(pezzo[:q] + "-", r) <= fine), default=0)
                        if taglio:
                            pezzi[i] = pezzo[:taglio] + "\xad" + pezzo[taglio:]
                            w = larghezza(pezzo[taglio:], r)
                    y, x, alta = y + max(alta, r["ls"]), 0, 0
                    fine = spazio(p, r)[1]
                x, alta = x + w, max(alta, r["ls"])
            r["t"] = "".join(pezzi)
        y += (alta or p["ls"]) + p["dopo"]
    return y


def fai_entrare(o, alto):
    """Publisher lascia sporgere il testo dalla casella, gli altri programmi nascondono le righe
    che non entrano: la casella si alza quando la cosa non si vede, altrimenti si usano i margini."""
    t = o["testo"]
    ls = max(p["ls"] for p in t["paras"])
    manca = alto - (o["h"] - t["m"][1] - t["m"][3])
    if manca > 0 and t["valign"]:
        # ancorato al centro o in basso: la prima riga parte piu' su, fino al bordo della casella
        t["m"][1], t["valign"] = max(0, t["m"][1] - manca / (2 if t["valign"] == 1 else 1)), 0
    if t["valign"]:
        return
    if not ("fill" in o or "line" in o or o["wrap"][0] or o["rot"]):
        allarga(o)
        o["h"] = max(o["h"], t["m"][1] + alto + t["m"][3] + ls)
    elif manca > -0.3 * ls:
        t["m"][3] = 0


def allarga(o):
    """Una riga che entra per un soffio andrebbe a capo: ogni programma misura il testo un po' a modo suo."""
    t = o["testo"]
    larga, righe = o["w"] - t["m"][0] - t["m"][2], []
    for p in t["paras"]:
        righe.append(p["left"] + p["right"] + p["first"])
        for r in p["runs"]:
            for i, pezzo in enumerate(re.split(r"[\n\x0b]", r["t"].rstrip("\r"))):
                if i:
                    righe.append(p["left"] + p["right"])
                righe[-1] += larghezza(pezzo.rstrip(), r)
    if 0.95 * larga < max(righe) < 1.02 * larga:
        extra = 0.05 * larga
        o["x"] -= extra * {1: 0.5, 2: 1}.get(t["paras"][0]["align"], 0)
        o["w"] += extra


def spiana(punti, segmenti) -> list:
    """Punti del contorno con le curve trasformate in tratti; senza segmenti i punti sono i vertici."""
    out, i = [], 0
    for k in range(u16(segmenti, 0) if len(segmenti) > 6 else 0):
        if 8 + 2 * k > len(segmenti):
            break
        v = u16(segmenti, 6 + 2 * k)
        tipo, quanti = v >> 13, max(1, v & 0x1FFF)
        if tipo == 1:
            for _ in range(quanti):
                if not out or i + 3 > len(punti):
                    break
                a, (b, c, d) = out[-1], punti[i:i + 3]
                for q in (n / 12 for n in range(1, 13)):
                    out.append(tuple((1 - q) ** 3 * a[j] + 3 * (1 - q) ** 2 * q * b[j] + 3 * (1 - q) * q * q * c[j]
                                     + q ** 3 * d[j] for j in (0, 1)))
                i += 3
        elif tipo in (0, 2):
            n = quanti if tipo == 0 else 1
            out += punti[i:i + n]
            i += n
    return out if len(out) > 2 else punti


def leggi_pub_diretto(pub: Path, cartella: Path):
    immagini = cartella / f"{pub.stem}_immagini"
    immagini.mkdir(parents=True, exist_ok=True)
    try:
        st = pythoncom.StgOpenStorage(str(pub.resolve()), None, storagecon.STGM_READ | storagecon.STGM_SHARE_DENY_WRITE, None, 0)
        f = flussi(st)
        lett = LettoreDiretto(f, immagini)
        return {"pagine": lett.pagine(), "immagini": immagini.name}, lett.avvisi
    except (KeyError, struct.error, IndexError) as e:
        raise NonLeggibile(f"formato non riconosciuto ({type(e).__name__}: {e})") from e
