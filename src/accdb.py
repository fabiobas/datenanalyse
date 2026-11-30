"""Minimaler Reader fuer Access-Dateien (ACE12/.accdb, Seitengroesse 4096).

Noetig, weil in der Umgebung weder mdbtools noch PyPI-Pakete verfuegbar sind.
Unterstuetzt Text, Zahlen, Datum, Waehrung, Boolean (keine OLE/Memo-Overflows).
"""
import struct, datetime

PS = 4096
u16 = lambda b, o: struct.unpack_from('<H', b, o)[0]
u32 = lambda b, o: struct.unpack_from('<I', b, o)[0]


def _text(raw):
    if raw[:2] == b'\xff\xfe':
        out, comp, i, raw = [], True, 0, raw[2:]
        buf = bytearray()
        while i < len(raw):
            if comp:
                if raw[i] == 0:
                    comp = False; i += 1; continue
                buf += bytes([raw[i], 0]); i += 1
            else:
                if raw[i:i + 2] == b'\x00\x00' or raw[i] == 0 and i + 1 >= len(raw):
                    comp = True; i += 2 if raw[i:i+2] == b'\x00\x00' else 1; continue
                buf += raw[i:i + 2]; i += 2
        return bytes(buf).decode('utf-16-le', 'replace')
    return raw.decode('utf-16-le', 'replace')


def _val(t, raw):
    if t == 1: return None
    if t == 2: return raw[0]
    if t == 3: return struct.unpack('<h', raw[:2])[0]
    if t == 4: return struct.unpack('<i', raw[:4])[0]
    if t == 5: return struct.unpack('<q', raw[:8])[0] / 10000
    if t == 6: return struct.unpack('<f', raw[:4])[0]
    if t == 7: return struct.unpack('<d', raw[:8])[0]
    if t == 8:
        d = struct.unpack('<d', raw[:8])[0]
        return datetime.datetime(1899, 12, 30) + datetime.timedelta(days=d)
    if t in (10, 11): return _text(raw)
    if t == 15: return raw.hex()
    return raw


class Accdb:
    def __init__(self, path):
        self.d = open(path, 'rb').read()
        self.n = len(self.d) // PS
        self._tables = None

    def page(self, i): return self.d[i * PS:(i + 1) * PS]

    def tdef(self, pg):
        b = self.page(pg)
        data = b
        nxt = u32(b, 4)
        while nxt:
            data += self.page(nxt)[8:]
            nxt = u32(self.page(nxt), 4)
        nrows = u32(data, 16)
        ncols, nidx, nridx = u16(data, 45), u32(data, 47), u32(data, 51)
        pos = 63 + nridx * 12
        cols = []
        for i in range(ncols):
            e = data[pos + i * 25: pos + i * 25 + 25]
            cols.append(dict(type=e[0], num=u16(e, 5), varnum=u16(e, 7),
                             fixed=bool(e[15] & 1), foff=u16(e, 21), size=u16(e, 23)))
        pos += ncols * 25
        for c in cols:
            l = u16(data, pos); c['name'] = data[pos + 2:pos + 2 + l].decode('utf-16-le'); pos += 2 + l
        return cols

    def rows(self, pg):
        cols = self.tdef(pg)
        cols_sorted = sorted(cols, key=lambda c: c['num'])
        out = []
        for p in range(3, self.n):
            b = self.page(p)
            if b[0] != 1 or u32(b, 4) != pg: continue
            nr = u16(b, 12)
            ends = PS
            for r in range(nr):
                off = u16(b, 14 + 2 * r)
                start = off & 0x1fff
                this_end = ends
                ends = start
                if off & 0xc000: continue
                row = b[start:this_end]
                out.append(self._row(row, cols_sorted))
        return out

    def _row(self, row, cols):
        ncols = u16(row, 0)
        bm = (ncols + 7) // 8
        nulls = row[len(row) - bm:]
        varlen = u16(row, len(row) - bm - 2)
        offs = [u16(row, len(row) - bm - 4 - 2 * i) for i in range(varlen + 1)]
        rec = {}
        for c in cols:
            nm = c['name']; n = c['num']
            present = (nulls[n // 8] >> (n % 8)) & 1 if n < ncols else 0
            if c['type'] == 1:
                rec[nm] = bool(present); continue
            if not present: rec[nm] = None; continue
            if c['fixed']:
                s = 2 + c['foff']; rec[nm] = _val(c['type'], row[s:s + c['size']])
            else:
                v = c['varnum']
                rec[nm] = _val(c['type'], row[offs[v]:offs[v + 1]]) if v < varlen else None
        return rec

    def tables(self):
        if self._tables is None:
            self._tables = {}
            for r in self.rows(2):
                if r.get('Type') == 1 and not str(r['Name']).startswith('MSys'):
                    self._tables[r['Name']] = r['Id'] & 0xffffff
        return self._tables

    def read(self, name):
        import pandas as pd
        return pd.DataFrame(self.rows(self.tables()[name]))
