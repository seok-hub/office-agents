# Reads .xlsx and old .xls files without Excel and without any extra package. Read only.
# read(path) returns [(sheet name, hidden or not, {(row, column): (kind, value)})]
# kind: s text, d date, n number, f number from a formula, e error
import datetime, io, re, struct, zipfile
import xml.etree.ElementTree as ET
N = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
RR = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'

def colno(c):
    n = 0
    for ch in c: n = n*26 + ord(ch) - 64
    return n
def colname(n):
    s = ''
    while n: n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s
def isdate(i, f):
    f = re.sub(r'\[[^\]]*\]|"[^"]*"|\\.|_.', '', f or '').lower().replace('general', '')
    return 14 <= i <= 22 or 27 <= i <= 36 or 50 <= i <= 58 or bool(re.search(r'[ymd]', f))

def read_xlsx(data):
    out = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = {n.lower(): n for n in z.namelist()}
        get = lambda n: ET.fromstring(z.read(names[n.lower()]))
        ss = [''.join(t.text or '' for r in si if r.tag != N+'rPh' for t in r.iter(N+'t')) for si in get('xl/sharedStrings.xml')] if 'xl/sharedstrings.xml' in names else []
        st = get('xl/styles.xml')
        nf = {int(x.get('numFmtId')): x.get('formatCode') for x in st.iter(N+'numFmt')}
        xf = [isdate(int(x.get('numFmtId') or 0), nf.get(int(x.get('numFmtId') or 0))) for x in st.find(N+'cellXfs')]
        wb = get('xl/workbook.xml'); pr = wb.find(N+'workbookPr'); off = 1462 if pr is not None and pr.get('date1904') in ('1', 'true') else 0
        rels = {r.get('Id'): r.get('Target') for r in get('xl/_rels/workbook.xml.rels')}
        for s in wb.find(N+'sheets'):
            t = rels[s.get(RR+'id')].lstrip('/'); t = t if t.startswith('xl/') else 'xl/' + t
            if 'worksheets' not in t: continue
            d = {}
            for c in get(t).iter(N+'c'):
                m = re.match(r'([A-Z]+)(\d+)$', c.get('r') or '')
                if not m: raise ValueError('cells have no address')
                v, i, ty = c.find(N+'v'), c.find(N+'is'), c.get('t')
                if i is not None: x = ('s', ''.join(a.text or '' for a in i.iter(N+'t')))
                elif v is None or not v.text: continue
                elif ty == 's': x = ('s', ss[int(v.text)])
                elif ty == 'str': x = ('s', v.text)
                elif ty == 'e': x = ('e', v.text)
                elif ty == 'b': continue
                else: x = num(float(v.text), xf[int(c.get('s') or 0)], c.find(N+'f') is not None, off)
                if str(x[1]).strip(): d[int(m[2]), colno(m[1])] = x
            out.append((s.get('name'), s.get('state', 'visible') != 'visible', d))
    return out

def num(v, date, formula, off=0):
    if date and 1 <= v < 2958466: return ('d', (datetime.date(1899, 12, 30) + datetime.timedelta(int(v) + off)))
    return ('f' if formula else 'n', int(v) if v == int(v) else round(v, 4))

def ole_stream(b):
    if b[:8] != bytes.fromhex('D0CF11E0A1B11AE1'): raise ValueError('not an old Excel file')
    ssz = 1 << struct.unpack_from('<H', b, 30)[0]; U = lambda o: struct.unpack_from('<I', b, o)[0]
    sec = lambda i: b[(i+1)*ssz:(i+2)*ssz]
    dif = [U(76 + 4*i) for i in range(109)]; x = U(68); guard = 0
    while x < 0xFFFFFFFA and guard < 10000:
        q = struct.unpack(f'<{ssz//4}I', sec(x)); dif += q[:-1]; x = q[-1]; guard += 1
    fat = []
    for i in dif:
        if i < 0xFFFFFFFA: fat += struct.unpack(f'<{ssz//4}I', sec(i))
    def chain(i, table, read):
        out = []; seen = set()
        while i < 0xFFFFFFFA:
            if i in seen: raise ValueError('broken file')
            seen.add(i); out.append(read(i)); i = table[i]
        return b''.join(out)
    dr = chain(U(48), fat, sec); ent = {}
    for o in range(0, len(dr), 128):
        n = struct.unpack_from('<H', dr, o + 64)[0]
        if n: ent[dr[o:o+n-2].decode('utf-16le', 'replace').lower()] = (dr[o+66], *struct.unpack_from('<II', dr, o + 116))
    root = next(v for v in ent.values() if v[0] == 5); e = ent.get('workbook') or ent.get('book')
    if not e: raise ValueError('no workbook inside')
    if e[2] >= U(56): return chain(e[1], fat, sec)[:e[2]]
    mini = chain(root[1], fat, sec); mf = chain(U(60), fat, sec); mf = struct.unpack(f'<{len(mf)//4}I', mf)
    return chain(e[1], mf, lambda i: mini[i*64:(i+1)*64])[:e[2]]

def rk(v):
    f = struct.unpack('<d', b'\0\0\0\0' + struct.pack('<I', v & 0xFFFFFFFC))[0] if not v & 2 else (v - (1 << 32) if v & 0x80000000 else v) >> 2
    return f / 100 if v & 1 else float(f)

def read_xls(data):
    b = ole_stream(data); recs = []; o = 0
    while o + 4 <= len(b):
        t, n = struct.unpack_from('<HH', b, o); recs.append((o, t, b[o+4:o+4+n])); o += 4 + n
    if recs[0][1] != 0x809 or struct.unpack_from('<H', recs[0][2])[0] != 0x600: raise ValueError('Excel format is too old')
    fm = {}; xf = []; sheets = []; ss = []; off = 0
    i = 0
    while i < len(recs):
        pos, t, d = recs[i]
        if t == 0x2F: raise ValueError('file has a password')
        elif t == 0x22: off = 1462 if d[0] else 0
        elif t == 0x41E: fm[struct.unpack_from('<H', d)[0]] = ustr(d, 2)
        elif t == 0xE0: xf.append(struct.unpack_from('<H', d, 2)[0])
        elif t == 0x85:
            n = d[6]; name = d[8:8+n*2].decode('utf-16le') if d[7] & 1 else d[8:8+n].decode('latin1')
            sheets.append((struct.unpack_from('<I', d)[0], d[4] & 3, d[5], name))
        elif t == 0xFC:
            parts = [d]
            while i + 1 < len(recs) and recs[i+1][1] == 0x3C: i += 1; parts.append(recs[i][2])
            ss = sst(parts)
        elif t == 0x0A: break
        i += 1
    dates = [isdate(k, fm.get(k)) for k in xf]; at = {r[0]: k for k, r in enumerate(recs)}; out = []
    for pos, hid, typ, name in sheets:
        if typ != 0: continue
        d = {}; k = at[pos] + 1; depth = 0; last = None
        while k < len(recs):
            _, t, r = recs[k]; k += 1
            if t == 0x809: depth += 1; continue
            if t == 0x0A:
                if not depth: break
                depth -= 1; continue
            if depth: continue
            if t in (0xFD, 0x203, 0x27E, 0x06, 0x204): y, c, x = struct.unpack_from('<HHH', r)
            if t == 0xFD: v = ('s', ss[struct.unpack_from('<I', r, 6)[0]])
            elif t == 0x204: v = ('s', ustr(r, 6))
            elif t == 0x203: v = num(struct.unpack_from('<d', r, 6)[0], dates[x], False, off)
            elif t == 0x27E: v = num(rk(struct.unpack_from('<I', r, 6)[0]), dates[x], False, off)
            elif t == 0x06:
                last = None
                if r[12:14] == b'\xff\xff':
                    if r[6] == 0: last = (y + 1, c + 1)
                    if r[6] == 2: d[y+1, c+1] = ('e', 'error')
                    continue
                v = num(struct.unpack_from('<d', r, 6)[0], dates[x], True, off)
            elif t == 0x207:
                if last: 
                    s = ustr(r, 0)
                    if s.strip(): d[last] = ('s', s)
                continue
            elif t == 0xBD:
                y, c = struct.unpack_from('<HH', r)
                for q in range((len(r) - 6)//6):
                    x, w = struct.unpack_from('<HI', r, 4 + q*6); d[y+1, c+1+q] = num(rk(w), dates[x], False, off)
                continue
            else: continue
            if str(v[1]).strip(): d[y+1, c+1] = v
        out.append((name, hid != 0, d))
    return out

def ustr(d, o):
    n, g = struct.unpack_from('<HB', d, o); o += 3
    if g & 8: o += 2
    if g & 4: o += 4
    return d[o:o+2*n].decode('utf-16le', 'replace') if g & 1 else d[o:o+n].decode('latin1')

def sst(parts):
    total = struct.unpack_from('<I', parts[0], 4)[0]; pi, o = 0, 8; out = []
    def take(n):
        nonlocal pi, o
        r = b''
        while n:
            if o >= len(parts[pi]): pi += 1; o = 0
            q = parts[pi][o:o+n]; r += q; o += len(q); n -= len(q)
        return r
    for _ in range(total):
        n, g = struct.unpack('<HB', take(3)); rt = struct.unpack('<H', take(2))[0] if g & 8 else 0; ex = struct.unpack('<I', take(4))[0] if g & 4 else 0
        s = ''
        while n:
            if o >= len(parts[pi]): pi += 1; g = parts[pi][0]; o = 1     # text that runs into the next record starts with a new flag byte
            w = 2 if g & 1 else 1; q = min(n, (len(parts[pi]) - o)//w)
            s += parts[pi][o:o+q*w].decode('utf-16le' if w == 2 else 'latin1', 'replace'); o += q*w; n -= q
        take(rt*4 + ex); out.append(s)
    return out

def read(path):
    # Take all the bytes at once and close the file, so nobody who is saving it has to wait.
    with open(path, 'rb') as f: data = f.read()
    return read_xlsx(data) if data[:2] == b'PK' else read_xls(data)
