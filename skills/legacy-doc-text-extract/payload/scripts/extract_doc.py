# -*- coding: utf-8 -*-
"""Extract plain text from a Word 97-2003 (.doc, OLE2) file via the piece table."""
import struct
import sys
import olefile


def extract(path):
    ole = olefile.OleFileIO(path)
    wd = ole.openstream('WordDocument').read()

    # --- FIB base ---
    wIdent, nFib = struct.unpack_from('<HH', wd, 0)
    flags = struct.unpack_from('<H', wd, 0x0A)[0]
    fWhichTblStm = (flags >> 9) & 1
    tbl_name = '1Table' if fWhichTblStm else '0Table'

    # --- FibRgFcLcb97 starts after base(32) + csw(2) + rgW97 + cslw(2) + rgLw97 ---
    csw = struct.unpack_from('<H', wd, 32)[0]
    off = 34 + csw * 2
    cslw = struct.unpack_from('<H', wd, off)[0]
    off += 2 + cslw * 4
    cbRgFcLcb = struct.unpack_from('<H', wd, off)[0]
    rgFcLcb_off = off + 2
    # fcClx is the 33rd FC/LCB pair (index 33) -> byte offset 33*8 within FibRgFcLcb97
    fcClx, lcbClx = struct.unpack_from('<II', wd, rgFcLcb_off + 33 * 8)

    tbl = ole.openstream(tbl_name).read()
    clx = tbl[fcClx:fcClx + lcbClx]

    # --- walk Clx: Prc entries (0x01) then Pcdt (0x02) ---
    i = 0
    pcdt = None
    while i < len(clx):
        t = clx[i]
        if t == 1:
            cb = struct.unpack_from('<h', clx, i + 1)[0]
            i += 3 + cb
        elif t == 2:
            lcb = struct.unpack_from('<I', clx, i + 1)[0]
            pcdt = clx[i + 5:i + 5 + lcb]
            break
        else:
            break
    if pcdt is None:
        raise RuntimeError('no Pcdt found')

    n = (len(pcdt) - 4) // 12  # (n+1) CPs + n PCDs
    cps = list(struct.unpack_from('<%dI' % (n + 1), pcdt, 0))

    out = []
    pcd_base = (n + 1) * 4
    for k in range(n):
        pcd = pcdt[pcd_base + k * 8: pcd_base + k * 8 + 8]
        fc = struct.unpack_from('<I', pcd, 2)[0]
        compressed = bool(fc & 0x40000000)
        fc = fc & 0x3FFFFFFF
        nchars = cps[k + 1] - cps[k]
        if compressed:
            raw = wd[fc // 2: fc // 2 + nchars]
            s = raw.decode('cp1252', errors='replace')
        else:
            raw = wd[fc: fc + nchars * 2]
            s = raw.decode('utf-16-le', errors='replace')
        out.append(s)

    text = ''.join(out)

    # --- cleanup: Word control chars ---
    reps = {
        '\r': '\n', '\x07': '\t', '\x0b': '\n', '\x0c': '\n',
        '\x1e': '-', '\x1f': '', '\x13': '', '\x14': '', '\x15': '',
        '\x01': '', '\x02': '', '\x05': '', '\x08': '',
        '\u3000': ' ',
    }
    for a, b in reps.items():
        text = text.replace(a, b)
    # drop remaining C0/C1 controls except newline/tab
    text = ''.join(ch for ch in text if ch >= ' ' or ch in '\n\t')
    lines = [ln.rstrip() for ln in text.split('\n')]
    # collapse >2 blank lines
    res, blank = [], 0
    for ln in lines:
        if ln.strip() == '':
            blank += 1
            if blank > 2:
                continue
        else:
            blank = 0
        res.append(ln)
    return '\n'.join(res)


if __name__ == '__main__':
    src = sys.argv[1]
    dst = sys.argv[2]
    t = extract(src)
    with open(dst, 'w', encoding='utf-8') as f:
        f.write(t)
    print('chars:', len(t))
    print('lines:', t.count('\n') + 1)
