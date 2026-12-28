"""dist/Otopano.bas -> dist/Otopano.xlam, Excel olmadan.

Neden: kurulum paketi hazır eklenti dosyası içermiyordu; ilk kullanıcı Alt+F11 ile .bas içe aktarıp Otopano_Kur
çalıştırmak zorundaydı. Bu betik eklenti dosyasını kaynaktan üretir; Kur.cmd çift tıkla kurar.

Nasıl: .xlam bir zip'tir; makrolar içindeki xl/vbaProject.bin dosyasında durur. O dosya bir "bileşik dosya"dır
(MS-CFB: içinde klasör ve akışlar olan küçük bir dosya sistemi) ve içindeki modül metni MS-OVBA ile sıkıştırılır.
Derlenmiş kod (p-code) yazılmaz: _VBA_PROJECT akışındaki sürüm 0xFFFF verilince Excel açılışta kaynaktan derler.

Sıkıştırma: belirtimdeki yöntemin aynısı (geriye bakıp tekrar eden diziyi kopyalama); sıkışmayan parça ham yazılır.

Doğrulama: test/xlam_kontrol.py dosyayı bağımsız okuyucularla (olefile, kendi çözücüsü) geri okur ve modül metninin
.bas ile bayt bayt aynı olduğunu denetler. Gerçek Excel'de açılması ayrıca elle denenir (DURUM.md).

Kullanım: python3 excel/build_xlam.py [serit.xml]   (serit.xml verilmezse şerit eklenmez)
"""
import io, pathlib, struct, sys, uuid, zipfile

R = pathlib.Path(__file__).resolve().parent
NOSTREAM = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
FATSECT = 0xFFFFFFFD
FREESECT = 0xFFFFFFFF


# ---------- MS-OVBA sıkıştırma (2.4.1) ----------
def _chunk(part: bytes) -> bytes:
    """Bir parçayı (en çok 4096 bayt) sıkıştırır: 8 belirteçlik gruplar, her grubun başında bayrak baytı.
    Belirteç ya düz bayttır ya da "şu kadar geriden şu kadar bayt kopyala" (2 bayt)."""
    n = len(part)
    seen = {}  # 3 baytlık dizi -> o diziyle başlayan konumlar
    out = bytearray()
    p = 0
    while p < n:
        flag = 0
        grp = bytearray()
        for bit in range(8):
            if p >= n:
                break
            bc = max((p - 1).bit_length(), 4) if p else 4
            maxlen = (0xFFFF >> bc) + 3
            best, bestpos = 0, 0
            key = part[p:p + 3]
            if len(key) == 3:
                for c in reversed(seen.get(key, ())[-64:]):
                    ln = 3
                    lim = min(maxlen, n - p)
                    while ln < lim and part[c + ln] == part[p + ln]:
                        ln += 1
                    if ln > best:
                        best, bestpos = ln, c
                        if ln == lim:
                            break
            step = best if best >= 3 else 1
            if best >= 3:
                flag |= 1 << bit
                grp += struct.pack('<H', ((p - bestpos - 1) << (16 - bc)) | (best - 3))
            else:
                grp.append(part[p])
            for q in range(p, p + step):
                k = part[q:q + 3]
                if len(k) == 3:
                    seen.setdefault(k, []).append(q)
            p += step
        out.append(flag)
        out += grp
    return bytes(out)


def ovba_compress(data: bytes) -> bytes:
    out = bytearray(b'\x01')  # imza
    for i in range(0, len(data), 4096):
        part = data[i:i + 4096]
        body = _chunk(part)
        if len(body) <= 4096:
            # Başlık: bit 0-11 = (gövde + 2 bayt başlık) - 3, bit 12-14 = 0b011, bit 15 = 1 (sıkıştırılmış)
            out += struct.pack('<H', (len(body) + 2 - 3) | 0x3000 | 0x8000) + body
        else:
            # Sıkışmayan parça ham yazılır; ham parça tam 4096 bayt olmak zorundadır
            assert len(part) == 4096, 'son parça sıkışmadı; ham yazılamaz'
            out += struct.pack('<H', 0x0FFF | 0x3000) + part
    return bytes(out)


def ovba_decompress(data: bytes) -> bytes:
    """Yalnız denetim için: genel çözücü (kopya belirteçlerini de çözer)."""
    assert data[0] == 1
    out = bytearray()
    p = 1
    while p < len(data):
        (h,) = struct.unpack_from('<H', data, p)
        size = (h & 0x0FFF) + 3
        end = p + size
        p += 2
        start = len(out)
        if not (h & 0x8000):
            out += data[p:p + 4096]
            p = end
            continue
        while p < end:
            flag = data[p]
            p += 1
            for bit in range(8):
                if p >= end:
                    break
                if flag & (1 << bit):
                    (tok,) = struct.unpack_from('<H', data, p)
                    p += 2
                    d = len(out) - start
                    bc = max((d - 1).bit_length(), 4)
                    ln = (tok & (0xFFFF >> bc)) + 3
                    off = (tok >> (16 - bc)) + 1
                    for _ in range(ln):
                        out.append(out[-off])
                else:
                    out.append(data[p])
                    p += 1
    return bytes(out)


# ---------- MS-OVBA 2.4.3: PROJECT akışındaki CMG / DPB / GC değerleri ----------
def ovba_encrypt(data: bytes, project_id: str, seed: int = 0x5A) -> str:
    key = sum(project_id.encode('ascii')) & 0xFF
    ver = 2
    out = [seed, seed ^ ver, seed ^ key]
    unenc, e1, e2 = key, seed ^ key, seed ^ ver
    ignored = (seed & 6) // 2
    for b in [0x07] * ignored + list(struct.pack('<I', len(data))) + list(data):
        enc = b ^ ((e2 + unenc) & 0xFF)
        out.append(enc)
        e2, e1, unenc = e1, enc, b
    return ''.join('%02X' % x for x in out)


# ---------- dir akışı (2.3.4.2) ----------
def rec(i, payload=b''):
    return struct.pack('<HI', i, len(payload)) + payload


def dir_stream(project, modules, codepage=1252):
    enc = 'cp%d' % codepage
    u = lambda s: s.encode('utf-16-le')
    d = b''
    d += rec(0x0001, struct.pack('<I', 3))           # SYSKIND: Win64 (32 bit Excel de okur)
    d += rec(0x0002, struct.pack('<I', 0x0409))      # LCID
    d += rec(0x0014, struct.pack('<I', 0x0409))      # LCIDINVOKE
    d += rec(0x0003, struct.pack('<H', codepage))    # CODEPAGE
    d += rec(0x0004, project.encode(enc))            # NAME
    d += rec(0x0005) + rec(0x0040)                   # DOCSTRING (boş) + unicode
    d += rec(0x0006) + rec(0x003D)                   # HELPFILEPATH
    d += rec(0x0007, struct.pack('<I', 0))           # HELPCONTEXT
    d += rec(0x0008, struct.pack('<I', 0))           # LIBFLAGS
    d += struct.pack('<HIIH', 0x0009, 4, 1, 0)       # VERSION: boy alanı 4 sabit, büyük sürüm 4 bayt, küçük 2 bayt
    d += rec(0x000C) + rec(0x003C)                   # CONSTANTS
    # Başvurular: Excel'in yeni kitaba kendiliğinden koyduğu dört kitaplık. Excel bunları kimlikle (GUID) bulur;
    # yol yalnız ipucudur. Excel 1.9 / Office 2.8 = Office 2016 ve sonrası (Kur.ps1 de 16.0 anahtarına yazar).
    for name, libid in REFS:
        lb = libid.encode(enc)
        d += rec(0x0016, name.encode(enc)) + rec(0x003E, u(name))
        d += rec(0x000D, struct.pack('<I', len(lb)) + lb + struct.pack('<IH', 0, 0))
    d += rec(0x000F, struct.pack('<H', len(modules)))  # MODULES
    d += rec(0x0013, struct.pack('<H', 0xFFFF))        # COOKIE
    for nm, kind, _ in modules:
        d += rec(0x0019, nm.encode(enc)) + rec(0x0047, u(nm))
        d += rec(0x001A, nm.encode(enc)) + rec(0x0032, u(nm))
        d += rec(0x001C) + rec(0x0048)
        d += rec(0x0031, struct.pack('<I', 0))         # metin akışın başında başlar (derlenmiş kod yok)
        d += rec(0x001E, struct.pack('<I', 0))
        d += rec(0x002C, struct.pack('<H', 0xFFFF))
        d += rec(0x0021 if kind == 'std' else 0x0022)
        d += rec(0x002B)
    d += rec(0x0010)
    return d


REFS = [
    ('VBA', '*\\G{000204EF-0000-0000-C000-000000000046}#4.2#9#C:\\Program Files\\Common Files\\Microsoft Shared\\VBA\\VBA7.1\\VBE7.DLL#Visual Basic For Applications'),
    ('Excel', '*\\G{00020813-0000-0000-C000-000000000046}#1.9#0#C:\\Program Files\\Microsoft Office\\root\\Office16\\EXCEL.EXE#Microsoft Excel 16.0 Object Library'),
    ('stdole', '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation'),
    ('Office', '*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.8#0#C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL#Microsoft Office 16.0 Object Library'),
]

DOC_ATTR = ('Attribute VB_Name = "%s"\r\nAttribute VB_Base = "0{%s}"\r\nAttribute VB_GlobalNameSpace = False\r\n'
            'Attribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\n'
            'Attribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = True\r\n')


# ---------- MS-CFB yazıcı (sürüm 3: 512 baytlık dilimler) ----------
def _key(name):
    return (len(name.encode('utf-16-le')), name.upper())


def cfb_write(tree):
    """tree: {'ad': bayt | {alt ağaç}}. Kök klasörün içeriğinden bileşik dosya üretir."""
    entries = [dict(name='Root Entry', type=5, child=NOSTREAM, left=NOSTREAM, right=NOSTREAM, data=None, color=1)]

    def add(node, parent):
        kids = []
        for nm in sorted(node, key=_key):
            v = node[nm]
            e = dict(name=nm, type=1 if isinstance(v, dict) else 2, child=NOSTREAM, left=NOSTREAM, right=NOSTREAM,
                     data=None if isinstance(v, dict) else bytes(v), color=1)
            entries.append(e)
            kids.append(len(entries) - 1)
            if isinstance(v, dict):
                add(v, len(entries) - 1)
        # Kardeşler kırmızı-siyah ağaçta durur. Dengeli ikili ağaç kurulur; en alt (eksik) kat kırmızı, gerisi siyah:
        # böylece her yolda aynı sayıda siyah düğüm olur.
        depth_full = (len(kids) + 1).bit_length() - 1 if kids else 0

        def build(lo, hi, depth):
            if lo > hi:
                return NOSTREAM
            mid = (lo + hi) // 2
            e = entries[kids[mid]]
            e['color'] = 0 if depth >= depth_full else 1
            e['left'] = build(lo, mid - 1, depth + 1)
            e['right'] = build(mid + 1, hi, depth + 1)
            return kids[mid]

        entries[parent]['child'] = build(0, len(kids) - 1, 0)

    add(tree, 0)
    SEC, MINI, CUT = 512, 64, 4096
    streams = [e for e in entries if e['type'] == 2]
    small = [e for e in streams if len(e['data']) < CUT]
    big = [e for e in streams if len(e['data']) >= CUT]
    # Küçük akışlar: mini akışın içinde 64 baytlık dilimler
    mini = bytearray()
    minifat = []
    for e in small:
        n = (len(e['data']) + MINI - 1) // MINI
        if n == 0:
            e['start'] = ENDOFCHAIN
            continue
        first = len(mini) // MINI
        e['start'] = first
        mini += e['data'] + b'\0' * (n * MINI - len(e['data']))
        minifat += [first + k + 1 for k in range(n - 1)] + [ENDOFCHAIN]
    nsec = lambda nbytes: (nbytes + SEC - 1) // SEC
    n_dir = nsec(len(entries) * 128)
    n_minifat = nsec(len(minifat) * 4)
    n_mini = nsec(len(mini))
    n_big = sum(nsec(len(e['data'])) for e in big)
    n_fat = 1
    while n_fat * (SEC // 4) < n_fat + n_dir + n_minifat + n_mini + n_big:
        n_fat += 1
    assert n_fat <= 109, 'dosya DIFAT gerektirecek kadar büyük'
    fat = [FATSECT] * n_fat
    pos = n_fat

    def chain(n):
        nonlocal pos
        if n == 0:
            return ENDOFCHAIN
        first = pos
        fat.extend([first + k + 1 for k in range(n - 1)] + [ENDOFCHAIN])
        pos += n
        return first

    dir_start = chain(n_dir)
    minifat_start = chain(n_minifat)
    mini_start = chain(n_mini)
    for e in big:
        e['start'] = chain(nsec(len(e['data'])))
    entries[0]['start'] = mini_start
    entries[0]['size'] = len(mini)
    out = io.BytesIO()
    hdr = bytearray(512)
    hdr[0:8] = bytes.fromhex('D0CF11E0A1B11AE1')
    struct.pack_into('<HHHHH', hdr, 24, 0x003E, 0x0003, 0xFFFE, 9, 6)
    struct.pack_into('<III', hdr, 40, 0, n_fat, dir_start)
    struct.pack_into('<III', hdr, 52, 0, CUT, minifat_start if n_minifat else ENDOFCHAIN)
    struct.pack_into('<III', hdr, 64, n_minifat, ENDOFCHAIN, 0)
    for k in range(109):
        struct.pack_into('<I', hdr, 76 + 4 * k, k if k < n_fat else FREESECT)
    out.write(hdr)
    fat += [FREESECT] * (n_fat * (SEC // 4) - len(fat))
    out.write(struct.pack('<%dI' % len(fat), *fat))
    d = bytearray()
    for e in entries:
        nm = e['name'].encode('utf-16-le')
        assert len(nm) <= 62
        ent = bytearray(128)
        ent[0:len(nm)] = nm
        struct.pack_into('<HBB', ent, 64, len(nm) + 2, e['type'], e['color'])
        struct.pack_into('<III', ent, 68, e['left'], e['right'], e['child'])
        if e['type'] == 2:
            struct.pack_into('<IQ', ent, 116, e.get('start', ENDOFCHAIN) if len(e['data']) else ENDOFCHAIN, len(e['data']))
        elif e['type'] == 5:
            struct.pack_into('<IQ', ent, 116, e['start'], e['size'])
        d += ent
    while len(d) % SEC:
        ent = bytearray(128)
        struct.pack_into('<III', ent, 68, NOSTREAM, NOSTREAM, NOSTREAM)
        d += ent
    out.write(d)
    mf = minifat + [FREESECT] * (n_minifat * (SEC // 4) - len(minifat))
    out.write(struct.pack('<%dI' % len(mf), *mf))
    out.write(bytes(mini) + b'\0' * (n_mini * SEC - len(mini)))
    for e in big:
        out.write(e['data'] + b'\0' * (nsec(len(e['data'])) * SEC - len(e['data'])))
    return out.getvalue()


# ---------- vbaProject.bin ----------
def vba_project(bas_text: str, module='Otopano', project='VBAProject', project_id=None):
    pid = project_id or '{' + str(uuid.uuid5(uuid.NAMESPACE_URL, 'https://github.com/ysfdurak/otopano')).upper() + '}'
    src = bas_text.encode('cp1252')  # kaynak yalnız ASCII'dir (derleme bunu denetler)
    mods = [('ThisWorkbook', 'doc', (DOC_ATTR % ('ThisWorkbook', '00020819-0000-0000-C000-000000000046')).encode('ascii')),
            ('Sheet1', 'doc', (DOC_ATTR % ('Sheet1', '00020820-0000-0000-C000-000000000046')).encode('ascii')),
            (module, 'std', src)]
    proj = ('ID="%s"\r\nDocument=ThisWorkbook/&H00000000\r\nDocument=Sheet1/&H00000000\r\nModule=%s\r\nName="%s"\r\n'
            'HelpContextID="0"\r\nVersionCompatible32="393222000"\r\nCMG="%s"\r\nDPB="%s"\r\nGC="%s"\r\n\r\n'
            '[Host Extender Info]\r\n&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n\r\n'
            '[Workspace]\r\nThisWorkbook=0, 0, 0, 0, C\r\nSheet1=0, 0, 0, 0, C\r\n%s=0, 0, 0, 0, \r\n') % (
        pid, module, project, ovba_encrypt(b'\0\0\0\0', pid), ovba_encrypt(b'\0', pid), ovba_encrypt(b'\xff', pid), module)
    wm = b''.join(n.encode('ascii') + b'\0' + n.encode('utf-16-le') + b'\0\0' for n, _, _ in mods) + b'\0\0'
    vba = {'dir': ovba_compress(dir_stream(project, mods)), '_VBA_PROJECT': bytes.fromhex('CC61FFFF000000')}
    for n, _, s in mods:
        vba[n] = ovba_compress(s)
    return cfb_write({'VBA': vba, 'PROJECT': proj.encode('ascii'), 'PROJECTwm': wm})


# ---------- .xlam ----------
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PREL = 'http://schemas.openxmlformats.org/package/2006/relationships'
X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def xlam(bas_text: str, ribbon_xml: str = ''):
    parts = {
        '[Content_Types].xml': X + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.addin.macroEnabled.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '</Types>',
        '_rels/.rels': X + '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/officeDocument" Target="xl/workbook.xml"/>%s</Relationships>' % (
            PREL, REL, '<Relationship Id="rIdOto" Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" Target="customUI/customUI.xml"/>' if ribbon_xml else ''),
        'xl/workbook.xml': X + '<workbook xmlns="%s" xmlns:r="%s"><workbookPr codeName="ThisWorkbook"/><bookViews><workbookView/></bookViews>'
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>' % (NS, REL),
        'xl/_rels/workbook.xml.rels': X + '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="%s/styles" Target="styles.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>' % (PREL, REL, REL),
        'xl/worksheets/sheet1.xml': X + '<worksheet xmlns="%s"><sheetPr codeName="Sheet1"/><sheetData/></worksheet>' % NS,
        'xl/styles.xml': X + '<styleSheet xmlns="%s"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>' % NS,
    }
    if ribbon_xml:
        parts['customUI/customUI.xml'] = ribbon_xml
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, text in parts.items():
            # Sabit tarih: aynı kaynaktan her seferinde bayt bayt aynı dosya çıkar (SHA256 karşılaştırılabilir)
            zi = zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0))
            zi.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(zi, text.encode('utf-8'))
        zi = zipfile.ZipInfo('xl/vbaProject.bin', (2026, 1, 1, 0, 0, 0))
        zi.compress_type = zipfile.ZIP_DEFLATED
        z.writestr(zi, vba_project(bas_text))
    return buf.getvalue()


if __name__ == '__main__':
    bas = (R.parent / 'dist/Otopano.bas').read_bytes()
    text = bas.decode('ascii')  # ASCII dışı karakter varsa burada durur
    rib = pathlib.Path(sys.argv[1]).read_text(encoding='utf-8') if len(sys.argv) > 1 else ''
    out = R.parent / 'dist/Otopano.xlam'
    out.write_bytes(xlam(text, rib))
    print('xlam', out.stat().st_size, 'şerit', 'var' if rib else 'yok')
