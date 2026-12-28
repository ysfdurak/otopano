import base64, pathlib
root = pathlib.Path(__file__).parent
src = root / 'src'
nm = root / 'node_modules'
def font():
    d = nm / '@fontsource-variable/schibsted-grotesk/files'
    latin = base64.b64encode((d/'schibsted-grotesk-latin-wght-normal.woff2').read_bytes()).decode()
    ext = base64.b64encode((d/'schibsted-grotesk-latin-ext-wght-normal.woff2').read_bytes()).decode()
    face = "@font-face{font-family:'Schibsted Grotesk';font-style:normal;font-display:swap;font-weight:400 900;src:url(data:font/woff2;base64,%s) format('woff2-variations');unicode-range:%s}"
    return face % (ext, 'U+0100-02BA,U+02BD-02C5,U+02C7-02CC,U+02CE-02D7,U+02DD-02FF,U+0304,U+0308,U+0329,U+1D00-1DBF,U+1E00-1E9F,U+1EF2-1EFF,U+2020,U+20A0-20AB,U+20AD-20B9,U+20BB-20C0,U+2113,U+2C60-2C7F,U+A720-A7FF') + \
           face % (latin, 'U+0000-00FF,U+0131,U+0152-0153,U+02BB-02BC,U+02C6,U+02DA,U+02DC,U+0304,U+0308,U+0329,U+2000-206F,U+20AC,U+2122,U+2191,U+2193,U+2212,U+2215,U+FEFF,U+FFFD')
def js(p):
    return pathlib.Path(p).read_text(encoding='utf-8').replace('</script', '<\\/script')
import re, json
_lib = (nm/'turkey-map-react/lib/index.js').read_text(encoding='utf-8')
_items = re.findall(r'\{id:"([^"]+)",plateNumber:(\d+),name:"([^"]+)",path:"([^"]+)"\}', _lib)
assert len(_items) == 81
_vb = re.search(r'viewBox:C=\{top:(-?\d+),left:(-?\d+),width:(\d+),height:(\d+)\}', _lib).groups()
trmap = 'const TR_MAP=' + json.dumps([{'plateNumber':int(p),'name':n,'path':d} for _,p,n,d in _items], ensure_ascii=False, separators=(',',':')) + ";\nconst TR_VIEWBOX='%s %s %s %s';" % (18,140,1014,451)
_tr = json.loads((nm/'i18n-iso-countries/langs/tr.json').read_text(encoding='utf-8'))['countries']
_en = json.loads((nm/'i18n-iso-countries/langs/en.json').read_text(encoding='utf-8'))['countries']
_cd = json.loads((nm/'i18n-iso-countries/codes.json').read_text(encoding='utf-8'))
_a2n = {c[0]: c[2] for c in _cd}
_num = lambda d: {_a2n[k]: v for k, v in d.items() if k in _a2n}
worldjs = 'const MAPDATA=' + (src/'mapdata.json').read_text(encoding='utf-8') + ';const WORLD_TOPO=' + (nm/'world-atlas/countries-110m.json').read_text(encoding='utf-8') + ';const COUNTRY_TR=' + json.dumps(_num(_tr), ensure_ascii=False) + ';const COUNTRY_EN=' + json.dumps(_num(_en), ensure_ascii=False) + ';\n' + js(nm/'topojson-client/dist/topojson-client.min.js')
html = (src/'index.template.html').read_text(encoding='utf-8')
for key, val in {
    '/*FONT*/': font(),
    '/*CSS*/': (src/'style.css').read_text(encoding='utf-8'),
    '/*XLSX*/': js(nm/'@e965/xlsx/dist/xlsx.full.min.js'),
    '/*CHART*/': js(nm/'chart.js/dist/chart.umd.js'),
    '/*DATA*/': js(src/'i18n.js')+'\nconst I18N_DICT='+json.dumps(json.loads((src/'i18n_en.json').read_text(encoding='utf-8')) if (src/'i18n_en.json').exists() else {},ensure_ascii=False)+';i18nInit(I18N_DICT);\n'+js(src/'ice-aktarma.js')+'\n'+js(src/'ortak-arayuz.js')+'\n'+js(src/'ortak-zaman.js')+'\n'+js(src/'data.js')+'\n'+js(src/'tidy.js')+'\n'+js(src/'denetim.js'),
    '/*FX*/': 'const ESLESME_SOZLUK='+json.dumps({k:v for k,v in json.loads((src/'eslesme_sozluk.json').read_text(encoding='utf-8')).items() if k!='aciklama'},ensure_ascii=False,separators=(',',':'))+';\n'+js(src/'fx.js'),
    '/*TOOLS*/': js(src/'tools.js'),
    '/*XL*/': js(src/'xl.js'),
    '/*IX*/': js(src/'ix.js'),
    '/*LIBS*/': js(nm/'qrcode-generator/dist/qrcode.js') + '\n;' + js(nm/'jsbarcode/dist/JsBarcode.all.min.js'),
    '/*TRMAP*/': trmap,
    '/*EXTRA*/': js(src/'extra.js'),
    '/*PERF*/': js(src/'perf.js'),
    '/*WORLD*/': worldjs,
    '/*CH2*/': js(src/'charts2.js')+'\n'+js(src/'charts3.js')+'\n'+js(src/'fx2.js')+'\n'+js(src/'ozet.js')+'\n'+js(src/'rolepick.js')+'\nconst OZ_TPLS='+json.dumps(json.loads((src/'oz_tpl.json').read_text(encoding='utf-8')),ensure_ascii=False)+';\n'+js(src/'oztpl.js')+'\n'+js(src/'ozxl.js')+'\n'+js(src/'ozplus.js'),
    '/*ARS*/': js(nm/'sql.js/dist/sql-wasm.js')+'\nconst SQLJS_WASM_B64="'+base64.b64encode((nm/'sql.js/dist/sql-wasm.wasm').read_bytes()).decode()+'";\n'+js(src/'arsiv_core.js')+'\n'+js(src/'arsiv.js'),
    '/*ASK*/': js(src/'ask.js'),
    '/*APP*/': js(src/'app.js')+'\n;try{i18nStart()}catch(e){console.error(e)}',
}.items():
    html = html.replace(key, val, 1)
# İçerik güvenlik politikası: dışarıya hiçbir istek yok, yalnız bu dosyadaki betikler (özetleriyle) çalışır
import hashlib
# Sürüm ve tarih tek yerde: package.json (eklenti de buradan okur, build_vba.py)
_pkg = json.loads((root/'package.json').read_text(encoding='utf-8'))
assert html.count('@SURUM@') == 1 and html.count('@TARIH@') == 1
html = html.replace('@SURUM@', _pkg['version']).replace('@TARIH@', _pkg['surumTarihi'])
html = html.replace('\r\n', '\n').replace('\r', '\n')
_h = []
for m in re.finditer(r'<script>(.*?)</script>', html, re.S):
    _h.append("'sha256-" + base64.b64encode(hashlib.sha256(m.group(1).encode('utf-8')).digest()).decode() + "'")
CSP = ("default-src 'none'; script-src 'wasm-unsafe-eval' " + ' '.join(_h) + "; style-src 'unsafe-inline'; img-src data: blob:; font-src data:; "
       "connect-src 'none'; media-src 'none'; object-src 'none'; frame-src 'none'; worker-src 'none'; base-uri 'none'; form-action 'none'")
html = html.replace('/*CSP*/', CSP, 1)
out = root / 'dist'
out.mkdir(exist_ok=True)
(out/'Otopano.html').write_text(html, encoding='utf-8')
# Kök dist/ kullanıcıya verilen kopyadır; her derlemede birlikte güncellenir (CI ikisini karşılaştırır).
(root.parent/'dist').mkdir(exist_ok=True)
(root.parent/'dist'/'Otopano.html').write_text(html, encoding='utf-8')
print((out/'Otopano.html').stat().st_size)
