"""Tarayıcı çıktısı ile Excel eklentisinin grafik yardımcı hücreleri (60. sütundan sağ, başlık/ölçek/değer) aynı mı?
Kullanım: SCR=... python3 test/ar/runoz3.py > $SCR/runoz3.log; python3 test/ar/esit_grafik.py $SCR/runoz3.log"""
import sys,os,re,subprocess,pathlib,openpyxl
HERE=pathlib.Path(__file__).resolve().parent;HTML=HERE.parents[2]/'html'
log=open(sys.argv[1],encoding='utf-8',errors='replace').read();scr=os.environ.get('SCR') or __import__('tempfile').mkdtemp()
out=pathlib.Path(scr)/'esit';out.mkdir(exist_ok=True)
files=['1_satis.csv','2_toplama.csv','5_ik.csv']
subprocess.run(['node',str(HTML/'test'/'oz'/'esit_export.js'),str(out)]+files,check=True)
subprocess.run(['soffice','--headless','--convert-to','xlsx','--outdir',str(out/'calc')]+[str(out/(f.rsplit('.',1)[0]+'.xlsx')) for f in files],check=True,capture_output=True)
def num(s):
    s=str(s).strip().replace('−','-')
    if re.fullmatch(r'-?\d{1,3}(,\d{3})+',s): s=s.replace(',','')
    elif re.fullmatch(r'-?\d{1,3}(\.\d{3})+',s): s=s.replace('.','')
    elif re.fullmatch(r'-?\d+,\d+',s): s=s.replace(',','.')
    try: return round(float(s),2)
    except: return s
bad=0
for f in files:
    part=log.split('===== '+f)[1].split('=====')[0]
    vba={(int(r),int(c)):v for r,c,v in re.findall(r'^H\|(\d+),(\d+)\|(.*)$',part,re.M) if int(c)>=60}
    ws=openpyxl.load_workbook(out/'calc'/(f.rsplit('.',1)[0]+'.xlsx'),data_only=True).worksheets[0]
    js={(c.row,c.column):c.value for row in ws.iter_rows(min_row=1,max_row=80,min_col=60,max_col=90) for c in row if c.value not in (None,'')}
    keys=sorted(set(vba)|set(js));diff=[(k,vba.get(k),js.get(k)) for k in keys if num(vba.get(k,''))!=num(js.get(k,''))]
    print(f,'hucre',len(keys),'fark',len(diff),diff[:6]);bad+=len(diff)
print('TAMAM' if not bad else 'SORUN');sys.exit(1 if bad else 0)
