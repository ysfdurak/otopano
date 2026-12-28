"""Şerit tanımını (RibbonXml) LibreOffice'te üretip dosyaya yazar; build_xlam.py bunu eklenti dosyasına koyar.
Kullanım: SCR=... python3 test/ar/serit_xml.py <çıktı.xml>"""
import os,subprocess,re,sys,pathlib,xml.etree.ElementTree as ET
R=pathlib.Path(__file__).resolve().parents[2];scr=os.environ.get('SCR','/tmp')
out=subprocess.run([sys.executable,str(R/'test/ar/runarsiv.py')],capture_output=True,text=True,env={**os.environ,'ARSBAS':str(R/'test/ar/serit.bas'),'SCR':scr}).stdout
m=re.search(r'^XML\|(.*)$',out,re.M)
if not m: print('şerit üretilemedi',out[-500:]);sys.exit(1)
xml=m.group(1).strip()
ET.fromstring(xml)  # bozuksa burada durur
pathlib.Path(sys.argv[1]).write_text('<?xml version="1.0" encoding="UTF-8"?>'+xml,encoding='utf-8')
print('şerit',len(xml),'bayt')
