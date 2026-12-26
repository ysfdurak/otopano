"""Şerit: komut kaybı yok, bölümler ve menüler sade. LibreOffice'te RibbonXml() üretilir, XML ayrıştırılır.
Kullanım: SCR=... python3 test/ar/serit_kontrol.py"""
import os,subprocess,re,sys,pathlib,xml.etree.ElementTree as ET
R=pathlib.Path(__file__).resolve().parents[2];scr=os.environ.get('SCR','/tmp')
out=subprocess.run(['python3',str(R/'test/ar/runarsiv.py')],capture_output=True,text=True,env={**os.environ,'ARSBAS':str(R/'test/ar/serit.bas'),'SCR':scr}).stdout
ns='{http://schemas.microsoft.com/office/2006/01/customui}'
bad=0
for tag in ['XML','XMLEN']:
    m=re.search(r'^%s\|(.*)$'%tag,out,re.M)
    if not m: print('XML yok',out[-500:]);sys.exit(1)
    root=ET.fromstring(m.group(1))
    tags=[b.get('tag') for b in root.iter(ns+'button')]
    groups=root.iter(ns+'group')
    print(tag,'düğme',len(tags),'tekil',len(set(tags)))
    for g in root.find(ns+'ribbon').find(ns+'tabs').find(ns+'tab'):
        top=[c for c in g]
        print(' ',g.get('id'),'üst öğe',len(top),[ (c.tag.replace(ns,''),len(list(c.iter(ns+'button')))) for c in top])
    et_s=[x.get('label') for x in root.iter(ns+'labelControl') if x.get('id')=='otoSurum']
    if len(et_s)!=1 or not re.match(r'^\d+\.\d+\.\d+ - \d\d\.\d\d\.\d{4}$',et_s[0]): bad+=1;print('şeritte sürüm yok',et_s)
    if tags.count('X_YeniSurum')!=1: bad+=1;print('şeritte "Yeni sürüm var mı?" yok')
    # Aynı komut şeritte iki yerde olmaz (tek istisna: Eşleşme düğmesinin kendisi ve altındaki ilk satır)
    cift=sorted({t for t in tags if tags.count(t)>1}-{'F_EslesmeKontrol'})
    if cift: bad+=1;print('aynı komut iki yerde',cift)
    esl=[b.get('tag') for sb in root.iter(ns+'splitButton') for b in sb.iter(ns+'button')]
    if esl!=['F_EslesmeKontrol','F_EslesmeKontrol','F_EslesmeUygula','F_EslesmeGeriAl']: bad+=1;print('eşleşmenin üç komutu tek düğmede değil',esl)
    # Menü grupları komut listesindeki sıra numarasıyla tanımlı: araya komut eklenince bütün gruplar kayar (26 Aralık 2026).
    # Hangi komutun hangi komutlarla aynı menüde durduğu dosyada saklanır; bilerek değiştiyse SERIT_YAZ=1 ile yenilenir.
    if tag=='XML':
        import json
        def gez(e,ac):
            kendi=sorted(c.get('tag') for c in e if c.tag==ns+'button')
            if kendi: ac.append(kendi)
            for c in e:
                if c.tag!=ns+'button': gez(c,ac)
            return ac
        gruplar=sorted(gez(root,[]));dosya=R/'test/ar/serit_gruplar.json'
        if os.environ.get('SERIT_YAZ'): dosya.write_text(json.dumps(gruplar,ensure_ascii=False,indent=0)+'\n',encoding='utf-8')
        eski=json.loads(dosya.read_text(encoding='utf-8')) if dosya.exists() else None
        if eski!=gruplar:
            bad+=1;print('menü grupları değişti (komut araya mı eklendi?)')
            for g in gruplar:
                if eski is not None and g not in eski: print('   yeni ya da kaymış:',g[:8])
    if tag=='XML': trT=set(tags)
    else:
        if set(tags)!=trT: bad+=1;print('TR/EN komut farkı',set(tags)^trT)
# Dil düğmesi: etiket sözlüğü İngilizce açıkken kurulsa da Türkçe kalmalı, Türkçe'ye dönünce bütün gruplar dönmeli
et=re.findall(r'^ETIKET\|(en|tr)\|([^|]*)\|(.*)$',out,re.M)
for dil,i,v in et:
    print(' ',dil,i,v)
    if dil=='en':
        tr,en=v.split('|',1)
        if tr!='Pano' or en!='Dashboard': bad+=1;print('  sözlük Türkçe değil ya da çeviri yok',i)
    else:
        en_v=[x[2].split('|')[1] for x in et if x[0]=='en' and x[1]==i][0]
        if v!='Pano': bad+=1;print('  Türkçeye dönmedi',i)
if not et: bad+=1;print('etiket çıktısı yok')
exp=os.environ.get('BEKLENEN')
if exp and len(trT)!=int(exp): bad+=1;print('beklenen komut',exp)
print('TAMAM' if not bad else 'FARK');sys.exit(1 if bad else 0)
