import json,math,datetime as dt
scr='/tmp/claude-0/-home-claude/2a38acc1-1909-5fe4-b964-49ff50be0a55/scratchpad'
rows=json.load(open(scr+'/of_rows.json'));g=json.load(open(scr+'/of_grid.json'))
h=g[0];d=g[1:31];tot=g[31] if len(g)>31 else None
print(h)
ix={n:i for i,n in enumerate(h)}
cat={'K1':'Ofis','K2':'Ofis','K3':'Ev'};ad={'Ofis':'K1','Ev':'K3'}
bad=0
def chk(name,fn):
    global bad
    col=ix[name];miss=0
    for r,o in zip(rows,d):
        e=fn(r);v=o[col]
        ok=(abs(v-e)<1e-6) if isinstance(e,(int,float)) and isinstance(v,(int,float)) else v==e
        if not ok: miss+=1;last=(v,e)
    print(f'{name}:', 'OK' if not miss else f'{miss} FARK {last}');bad+=miss
B=lambda r:r[1]
sumB={};cntB={}
for r in rows: sumB[B(r)]=sumB.get(B(r),0)+r[4];cntB[B(r)]=cntB.get(B(r),0)+1
total=sum(r[4] for r in rows)
chk('Kategori',lambda r:cat.get(r[2],''))
chk('Toplam Tutar',lambda r:sumB[B(r)])
chk('Kayıt sayısı',lambda r:cntB[B(r)])
chk('Ortalama Tutar',lambda r:sumB[B(r)]/cntB[B(r)])
chk('Durum',lambda r:'Yuksek' if r[4]>1000 else 'Dusuk')
chk('Iki',lambda r:'Evet' if r[4]>1000 and r[1]=='Ege' else 'Hayir')
chk('Not (temiz)',lambda r:'a b')
chk('Bolge + Kod',lambda r:r[1]+' - '+r[2])
base=dt.date(1899,12,30)
chk('Tarih yıl',lambda r:(base+dt.timedelta(days=r[0])).year)
chk('Tutar (yuvarlanmış)',lambda r:math.floor(r[4]+.5))
chk('Tutar payı',lambda r:r[4]/total)
chk('Tutar değişim',lambda r:r[4]/r[3]-1)
run=[];s=0
for r in rows: s+=r[3];run.append(s)
pos={id(r):i for i,r in enumerate(rows)}
chk('Adet birikimli',lambda r:run[pos[id(r)]])
chk('Fark (gün)',lambda r:45)
print('kod2 (bulunamazsa yok)',set(o[ix['Kod 2']] for o in d))
print('sol arama',[(o[ix['Kategori']],o[ix['Kod 3']]) for o in d[:6]] if 'Kod 3' in ix else None)
print('toplam satiri',tot[:1],tot[ix['Tutar']] if tot else None,'beklenen',round(total,2))
print('FARK',bad)
