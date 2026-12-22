"""rapor.js için doğru cevaplar: programdan bağımsız, dosyadaki hücrelerden hesaplanır."""
import openpyxl,json,pathlib
D=pathlib.Path(__file__).parent/'rapor'
ws=lambda f:openpyxl.load_workbook(D/f).active
r=[[c.value for c in x] for x in ws('genis_aylar.xlsx').iter_rows(min_row=4,max_row=19)]
i=[[c.value for c in x] for x in ws('iki_baslik.xlsx').iter_rows(min_row=3)]
p=[[c.value for c in x] for x in ws('plan_fiili.xlsx').iter_rows(min_row=4) if 'oplam' not in x[0].value]
y=[[c.value for c in x] for x in ws('yillar.xlsx').iter_rows(min_row=2)]
u=[x[6].value for x in ws('ustbilgili.xlsx').iter_rows(min_row=6) if x[6].value is not None]
e=[x[2].value for x in ws('personel.xlsx').iter_rows(min_row=2)]
import datetime as T
t=lambda s:T.datetime.strptime(s,'%d.%m.%Y')
q=[[c.value for c in x] for x in ws('proje.xlsx').iter_rows(min_row=2)]
ref=max(t(x[2]) for x in q)
print(json.dumps({'genis':{'ekim':sum(x[11] for x in r),'toplam':sum(sum(x[2:12]) for x in r)},
 'iki':{'son':sum(x[7] for x in i),'izmir':sum(x[7] for x in i[6:9])},'plan':{'fiili':sum(sum(x[3:10:2]) for x in p)},
 'yil':{'son':sum(x[4] for x in y)},'ust':{'sure':sum(t.hour*60+t.minute for t in u)},'proje':{'yakin':sum(1 for x in q if x[5]!='Bitti' and (t(x[3])-ref).days<=30)},'per':{'yas':f'{sum(e)/len(e):.2f}'.rstrip('0').rstrip('.').replace('.',',')}}))
