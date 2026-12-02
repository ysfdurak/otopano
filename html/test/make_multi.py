import openpyxl,random,pathlib,json,datetime as dt
from openpyxl.styles import PatternFill
random.seed(11)
wb=openpyxl.Workbook();il=['İstanbul','Ankara','İzmir','Bursa','Adana','Şanlıurfa']
def fill(ws,start,n):
    ws.append(['Tarih','Şehir','Kanal','Kod','Tutar'])
    out=[]
    for i in range(n):
        r=[start+dt.timedelta(days=i),random.choice(il),random.choice(['Web','Bayi']),random.choice(['A1','B2','C3']),round(random.uniform(10,900),2)]
        ws.append(r);out.append(r)
    return out
ws=wb.active;ws.title='Ocak';a=fill(ws,dt.date(2024,1,1),40)
ws2=wb.create_sheet('Subat');b=fill(ws2,dt.date(2024,2,1),25)
ws3=wb.create_sheet('Urunler');ws3.append(['Kod','Ad','Bölge']);[ws3.append(x) for x in [['A1','Kalem','Marmara'],['B2','Defter','Ege'],['C3','Lamba','Akdeniz']]]
ws4=wb.create_sheet('Not');ws4['A1']='Bu sayfa açıklamadır'
ws5=wb.create_sheet('Gizli');ws5.append(['X','Y']);ws5.append([1,2]);ws5.append([3,4]);ws5.sheet_state='hidden'
y=PatternFill('solid',fgColor='FFFFFF00')
for r in range(2,6): ws.cell(r,5).fill=y
ws3['E1']='=1/0';ws3['E2']='=SUM(A2:A3)'
root=pathlib.Path(__file__).parent/'fx2'
wb.save(root/'cok.xlsx')
json.dump({'ocak':len(a),'subat':len(b),'sumO':round(sum(x[4] for x in a),2),'sumS':round(sum(x[4] for x in b),2),'yellow':[4,round(sum(x[4] for x in a[:4]),2)]},open(pathlib.Path(__file__).parent/'multi_exp.json','w'))
