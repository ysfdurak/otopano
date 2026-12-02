"""Test verileri: dağınık TR CSV, cp1254 CSV, EN CSV, başlık öncesi satırlı Excel, sadece kategori, geniş format."""
import random, datetime as dt, pathlib, openpyxl
out = pathlib.Path(__file__).parent / 'fixtures'; out.mkdir(exist_ok=True)
random.seed(7)
# 1) TR dağınık, ; ayraç, UTF-8
rows = ['Tarih;Şehir;Ürün Grubu;Müşteri No;Tutar;Oran']
d = dt.date(2024,1,1)
for i in range(600):
    dd = d + dt.timedelta(days=i % 300)
    city = random.choice(['İstanbul','istanbul','ISTANBUL','İzmir','IZMIR','Ankara','Ankara ','Bursa'])
    grp = random.choice(['A','B','C'])
    tut = round(random.uniform(100, 5000), 2)
    tuts = f"{tut:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.') + ' ₺'
    if i % 97 == 0: tuts = 'hata'
    if i % 53 == 0: tuts = ''
    oran = f"%{random.randint(1,40)}"
    rows.append(f"{dd.strftime('%d.%m.%Y')};{city};{grp};{1000+i};{tuts};{oran}")
rows += [rows[5], rows[6], 'Toplam;;;;1.000.000,00 ₺;']
(out/'tr_dagnik.csv').write_text('\n'.join(rows), encoding='utf-8')
# 2) cp1254 CSV Türkçe karakter
(out/'cp1254.csv').write_bytes('Bölge;Satış Adedi\nDoğu;12\nGüney;7\nİç Anadolu;33\nDoğu;8\n'.encode('cp1254'))
# 3) EN CSV, virgül, ABD tarihi, binlik virgül
rows = ['order_date,region,product,sales,price']
for i in range(240):
    day = dt.date(2023,1,15) + dt.timedelta(days=i*3)
    s = random.randint(900, 25000)
    rows.append(f'{day.month}/{day.day}/{day.year},{random.choice(["North","South","East"])},"Widget, {random.choice("ABCD")}","{s:,}",{random.uniform(1,99):.2f}')
(out/'en.csv').write_text('\n'.join(rows), encoding='utf-8')
# 4) Excel: üstte başlık metni, gerçek tarih/sayı hücreleri, iki sayfa
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Satışlar'
ws.append(['2024 Satış Raporu']); ws.append([])
ws.append(['Tarih','Kanal','Adet','Gelir'])
for i in range(120):
    ws.append([dt.datetime(2024,1,1)+dt.timedelta(days=i), random.choice(['Web','Mağaza']), random.randint(1,9), round(random.uniform(10,900),2)])
    ws.cell(row=ws.max_row, column=1).number_format = 'DD.MM.YYYY'
ws2 = wb.create_sheet('Personel'); ws2.append(['Ad','Departman','Yaş','Maaş'])
for i in range(40): ws2.append([f'Kişi {i}', random.choice(['Satış','İK','BT']), random.randint(22,60), random.randint(30000,120000)])
wb.create_sheet('Bos')
wb.save(out/'rapor.xlsx')
# 5) sadece kategori, 6) tek sayı sütunu, 7) boş, 8) XSS başlık/değer
(out/'kategori.csv').write_text('Renk,Beden\n'+'\n'.join(f"{random.choice(['Kırmızı','Mavi'])},{random.choice('SML')}" for _ in range(50)), encoding='utf-8')
(out/'tek_sayi.csv').write_text('Değer\n'+'\n'.join(str(random.gauss(50,10)) for _ in range(200)), encoding='utf-8')
(out/'bos.csv').write_text('', encoding='utf-8')
(out/'xss.csv').write_text('<img src=x onerror=window.__xss=1>,Tutar\n'+'\n'.join(f'<img src=x onerror=window.__xss=1>{i%3},{i}' for i in range(30)), encoding='utf-8')
(out/'genis.csv').write_text('Ürün,Ocak,Şubat,Mart,Nisan\nA,1,2,3,4\nB,5,6,7,8\nC,2,2,9,1\n', encoding='utf-8')
