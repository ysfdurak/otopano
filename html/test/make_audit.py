import openpyxl,pathlib
wb=openpyxl.Workbook();ws=wb.active;ws.title='Veri'
ws.append(['Ad','Sayi','Kat','Metin'])
for i in range(2,9):
    ws.append([f'x{i}',i*10,f'=B{i}*2',str(i*5)])
ws['C5']='=B5*3'
ws['B9']=0;ws['A9']='y';ws['C9']='=1/B9'
ws['E1']='Sabitli';ws['E2']='=B2*1.2'
ws.merge_cells('G1:H1');ws['G1']='birlesik'
h=wb.create_sheet('Gizli');h['A1']='k';h.sheet_state='hidden'
wb.save(pathlib.Path(__file__).parent/'fx2'/'denetim.xlsx')
