# -*- coding: utf-8 -*-
"""Otopano makrosuz formül paketi: =OTO.xxx LAMBDA tanımları.
Tek kaynak: eklenti (Names.Add), kılavuz sayfası, satır içi REGEX yolu ve testler buradan üretilir.
Alanlar: ad, parametreler (kullanıcıya gösterilen), formül (=LAMBDA...), açıklama, örnek ifade, beklenen, kategori.
Beklenen değerde tablo: satırlar ';' sütunlar ',' ile; sayı noktalı yazılır.
Sıra önemli: bağımlı tanım, kullandığı tanımdan sonra gelir.
"""
MOJI_FROM='|'.join(['Ä±','Ä°','ÅŸ','Åž','ÄŸ','Äž','Ã¼','Ãœ','Ã¶','Ã–','Ã§','Ã‡','ð','Ð','ý','Ý','þ','Þ'])
MOJI_TO='|'.join(['ı','İ','ş','Ş','ğ','Ğ','ü','Ü','ö','Ö','ç','Ç','ğ','Ğ','ı','İ','ş','Ş'])
CL='[\\s().-]*'
DEFS=[
# --- Metin ---
('OTO.BUYUK','metin','=LAMBDA(metin,UPPER(SUBSTITUTE(SUBSTITUTE(metin,"i","İ"),"ı","I")))',
 'Türkçe büyük harf (i → İ, ı → I)','OTO.BUYUK("istanbul ılık")','İSTANBUL ILIK','Metin'),
('OTO.KUCUK','metin','=LAMBDA(metin,LOWER(SUBSTITUTE(SUBSTITUTE(metin,"I","ı"),"İ","i")))',
 'Türkçe küçük harf (I → ı, İ → i)','OTO.KUCUK("IŞIK İZMİR")','ışık izmir','Metin'),
('OTO.DUZGUN','metin','=LAMBDA(metin,TEXTJOIN(" ",TRUE,MAP(TEXTSPLIT(TRIM(metin)," "),LAMBDA(w,OTO.BUYUK(LEFT(w,1))&OTO.KUCUK(MID(w,2,LEN(w)))))))',
 'Türkçe baş harfleri büyük','OTO.DUZGUN("iSTANBUL ılgaz dAĞI")','İstanbul Ilgaz Dağı','Metin'),
('OTO.TURKCEONAR','metin','=LAMBDA(metin,LET(f,TEXTSPLIT("%s","|"),t,TEXTSPLIT("%s","|"),REDUCE(metin,SEQUENCE(COLUMNS(f)),LAMBDA(a,i,SUBSTITUTE(a,INDEX(f,i),INDEX(t,i))))))'%(MOJI_FROM.replace('"','""'),MOJI_TO),
 'Bozuk Türkçe harfleri onarır (Ä± → ı)','OTO.TURKCEONAR("%s")'%'Çalışma Şişli Gözlük'.encode('utf-8').decode('cp1252'),'Çalışma Şişli Gözlük','Metin'),
('OTO.ARASI','metin, baş, son','=LAMBDA(metin,bas,son,IFERROR(TEXTBEFORE(TEXTAFTER(metin,bas),son),""))',
 'İki işaret arasındaki metin','OTO.ARASI("Sipariş [A-12] onaylandı","[","]")','A-12','Metin'),
('OTO.KELIME','metin, sıra','=LAMBDA(metin,n,IFERROR(CHOOSECOLS(TEXTSPLIT(TRIM(metin)," "),n),""))',
 'N. kelime; -1 son kelime','OTO.KELIME("Ali Veli Can",-1)','Can','Metin'),
('OTO.MASKE','metin','=LAMBDA(metin,LET(t,metin&"",n,LEN(t),p,IFERROR(FIND("@",t),0),IF(p>2,LEFT(t)&REPT("*",p-2)&MID(t,p,n),IF(n<=2,REPT("*",n),IF(n<=5,LEFT(t)&REPT("*",n-1),LEFT(t,2)&REPT("*",n-4)&RIGHT(t,2))))))',
 'Kişisel veriyi maskeler','OTO.MASKE("ahmet@ornek.com")','a****@ornek.com','Metin'),
# --- Ayıkla (REGEX: yalnız Excel 365) ---
('OTO.EPOSTA','metin','=LAMBDA(metin,IFERROR(REGEXEXTRACT(metin,"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\\.[A-Za-z0-9-]+)*\\.[A-Za-z]{2,}"),""))',
 'Metindeki ilk e-posta','OTO.EPOSTA("Ali ali.veli@ornek.com.tr yazdı")','ali.veli@ornek.com.tr','Ayıkla'),
('OTO.TELEFON','metin','=LAMBDA(metin,LET(m,IFERROR(REGEXEXTRACT(metin,"(?:\\+?90)?%s0?%s[1-9]\\d{2}%s\\d{3}%s\\d{2}%s\\d{2}"),""),d,REGEXREPLACE(m,"\\D",""),IF(d="","",RIGHT(d,10))))'%(CL,CL,CL,CL,CL),
 'Telefonu 10 hane olarak ayıklar','OTO.TELEFON("Tel: +90 (532) 123 45 67")','5321234567','Ayıkla'),
('OTO.LINK','metin','=LAMBDA(metin,IFERROR(REGEXREPLACE(REGEXEXTRACT(metin,"(?:https?://|www\\.)[^\\s<>""]+",0,1),"[.,;:)]+$",""),""))',
 'Metindeki ilk bağlantı','OTO.LINK("bkz. https://ornek.com/a?b=1).")','https://ornek.com/a?b=1','Ayıkla'),
('OTO.SAYI','metin','=LAMBDA(metin,LET(s,IFERROR(REGEXEXTRACT(metin,"-?\\d+(?:[.,]\\d+)*"),""),IF(s="","",IF(ISNUMBER(SEARCH(",",s))+(LEN(s)-LEN(SUBSTITUTE(s,".",""))>1),NUMBERVALUE(s,",","."),NUMBERVALUE(s,".",",")))))',
 'Metindeki ilk sayı (1.250,75 → 1250,75)','OTO.SAYI("Tutar: 1.250,75 TL")','1250.75','Ayıkla'),
# --- Sayı ---
('OTO.RAKAM','rakam','=LAMBDA(b,CHOOSE(b+1,"","bir ","iki ","üç ","dört ","beş ","altı ","yedi ","sekiz ","dokuz "))',
 'Yardımcı: rakamı yazıyla','OTO.RAKAM(4)','dört ','Yardımcı'),
('OTO.UCLU','sayı (0-999)','=LAMBDA(g,LET(y,INT(g/100),o,INT(MOD(g,100)/10),b,MOD(g,10),IF(y>1,OTO.RAKAM(y),"")&IF(y,"yüz ","")&CHOOSE(o+1,"","on ","yirmi ","otuz ","kırk ","elli ","altmış ","yetmiş ","seksen ","doksan ")&OTO.RAKAM(b)))',
 'Yardımcı: üç haneyi yazıyla','OTO.UCLU(105)','yüz beş ','Yardımcı'),
('OTO.GRUPLAR','tam sayı','=LAMBDA(n,LET(g,LAMBDA(e,INT(MOD(n,1000*e)/e)),t,g(1E12),m,g(1E9),o,g(1E6),b,g(1000),IF(t,OTO.UCLU(t)&"trilyon ","")&IF(m,OTO.UCLU(m)&"milyar ","")&IF(o,OTO.UCLU(o)&"milyon ","")&IF(b=1,"bin ",IF(b,OTO.UCLU(b)&"bin ",""))&OTO.UCLU(g(1))))',
 'Yardımcı: binlik gruplar','OTO.GRUPLAR(2001)','iki bin bir ','Yardımcı'),
('OTO.SAYIYAZI','sayı','=LAMBDA(sayi,LET(n,INT(ABS(sayi)),k,ROUND(MOD(ABS(sayi),1)*100,0),TRIM(IF(sayi<0,"eksi ","")&IF(n=0,"sıfır ",OTO.GRUPLAR(n))&IF(k,"virgül "&OTO.UCLU(k),""))))',
 'Sayıyı Türkçe yazıyla yazar','OTO.SAYIYAZI(1234567.5)','bir milyon iki yüz otuz dört bin beş yüz altmış yedi virgül elli','Sayı'),
('OTO.TCKIMLIK','numara','=LAMBDA(no,LET(t,TRIM(no&""),d,IFERROR(--MID(t,SEQUENCE(11),1),-1),IF(AND(LEN(t)=11,MIN(d)>=0,INDEX(d,1)>0),AND(MOD(SUM(INDEX(d,{1;3;5;7;9}))*7-SUM(INDEX(d,{2;4;6;8})),10)=INDEX(d,10),MOD(SUM(TAKE(d,10)),10)=INDEX(d,11)),FALSE)))',
 'TC kimlik no biçim kontrolü','OTO.TCKIMLIK("12345678901")','FALSE','Sayı'),
# --- Tablo (dinamik dizi) ---
('OTO.GRUPOZET','kategori, değer, [1 toplam | 2 ortalama | 3 adet]','=LAMBDA(kategori,deger,[islem],LET(k,UNIQUE(FILTER(kategori,kategori<>"")),v,CHOOSE(IF(ISOMITTED(islem),1,islem),SUMIFS(deger,kategori,k),AVERAGEIFS(deger,kategori,k),COUNTIFS(kategori,k)),SORTBY(HSTACK(k,v),v,-1)))',
 'Kategori başına toplam, büyükten küçüğe','OTO.GRUPOZET(A2:A9,B2:B9)','Raf A,200;Raf B,55;Raf C,25;Raf D,20','Tablo'),
('OTO.ABC','kategori, değer','=LAMBDA(kategori,deger,LET(g,OTO.GRUPOZET(kategori,deger),v,CHOOSECOLS(g,2),bk,SCAN(0,v,LAMBDA(a,b,a+b))/SUM(v),p,bk-v/SUM(v),VSTACK({"Kalem","Toplam","Birikimli","Sınıf"},HSTACK(g,bk,IF((bk<=0.8)+(p=0),"A",IF(bk<=0.95,"B","C"))))))',
 'ABC (Pareto) sınıflaması','OTO.ABC(A2:A9,B2:B9)','Kalem,Toplam,Birikimli,Sınıf;Raf A,200,0.666666667,A;Raf B,55,0.85,B;Raf C,25,0.933333333,B;Raf D,20,1,C','Tablo'),
('OTO.AYLIK','tarih, değer','=LAMBDA(tarih,deger,LET(a,SORT(UNIQUE(FILTER(tarih-DAY(tarih)+1,ISNUMBER(tarih)))),HSTACK(YEAR(a)&"-"&RIGHT("0"&MONTH(a),2),SUMIFS(deger,tarih,">="&a,tarih,"<"&DATE(YEAR(a),MONTH(a)+1,1)))))',
 'Aylık toplam','OTO.AYLIK(C2:C9,B2:B9)','2026-01,160;2026-02,45;2026-03,95','Tablo'),
('OTO.CAPRAZ','satır, sütun, değer','=LAMBDA(satir,sutun,deger,LET(sa,SORT(UNIQUE(FILTER(satir,satir<>""))),su,TOROW(SORT(UNIQUE(FILTER(sutun,sutun<>"")))),VSTACK(HSTACK("",su),HSTACK(sa,SUMIFS(deger,satir,sa,sutun,su)))))',
 'Çapraz özet tablo','OTO.CAPRAZ(A2:A9,D2:D9,B2:B9)',',Gece,Gündüz;Raf A,100,100;Raf B,50,5;Raf C,10,15;Raf D,0,20','Tablo'),
('OTO.TEKRARLAR','aralık','=LAMBDA(aralik,LET(u,UNIQUE(FILTER(aralik,aralik<>"")),n,COUNTIF(aralik,u),FILTER(HSTACK(u,n),n>1,"Tekrar yok")))',
 'Tekrar eden değerler ve sayısı','OTO.TEKRARLAR(A2:A9)','Raf A,3;Raf B,2;Raf C,2','Tablo'),
('OTO.FARKLAR','liste1, liste2','=LAMBDA(liste1,liste2,LET(u,UNIQUE(FILTER(liste1,liste1<>"")),FILTER(u,ISNA(MATCH(u,liste2,0)),"Fark yok")))',
 'Birinci listede olup ikincide olmayanlar','OTO.FARKLAR(A2:A9,E2:E3)','Raf B;Raf D','Tablo'),
('OTO.HAREKETLIORT','değer, n','=LAMBDA(deger,n,MAP(SEQUENCE(ROWS(deger)),LAMBDA(i,IF(i<n,"",AVERAGE(TAKE(TAKE(deger,i),-n))))))',
 'Son n satırın ortalaması','OTO.HAREKETLIORT(F2:F9,3)',';;11;12;41.33333333;41.66666667;41;11.66666667','Tablo'),
('OTO.AYKIRI','değer','=LAMBDA(deger,LET(alt,QUARTILE.INC(deger,1),ust,QUARTILE.INC(deger,3),k,1.5*(ust-alt),IF(ISNUMBER(deger),IF((deger<alt-k)+(deger>ust+k),"Aykırı","Normal"),"")))',
 'Çeyrekler açıklığına göre aykırı değer','OTO.AYKIRI(F2:F9)','Normal;Normal;Normal;Normal;Aykırı;Normal;Normal;Normal','Tablo'),
]
# Test verisi (A1:F9); tarihler Excel seri numarası
from datetime import date
def ser(y,m,d): return (date(y,m,d)-date(1899,12,30)).days
SAMPLE=[['Kategori','Tutar','Tarih','Vardiya','Liste2','Ölçüm'],
 ['Raf A',100,ser(2026,1,15),'Gündüz','Raf A',10],
 ['Raf B',50,ser(2026,1,20),'Gece','Raf C',12],
 ['Raf A',30,ser(2026,2,3),'Gece','',11],
 ['Raf C',15,ser(2026,2,10),'Gündüz','',13],
 ['Raf B',5,ser(2026,3,1),'Gündüz','',100],
 ['Raf A',70,ser(2026,3,5),'Gece','',12],
 ['Raf D',20,ser(2026,3,20),'Gündüz','',11],
 ['Raf C',10,ser(2026,1,2),'Gece','',12]]
# Satır içi yol (komutların yazdığı canlı formül): yalnız tek parametreli REGEX tanımları
INLINE={'email':'OTO.EPOSTA','phone':'OTO.TELEFON','url':'OTO.LINK','number':'OTO.SAYI'}
