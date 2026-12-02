' ÜRETİLDİ: lam/gen_lam.py (kaynak lam/lamdefs.py). Elle değiştirme.

' Her kayıt: ad, parametreler, formül, açıklama, örnek ifade, beklenen, kategori
Public Function LamDefs() As Variant
    Dim d(1 To 24) As Variant
    d(1) = Array("OTO.BUYUK", "metin", _
        "=LAMBDA(metin,UPPER(SUBSTITUTE(SUBSTITUTE(metin,""i"",""İ""),""ı"",""I"")))", _
        "Türkçe büyük harf (i → İ, ı → I)", "OTO.BUYUK(""istanbul ılık"")", _
        "İSTANBUL ILIK", "Metin")
    d(2) = Array("OTO.KUCUK", "metin", _
        "=LAMBDA(metin,LOWER(SUBSTITUTE(SUBSTITUTE(metin,""I"",""ı""),""İ"",""i"")))", _
        "Türkçe küçük harf (I → ı, İ → i)", "OTO.KUCUK(""IŞIK İZMİR"")", _
        "ışık izmir", "Metin")
    d(3) = Array("OTO.DUZGUN", "metin", _
        "=LAMBDA(metin,TEXTJOIN("" "",TRUE,MAP(TEXTSPLIT(TRIM(metin),"" ""),LAMBDA(w,OTO.BUYUK(LEFT(w,1))&OTO.KUCUK(MID(w,2,LEN(w)))))))", _
        "Türkçe baş harfleri büyük", "OTO.DUZGUN(""iSTANBUL ılgaz dAĞI"")", _
        "İstanbul Ilgaz Dağı", "Metin")
    d(4) = Array("OTO.TURKCEONAR", "metin", _
        "=LAMBDA(metin,LET(f,TEXTSPLIT(""Ä±|Ä°|ÅŸ|Åž|ÄŸ|Äž|Ã¼|Ãœ|Ã¶|Ã–|Ã§|Ã‡|ð|Ð|ý|Ý|þ|Þ"",""|""),t,TEXTSPLIT(""ı|İ|ş|Ş|ğ|Ğ|ü|Ü|ö|Ö|ç|Ç|ğ|Ğ|ı|İ|ş|Ş"",""|""),REDUCE(metin,SEQUENCE(COLUMNS(f)),LAMBDA(a,i,SUBSTITUTE(a,INDEX(f,i),INDEX(t,i))))))", _
        "Bozuk Türkçe harfleri onarır (Ä± → ı)", "OTO.TURKCEONAR(""Ã‡alÄ±ÅŸma ÅžiÅŸli GÃ¶zlÃ¼k"")", _
        "Çalışma Şişli Gözlük", "Metin")
    d(5) = Array("OTO.ARASI", "metin, baş, son", _
        "=LAMBDA(metin,bas,son,IFERROR(TEXTBEFORE(TEXTAFTER(metin,bas),son),""""))", _
        "İki işaret arasındaki metin", "OTO.ARASI(""Sipariş [A-12] onaylandı"",""["",""]"")", _
        "A-12", "Metin")
    d(6) = Array("OTO.KELIME", "metin, sıra", _
        "=LAMBDA(metin,n,IFERROR(CHOOSECOLS(TEXTSPLIT(TRIM(metin),"" ""),n),""""))", _
        "N. kelime; -1 son kelime", "OTO.KELIME(""Ali Veli Can"",-1)", _
        "Can", "Metin")
    d(7) = Array("OTO.MASKE", "metin", _
        "=LAMBDA(metin,LET(t,metin&"""",n,LEN(t),p,IFERROR(FIND(""@"",t),0),IF(p>2,LEFT(t)&REPT(""*"",p-2)&MID(t,p,n),IF(n<=2,REPT(""*"",n),IF(n<=5,LEFT(t)&REPT(""*"",n-1),LEFT(t,2)&REPT(""*"",n-4)&RIGHT(t,2))))))", _
        "Kişisel veriyi maskeler", "OTO.MASKE(""ahmet@ornek.com"")", _
        "a****@ornek.com", "Metin")
    d(8) = Array("OTO.EPOSTA", "metin", _
        "=LAMBDA(metin,IFERROR(REGEXEXTRACT(metin,""[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}""),""""))", _
        "Metindeki ilk e-posta", "OTO.EPOSTA(""Ali ali.veli@ornek.com.tr yazdı"")", _
        "ali.veli@ornek.com.tr", "Ayıkla")
    d(9) = Array("OTO.TELEFON", "metin", _
        "=LAMBDA(metin,LET(m,IFERROR(REGEXEXTRACT(metin,""(?:\+?90)?[\s().-]*0?[\s().-]*[1-9]\d{2}[\s().-]*\d{3}[\s().-]*\d{2}[\s().-]*\d{2}""),""""),d,REGEXREPLACE(m,""\D"",""""),IF(d="""","""",RIGHT(d,10))))", _
        "Telefonu 10 hane olarak ayıklar", "OTO.TELEFON(""Tel: +90 (532) 123 45 67"")", _
        "5321234567", "Ayıkla")
    d(10) = Array("OTO.LINK", "metin", _
        "=LAMBDA(metin,IFERROR(REGEXREPLACE(REGEXEXTRACT(metin,""(?:https?://|www\.)[^\s<>""""]+"",0,1),""[.,;:)]+$"",""""),""""))", _
        "Metindeki ilk bağlantı", "OTO.LINK(""bkz. https://ornek.com/a?b=1)."")", _
        "https://ornek.com/a?b=1", "Ayıkla")
    d(11) = Array("OTO.SAYI", "metin", _
        "=LAMBDA(metin,LET(s,IFERROR(REGEXEXTRACT(metin,""-?\d+(?:[.,]\d+)*""),""""),IF(s="""","""",IF(ISNUMBER(SEARCH("","",s))+(LEN(s)-LEN(SUBSTITUTE(s,""."",""""))>1),NUMBERVALUE(s,"","","".""),NUMBERVALUE(s,""."","","")))))", _
        "Metindeki ilk sayı (1.250,75 → 1250,75)", "OTO.SAYI(""Tutar: 1.250,75 TL"")", _
        "1250.75", "Ayıkla")
    d(12) = Array("OTO.RAKAM", "rakam", _
        "=LAMBDA(b,CHOOSE(b+1,"""",""bir "",""iki "",""üç "",""dört "",""beş "",""altı "",""yedi "",""sekiz "",""dokuz ""))", _
        "Yardımcı: rakamı yazıyla", "OTO.RAKAM(4)", _
        "dört ", "Yardımcı")
    d(13) = Array("OTO.UCLU", "sayı (0-999)", _
        "=LAMBDA(g,LET(y,INT(g/100),o,INT(MOD(g,100)/10),b,MOD(g,10),IF(y>1,OTO.RAKAM(y),"""")&IF(y,""yüz "","""")&CHOOSE(o+1,"""",""on "",""yirmi "",""otuz "",""kırk "",""elli "",""altmış "",""yetmiş "",""seksen "",""doksan "")&OTO.RAKAM(b)))", _
        "Yardımcı: üç haneyi yazıyla", "OTO.UCLU(105)", _
        "yüz beş ", "Yardımcı")
    d(14) = Array("OTO.GRUPLAR", "tam sayı", _
        "=LAMBDA(n,LET(g,LAMBDA(e,INT(MOD(n,1000*e)/e)),t,g(1E12),m,g(1E9),o,g(1E6),b,g(1000),IF(t,OTO.UCLU(t)&""trilyon "","""")&IF(m,OTO.UCLU(m)&""milyar "","""")&IF(o,OTO.UCLU(o)&""milyon "","""")&IF(b=1,""bin "",IF(b,OTO.UCLU(b)&""bin "",""""))&OTO.UCLU(g(1))))", _
        "Yardımcı: binlik gruplar", "OTO.GRUPLAR(2001)", _
        "iki bin bir ", "Yardımcı")
    d(15) = Array("OTO.SAYIYAZI", "sayı", _
        "=LAMBDA(sayi,LET(n,INT(ABS(sayi)),k,ROUND(MOD(ABS(sayi),1)*100,0),TRIM(IF(sayi<0,""eksi "","""")&IF(n=0,""sıfır "",OTO.GRUPLAR(n))&IF(k,""virgül ""&OTO.UCLU(k),""""))))", _
        "Sayıyı Türkçe yazıyla yazar", "OTO.SAYIYAZI(1234567.5)", _
        "bir milyon iki yüz otuz dört bin beş yüz altmış yedi virgül elli", "Sayı")
    d(16) = Array("OTO.TCKIMLIK", "numara", _
        "=LAMBDA(no,LET(t,TRIM(no&""""),d,IFERROR(--MID(t,SEQUENCE(11),1),-1),IF(AND(LEN(t)=11,MIN(d)>=0,INDEX(d,1)>0),AND(MOD(SUM(INDEX(d,{1;3;5;7;9}))*7-SUM(INDEX(d,{2;4;6;8})),10)=INDEX(d,10),MOD(SUM(TAKE(d,10)),10)=INDEX(d,11)),FALSE)))", _
        "TC kimlik no biçim kontrolü", "OTO.TCKIMLIK(""12345678901"")", _
        "FALSE", "Sayı")
    d(17) = Array("OTO.GRUPOZET", "kategori, değer, [1 toplam | 2 ortalama | 3 adet]", _
        "=LAMBDA(kategori,deger,[islem],LET(k,UNIQUE(FILTER(kategori,kategori<>"""")),v,CHOOSE(IF(ISOMITTED(islem),1,islem),SUMIFS(deger,kategori,k),AVERAGEIFS(deger,kategori,k),COUNTIFS(kategori,k)),SORTBY(HSTACK(k,v),v,-1)))", _
        "Kategori başına toplam, büyükten küçüğe", "OTO.GRUPOZET(A2:A9,B2:B9)", _
        "Raf A,200;Raf B,55;Raf C,25;Raf D,20", "Tablo")
    d(18) = Array("OTO.ABC", "kategori, değer", _
        "=LAMBDA(kategori,deger,LET(g,OTO.GRUPOZET(kategori,deger),v,CHOOSECOLS(g,2),bk,SCAN(0,v,LAMBDA(a,b,a+b))/SUM(v),p,bk-v/SUM(v),VSTACK({""Kalem"",""Toplam"",""Birikimli"",""Sınıf""},HSTACK(g,bk,IF((bk<=0.8)+(p=0),""A"",IF(bk<=0.95,""B"",""C""))))))", _
        "ABC (Pareto) sınıflaması", "OTO.ABC(A2:A9,B2:B9)", _
        "Kalem,Toplam,Birikimli,Sınıf;Raf A,200,0.666666667,A;Raf B,55,0.85,B;Raf C,25,0.933333333,B;Raf D,20,1,C", "Tablo")
    d(19) = Array("OTO.AYLIK", "tarih, değer", _
        "=LAMBDA(tarih,deger,LET(a,SORT(UNIQUE(FILTER(tarih-DAY(tarih)+1,ISNUMBER(tarih)))),HSTACK(YEAR(a)&""-""&RIGHT(""0""&MONTH(a),2),SUMIFS(deger,tarih,"">=""&a,tarih,""<""&DATE(YEAR(a),MONTH(a)+1,1)))))", _
        "Aylık toplam", "OTO.AYLIK(C2:C9,B2:B9)", _
        "2026-01,160;2026-02,45;2026-03,95", "Tablo")
    d(20) = Array("OTO.CAPRAZ", "satır, sütun, değer", _
        "=LAMBDA(satir,sutun,deger,LET(sa,SORT(UNIQUE(FILTER(satir,satir<>""""))),su,TOROW(SORT(UNIQUE(FILTER(sutun,sutun<>"""")))),VSTACK(HSTACK("""",su),HSTACK(sa,SUMIFS(deger,satir,sa,sutun,su)))))", _
        "Çapraz özet tablo", "OTO.CAPRAZ(A2:A9,D2:D9,B2:B9)", _
        ",Gece,Gündüz;Raf A,100,100;Raf B,50,5;Raf C,10,15;Raf D,0,20", "Tablo")
    d(21) = Array("OTO.TEKRARLAR", "aralık", _
        "=LAMBDA(aralik,LET(u,UNIQUE(FILTER(aralik,aralik<>"""")),n,COUNTIF(aralik,u),FILTER(HSTACK(u,n),n>1,""Tekrar yok"")))", _
        "Tekrar eden değerler ve sayısı", "OTO.TEKRARLAR(A2:A9)", _
        "Raf A,3;Raf B,2;Raf C,2", "Tablo")
    d(22) = Array("OTO.FARKLAR", "liste1, liste2", _
        "=LAMBDA(liste1,liste2,LET(u,UNIQUE(FILTER(liste1,liste1<>"""")),FILTER(u,ISNA(MATCH(u,liste2,0)),""Fark yok"")))", _
        "Birinci listede olup ikincide olmayanlar", "OTO.FARKLAR(A2:A9,E2:E3)", _
        "Raf B;Raf D", "Tablo")
    d(23) = Array("OTO.HAREKETLIORT", "değer, n", _
        "=LAMBDA(deger,n,MAP(SEQUENCE(ROWS(deger)),LAMBDA(i,IF(i<n,"""",AVERAGE(TAKE(TAKE(deger,i),-n))))))", _
        "Son n satırın ortalaması", "OTO.HAREKETLIORT(F2:F9,3)", _
        ";;11;12;41.33333333;41.66666667;41;11.66666667", "Tablo")
    d(24) = Array("OTO.AYKIRI", "değer", _
        "=LAMBDA(deger,LET(alt,QUARTILE.INC(deger,1),ust,QUARTILE.INC(deger,3),k,1.5*(ust-alt),IF(ISNUMBER(deger),IF((deger<alt-k)+(deger>ust+k),""Aykırı"",""Normal""),"""")))", _
        "Çeyrekler açıklığına göre aykırı değer", "OTO.AYKIRI(F2:F9)", _
        "Normal;Normal;Normal;Normal;Aykırı;Normal;Normal;Normal", "Tablo")
    LamDefs = d
End Function

Public Function LamSample() As Variant
    Dim d(1 To 9) As Variant
    d(1) = Array("Kategori", "Tutar", "Tarih", "Vardiya", "Liste2", "Ölçüm")
    d(2) = Array("Raf A", 100, 46037, "Gündüz", "Raf A", 10)
    d(3) = Array("Raf B", 50, 46042, "Gece", "Raf C", 12)
    d(4) = Array("Raf A", 30, 46056, "Gece", "", 11)
    d(5) = Array("Raf C", 15, 46063, "Gündüz", "", 13)
    d(6) = Array("Raf B", 5, 46082, "Gündüz", "", 100)
    d(7) = Array("Raf A", 70, 46086, "Gece", "", 12)
    d(8) = Array("Raf D", 20, 46101, "Gündüz", "", 11)
    d(9) = Array("Raf C", 10, 46024, "Gece", "", 12)
    LamSample = d
End Function

