import re,os
def shake(code,tests):
    """Yalnız testlerin ulaştığı yordamlar kalır: LibreOffice Basic metin havuzu sınırına takılmamak için."""
    code=re.sub(r"Attribute VB_Name[^\n]*\n",'',code)
    # Eşleşme kontrolü yalnız kendi sınamasında (ar/eslesme.py, of/mis.py) gerekir; ötekilerde DiagnoseKeys boş gövdeyle kalır. LibreOffice
    # Basic bir modülde 64 bin karakterden çok ad ve metin taşıyamıyor: önce yanlış sonuç veriyor, sonra çöküyor (27 Aralık 2026).
    if not re.search(r'(?i)esles|esl\b|mismatch|ApplyFixes|DiagnoseKeys',tests):
        code=re.sub(r'(?ms)^(Private Function DiagnoseKeys\([^\n]*\n).*?^(End Function)',r'\1\2',code)
    ms=list(re.finditer(r'^(?:Public |Private )(?:Sub|Function) (\w+)',code,re.M))
    body={};tails=[]
    for i,m in enumerate(ms):
        seg=code[m.start():(ms[i+1].start() if i+1<len(ms) else len(code))]
        e=list(re.finditer(r'^End (?:Sub|Function)\s*$',seg,re.M))
        cut=e[-1].end() if e else len(seg)
        body[m[1].lower()]=seg[:cut]+'\n'
        rest=seg[cut:]
        if rest.strip(): tails.append(rest)
    head=code[:ms[0].start()]+''.join(tails)
    seen=set();st=[tests,head]
    while st:
        t0=re.sub(r"'[^\n]*",'',re.sub(r'"[^"\n]*"','""',st.pop()))   # yorumda adı geçen yordam ulaşılmış sayılmaz
        for w in set(re.findall(r'[A-Za-z_]\w*',t0)):
            k=w.lower()
            if k in body and k not in seen:
                seen.add(k);st.append(body[k])
    out=head+''.join(body[k] for k in body if k in seen)
    return lxtrim(drop_ars(out),tests)


def lxtrim(out,tests=''):
    # Dil sözlüğü: Türkçe sınamada boş, İngilizcede yalnız modülde geçen metinler (metin havuzu sınırı)
    if (os.environ.get('OZEN') or os.environ.get('OTOPANO_LANG')=='en') and not os.environ.get('LXEMPTY'):
        rest=re.sub(r'(?ms)^Private Sub LxLoad\d+\(\)\n.*?^End Sub\n','',out)+tests
        keep=lambda l:(lambda m:bool(m) and (m.group(1).strip() in rest))(re.match(r'\s*LxAdd (?:TX\()?"([^"]*)"',l))
        out='\n'.join(l for l in out.split('\n') if not l.lstrip().startswith('LxAdd ') or keep(l))
    else: out=re.sub(r'(?ms)^(Private Sub LxLoad\d+\(\)\n).*?^(End Sub)',r'\1\2',out)
    return out


def drop_ars(code):
    # Küp arşivi modülünün bildirimleri: sınamada arşiv yordamı yoksa çıkar (LibreOffice ad/metin havuzu sınırı)
    if re.search(r'(?m)^(?:Public |Private )(?:Sub|Function) (?:G_)?Ars',code): return code
    return re.sub(r'(?m)^Private ar[A-Za-z]+(?:\(\))? As \w+\n','',code)


def bol(code,sinir=45000):
    """Büyük sınama kodunu LibreOffice modüllerine böler: ad ve metin havuzu sınırı (~64 bin karakter) modül başınadır, aşılınca Basic sessizce çöker.
    İlk modülde bildirimler (Public), ötekilerde yordamlar; adlar kitaplık içinde ortaktır."""
    ms=list(re.finditer(r'(?m)^(?:Public |Private )?(?:Sub|Function) (\w+)',code));head=code[:ms[0].start()]
    pub=lambda t:re.sub(r'(?m)^(?:Private|Dim) (?=\w)','Public ',t)
    tipler=re.findall(r'(?ms)^(?:Public |Private )?Type \w+.*?^End Type\n',head);duz=head
    for t in tipler: duz=duz.replace(t,'')
    # Tür tanımı modüle özgüdür, her modüle konur; değişken ve sabitler bir kez
    tip=''.join(re.sub(r'^(?:Public |Private )','',t) for t in tipler)
    bas='Option VBASupport 1\n'+tip;mod=[bas+pub(re.sub(r'(?m)^Option .*\n','',duz))];par='';n=0;havuz=set()
    for i,m in enumerate(ms):
        seg=pub(code[m.start():(ms[i+1].start() if i+1<len(ms) else len(code))])
        yeni={w for w in re.findall(r'"[^"\n]*"|[A-Za-z_]\w*',seg)}-havuz;k=sum(map(len,yeni))
        if n+k>sinir and par: mod.append(bas+par);par='';n=0;havuz=set();yeni={w for w in re.findall(r'"[^"\n]*"|[A-Za-z_]\w*',seg)};k=sum(map(len,yeni))
        par+=seg;n+=k;havuz|=yeni
    return mod+[bas+par]
def koy(lib,mod,giris):
    """Kodu havuz sınırını aşmayacak modüllere bölüp kitaplığa koyar; giris yordamının bulunduğu modülün adını verir"""
    # LibreOffice, bölünmüş modülde (Option Explicit yok) tek satırlık "If ... Then ReDim" ile diziyi yeniden tanımlar, öncesindeki yazımlar kaybolur
    mod=re.sub(r'(?m)^(\s*)If ([^\n]+?) Then (ReDim [^\n]+)$',r'\1If \2 Then\n\1    \3\n\1End If',mod)
    p=bol(yaz_izle(mod))
    for i,x in enumerate(p): lib.insertByName('Of%d'%i,x)
    return next('Of%d'%i for i,x in enumerate(p) if re.search(r'(?m)^(?:Public |Private )?Sub %s\b'%giris,x))

def yaz_izle(mod):
    """Hücreye yazılan her değer XYaz'dan geçer: gerçek Excel'in sayıya, tarihe ya da formüle çevireceği düz metin çıktıya DONER|adres|metin diye yazılır.
    LibreOffice çevirmediği için denemeler bunu görmezdi (2 Ocak 2027). Durağan denetimi metin_yazimi.py yapar."""
    y=re.sub(r'(?m)^(\s*(?:(?!.* Else )If [^\n]*? Then )?)((?:\w+\.)*(?:Cells|Range|Offset|Resize)\([^\n]*?\)|cel|c|cl|cellH|cellX|target|rng|ar|spr)\.Value = ((?!Array\()[^\n]+)$',r'\1XYaz \2, \3',mod)
    return y+'''
Private Sub XYaz(ByVal h As Object, ByVal v As Variant)
    Dim r As Long, c As Long
    h.Value = v
    On Error Resume Next
    If IsArray(v) Then
        For r = LBound(v, 1) To UBound(v, 1)
            For c = LBound(v, 2) To UBound(v, 2)
                If VarType(v(r, c)) = vbString Then
                    If XDon(v(r, c)) Then If h.Cells(r, c).NumberFormat <> "@" Then Print #1, "DONER|" & h.Cells(r, c).Address & "|" & v(r, c)
                End If
            Next c
        Next r
    ElseIf VarType(v) = vbString Then
        If XDon(v) Then If h.NumberFormat <> "@" Then Print #1, "DONER|" & h.Address & "|" & v
    End If
End Sub
Private Function XDon(ByVal s As String) As Boolean
    Dim i As Long, k As String
    If Len(s) = 0 Or Left$(s, 1) = "'" Then Exit Function
    If InStr("=#", Left$(s, 1)) > 0 Or InStr("|TRUE|FALSE|DOĞRU|YANLIŞ|", "|" & UCase$(s) & "|") > 0 Then
        XDon = True
        Exit Function
    End If
    For i = 1 To Len(s)
        k = Mid$(s, i, 1)
        If InStr("0123456789", k) > 0 Then
            XDon = True
        ElseIf InStr(" .,-/:%+()$€£₺Ee", k) = 0 Then
            XDon = False
            Exit Function
        End If
    Next i
End Function
'''
