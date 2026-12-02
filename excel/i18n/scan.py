"""VBA kaynaklarındaki metinleri bulur; arayüz bağlamında olanları ayırır."""
import re,pathlib,json
FILES=['Otopano','Otoformul','Otoarac','Otokat','Otokat_gen','Otokat2','Otolam','Otolam_gen','Otooz','Otooz_tdef','Otooz_tpl']
LIT=re.compile(r'"((?:[^"]|"")*)"')
CMP=re.compile(r'^\s*(Case\b|If\b|ElseIf\b|Do While|Do Until|Loop While|Loop Until|While\b)|InStr|InStrRev|\bLike\b|Replace\(|Split\(|Fold\(|StrComp|Const |Optional |Declare |Attribute |GetSetting|SaveSetting|DeleteSetting|\.Formula|FormulaLocal|FormulaR1C1|NumberFormat|Application\.Run|OnKey|OnAction|\.Name = |Sheets\(|Worksheets\(|imageMso|CreateObject|GetObject|\.Tag\b')
def lits(line):
    code=line
    # yorum
    out=[];i=0;n=len(line)
    while i<n:
        ch=line[i]
        if ch=='"':
            j=i+1
            while j<n:
                if line[j]=='"':
                    if j+1<n and line[j+1]=='"': j+=2;continue
                    break
                j+=1
            out.append((i,j,line[i+1:j]));i=j+1
        elif ch=="'": break
        else: i+=1
    return out
UIF={'asktextui','asktext','askyesui','askyes','askcellui','askcell','askthree','pickcol','picksamesheet','ozpickcol','msgbox','inputbox','say'}
def encl(line,pos):
    d=0;i=pos-1;q=False
    while i>=0:
        ch=line[i]
        if ch=='"': q=not q
        elif not q:
            if ch==')': d+=1
            elif ch=='(':
                if d==0:
                    m=re.search(r'([A-Za-z_]\w*)\s*$',line[:i])
                    return m.group(1).lower() if m else ''
                d-=1
        i-=1
    return None
CMP2=re.compile(r'^\s*(If\b|ElseIf\b)')
def ui_ok(line,lit,pos=None):
    if CMP2.search(line) and pos is not None:
        t=line.find(' Then')
        if t>=0 and pos<t:
            if encl(line,pos) not in UIF or re.search(r'(=|<>)\s*$',line[:pos]): return False
            return ui_basic(lit)
        if t<0: return False
        rest=line[t:]
        if CMP.search(rest.replace(' Then','',1)) and not re.search(r'\.(Value|Caption)\s*=\s*$',line[:pos]): return False
        if re.search(r'\b(If|ElseIf|And|Or|Not)\s+\w+(\.\w+)*\s*(=|<>)\s*$',line[t:pos]): return False
    elif re.match(r'^\s*Case\b',line) and pos is not None:
        q=False;cpos=-1
        for i,ch in enumerate(line):
            if ch=='"': q=not q
            elif ch==':' and not q: cpos=i;break
        if cpos<0 or pos<cpos: return False
        if CMP.search(line[cpos+1:].replace('Case','')) and not re.match(r'^\s*Case',line[cpos+1:]): return False
    elif CMP.search(line): return False
    return ui_basic(lit)
def ui_basic(lit):
    if '=' in lit[:2] or lit.startswith('=') : return False
    if not re.search(r'[A-Za-zÇĞİÖŞÜçğıöşü]{2}',lit): return False
    if re.fullmatch(r'[A-Za-z0-9_.$:]+',lit) and not re.search(r'[a-zçğıöşü]{3}',lit): return False
    if '|' in lit: return False
    if re.search(r'<\w|\{[a-z]\}|""',lit): return False
    return True
if __name__=='__main__':
    res={}
    for f in FILES:
        for ln in pathlib.Path(f'src/{f}.vba').read_text(encoding='utf-8').splitlines():
            for a,b,l in lits(ln):
                if ui_ok(ln,l,a): res.setdefault(l,f)
    json.dump(res,open('i18n/ui_lits.json','w'),ensure_ascii=False,indent=0)
    print(len(res))
