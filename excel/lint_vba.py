"""Basit VBA denetimi: blok dengesi, tanimsiz degisken (Option Explicit), yinelenen Dim, procedure boyutu."""
import re,pathlib,sys
src=pathlib.Path(sys.argv[1] if len(sys.argv)>1 else 'dist/Otopano.bas').read_text().splitlines()
procs=[];cur=None
for n,l in enumerate(src,1):
    s=re.sub(r"\"(?:[^\"]|\"\")*\"",'""',l); s=s.split("'")[0].strip()
    m=re.match(r'(?:Public |Private )?(Sub|Function)\s+(\w+)',s)
    if m: cur={'name':m[2],'kind':m[1],'start':n,'lines':[]}; procs.append(cur); 
    if cur is not None: cur['lines'].append((n,s))
    if re.match(r'End (Sub|Function)\b',s): cur=None
names={p['name'].lower() for p in procs}
glob=set()
for l in src:
    s=l.split("'")[0]
    m=re.match(r'\s*Private Const (\w+)',s)
    if m: glob.add(m[1].lower())
    m=re.match(r'\s*Private (m\w+)(?:\(\))? As',s)
    if m: glob.add(m[1].lower())
KW=set('''if then else elseif end for next to step do loop while wend select case exit sub function dim redim preserve as long string double boolean variant object byte integer date public private const set new nothing not and or mod like is true false empty null on error goto resume call open close get binary access read input output type with each in byref byval optional stop''' .split())
BI=set('''round vba string$ format$ log isMissing rows log sqr hex hex$ dir dir$ mkdir eof line vbdirectory abs vbyesno typeof count sum vbempty vbnull vberror vbstring vbdate vbboolean vbdouble vbsingle vbinteger vblong vbcurrency vbdecimal vbbyte vbtab vbcr vblf vbcrlf vbyes vbno vbcancel vbok vbokcancel vbyesnocancel vbquestion vbinformation vbexclamation vbtextcompare vbbinarycompare len left right mid instr instrrev replace trim lcase ucase chrw chr ascw cstr cdbl clng cdate val int year month day dateserial split join lbound ubound isempty iserror isnumeric isarray vartype typename strcomp iif array rgb msgbox createobject err application activeworkbook thisworkbook collection doevents freefile lof left$ right$ mid$ trim$ lcase$ ucase$ chrw$ chr$ debug print'''.split())
problems=0
seen_mod={}
for li in src:
    if re.match(r'(?:Public |Private )?(?:Sub|Function) ',li): break
    m=re.match(r'Private (?:Const |Type )?(\w+)',li)
    if m:
        k=m[1].lower()
        if k in seen_mod: print('DUPMOD',m[1]);problems+=1
        seen_mod[k]=1
pn=[p['name'].lower() for p in procs]
for n in set(pn):
    if pn.count(n)>1: print('DUPPROC',n);problems+=1
    if n in seen_mod: print('PROC=DECL',n);problems+=1
for p in procs:
    text='\n'.join(s for _,s in p['lines'])
    if len(text)>60000: print('LONG',p['name']);problems+=1
    decl=set()
    head=p['lines'][0][1]
    joined=head; k=1
    while joined.endswith('_') and k<len(p['lines']): joined=joined[:-1]+' '+p['lines'][k][1]; k+=1
    pars=re.search(r'\((.*)\)',joined)
    if pars:
        for a in pars[1].split(','):
            m=re.search(r'(\w+)(\(\))?\s+As',a)
            if m: decl.add(m[1].lower())
    seen=set();pdecl=set(decl)
    for n,s in p['lines']:
        if s.startswith('Dim ') or ' Dim ' in s:
            body=s.split('Dim ',1)[1]
            for v in re.split(r',(?![^(]*\))',body):
                m=re.match(r'\s*(\w+)',v)
                if m:
                    nm=m[1].lower()
                    if nm in seen or nm in pdecl: print('DUPDIM',p['name'],n,nm);problems+=1
                    seen.add(nm);decl.add(nm)
    for n,s in p['lines'][k-1 if k>1 else 1:]:
        if s.startswith('Dim '): continue
        t=re.sub(r'""','',s)
        t=re.sub(r'\.\s*\w+','',t)        # uye
        t=re.sub(r'\b\w+:=','',t)          # adli arg
        t=re.sub(r'#\w+','',t)
        t=re.sub(r'&H\w+','',t)
        t=re.sub(r'^\w+:$','',t)
        for w in re.findall(r'\b[A-Za-z_]\w*\$?',t):
            lw=w.lower()
            if lw in KW or lw in BI or lw in decl or lw.rstrip('$') in BI or lw in names or lw in glob: continue
            if lw==p['name'].lower(): continue
            if lw=='tx' and 'tx' not in names: print('MISSING TX');problems+=1;continue
            if re.match(r'goto',lw): continue
            if lw in ('fail','skip','chartfail','noengine','_','nextp'): continue
            print('UNDECL',p['name'],n,w,'::',s[:90]);problems+=1
    # blok dengesi
    bal={'If':0,'For':0,'Do':0,'Select':0}
    for n,s in p['lines'][1:]:
        if re.match(r'If\b.*\bThen\s*$',s) : bal['If']+=1
        if s.startswith('End If'): bal['If']-=1
        if re.match(r'For\b',s) : bal['For']+=1
        if re.match(r'Next\b',s): bal['For']-=1
        if re.match(r'Do\b',s): bal['Do']+=1
        if re.match(r'Loop\b',s): bal['Do']-=1
        if s.startswith('Select Case'): bal['Select']+=1
        if s.startswith('End Select'): bal['Select']-=1
    for k2,v in bal.items():
        if v: print('UNBAL',p['name'],k2,v);problems+=1
print(len(procs),'procs',problems,'problems')
