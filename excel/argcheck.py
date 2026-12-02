import re,sys
c=open(sys.argv[1],encoding='latin1').read().replace('\r\n','\n')
c=re.sub(r' _\n\s*',' ',c)
procs={}
for m in re.finditer(r'^(?:Public |Private )?(Sub|Function) (\w+)\((.*?)\)(?: As [\w.]+(?:\(\))?)?\s*$',c,re.M):
    a=[x.strip() for x in m.group(3).split(',') if x.strip()]
    procs[m.group(2).lower()]=(m.group(2),len([x for x in a if not x.startswith('Optional')]),len(a))
def split_args(s):
    out=[];d=0;q=False;cur=''
    for ch in s:
        if ch=='"': q=not q
        if not q:
            if ch=='(':d+=1
            if ch==')':
                if d==0: break
                d-=1
            if ch==',' and d==0: out.append(cur);cur='';continue
        cur+=ch
    if cur.strip(): out.append(cur)
    return out
bad=0
for ln,line in enumerate(c.split('\n'),1):
    l=line.strip()
    if l.startswith("'") or re.match(r'(Public |Private )?(Sub|Function) ',l) or l.startswith('Dim '): continue
    for m in re.finditer(r'(?<![\w.$"])([A-Za-z_]\w*)\(',l):
        k=m.group(1).lower()
        if k in procs:
            n=len(split_args(l[m.end():]))
            _,lo,hi=procs[k]
            if not lo<=n<=hi: print('ARG',ln,m.group(1),n,lo,hi,l[:90]);bad+=1
    for seg in re.split(r'\bThen\b|\bElse\b|:(?!=)',l):
        s=seg.strip()
        m=re.match(r'(?:Call )?([A-Za-z_]\w*)(?:\s+(.*))?$',s)
        if m and m.group(1).lower() in procs and not re.match(r'\w+\s*=',s):
            rest=m.group(2) or ''
            if rest.startswith('='): continue
            n=len(split_args(rest))
            _,lo,hi=procs[m.group(1).lower()]
            if not lo<=n<=hi: print('ARG',ln,m.group(1),n,lo,hi,s[:90]);bad+=1
print('arg problems',bad)
