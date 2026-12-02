import uno,subprocess,time,os,re,pathlib
from com.sun.star.beans import PropertyValue
root=pathlib.Path(__file__).resolve().parent.parent
scr=os.environ['SCR']
proc=subprocess.Popen(['soffice','--headless','--norestore','--nologo','--accept=socket,host=localhost,port=2002;urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
for i in range(60):
    try:
        local=uno.getComponentContext()
        res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve('uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
hid=PropertyValue();hid.Name='Hidden';hid.Value=True
doc=desk.loadComponentFromURL('private:factory/scalc','_blank',0,(hid,))
code=(root/'dist/Otopano_t.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
code+='\n'+(root/'test/tests.bas').read_text()
parts=re.split(r'(?m)^(?=(?:Public |Private )?(?:Sub|Function) )',code)
hdr=parts[0]
# tests.bas module var
hdr+='\nPrivate mOut As Integer\n'
procs=[p for p in parts[1:]]
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
lib=libs.getByName('Standard')
sp=doc.getScriptProvider()
bad=[]
for i,p in enumerate(procs):
    src='Option VBASupport 1\n'+hdr+p+'\nSub PingX(ByVal f As String)\nDim n As Integer\nn=FreeFile\nOpen f For Output As #n\nClose #n\nEnd Sub\n'
    src=src.replace('\nPrivate mOut As Integer\n\nPrivate mOut','\nPrivate mOut') 
    if lib.hasByName('M'): lib.removeByName('M')
    lib.insertByName('M',src)
    out=os.path.join(scr,'ping.txt')
    if os.path.exists(out): os.remove(out)
    try:
        sp.getScript('vnd.sun.star.script:Standard.M.PingX?language=Basic&location=document').invoke((out,),(),())
    except Exception as e: pass
    if not os.path.exists(out):
        bad.append(p.split('\n')[0][:90])
def compiles(src):
    if lib.hasByName('M'): lib.removeByName('M')
    lib.insertByName('M',src)
    out=os.path.join(scr,'ping.txt')
    if os.path.exists(out): os.remove(out)
    try: sp.getScript('vnd.sun.star.script:Standard.M.PingX?language=Basic&location=document').invoke((out,),(),())
    except Exception: pass
    return os.path.exists(out)
PING='\nSub PingX(ByVal f As String)\nDim n As Integer\nn=FreeFile\nOpen f For Output As #n\nClose #n\nEnd Sub\n'
for p in procs:
    if p.split('\n')[0][:90] in bad:
        ls=p.split('\n')
        for i in range(1,len(ls)):
            l=ls[i].strip()
            if not l or re.match(r'(If .*Then$|Else|End |For |Next|Do |Loop|Select|Case)',l): continue
            if compiles('Option VBASupport 1\n'+hdr+'\n'.join(ls[:i]+ls[i+1:])+PING):
                print('OFFENDER:',ls[i][:140]);break
for p in procs:
    if p.split('\n')[0][:90] in bad:
        ids=set(re.findall(r'\b[A-Za-z]\w*\b',re.sub(r'"[^"]*"','""',p)))
        for w in sorted(ids):
            q=re.sub(r'\b'+w+r'\b',w+'Zq',p,flags=re.I)
            if compiles('Option VBASupport 1\n'+hdr+q+PING):
                print('RENAME FIXES:',w)
        # kumulatif satir silme: ilk N govde satirini derle
        ls=p.split('\n')
        for i in range(1,len(ls)):
            pre=ls[:i]
            bal=0
            for l in pre[1:]:
                x=l.strip()
                if re.match(r'If .*Then$',x) or re.match(r'For |Do |Select ',x): bal+=1
                if re.match(r'End If|Next|Loop|End Select',x): bal-=1
            if bal==0 and i%5==0 or bal==0:
                if not compiles('Option VBASupport 1\n'+hdr+'\n'.join(pre)+'\nEnd Sub\n'+PING):
                    print('FIRST BAD PREFIX ends:',i,ls[i-1][:140]);break
print(len(procs),'procs; failing:')
print('\n'.join(bad))
doc.close(True)
try: desk.terminate()
except Exception: pass
proc.wait(timeout=20)
