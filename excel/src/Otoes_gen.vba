' ÜRETİLDİ: gen_es.py (kaynak html/src/eslesme_sozluk.json). Elle değiştirme.

Public Function EsSon() As String
    Dim s As String
    s = "|"
    s = s & "ab|ag|anonim|aps|as|asa|bhd|bv|bvba|co|company|corp|corporation|doo|ead|"
    s = s & "ehf|eurl|gbr|gmbh|hf|inc|incorporated|kft|kg|kgaa|kk|koll|kollektif|kom|"
    s = s & "komandit|lda|limited|llc|llp|lp|ls|ltd|ltda|mbh|nv|nyrt|oao|ohg|ood|ooo|"
    s = s & "oy|oyj|pao|plc|pllc|pte|pty|pvt|sa|sae|sarl|sas|sasu|sca|scs|sdn|sirket|"
    s = s & "sirketi|sl|snc|spa|sprl|srl|sro|sti|uab|unlimited|unltd|vof|zao|zrt|"
    EsSon = s
End Function

Public Function EsBag() As String
    Dim s As String
    s = "|"
    s = s & "ve|and|und|"
    EsBag = s
End Function

Public Function EsGenel() As String
    Dim s As String
    s = "|"
    s = s & "sanayi|sanayii|san|ticaret|ticareti|tic|ithalat|ihracat|ith|ihr|pazarlama|"
    s = s & "paz|pzr|dis|ic|dahili|grup|group|holding|holdings|"
    EsGenel = s
End Function

Public Function EsIl() As String
    Dim s As String
    s = "|"
    s = s & "adiyaman|avcilar|aydin|balikesir|bartin|diyarbakir|iskenderun|istanbul|"
    s = s & "izmir|izmit|kirikkale|kirklareli|sariyer|"
    EsIl = s
End Function

Public Function EsKis() As String
    Dim s As String
    s = "|"
    s = s & "amb=ambalaj,ambassador,ambulance|amer=america,american|apt=apartman,apartment|"
    s = s & "assn=association|assoc=associate,associated,association|bas=basim|bil=bilisim,bilgisayar|"
    s = s & "bilg=bilgisayar|bld=belediye,building|bldg=building|blg=bolge,bailing|"
    s = s & "blv=bulvar|bol=bolge|bros=brothers|bsk=baskanli,basket|bul=bulvar|cad=cadde|"
    s = s & "cd=cadde|chem=chemical,chemist|co=company,cooperative,country,county|comm=commander,commerce,commission,committee,communicate,communication,community|"
    s = s & "cons=consolidated,consultant,consumer|constr=construction,constructor|"
    s = s & "corp=corporal,corporate,corporation|ctr=center,centre|ctrl=central,control|"
    s = s & "dag=dagitim|dagt=dagitim|dan=danismanlik|den=denizcilik|dept=department,deputy|"
    s = s & "dev=development|dist=distiller,distillery,distribution,district|distr=distributing,distribution,distributor|"
    s = s & "div=divide,division,divisional|dp=depo|egt=egitim|elec=elect,electric,electrical,electrician,electricity,electronic|"
    s = s & "elect=elected,electric,electrical,electrician,electricity,electronic|elek=elektr|"
    s = s & "elk=elektr|elkt=elektr|end=endustri|engr=engineer,engineering|engrg=engineering|"
    s = s & "enj=enerji|ent=enterprise,entry|envir=environment|equip=equipment|exch=exchange|"
    s = s & "fak=fakulte|fdn=foundation|fed=federal|fin=finans,finance,financier|finl=financial|"
    s = s & "gay=gayrimenkul|gd=gida|gen=general|gn=genel,general|govt=government|grp=grup,group|"
    s = s & "guv=guvenlik|hast=hastane|hay=hayvancilik|hiz=hizmet|hizm=hizmet|hlth=health|"
    s = s & "hold=holding|hosp=hospice,hospital|hst=hastane|ihr=ihracat|imal=imalat|"
    s = s & "iml=imalat|inc=incorporated|ind=independent,industrial,industry|indl=industrial|"
    s = s & "inds=industry|info=information|ins=insaat,inspector,insurance|inst=institute,instructor|"
    s = s & "intl=initial,international|inv=investment,invoice|ith=ithalat|kim=kimya|"
    s = s & "kir=kiralama|konf=konfeksiyon|lab=label,laboratory|log=logging|loj=lojistik|"
    s = s & "ltd=limited|mach=machine,machiner,machinery,machining,machinist|mad=madencilik|"
    s = s & "mag=magaza,magazine|mah=mahalle|mak=makine,makina|mal=malzeme|malz=malzeme|"
    s = s & "mar=marine|mat=mattress|matl=material,materiel|md=mudur|mech=mechanic,mechanical|"
    s = s & "med=medikal,media,medical,medicine,medium|mer=merkez|met=metal,metallurgical,metallurgist,meteorologist|"
    s = s & "mfg=manufacturing|mfr=manufacture,manufacturer|mgmt=management|mim=mimarlik|"
    s = s & "mktg=marketing|mlz=malzeme|mob=mobilya,mobile|mrk=merkez|mtr=motor|mud=mudurlu|"
    s = s & "muh=muhendis|mus=musavir,museum,music|nak=nakliyat,nakliye|natl=national|"
    s = s & "org=organizasyon,organize|oto=otomotiv,otology|otom=otomotiv,otomasyon|"
    s = s & "paz=pazarlama|petro=petroleum|pharm=pharmacist,pharmacy|pkg=package,packaging,packing|"
    s = s & "plas=plastik,plastic|prod=produce,producer,product,production|prop=property|"
    s = s & "pub=public,publisher,publishing|pwr=power|pzr=pazarlama|rek=reklam|res=research,resident,resource|"
    s = s & "rlty=realty|rr=railroad|rsch=research|sag=saglik|san=sanayi|sb=sube|sch=school|"
    s = s & "sci=science,scientific|sec=second,secretarial,secretary,security|sig=sigorta|"
    s = s & "sis=sistem,sister|sit=sitesi|sk=sokak,sokag|sok=sokak,sokag|std=standard,studio|"
    s = s & "sti=sirket|stl=steel|str=stereo,store|sup=superior,supply|supl=supply|"
    s = s & "svc=service|sys=system|taah=taahhut|tar=tarim|tas=tasimacilik|tech=technical,technician,technologist,technology|"
    s = s & "tek=teknik,teknoloji,tekstil|teks=tekstil|tel=telephone|telecom=telecommunication|"
    s = s & "telecomm=telecommunication|tem=temizlik|tic=ticaret|tks=tekstil|trans=transformer,transmission,transport|"
    s = s & "transp=transportation|trd=trade|trdg=trading|trz=turizm|tur=turizm|uni=universite|"
    s = s & "univ=universal,university|unv=universite|uret=uretim|urn=urun|whse=warehouse,wholesale|"
    s = s & "whsl=wholesale|yat=yatirim|yay=yayin|yaz=yazilim|yon=yonetim|"
    EsKis = s
End Function
