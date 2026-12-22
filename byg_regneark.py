"""Bygger marginalskat.xlsx ud fra reglerne i index.html (RULES, REG og reformoversigten).

Kør fra repoets mappe:  python3 byg_regneark.py
Kræver Python med xlsxwriter og openpyxl, Node og LibreOffice (soffice). LibreOffice beregner formlerne, så filen også
viser tal i en forhåndsvisning. Ændres reglerne i index.html, så ret også AFT (bemærkninger pr. år), MIN (ministeriets
marginalskat pr. år) og de andre kontroltal. Statusdatoen læses fra sidens bund.
"""
import json, subprocess, os, sys, tempfile, xlsxwriter
from xlsxwriter.utility import xl_col_to_name as cn
HER=os.path.dirname(os.path.abspath(__file__))
UDTRAEK=r"""
const h=require('fs').readFileSync(process.argv[1],'utf8');
let s=h.slice(h.lastIndexOf('<script>')+8,h.lastIndexOf('</script>'));s=s.slice(s.indexOf('const XM'),s.indexOf('const fnOf'));
const M=eval('(()=>{'+s+';return {MODEL,YEARS,mAt,RULES,base,REG}})()');
const strip=t=>t.replace(/<[^>]+>/g,'').replace(/&nbsp;/g,' ').replace(/&amp;/g,'&').replace(/\s+/g,' ').trim();
const rf=[...h.matchAll(/<details class="rf" id="([^"]+)">([\s\S]*?)<\/details>/g)].map(m=>({when:strip(m[2].match(/class="when">([\s\S]*?)<\/span>/)[1]),
 nm:strip(m[2].match(/<span class="nm">([\s\S]*?)<\/span><span class="ag/)[1]),ag:strip(m[2].match(/<span class="ag[^"]*">([\s\S]*?)<\/span>/)[1]),what:strip(m[2].match(/class="what">([\s\S]*?)<\/p>/)[1]),
 li:[...m[2].matchAll(/<li>([\s\S]*?)<\/li>/g)].map(x=>({t:strip(x[1].replace(/<span class="nf">[\s\S]*?<\/span>/g,'')),nf:/class="nf"/.test(x[1])}))}));
const grid=[];for(const y of M.YEARS)for(const w of [3e5,6e5,9e5,3e6])grid.push([y,w,M.mAt(y,w)]);
const dato=h.match(/Status pr\. (\d+\. [a-zæøå]+ \d{4})\. Tallene/)[1];
console.log(JSON.stringify({reg:M.REG,rules:M.RULES,base:M.base,rf,grid,dato}));
"""
D=json.loads(subprocess.run(['node','-e',UDTRAEK,os.path.join(HER,'index.html')],check=True,capture_output=True,text=True).stdout)
NAVY,RED,GREY,BOX='#14143C','#97082E','#72728A','#F0EDED'
DATO,NAVN=D['dato'],'Jens Christian Bendixen Aggebo'
PLAN='Aftale om skattereform (november 2026), som ikke er vedtaget'
STJ='* 2027–2030 følger '+PLAN+f' (status pr. {DATO}).'
YEARS=list(range(1998,2031)); KEYS=YEARS+['Uden aftalen']; N=len(KEYS)
R0=5                       # første datarække (0-indekseret) på Regler, Regler 2027-niveau og Knæk og trin
XM=3500000
AFT={1998:'1994-skattereformen (maj 1993), fuldt indfaset',
1999:'Pinsepakken (juni 1998). Særlig pensionsopsparing regnes med som skat 1999–2001',2000:'Pinsepakken (juni 1998)',
2001:'Pinsepakken (juni 1998). Personfradraget holdes uændret efter aftale mellem regeringen, SF og Enhedslisten (L 52, 2000-01)',2002:'Pinsepakken (juni 1998), fuldt indfaset',
2003:'Kun almindelig regulering',2004:'Lavere skat på arbejdsindkomst (juni 2003) og Forårspakke 1.0 (marts 2004)',
2005:'Skattestoppet: bundskatten justeres',2006:'Skattestoppet: bundskatten justeres',2007:'Kommunalreformen (juni 2004): amtsskatten afløses af et sundhedsbidrag på 8 pct. og en højere kommuneskat',
2008:'Lavere skat på arbejde (september 2007)',2009:'Lavere skat på arbejde (september 2007), fuldt indfaset. Skattestoppet: bundskatten sænkes fra 5,48 til 5,04 pct.',
2010:'Forårspakke 2.0 (marts 2009). Beløbsgrænserne nulreguleres',2011:'Genopretningsaftalen (juni 2010): nulregulering. Forårspakke 2.0 indfases',
2012:'Genopretningsaftalen (juni 2010): nulregulering. Forårspakke 2.0 lægger sundhedsbidraget over i bundskatten frem til 2019',2013:'Aftale om skattereform (juni 2012). Genopretningsaftalen: nulregulering. Finansloven for 2013: lavere personfradrag, højere bundskat og skatteloft',
2014:'Forårspakke 2.0 (udskudt forhøjelse af topskattegrænsen) og Aftale om skattereform (juni 2012)',
2015:'Forårspakke 2.0 og Aftale om skattereform (juni 2012) indfases. Bundskat og skatteloft hæves desuden 0,25 procentpoint (tilbagerulning af forsyningssikkerhedsafgiften)',2016:'Forårspakke 2.0 og Aftale om skattereform (juni 2012) indfases',2017:'Forårspakke 2.0 og Aftale om skattereform (juni 2012) indfases',
2018:'Lavere skat på arbejdsindkomst og større fradrag for pensionsindbetalinger (februar 2018): jobfradraget indføres, og det maksimale beskæftigelsesfradrag hæves med 1.000 kr. Forårspakke 2.0 og Aftale om skattereform (juni 2012) indfases',
2019:'Jobfradraget og Aftale om skattereform (juni 2012) indfases. Forårspakke 2.0 fuldt indfaset. Personfradraget sænkes (afskaffelse af medielicensen, marts 2018)',
2020:'Jobfradraget fuldt indfaset. Aftale om skattereform (juni 2012) indfases. Personfradraget sænkes (medielicensen). Bundskatten sænkes som kompensation for højere kommuneskat',
2021:'Aftale om skattereform (juni 2012) indfases. Personfradraget sænkes (medielicensen). Bundskatten sænkes som kompensation for højere kommuneskat',
2022:'Aftale om skattereform (juni 2012), fuldt indfaset. Kompensation af borgere for stigende energipriser (juni 2022): midlertidigt højere maksimalt beskæftigelsesfradrag. Personfradraget sænkes (medielicensen)',
2023:'Kompensation af borgere for stigende energipriser (juni 2022): midlertidigt højere maksimalt beskæftigelsesfradrag. Bundskatten sænkes som kompensation for højere kommuneskat',
2024:'Den midlertidige forhøjelse af det maksimale beskæftigelsesfradrag bortfalder. Bundskatten sænkes som kompensation for højere kommuneskat',
2025:'Reform af personskat (december 2023), første del',2026:'Reform af personskat (december 2023), anden del',
2027:'Aftale om skattereform (november 2026), ikke vedtaget: mellemskattegrænsen hæves',2028:'Aftale om skattereform (november 2026), ikke vedtaget: mellemskattegrænsen hæves igen, og toptopskatten afskaffes',
2029:'Aftale om skattereform (november 2026), ikke vedtaget: mellemskatten afskaffes',2030:'Aftale om skattereform (november 2026), ikke vedtaget. Samme regler som 2029',
'Uden aftalen':'Gældende regler med beløb for 2027. Kun mellemskattegrænsen er en anden end i 2027 med aftalen'}
# Skatte- og Vækstministeriet: Marginalskatteprocenter siden 1993, inkl. arbejdsmarkedsbidrag. Laveste (uden jobfradrag) og højeste
MIN={1998:(44.5,61.4),1999:(44.8,62.7),2000:(44.5,62.7),2001:(44.2,62.7),2002:(43.0,62.3),2003:(43.0,62.3),2004:(42.2,62.3),2005:(42.2,62.3),2006:(42.2,62.3),2007:(42.2,62.3),
2008:(41.9,62.3),2009:(41.4,62.1),2010:(40.2,55.4),2011:(40.2,55.4),2012:(40.2,55.4),2013:(39.7,55.6),2014:(39.5,55.6),2015:(39.7,55.8),2016:(39.7,55.8),2017:(39.7,55.8),
2018:(39.6,55.9),2019:(39.6,55.9),2020:(39.5,55.9),2021:(39.4,55.9),2022:(39.4,55.9),2023:(39.4,55.9),2024:(39.4,55.9),2025:(39.0,55.9),2026:(38.9,60.5)}
RULES={int(k):v for k,v in D['rules'].items()}
RULES['Uden aftalen']={**RULES[2027],'mg':659900}

def build(path,vals=None):
    wb=xlsxwriter.Workbook(path); wb.set_properties({'title':'Marginalskat 1998–2030','subject':'Skatteregler og beregninger bag Marginalskattens historie','author':NAVN,'comments':f'Status pr. {DATO}. Ikke udgivet eller godkendt af Skatte- og Vækstministeriet'})
    wb.formats[0].set_font_name('Arial'); wb.formats[0].set_font_size(10)
    cache={}
    def F(**k): 
        key=tuple(sorted(k.items()))
        if key not in cache: cache[key]=wb.add_format({'font_name':'Arial','font_size':10,'valign':'vcenter',**k})
        return cache[key]
    H1=F(bold=True,font_size=16,font_color=NAVY); SUB=F(font_color=GREY); SUBI=F(font_color=GREY,indent=1); SUBW=F(font_color=GREY,text_wrap=True,valign='top')
    HD=F(bold=True,font_color='#FFFFFF',bg_color=NAVY,text_wrap=True,align='center',border=1,border_color='#FFFFFF'); HDL=F(bold=True,font_color='#FFFFFF',bg_color=NAVY,text_wrap=True,border=1,border_color='#FFFFFF')
    GR=F(bold=True,font_color=NAVY,bg_color=BOX,align='center'); H2=F(bold=True,font_size=12,font_color=NAVY)
    LB=dict(bottom=1,bottom_color='#E3DCDA')
    T=F(**LB); TB=F(bold=True,**LB); TW=F(text_wrap=True,valign='top',**LB); TWB=F(text_wrap=True,valign='top',bold=True,**LB)
    KR='#,##0;-#,##0;–'; P2='0.00%;-0.00%;–'; P3='0.00#%'; P1='0.0%'
    YR=F(bold=True,align='left',**LB); YS=F(bold=True,align='left',num_format='0"*"',**LB); yr=lambda y: YS if isinstance(y,int) and y>2026 else YR
    def inp(nf): return F(font_color='#0000FF',num_format=nf,align='right',**LB)
    def cal(nf,**k): return F(num_format=nf,align='right',**LB,**k)
    def sel(nf='General',**k): return F(font_color='#0000FF',bg_color='#FFFF99',border=1,border_color='#BFB56A',bold=True,num_format=nf,align='center',**k)
    ws={n:wb.add_worksheet(n) for n in ['Læs mig','Figur','Over tid','Eksempel','Regler','Regler 2027-niveau','Knæk og trin','Aftaler','Kontrol']}
    def f(sh,r,c,formula,fmt):
        v=0
        if vals is not None: v=vals.get((sh,r,c)); v='' if v is None else v
        ws[sh].write_formula(r,c,formula,fmt,v)
    for n,w in ws.items():
        w.hide_gridlines(2); w.set_landscape(); w.set_paper(9); w.fit_to_pages(1,0); w.set_margins(.5,.5,.6,.6)
        w.set_footer(f'&L&"Arial"&8Marginalskat 1998–2030, status pr. {DATO}&R&"Arial"&8&A, side &P')
    for n,c in {'Læs mig':GREY,'Figur':RED,'Over tid':RED,'Eksempel':RED,'Regler':NAVY,'Regler 2027-niveau':NAVY,'Knæk og trin':NAVY,'Aftaler':GREY,'Kontrol':GREY}.items(): ws[n].set_tab_color(c)

    # ---------------- Regler ----------------
    w=ws['Regler']; w.write(0,0,'Satser og beløbsgrænser i hvert års niveau',H1)
    w.write(1,0,'Blå tal er indtastede regler og kan rettes. Resten af regnearket regner med dem. Beløb er i kroner i det niveau, der står i kolonne B. Grænserne for mellem-, top- og toptopskat er personlig indkomst efter arbejdsmarkedsbidrag.',SUB)
    cols=[('År',13,None),('Beløbs-niveau',9,None),('Regulering',10.5,None),('Indeks (1998 = 100)',9.5,None),('Arbejds-markeds-bidrag','am',P2),('Særlig pensions-opsparing','sp',P2),('Kommune-skat (inkl. amt før 2007)','k',P3),('Sundheds-bidrag','s',P2),('Bundskat','b',P2),
      ('Mellem-skat','m',P2),('Mellem-skattegrænse','mg',KR),('Topskat','t',P2),('Topskatte-grænse','tg',KR),('Toptop-skat','tt',P2),('Toptop-skattegrænse','ttg',KR),('Skatteloft','loft',P2),('Loftet gælder til og med','lf',None),
      ('Person-fradrag','pf',KR),('Beskæfti-gelses-fradrag, sats','bf',P2),('Beskæfti-gelses-fradrag, maks.','bfmax',KR),('Job-fradrag, sats','jf',P2),('Jobfradrag af løn over','jfg',KR),('Job-fradrag, maks.','jfmax',KR),('Aftaler og bemærkninger',72,None)]
    for (a,b,t) in [(0,3,'År og regulering'),(4,5,'Bidrag'),(6,8,'Skatter af al indkomst'),(9,14,'Skatter over en grænse'),(15,16,'Skatteloft'),(17,22,'Fradrag')]: w.merge_range(3,a,3,b,t,GR)
    w.write(3,23,'',GR); w.set_row(4,54)
    for c,(h,k,nf) in enumerate(cols): w.write(4,c,h,HDL if c in(0,23) else HD); w.set_column(c,c,k if isinstance(k,(int,float)) else 11.5)
    BASE=D['base']
    for i,y in enumerate(KEYS):
        r=R0+i; p={**BASE,**RULES[y]}; w.write(r,0,y,yr(y)); lvl=y if isinstance(y,int) and y<=2027 else 2027
        w.write(r,1,lvl,inp('0'))
        if isinstance(y,int) and y<=2027:
            if y==1998: w.write(r,2,'',T); w.write(r,3,100,inp('0.0'))
            else: w.write(r,2,D['reg'][str(y)]/100,inp('0.0%')); f('Regler',r,3,f'=D{r}*(1+C{r+1})',cal('0.0'))
        else: w.write(r,2,'',T); w.write(r,3,'',T)
        for c,(h,k,nf) in enumerate(cols):
            if not isinstance(k,str): continue
            if k=='lf': w.write(r,c,'mellemskat' if p['lf']=='mellem' else 'topskat',F(font_color='#0000FF',align='center',**LB))
            else: w.write(r,c,p[k],inp(nf))
        w.write(r,23,AFT[y],F(text_wrap=True,indent=1,**LB)); w.set_row(r,15 if len(AFT[y])<77 else 27 if len(AFT[y])<150 else 40)
    w.write(R0+N,0,'Ingen',SUB); w.write(R0+N,1,'Bruges kun i listen for kurve 3 på arket Figur',SUB)
    w.write(R0+N+2,0,'Regulering er ændringen i reguleringstallet i personskattelovens § 20. I 2010–2013, hvor beløbsgrænserne ikke blev reguleret, er det den underliggende procent. Beløb for 2028–2030 er i 2027-niveau. Kilder står på arket Læs mig.',SUB)
    w.write(R0+N+3,0,STJ+' Efter gældende regler er mellemskattegrænsen i 2027 659.900 kr. (rækken Uden aftalen).',SUB)
    w.freeze_panes(5,1); w.repeat_rows(3,4)
    LAST=R0+N   # excel-rækkenr. på sidste regelsæt
    Y1,YN=R0+1,R0+N
    # ---------------- Regler 2027-niveau ----------------
    w=ws['Regler 2027-niveau']; w.write(0,0,'Skatteregler omregnet til 2027-niveau',H1)
    w.write(1,0,'Beløb fra arket Regler ganges med faktoren i kolonne B. Mellem- og topskat er satserne efter nedslag for skatteloftet. Alt er formler.',SUB)
    c2=[('År',13),('Faktor til 2027-niveau',11),('AM-bidrag og særlig pension',11),('Kommune-skat',10),('Sundheds-bidrag',10),('Bundskat',10),('Mellemskat efter skatteloft',11.5),('Mellem-skattegrænse',12),('Topskat efter skatteloft',11),('Topskatte-grænse',12),('Toptop-skat',10),('Toptop-skattegrænse',12),('Person-fradrag',11),('Beskæfti-gelses-fradrag, sats',11),('Beskæfti-gelses-fradrag, maks.',11),('Job-fradrag, sats',10),('Jobfradrag af løn over',11),('Job-fradrag, maks.',10)]
    w.set_row(4,54)
    for c,(h,wd) in enumerate(c2): w.write(4,c,h,HD if c else HDL); w.set_column(c,c,wd)
    for i,y in enumerate(KEYS):
        r=R0+i; e=r+1; f('Regler 2027-niveau',r,0,f'=Regler!A{e}',yr(y))
        f('Regler 2027-niveau',r,1,f'=INDEX(Regler!$D${Y1}:$D${YN},MATCH(2027,Regler!$A${Y1}:$A${YN},0))/INDEX(Regler!$D${Y1}:$D${YN},MATCH(Regler!B{e},Regler!$A${Y1}:$A${YN},0))',cal('0.0000'))
        fm={2:(f'=Regler!E{e}+Regler!F{e}',P2),3:(f'=Regler!G{e}',P3),4:(f'=Regler!H{e}',P2),5:(f'=Regler!I{e}',P2),
            6:(f'=IF(Regler!Q{e}="mellemskat",MAX(0,MIN(Regler!J{e},Regler!P{e}-D{e}-E{e}-F{e})),Regler!J{e})',P2),7:(f'=Regler!K{e}*$B{e}',KR),
            8:(f'=IF(Regler!Q{e}="topskat",MAX(0,MIN(Regler!L{e},Regler!P{e}-D{e}-E{e}-F{e}-G{e})),Regler!L{e})',P2),9:(f'=Regler!M{e}*$B{e}',KR),
            10:(f'=Regler!N{e}',P2),11:(f'=Regler!O{e}*$B{e}',KR),12:(f'=Regler!R{e}*$B{e}',KR),13:(f'=Regler!S{e}',P2),14:(f'=Regler!T{e}*$B{e}',KR),15:(f'=Regler!U{e}',P2),16:(f'=Regler!V{e}*$B{e}',KR),17:(f'=Regler!W{e}*$B{e}',KR)}
        for c,(x,nf) in fm.items(): f('Regler 2027-niveau',r,c,x,cal(nf))
    w.freeze_panes(5,1)
    w.write(R0+N+1,0,STJ,SUB)
    # ---------------- Knæk og trin ----------------
    w=ws['Knæk og trin']; S='Knæk og trin'; w.write(0,0,'Knæk på kurven og marginalskat på hvert trin',H1)
    w.write(1,0,'Et knæk er den løn før arbejdsmarkedsbidrag (2027-niveau), hvor marginalskatten skifter. Knækkene sorteres, og marginalskatten beregnes midt på hvert trin.',SUB)
    w.merge_range(3,1,3,7,'Knæk: løn før AM-bidrag, 2027-niveau',GR); w.merge_range(3,8,3,14,'Knæk i rækkefølge (3,5 mio. kr. = slut på aksen)',GR); w.merge_range(3,15,3,22,'Marginalskat på trinnet',GR); w.write(3,23,'',GR); w.write(3,0,'',GR)
    h3=['År','Person-fradrag','Jobfradrag','Maks. jobfradrag','Maks. beskæfti-gelsesfradrag','Mellem-skattegrænse','Topskatte-grænse','Toptop-skattegrænse']+[f'Knæk {n}' for n in range(1,8)]+[f'Trin {n}' for n in range(1,9)]+['Højeste marginal-skat']
    w.set_row(4,42); w.set_column(0,0,13); w.set_column(1,14,11.5); w.set_column(15,23,9)
    for c,h in enumerate(h3): w.write(4,c,h,HD if c else HDL)
    Q="'Regler 2027-niveau'!"
    for i,y in enumerate(KEYS):
        r=R0+i; e=r+1; f(S,r,0,f'=Regler!A{e}',yr(y))
        kn=[f'={Q}M{e}*({Q}D{e}+{Q}E{e}+{Q}F{e})/(({Q}D{e}+{Q}E{e})*(1-{Q}C{e}-{Q}N{e})+{Q}F{e}*(1-{Q}C{e}))',
            f'=IF({Q}P{e}>0,{Q}Q{e},"")',f'=IF({Q}P{e}>0,{Q}Q{e}+{Q}R{e}/{Q}P{e},"")',f'=IF({Q}N{e}>0,{Q}O{e}/{Q}N{e},"")',
            f'=IF({Q}G{e}>0,{Q}H{e}/(1-{Q}C{e}),"")',f'=IF({Q}I{e}>0,{Q}J{e}/(1-{Q}C{e}),"")',f'=IF({Q}K{e}>0,{Q}L{e}/(1-{Q}C{e}),"")']
        for c,x in enumerate(kn): f(S,r,1+c,x,cal('#,##0'))
        for n in range(1,8): f(S,r,7+n,f'=IF(COUNT($B{e}:$H{e})>={n},SMALL($B{e}:$H{e},{n}),{XM})',cal('#,##0'))
        for n in range(1,9):
            lo='0' if n==1 else f'{cn(6+n)}{e}'; hi=str(XM) if n==8 else f'{cn(7+n)}{e}'; x=f'(({lo}+{hi})/2)'
            f(S,r,14+n,(f'={Q}$C{e}+IF({x}>$B{e},({Q}$D{e}+{Q}$E{e})*(1-{Q}$C{e}-IF({Q}$N{e}>0,IF({x}<$E{e},{Q}$N{e},0),0)-IF({Q}$P{e}>0,IF(AND({x}>$C{e},{x}<$D{e}),{Q}$P{e},0),0))+{Q}$F{e}*(1-{Q}$C{e}),0)'
               f'+(1-{Q}$C{e})*(IF({Q}$G{e}>0,IF({x}>$F{e},{Q}$G{e},0),0)+IF({Q}$I{e}>0,IF({x}>$G{e},{Q}$I{e},0),0)+IF({Q}$K{e}>0,IF({x}>$H{e},{Q}$K{e},0),0))'),cal(P1))
        f(S,r,23,f'=MAX(P{e}:W{e})',cal(P1,bold=True))
    w.write(R0+N+1,0,STJ,SUB); w.freeze_panes(5,1)
    K="'Knæk og trin'!"
    def marg(row,wage): # marginalskat ved en løn i 2027-niveau; row = rækkenr. i listen (celle), wage = celle
        return f'INDEX({K}$P${Y1}:$W${YN},{row},1+SUMPRODUCT(--(INDEX({K}$I${Y1}:$O${YN},{row},0)<={wage})))'
    margr=lambda e,wage: f'INDEX({K}$P{e}:$W{e},1+SUMPRODUCT(--({K}$I{e}:$O{e}<={wage})))'  # samme, når rækken er kendt
    MATCH=lambda cell: f'MATCH({cell},Regler!$A${Y1}:$A${YN},0)'
    # ---------------- Figur ----------------
    w=ws['Figur']; S='Figur'; w.set_column(0,0,25); w.set_column(1,9,14)
    w.write(0,0,'Figur: marginalskat efter løn',H1); w.write(1,0,'Vælg i de gule felter. Figurerne følger med og kan kopieres til Word eller PowerPoint.',SUB)
    for c,h in enumerate(['','Kurve 1','Kurve 2','Kurve 3']): w.write(3,c,h,HD if c else HDL)
    w.write(4,0,'Regler for',TB)
    for c,v in enumerate([2030,1998,'Uden aftalen']): w.write(4,1+c,v,sel())
    w.data_validation(4,1,4,2,{'validate':'list','source':f'=Regler!$A${Y1}:$A${YN}','error_title':'Ukendt år','error_message':'Vælg et år fra listen.'})
    w.data_validation(4,3,4,3,{'validate':'list','source':f'=Regler!$A${Y1}:$A${YN+1}','error_title':'Ukendt år','error_message':'Vælg et år fra listen eller Ingen.'})
    w.write(4,4,'"Uden aftalen" er gældende regler med beløb for 2027. Vælg "Ingen" for at fjerne kurve 3 (slet også stregen i forklaringen).',SUBI)
    w.write(5,0,'Navn i figuren',TB)
    for c in 'BCD':
        f(S,5,'ABCD'.index(c),f'=IF({c}5="Ingen","",IF({c}5="Uden aftalen","Uden aftalen",IF({c}5>=2027,{c}5&" med aftalen",{c}5&"")))',F(align='center',**LB))
    w.write(6,0,'Beløb i niveau for',TB); w.write(6,1,2027,sel()); w.data_validation(6,1,6,1,{'validate':'list','source':[y for y in range(1998,2028) if not 2010<=y<=2013],'error_title':'Ukendt niveau','error_message':'Vælg et år fra listen. 2010–2013 kan ikke vælges, fordi beløbsgrænserne ikke blev reguleret.'}); w.write(6,4,'Lønnen omregnes med reguleringstallet, så figuren kan vises i fx 2026-niveau. 2010–2013 er ikke med, fordi beløbsgrænserne ikke blev reguleret.',SUBI)
    w.write(7,0,'Figurens titel',TB); w.merge_range(7,1,7,3,'Marginalskat efter løn',sel()); w.write(7,4,'Skriv selv en anden titel, hvis du vil.',SUBI)
    w.write(8,0,'Aksetitel',TB); f(S,8,1,'="Løn før arbejdsmarkedsbidrag, 1.000 kr. ("&B7&"-niveau)"',T)
    w.write(9,0,'Note til figuren',TB); w.set_row(9,56)
    w.merge_range(9,1,9,9,'',TW)
    f(S,9,1,'="Anm.: Marginalskat af løn inkl. arbejdsmarkedsbidrag for en ugift lønmodtager uden børn. Gennemsnitlig kommuneskat ekskl. kirkeskat. Beløb er omregnet til "&B7&"-niveau med reguleringstallet i personskattelovens § 20."'
      '&IF(COUNTIFS(B5:D5,">=1999",B5:D5,"<=2001")>0," Særlig pensionsopsparing på 1 pct. er regnet med i 1999–2001.","")'
      f'&IF(OR(COUNTIF(B5:D5,">=2027")>0,COUNTIF(B5:D5,"Uden aftalen")>0)," Aftalen er {PLAN} (status pr. {DATO}).","")'
      '&" "&"Kilde: Regnearket Marginalskat 1998–2030, beregnet ud fra Skatte- og Vækstministeriets satser og beløbsgrænser."',TW)
    w.write(10,0,'Hjælpefelt: række og faktor',SUB)
    for c in 'BCD': f(S,10,'ABCD'.index(c),f'=IF({c}5="Ingen",0,{MATCH(c+"5")})',F(font_color=GREY,align='center'))
    f(S,10,4,f'=INDEX(Regler!$D${Y1}:$D${YN},MATCH(B7,Regler!$A${Y1}:$A${YN},0))/INDEX(Regler!$D${Y1}:$D${YN},MATCH(2027,Regler!$A${Y1}:$A${YN},0))',F(font_color=GREY,align='center',num_format='0.0000'))
    w.set_h_pagebreaks([35])
    ST=37   # tabel med trin (0-indekseret overskriftsrække)
    w.write(ST-2,0,'Trin på kurverne',H2); w.write(ST-2,2,'Klar til en tabel i et notat. Løn før arbejdsmarkedsbidrag i det valgte niveau, afrundet til 100 kr.',SUB)
    w.write(ST-1,0,'',GR)
    for k in range(3):
        c0=1+3*k; w.merge_range(ST-1,c0,ST-1,c0+2,'',GR); f(S,ST-1,c0,f'={"BCD"[k]}6',GR)
        for j,h in enumerate(['Løn fra, kr.','Løn til, kr.','Marginalskat']): w.write(ST,c0+j,h,HD)
    w.write(ST,0,'Trin',HDL)
    for n in range(1,9):
        r=ST+n; w.write(r,0,n,YR)
        for k in range(3):
            c0=1+3*k; col='BCD'[k]; idx=f'${col}$11'
            lo='0' if n==1 else f'INDEX({K}$I${Y1}:$O${YN},{idx},{n-1})'; hi=str(XM) if n==8 else f'INDEX({K}$I${Y1}:$O${YN},{idx},{n})'
            tom=f'{idx}=0' if n==1 else f'IF({idx}=0,TRUE,{lo}>={hi})'
            f(S,r,c0,f'=IF({tom},"",ROUND({lo}*$E$11,-2))',cal('#,##0'))
            f(S,r,c0+1,f'=IF({tom},"",IF({hi}>={XM},"og derover",ROUND({hi}*$E$11,-2)))',cal('#,##0'))
            f(S,r,c0+2,f'=IF({tom},"",INDEX({K}$P${Y1}:$W${YN},{idx},{n}))',cal(P1,bold=True))
    PT=ST+12  # punkter til figuren
    w.write(PT-1,0,'Data bag figurerne',H2); w.write(PT-1,2,'To punkter pr. trin. Løn i 1.000 kr.',SUB)
    w.write(PT,0,'Punkt',HDL)
    for k in range(3):
        c0=1+2*k; f(S,PT,c0,f'="Løn, "&{"BCD"[k]}6',HD); f(S,PT,c0+1,f'={"BCD"[k]}6',HD)
    w.set_row(PT,30)
    for q in range(16):
        r=PT+1+q; n=q//2+1; w.write(r,0,q+1,YR)
        for k in range(3):
            c0=1+2*k; idx=f'${"BCD"[k]}$11'; b=n-1 if q%2==0 else n
            x='0' if b==0 else str(XM) if b==8 else f'INDEX({K}$I${Y1}:$O${YN},{idx},{b})'
            f(S,r,c0,f'=IF({idx}=0,NA(),IF({x}>={XM},{XM},{x}*$E$11)/1000)',cal('#,##0.0'))   # kurven er vandret efter sidste knæk og føres altid til aksens ende
            f(S,r,c0+1,f'=IF({idx}=0,NA(),INDEX({K}$P${Y1}:$W${YN},{idx},{n}))',cal(P1))
    w.conditional_format(PT+1,1,PT+16,6,{'type':'formula','criteria':f'=ISNA(B{PT+2})','format':wb.add_format({'font_color':'#FFFFFF'})})
    fnt=lambda s=9,b=False,c='#14143C': {'name':'Arial','size':s,'bold':b,'color':c}
    def chart(xmax,maj,sub):
        ch=wb.add_chart({'type':'scatter','subtype':'straight'})
        for k,(col,wd,ds) in enumerate([(RED,2.5,'solid'),(NAVY,2.25,'solid'),(GREY,2,'dash')]):
            c0=1+2*k; ch.add_series({'name':f"=Figur!${'BCD'[k]}$6",'categories':['Figur',PT+1,c0,PT+16,c0],'values':['Figur',PT+1,c0+1,PT+16,c0+1],'line':{'color':col,'width':wd,'dash_type':ds},'marker':{'type':'none'}})
        ch.set_title({'name':'=Figur!$B$8','name_font':fnt(12,True),'overlay':False})
        ch.set_x_axis({'name':'=Figur!$B$9','name_font':fnt(),'num_font':fnt(),'min':0,'max':xmax,'major_unit':maj,'num_format':'#,##0','major_gridlines':{'visible':False},'line':{'color':NAVY},'major_tick_mark':'outside'})
        ch.set_y_axis({'name':'Marginalskat','name_font':fnt(),'num_font':fnt(),'min':0,'max':.7,'major_unit':.1,'num_format':'0%','major_gridlines':{'visible':True,'line':{'color':'#E3DCDA','width':.75}},'line':{'none':True}})
        ch.set_legend({'position':'bottom','font':fnt(10)}); ch.set_size({'width':590,'height':440}); ch.set_chartarea({'border':{'none':True},'fill':{'color':'#FFFFFF'}})
        ch.show_na_as_empty_cell() if hasattr(ch,'show_na_as_empty_cell') else None
        ch.show_blanks_as('gap'); return ch
    w.insert_chart(12,0,chart(1000,100,''),{'x_offset':2,'y_offset':4,'description':'Marginalskat efter løn op til 1 mio. kr. for de valgte regler'})
    w.insert_chart(12,5,chart(3500,500,''),{'x_offset':10,'y_offset':4,'description':'Marginalskat efter løn op til 3,5 mio. kr. for de valgte regler'})
    w.write(11,0,'Løn op til 1 mio. kr.',H2); w.write(11,5,'  Løn op til 3,5 mio. kr. (med toptopskat)',H2)
    # ---------------- Over tid ----------------
    w=ws['Over tid']; S='Over tid'; w.set_column(0,0,16); w.set_column(1,4,15); w.set_column(5,5,3)
    w.write(0,0,'Figur: marginalskat over tid',H1); w.write(1,0,'Skriv tre lønninger i de gule felter (2027-niveau, under 3,5 mio. kr.). Tallene viser marginalskatten ved den samme relative løn i hvert år.',SUB)
    w.write(3,0,'Løn, kr.',TB)
    for c,v in enumerate([400000,650000,800000]): w.write(3,1+c,v,sel('#,##0'))
    w.data_validation(3,1,3,3,{'validate':'decimal','criteria':'between','minimum':0,'maximum':3499999,'error_title':'Løn','error_message':'Skriv en løn mellem 0 og 3.499.999 kr.'})
    w.write(4,0,'År',HDL); w.set_row(4,30)
    for c in range(3): f(S,4,1+c,f'="Løn på "&FIXED({"BCD"[c]}4,0)&" kr."',HD)
    w.write(4,4,'Højeste marginalskat',HD)
    for i,y in enumerate(KEYS):
        r=R0+i; e=r+1; f(S,r,0,f'=Regler!A{e}',yr(y))
        for c in range(3): f(S,r,1+c,f'={margr(e,f"{chr(66+c)}$4")}',cal(P1))
        f(S,r,4,f'={K}X{e}',cal(P1))
    w.write(R0+N,0,STJ+' "Uden aftalen" er gældende regler med beløb for 2027.',SUB)
    ch=wb.add_chart({'type':'line'})
    for c,(col,wd,ds) in enumerate([(GREY,2.25,'solid'),(RED,2.5,'solid'),(NAVY,2.25,'solid'),(NAVY,1.75,'dash')]):
        ch.add_series({'name':['Over tid',4,1+c],'categories':['Over tid',R0,0,R0+32,0],'values':['Over tid',R0,1+c,R0+32,1+c],'line':{'color':col,'width':wd,'dash_type':ds}})
    ch.set_title({'name':'Marginalskat ved udvalgte lønninger, 1998–2030 (2027–2030: aftale, ikke vedtaget)','name_font':fnt(12,True),'overlay':False})
    ch.set_x_axis({'num_font':fnt(),'interval_unit':4,'interval_tick':4,'line':{'color':NAVY}}); ch.set_y_axis({'name':'Marginalskat','name_font':fnt(),'num_font':fnt(),'min':.3,'max':.7,'major_unit':.1,'num_format':'0%','major_gridlines':{'visible':True,'line':{'color':'#E3DCDA','width':.75}},'line':{'none':True}})
    ch.set_legend({'position':'bottom','font':fnt(10)}); ch.set_size({'width':640,'height':440}); ch.set_chartarea({'border':{'none':True},'fill':{'color':'#FFFFFF'}})
    w.insert_chart(3,6,ch,{'description':'Marginalskat over tid ved de valgte lønninger'}); w.write(26,6,'Note til figuren',TB); w.merge_range(27,6,32,15,'',TW)
    w.write(27,6,f'Anm.: Marginalskat inkl. arbejdsmarkedsbidrag ved samme relative løn i alle år (2027-niveau) for en ugift lønmodtager uden børn. Gennemsnitlig kommuneskat ekskl. kirkeskat. I 1999–2001 er særlig pensionsopsparing på 1 pct. regnet med. 2027–2030 følger {PLAN} (status pr. {DATO}). Aksen begynder ved 30 pct. Kilde: Regnearket Marginalskat 1998–2030, beregnet ud fra Skatte- og Vækstministeriets satser og beløbsgrænser.',TW); w.freeze_panes(5,1)
    # ---------------- Eksempel ----------------
    w=ws['Eksempel']; S='Eksempel'; w.set_column(0,0,44); w.set_column(1,3,15); w.set_column(4,4,88)
    w.write(0,0,'Eksempel: skatten trin for trin',H1); w.write(1,0,'Vælg løn og regler i de gule felter. Beregningen er den samme, som ligger bag kurverne. Beløb er i 2027-niveau.',SUB)
    f(S,2,0,f'=IF(COUNTIF(B5:D5,">=2027")>0,"{STJ}","")',F(font_color=RED))
    w.write(3,0,'Løn før arbejdsmarkedsbidrag, kr.',TB); w.write(3,1,650000,sel('#,##0')); w.data_validation(3,1,3,1,{'validate':'decimal','criteria':'between','minimum':0,'maximum':3499999})
    w.write(4,0,'Regler for',HDL)
    for c,v in enumerate([1998,2026,2030]): w.write(4,1+c,v,sel())
    w.data_validation(4,1,4,3,{'validate':'list','source':f'=Regler!$A${Y1}:$A${YN}'}); w.write(4,4,'Sådan beregnes det',HDL)
    w.write(5,0,'Hjælpefelt: række i arket Regler',SUB)
    names=['AM-bidrag og særlig pensionsopsparing','Kommune- og amtsskat','Sundhedsbidrag','Bundskat','Mellemskat efter skatteloft','Mellemskattegrænse (personlig indkomst)','Topskat efter skatteloft','Topskattegrænse (personlig indkomst)','Toptopskat','Toptopskattegrænse (personlig indkomst)','Personfradrag','Beskæftigelsesfradrag, sats','Beskæftigelsesfradrag, maks.','Jobfradrag, sats','Jobfradrag af løn over','Jobfradrag, maks.']
    nfs=[P2,P3,P2,P2,P2,KR,P2,KR,P2,KR,KR,P2,KR,P2,KR,KR]
    w.write(7,0,'Regler, 2027-niveau',H2)
    for j,nm in enumerate(names): w.write(8+j,0,nm,T); w.write(8+j,4,'Fra arket Regler 2027-niveau' if j==0 else '',F(font_color=GREY,indent=1,**LB))
    calc=[('Løn før arbejdsmarkedsbidrag','{c4}','Den valgte løn'),('AM-bidrag og særlig pensionsopsparing','{c}28*{c}9','Løn × sats'),('Personlig indkomst','{c}28-{c}29','Løn − bidrag'),
      ('Beskæftigelsesfradrag','MIN({c}20*{c}28,{c}21)','Løn × sats, højst det maksimale fradrag'),('Jobfradrag','MIN({c}22*MAX(0,{c}28-{c}23),{c}24)','Løn over grænsen × sats, højst det maksimale fradrag'),('Skattepligtig indkomst','{c}30-{c}31-{c}32','Personlig indkomst − fradragene'),
      ('Kommuneskat og sundhedsbidrag','({c}10+{c}11)*{c}33','Af skattepligtig indkomst, før personfradrag'),('Bundskat','{c}12*{c}30','Af personlig indkomst, før personfradrag'),
      ('Skatteværdi af personfradrag','-MIN(({c}10+{c}11+{c}12)*{c}19,{c}34+{c}35)','Personfradrag × (kommuneskat + sundhedsbidrag + bundskat), højst skatten ovenfor'),
      ('Mellemskat','{c}13*MAX(0,{c}30-{c}14)','Af personlig indkomst over grænsen'),('Topskat','{c}15*MAX(0,{c}30-{c}16)','Af personlig indkomst over grænsen'),('Toptopskat','{c}17*MAX(0,{c}30-{c}18)','Af personlig indkomst over grænsen'),
      ('Skat i alt','{c}29+SUM({c}34:{c}39)','Bidrag og skatter')]
    w.write(26,0,'Beregning, kr.',H2)
    TAXF=lambda c,wg: f'({wg}*{c}9+MAX(0,({c}10+{c}11)*({wg}*(1-{c}9)-MIN({c}20*{wg},{c}21)-MIN({c}22*MAX(0,{wg}-{c}23),{c}24))+{c}12*{wg}*(1-{c}9)-({c}10+{c}11+{c}12)*{c}19)+{c}13*MAX(0,{wg}*(1-{c}9)-{c}14)+{c}15*MAX(0,{wg}*(1-{c}9)-{c}16)+{c}17*MAX(0,{wg}*(1-{c}9)-{c}18))'
    for k in range(3):
        c='BCD'[k]; f(S,5,1+k,f'={MATCH(c+"5")}',F(font_color=GREY,align='center'))
        for j in range(16): f(S,8+j,1+k,f"=INDEX({Q}{cn(2+j)}${Y1}:{cn(2+j)}${YN},{c}$6)",cal(nfs[j]))
        for j,(nm,x,t) in enumerate(calc): f(S,27+j,1+k,'='+x.replace('{c4}','$B$4').replace('{c}',c),cal('#,##0;-#,##0;–',**({'bold':True,'top':1} if j==12 else {})))
        f(S,42,1+k,f'={marg(c+"$6","$B$4")}',cal(P1,bold=True,bg_color=BOX)); f(S,43,1+k,f'=({TAXF(c,"($B$4+100)")}-{c}40)/100',cal(P1)); f(S,44,1+k,f'=IF({c}28=0,0,{c}40/{c}28)',cal(P1))
    for j,(nm,x,t) in enumerate(calc): w.write(27+j,0,nm,TB if j==12 else T); w.write(27+j,4,t,F(font_color=GREY,indent=1,**LB))
    w.write(41,0,'Resultat',H2)
    for j,(nm,t) in enumerate([('Marginalskat','Fra arket Knæk og trin. Det er dette tal, kurverne viser'),('Kontrol: skat af de næste 100 kr.','Skatten beregnet ved en løn, der er 100 kr. højere. Afviger kun, når et knæk ligger inden for de 100 kr.'),('Gennemsnitsskat','Skat i alt ÷ løn. Samme forudsætninger, så bl.a. kirkeskat og grøn check er ikke med')]):
        w.write(42+j,0,nm,TB if j==0 else T); w.write(42+j,4,t,F(font_color=GREY,indent=1,**LB))
    w.freeze_panes(5,1)
    # ---------------- Aftaler ----------------
    w=ws['Aftaler']; w.write(0,0,'Aftaler og ændringer i personskatten',H1); w.write(1,0,'Samme oversigt som på hjemmesiden, ordnet efter det år, ændringerne begynder at virke. Til sidst står fire aftaler, der ikke ændrer figuren. Navnene følger Skatteøkonomisk redegørelse 2026, boks 3A.1.',SUB)
    for c,(h,wd) in enumerate([('Virker i',12),('Aftale eller ændring',44),('Bemærkning',22),('Kort fortalt',48),('Konkrete ændringer',110)]): w.write(3,c,h,HDL); w.set_column(c,c,wd)
    for i,x in enumerate(D['rf']):
        li='\n'.join('• '+l['t']+(' (påvirker ikke figurerne)' if l['nf'] else '') for l in x['li'])
        for c,v in enumerate([x['when'],x['nm'],x['ag'],x['what'],li]): w.write(4+i,c,v,TWB if c==1 else TW)
        w.set_row(4+i,max(28,13.5*sum(1+len(l)//118 for l in li.split('\n'))+4))
    w.freeze_panes(4,2); w.autofilter(3,0,3+len(D['rf']),4)
    # ---------------- Kontrol ----------------
    w=ws['Kontrol']; S='Kontrol'; w.set_column(0,0,58); w.set_column(1,12,14.5)
    w.write(0,0,'Kontrol af beregningerne',H1); w.write(1,0,'Regnearket sammenlignes med ministeriets offentliggjorte tal for hvert år 1998–2026, med Skatteøkonomisk redegørelse 2026 og med hjemmesidens beregning.',SUB)
    w.write(3,0,'Samlet resultat',TB)
    w.write(5,0,'Mod Skatteøkonomisk redegørelse 2026, kapitel 3',H2)
    for c,h in enumerate(['Størrelse','Regnearket','Ministeriet','Forskel','Vurdering']): w.write(6,c,h,HD if c else HDL)
    ix=lambda y: KEYS.index(y)+1
    kn=lambda col,y: f'={K}{col}{R0+ix(y)}'
    m_=lambda y,wg: margr(R0+ix(y),wg)
    chk=[('Topskattegrænse 1998, løn i kr.',kn('G',1998),592700,'kr'),('Mellemskattegrænse 1998, løn i kr.',kn('F',1998),327800,'kr'),('Jobfradrag begynder 2030, løn i kr.',kn('C',2030),242100,'kr'),('Maks. jobfradrag 2030, løn i kr.',kn('D',2030),313200,'kr'),
      ('Maks. beskæftigelsesfradrag 2030, løn i kr.',kn('E',2030),511400,'kr'),('Mellemskattegrænse uden aftalen, løn i kr.',kn('F','Uden aftalen'),717300,'kr'),('Topskattegrænse 2030, løn i kr.',kn('G',2030),870100,'kr'),
      ('Højeste marginalskat 1998',f'={K}X{R0+ix(1998)}',.614,'p'),('Højeste marginalskat uden aftalen',f'={K}X{R0+ix("Uden aftalen")}',.605,'p'),('Marginalskat 2030 ved 650.000 kr. i løn','='+m_(2030,650000),.421,'p'),
      ('Ændring 1998–2030 ved 400.000 kr. i løn',f'={m_(2030,400000)}-{m_(1998,400000)}',-.111,'p'),('Ændring 1998–2030 ved 650.000 kr. i løn',f'={m_(2030,650000)}-{m_(1998,650000)}',-.193,'p'),
      ('Ændring siden 1998 ved 800.000 kr. i løn, uden aftalen',f'={m_("Uden aftalen",800000)}-{m_(1998,800000)}',-.124,'p'),('Ændring siden 1998 ved 3 mio. kr. i løn, uden aftalen',f'={m_("Uden aftalen",3000000)}-{m_(1998,3000000)}',-.009,'p')]
    for i,(nm,x,v,u) in enumerate(chk):
        r=7+i; e=r+1; nf='#,##0' if u=='kr' else '0.0%'
        w.write(r,0,nm,T); f(S,r,1,x,cal(nf)); w.write(r,2,v,inp(nf)); f(S,r,3,f'=B{e}-C{e}',cal('#,##0;-#,##0;0' if u=='kr' else '0.00%;-0.00%;0.00%')); f(S,r,4,f'=IF(ABS(D{e})<={f"0.001*C{e}" if u=="kr" else "0.001"},"OK","Tjek")',F(align='center',**LB))
    c1,cN=8,7+len(chk); w.write(cN,0,'Grænsen for OK er 0,1 pct. af lønnen og 0,1 procentpoint for marginalskat. Ministeriets tal er afrundede. Den største forskel er ca. 300 kr. for topskattegrænsen i 1998, når den omregnes til 2027-niveau.',SUB)
    q0=cN+3; w.write(q0-1,0,'Mod ministeriets marginalskatteprocenter for hvert år',H2); w.set_row(q0,42)
    for c,h in enumerate(['År','Laveste, regnearket','Laveste, ministeriet','Højeste, regnearket','Højeste, ministeriet','Største forskel','Vurdering']): w.write(q0,c,h,HD if c else HDL)
    for i,(y,(lav,hoej)) in enumerate(MIN.items()):
        r=q0+1+i; e=r+1; w.write(r,0,y,YR); f(S,r,1,'='+m_(y,200000),cal('0.00%')); w.write(r,2,lav/100,inp('0.0%')); f(S,r,3,f'={K}X{R0+ix(y)}',cal('0.00%')); w.write(r,4,hoej/100,inp('0.0%'))
        f(S,r,5,f'=MAX(ABS(B{e}-C{e}),ABS(D{e}-E{e}))',cal('0.00%')); f(S,r,6,f'=IF(F{e}<=0.001,"OK","Tjek")',F(align='center',**LB))
    q1,qN=q0+2,q0+1+len(MIN)
    w.write(qN,0,'Kilde: Skatte- og Vækstministeriet, Marginalskatteprocenter siden 1993, inkl. arbejdsmarkedsbidrag. Ministeriets laveste er uden jobfradrag, så regnearket viser marginalskatten ved 200.000 kr. i løn, før jobfradraget begynder. Grænsen for OK er 0,1 procentpoint.',SUB)
    b0=qN+3; w.write(b0-1,0,f'Mod hjemmesidens beregning ({DATO}). Samme regler, så her kontrolleres kun formlerne',H2)
    hd=['År','300.000 kr., ark','300.000 kr., side','600.000 kr., ark','600.000 kr., side','900.000 kr., ark','900.000 kr., side','3 mio. kr., ark','3 mio. kr., side','Største forskel','Vurdering']; w.set_row(b0,42)
    for c,h in enumerate(hd): w.write(b0,c,h,HD if c else HDL)
    G={(y,wg):m for y,wg,m in D['grid']}
    for i,y in enumerate(YEARS):
        r=b0+1+i; e=r+1; w.write(r,0,y,YR)
        for j,wg in enumerate([300000,600000,900000,3000000]): f(S,r,1+2*j,'='+m_(y,wg),cal('0.00%')); w.write(r,2+2*j,round(G[(y,wg)],10),inp('0.00%'))
        f(S,r,9,f'=MAX(ABS(B{e}-C{e}),ABS(D{e}-E{e}),ABS(F{e}-G{e}),ABS(H{e}-I{e}))',cal('0.0000%')); f(S,r,10,f'=IF(J{e}<0.000001,"OK","Tjek")',F(align='center',**LB))
    d1,dN=b0+2,b0+1+len(YEARS)
    tot=len(chk)+len(MIN)+len(YEARS); f(S,3,1,f'=IF(COUNTIF(E{c1}:E{cN},"OK")+COUNTIF(G{q1}:G{qN},"OK")+COUNTIF(K{d1}:K{dN},"OK")={tot},"Alt OK","Tjek")',F(bold=True,align='center',bg_color=BOX)); w.write(3,2,'Hvis du retter reglerne på arket Regler, vil kontrollen melde Tjek. Det er meningen.',SUBI)
    bad=wb.add_format({'bg_color':'#F3C9D4','font_color':RED,'bold':True})
    for a in (f'E{c1}:E{cN}',f'G{q1}:G{qN}',f'K{d1}:K{dN}','B4'): w.conditional_format(a,{'type':'cell','criteria':'==','value':'"Tjek"','format':bad})
    # ---------------- Læs mig ----------------
    w=ws['Læs mig']; w.set_column(0,0,26); w.set_column(1,1,104); r=0
    w.write(r,0,'Marginalskat 1998–2030',H1); r=1; w.write(r,0,f'Skatteregler og beregninger bag hjemmesiden Marginalskattens historie. Status pr. {DATO}.',SUB); r=2; w.write(r,0,f'Lavet af {NAVN}. Regnearket er ikke udgivet eller godkendt af Skatte- og Vækstministeriet.',SUB)
    link=F(font_color=NAVY,underline=1,**LB); linkw=F(font_color=NAVY,underline=1,text_wrap=True,valign='top',**LB)
    def sec(t): 
        nonlocal r; r+=2; w.write(r,0,t,H2)
    def row(a,b,h=None,la=None,lb=None):
        nonlocal r; r+=1
        if la: w.write_url(r,0,la,link,a)
        else: w.write(r,0,a,TWB)
        if lb: w.write_url(r,1,lb,linkw,b)
        else: w.write(r,1,b,TW)
        w.set_row(r,h or 15*(1+len(b)//122)+3)
    sec('Lav en figur til et notat')
    row('1. Vælg regler','Gå til arket Figur, og vælg op til tre regelsæt i de gule felter, fx 1998, 2030 og Uden aftalen.')
    row('2. Vælg niveau','Vælg eventuelt et andet beløbsniveau end 2027.')
    row('3. Kopiér','Kopiér figuren til Word eller PowerPoint. Teksten i feltet Note til figuren kan bruges under figuren.')
    row('Udvikling over tid','Brug arket Over tid, hvis figuren skal vise marginalskatten år for år ved bestemte lønninger. Teksten under figuren kan kopieres med.')
    sec('Arkene')
    for n,t in [('Figur','Marginalskat efter løn for op til tre regelsæt. To figurer, en tabel med trin og data bag figurerne.'),('Over tid','Marginalskat 1998–2030 ved tre valgfrie lønninger og den højeste marginalskat.'),('Eksempel','Skatten beregnet linje for linje for én løn og tre regelsæt.'),('Regler','Satser og beløbsgrænser i hvert års niveau. Her ligger alle indtastede tal.'),('Regler 2027-niveau','Beløbene omregnet til 2027-niveau og satserne efter skatteloft.'),('Knæk og trin','Hvor kurven knækker, og marginalskatten på hvert trin. Det er kurverne på hjemmesiden.'),('Aftaler','Hvilke aftaler der har ændret reglerne, og hvad de ændrede.'),('Kontrol','Sammenligning med ministeriets tal, bl.a. for hvert år 1998–2026, og med hjemmesiden.')]: row(n,t,la=f"internal:'{n}'!A1")
    sec('Farver')
    r+=1; w.write(r,0,'Gult felt',sel()); w.write(r,1,'Felter, du selv vælger eller skriver i.',T)
    r+=1; w.write(r,0,'Blå tal',F(font_color='#0000FF',**LB)); w.write(r,1,'Indtastede regler og sammenligningstal.',T)
    r+=1; w.write(r,0,'Sorte tal',T); w.write(r,1,'Formler. Ret dem ikke.',T)
    sec('Forudsætninger')
    row('Person','Ugift lønmodtager uden børn og uden andre indkomster eller fradrag.')
    row('Løn','Før arbejdsmarkedsbidrag og uden pensionsindbetalinger.')
    row('Marginalskat','Satserne i skatteskalaen (skalamarginalskatten). Ministeriet offentliggør også en faktisk marginalskat, som er højere.')
    row('Med i beregningen','Arbejdsmarkedsbidrag, kommune- og amtsskat, sundhedsbidrag, bund-, mellem-, top- og toptopskat, personfradrag, beskæftigelses- og jobfradrag, det skrå skatteloft og særlig pensionsopsparing i 1999–2001.')
    row('Ikke med','Kirkeskat, seniorfradrag og fradrag for enlige forsørgere. Heller ikke aftrapning af grøn check, børne- og ungeydelse, boligstøtte og tilskud til daginstitution eller moms og afgifter.')
    row('Kommuneskat','Landsgennemsnit ekskl. kirkeskat, før 2007 inkl. amtsskat og med færre decimaler. Fra 2026 bruges 25,05 pct. som i Skatteøkonomisk redegørelse 2026.')
    row('2027-niveau','Beløb omregnes med reguleringstallet i personskattelovens § 20, som omtrent følger lønudviklingen. Årene sammenlignes ved samme relative løn, ikke ved samme købekraft.')
    row('2027–2030','Følger Aftale om skattereform (november 2026). Den er ikke vedtaget. Et lovudkast, der bl.a. afskaffer mellemskatten, er i høring til 11. januar 2027. Toptopskatten skal afskaffes i et senere lovforslag. Beløb for 2028–2030 er i 2027-niveau.')
    row('Uden aftalen','Gældende regler med beløb for 2027. Satser og grænser er de samme som i 2027 med aftalen bortset fra mellemskattegrænsen, som er 659.900 kr. i stedet for 673.900 kr.')
    row('Særlige år','Beløbene i 2010–2013 blev ikke reguleret. De omregnes med den underliggende reguleringsprocent, så grænserne falder i 2027-niveau.')
    sec('Kilder')
    for a,b,u in [('Satser og grænser','Skatte- og Vækstministeriet: Centrale skattesatser i skattelovgivningen (tidsserier) og tilsvarende tidsserier for beløbsgrænser','https://svmn.dk/tal-og-metode/satser/tidsserier/centrale-skattesatser-i-skattelovgivningen-2018-2024'),
      ('Reguleringstal','Skatte- og Vækstministeriet: Reguleringstallet i PSL § 20 – en historisk oversigt','https://svmn.dk/tal-og-metode/satser/skattehistorik/reguleringstallet-i-psl-20-en-historisk-oversigt'),
      ('2026-satser','Skattestyrelsen: Bundskat, mellemskat, topskat og toptopskat','https://skat.dk/hjaelp/bundskat-mellemskat-topskat-og-toptopskat'),
      ('Marginalskat pr. år','Skatte- og Vækstministeriet: Marginalskatteprocenter siden 1993','https://svmn.dk/tal-og-metode/satser/tidsserier/marginalskatteprocenter-siden-1993'),
      ('Kommuneskat fra 2007','Skatte- og Vækstministeriet: Kommuneskatter, gennemsnitsprocenter siden 2007','https://svmn.dk/tal-og-metode/satser/statistik-i-kommunerne/kommuneskatter-gennemsnitsprocenter-siden-2007'),
      ('Kommuneskat før 2007','Skatte- og Vækstministeriet: Kommuneskatter, gennemsnitsprocenter 1977–2006 (1998: Indenrigsministeriet, Det kommunale budget 1999)','https://svmn.dk/tal-og-metode/satser/statistik-i-kommunerne/kommuneskatter-gennemsnitsprocenter-1977-2006'),
      ('2027 uden aftalen','Deloitte: Skattegrænser for 2027 (mellemskattegrænse 659.900 kr.)','https://www.deloitte.com/dk/en/services/tax/perspectives/skattegraenser-for-2027.html'),
      ('Aftaler og kontroltal','Skatte- og Vækstministeriet: Skatteøkonomisk redegørelse 2026, kapitel 3 og boks 3A.1','https://svmn.dk/media/gilfc2rp/skatteoekonomisk-redegoerelse-2026.pdf'),
      ('Aftalen fra november 2026','PwC: Regeringen har indgået aftale om en skattereform','https://www.pwc.dk/da/artikler/2026/11/regeringen-har-indgaaet-aftale-om-en-skattereform.html'),
      ('Kode og ny version','GitHub: jcaggebo/marginalskat','https://github.com/jcaggebo/marginalskat')]: row(a,b,lb=u)
    ws['Læs mig'].activate(); wb.close()

if __name__=='__main__':
    import openpyxl
    ud=os.path.join(HER,'marginalskat.xlsx')
    with tempfile.TemporaryDirectory() as t:
        a,b=os.path.join(t,'a.xlsx'),os.path.join(t,'b.xlsx'); build(a)
        openpyxl.load_workbook(a).save(b)      # uden gemte værdier, så LibreOffice regner alle formler
        subprocess.run(['soffice','--headless','--convert-to','xlsx','--outdir',os.path.join(t,'ud'),b],check=True,capture_output=True)
        v=openpyxl.load_workbook(os.path.join(t,'ud','b.xlsx'),data_only=True)
    vals={(s.title,c.row-1,c.column-1):c.value for s in v for rk in s.iter_rows() for c in rk if c.value is not None}
    fejl=[k for k,x in vals.items() if isinstance(x,str) and x.startswith('#')]
    if fejl: sys.exit(f'Formelfejl: {fejl[:5]}')
    for k,x in vals.items():                   # dansk tusindtalsskilletegn i navnene, også før Excel har regnet
        if k[0]=='Over tid' and isinstance(x,str) and x.startswith('Løn på '): vals[k]=x.replace(',','.')
    build(ud,vals); print('marginalskat.xlsx er bygget. Kontrol:',vals.get(('Kontrol',3,1)))
