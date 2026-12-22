"""Bygger marginalskat.xlsx ud fra reglerne i index.html (RULES, RT, LOEN og reformoversigten).

Kør fra repoets mappe:  python3 byg_regneark.py
Kræver Python med xlsxwriter og openpyxl, Node og LibreOffice (soffice). LibreOffice beregner formlerne, så filen også
viser tal i en forhåndsvisning. Beløb i RULES er lovens grundbeløb. Ændres reglerne i index.html, så ret også AFT (bemærkninger pr. år),
MIN (ministeriets marginalskat pr. år), OFF (ministeriets beløbsgrænser pr. år), KILDE og de andre kontroltal. Statusdatoen læses fra sidens bund.

Arkene: Forside, Figur, Over tid, Beregn, Aftaler, Kontrol og Metode ligger på et net af 12 lige brede kolonner (B:M), ligesom
hjemmesiden. Regler, Grundbeløb, Regler 2027-niveau, Knæk og trin og Figurdata er almindelige tabeller. Farverne står i FARVER.
VALG er det, der er valgt, når regnearket åbnes. TYPER er de persontyper, man kan vælge. Deres ekstra fradrag læses fra EKSTRA i index.html, og den
lave og høje kommuneskat står i KOM.
"""
import json, subprocess, os, sys, tempfile, xlsxwriter
from xlsxwriter.utility import xl_col_to_name as cn, xl_rowcol_to_cell as adr
HER=os.path.dirname(os.path.abspath(__file__))
UDTRAEK=r"""
const h=require('fs').readFileSync(process.argv[1],'utf8');
let s=h.slice(h.lastIndexOf('<script>')+8,h.lastIndexOf('</script>'));s=s.slice(s.indexOf('const XM'),s.indexOf('const fnOf'));
const M=eval('(()=>{'+s+';return {MODEL,YEARS,mAt,RULES,EKSTRA,base,RT,LOEN}})()');
const strip=t=>t.replace(/<[^>]+>/g,'').replace(/&nbsp;/g,' ').replace(/&amp;/g,'&').replace(/\s+/g,' ').trim();
const rf=[...h.matchAll(/<details class="rf" id="([^"]+)">([\s\S]*?)<\/details>/g)].map(m=>({when:strip(m[2].match(/class="when">([\s\S]*?)<\/span>/)[1]),
 nm:strip(m[2].match(/<span class="nm">([\s\S]*?)<\/span><span class="ag/)[1]),ag:strip(m[2].match(/<span class="ag[^"]*">([\s\S]*?)<\/span>/)[1]),what:strip(m[2].match(/class="what">([\s\S]*?)<\/p>/)[1]),
 li:[...m[2].matchAll(/<li>([\s\S]*?)<\/li>/g)].map(x=>({t:strip(x[1].replace(/<span class="nf">[\s\S]*?<\/span>/g,'')),nf:!/class="nf"/.test(x[1])?'':/eget afsnit/.test(x[1])?'kan vælges på arket Figur':'ikke i figuren'}))}));
const grid=[];for(const y of M.YEARS)for(const w of [3e5,6e5,9e5,3e6])grid.push([y,w,M.mAt(y,w)]);
const dato=h.match(/Status pr\. (\d+\. [a-zæøå]+ \d{4})\. Tallene/)[1];
console.log(JSON.stringify({rt:M.RT,loen:M.LOEN,rules:M.RULES,ekstra:M.EKSTRA,base:M.base,rf,grid,dato}));
"""
D=json.loads(subprocess.run(['node','-e',UDTRAEK,os.path.join(HER,'index.html')],check=True,capture_output=True,text=True).stdout)
# ---------- FARVER: de samme som på hjemmesiden ----------
NAVY,RED,GREY,MUTE,BOX,RULE,GRID='#14143C','#97082E','#72728A','#5C5C72','#F0EDED','#E3DCDA','#ECE7E6'
BLUE,ROSA,SVAG='#2B4FA8','#F7E3E9','#B9B7C4'      # indtastede tal, ændret siden året før og tal uden betydning
SIDE='https://jcaggebo.github.io/marginalskat/'
DATO,NAVN=D['dato'],'Jens Christian Bendixen Aggebo'
PLAN='Aftale om skattereform (november 2026), som ikke er vedtaget'
STJ='* 2027–2030 følger '+PLAN+f' (status pr. {DATO}).'
YEARS=list(range(1998,2031)); KEYS=YEARS+['Uden aftalen']; N=len(KEYS)
R0=5                       # første datarække (0-indekseret) på Regler, Grundbeløb, Regler 2027-niveau og Knæk og trin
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
# Skatte- og Vækstministeriet: beløbsgrænser i hvert års kroner (hundreder), 1998–2027. 2027 er gældende regler. Bruges kun til kontrol: Regnearket regner selv beløbene ud fra grundbeløbene
OFF={'mg':[1390,1510,1643,1779,1912,1980,2540,2595,2655,2726,2798,3472,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,6412,6599],
'tg':[2512,2584,2676,2769,2852,2953,3048,3115,3187,3272,3358,3472,3899,3899,3899,4210,4491,4592,4673,4796,4989,5134,5310,5448,5525,5689,5889,6118,7779,8005],
'ttg':[0]*28+[25927,26682],
'pf':[314,323,334,334,344,356,368,376,385,395,410,429,429,429,429,420,428,434,440,450,460,462,465,467,466,480,497,516,541,557],
'bfmax':[0]*6+[70,72,73,75,123,136,136,136,141,223,250,268,280,300,343,372,394,406,435,456,451,556,633,652],
'jfg':[0]*20+[1875,1916,1958,2003,2027,2087,2161,2245,2352,2421],
'jfmax':[0]*20+[14,21,26,26,27,27,28,29,31,32],
'eemax':[0]*16+[177,179,188,198,212,224,229,234,237,244,253,483,506,520],
'esmax':[0]*28+[370,381]}
MGPLAN={2027:673900,2028:780900}                                 # mellemskattegrænsen i Aftale om skattereform (november 2026), 2027-niveau
# kilden til hvert års grundbeløb: ministeriets side med beløbsgrænser for to år ad gangen
KILDE={**dict.fromkeys(range(1998,2004),1998),**dict.fromkeys(range(2004,2008),2004),2008:2008,2009:2008,2010:2012,2011:2012,2012:2012,2013:2013,2014:2013,2015:2015,2016:2015,2017:2017,2018:2017,2019:2019,2020:2019,2021:2021,2022:2022,2023:2022,2024:2021,2025:2025,2026:2025,2027:2026,'Uden aftalen':2026}
KILDE_URL='https://svmn.dk/tal-og-metode/satser/regulering-af-beloebsgraenser/beloebsgraenser-i-skattelovgivningen-der-reguleres-efter-personskattelovens-20-'
RULES={int(k):v for k,v in D['rules'].items()}
RULES['Uden aftalen']={**RULES[2027],'mg':467000}
for t,a in (('enlig','ee'),('senior','es')):                      # ekstra beskæftigelsesfradrag: sats og maksimalt fradrag
    for y in KEYS: RULES[y][a],RULES[y][a+'max']=D['ekstra'][t].get(str(2027 if y=='Uden aftalen' else y),[0,0])
TYPER=['Lønmodtagere','Enlige forsørgere','Seniorer','Lav kommuneskat','Høj kommuneskat']; OEVRIGE='Øvrige lønmodtagere'      # OEVRIGE: navnet på den første type, når den sammenlignes med de to næste
KOM=[('Lav',.2339,'København har den laveste sats i 2027'),('Høj',.2630,'Den højeste sats i 2027, bl.a. på Lolland')]     # Skatte- og Vækstministeriet: Kommuneskatteprocenter 2027, top 20
# ministeriets laveste marginalskat for enlige forsørgere, uden og med jobfradrag (Centrale skattesatser i skattelovgivningen)
ENLIG={2014:(37.9,),2015:(38.1,),2016:(38.2,),2017:(38.1,),2018:(38.1,37.4),2019:(38.0,37.1),2020:(37.9,36.8),2021:(37.9,36.8),2022:(37.9,36.8),2023:(37.9,36.8),2024:(37.9,36.7),2025:(36.1,35.0)}

# det, der er valgt, når regnearket åbnes
VALG={'kurver':[2030,1998,'Uden aftalen'],'niveau':2027,'titel':'Marginalskat efter løn','loen':650000,'over_tid':[400000,650000,800000],'beregn':650000,'regler':[1998,2026,2030],
      'kurvetyper':[TYPER[0]]*3,'over_tid_typer':[TYPER[0]]*3,'beregn_typer':[TYPER[0]]*3}
ARK=[('Forside','Forside',RED),('Figur','Figur',RED),('Over tid','Over tid',RED),('Beregn','Beregn',RED),('Regler','Regler',NAVY),('Grundbeløb','Grundbeløb',NAVY),('Regler 2027-niveau','2027-niveau',NAVY),('Knæk og trin','Knæk og trin',NAVY),
     ('Aftaler','Aftaler',GREY),('Kontrol','Kontrol',GREY),('Metode','Metode',GREY),('Figurdata',None,'#D5D3DC')]      # navn, tekst i menuen, farve på fanen

# Bredden af tegnene i Arial (tusindedele af skriftstørrelsen). Bruges til at regne ud, hvor mange linjer en tekst fylder
BR={**dict.fromkeys('0123456789abdeghnopquåL§–«»',556),**dict.fromkeys('ckszvxyJ',500),**dict.fromkeys('ijl',222),**dict.fromkeys(' ft.,:;/I!',278),**dict.fromkeys('r()-',333),**dict.fromkeys('ABEKPSVXYÅ&',667),
    **dict.fromkeys('CDHNRUw',722),**dict.fromkeys('GOQØ',778),**dict.fromkeys('FTZø',611),'m':833,'M':833,'W':944,'æ':889,'%':889,'Æ':1000,'•':350,'→':1000}
def linjer(tekst,bredde,pt=10,fed=False):
    n,mm=0,pt*96/72/1000*(1.07 if fed else 1)
    for afsnit in tekst.split('\n'):
        n+=1; x=0
        for ord_ in afsnit.split(' '):
            b=sum(BR.get(t,600) for t in ord_)*mm
            if x and x+b>bredde: n+=1; x=0
            x+=b+278*mm
    return n
def hoejde(tekst,bredde,pt=10,luft=10,fed=False): return round(linjer(tekst,.97*bredde-6,pt,fed)*pt*96/72*1.29+luft)      # Excel bruger ca. 17 pixel til en linje i 10 punkt

def build(path,vals=None):
    wb=xlsxwriter.Workbook(path); wb.set_properties({'title':'Marginalskattens historie i tal','subject':'Skatteregler og beregninger bag Marginalskattens historie, 1998–2030','author':NAVN,'comments':f'Status pr. {DATO}. Ikke udgivet eller godkendt af Skatte- og Vækstministeriet'})
    wb.formats[0].set_font_name('Arial'); wb.formats[0].set_font_size(10)
    gemt={}
    def F(**k):
        k={'font_name':'Arial','font_size':10,'font_color':NAVY,'valign':'vcenter',**({'align':'left'} if 'indent' in k else {}),**k}; key=tuple(sorted(k.items()))
        if key not in gemt: gemt[key]=wb.add_format(k)
        return gemt[key]
    ws={n:wb.add_worksheet(n) for n,_,_ in ARK}
    for n,_,farve in ARK: ws[n].set_tab_color(farve)
    def f(sh,r,c,formel,fmt):
        v=0
        if vals is not None: v=vals.get((sh,r,c)); v='' if v is None else v
        ws[sh].write_formula(r,c,formel,fmt,v)
    def put(sh,r,c,v,fmt,c2=None,r2=None,url=None,tip=None):      # én celle eller et felt på tværs af flere
        w=ws[sh]; c2=c if c2 is None else c2; r2=r if r2 is None else r2
        if (r,c)!=(r2,c2): w.merge_range(r,c,r2,c2,'',fmt)
        if url: w.write_url(r,c,url,fmt,v,tip)
        elif isinstance(v,str) and v.startswith('='): f(sh,r,c,v,fmt)
        elif v is None or v=='': w.write_blank(r,c,None,fmt)
        else: w.write(r,c,v,fmt)
    def rig(sh,r,c,dele,fmt,c2=None,r2=None):                      # tekst med flere formater i samme celle
        put(sh,r,c,'',fmt,c2,r2); ws[sh].write_rich_string(r,c,*dele,fmt)
    def rk(sh,d):
        for r,h in d.items(): ws[sh].set_row_pixels(r,h)

    # ---------- formater ----------
    KR='#,##0;"−"#,##0;"–"'; P2='0.00 %;"−"0.00 %;"–"'; P3='0.00# %'; P1='0.0 %'; PP='+0.0" procentpoint";"−"0.0" procentpoint";0.0" procentpoint"'
    LISTE='0"  ▾";;;@"  ▾"'; LOEN='#,##0" kr."'
    LB=dict(bottom=1,bottom_color=RULE); LN=dict(bottom=2,bottom_color=NAVY)
    H1=F(bold=True,font_size=24); H2=F(bold=True,font_size=15); H3=F(bold=True,font_size=11); LEDE=F(font_size=11,font_color=MUTE); SM=F(font_size=9,font_color=MUTE); SMW=F(font_size=9,font_color=MUTE,text_wrap=True,valign='top')
    T=F(**LB)
    HD=F(bold=True,font_size=9,text_wrap=True,align='right',valign='bottom',**LN); HDL=F(bold=True,font_size=9,text_wrap=True,valign='bottom',**LN)
    GR=F(font_size=9,font_color=MUTE,bold=True); BX=F(bg_color=BOX)
    YR=F(bold=True,align='left',**LB)
    def inp(nf,**k): return F(**{**dict(font_color=BLUE,num_format=nf,align='right'),**LB,**k})
    def cal(nf,**k): return F(**{**dict(num_format=nf,align='right'),**LB,**k})
    def valgfelt(nf=LISTE,**k): return F(**{**dict(bg_color='#FFFFFF',border=1,border_color=GREY,bold=True,font_size=12,align='center',num_format=nf),**k})
    def typefelt(): return F(bg_color='#FFFFFF',border=1,border_color=GREY,font_size=9.5,align='center',num_format=LISTE)      # det lille felt med persontypen under et valgfelt
    fnt=lambda s=9,b=False,c=MUTE,**k: {'name':'Arial','size':s,'bold':b,'color':c,**k}

    # ---------- menu, net og panel ----------
    MAAL={'Figur':'B8','Over tid':'B8','Beregn':'B8'}
    def menu(sh,c0,cN):
        w=ws[sh]; w.set_row_pixels(0,32)
        for c in range(cN+(2 if c0 else 1)): w.write_blank(0,c,None,F(**LB))
        for j,(ark,t,_) in enumerate(a for a in ARK if a[1]):
            if ark==sh: w.write(0,c0+j,t,F(bold=True,font_size=9.5,font_color=RED,bottom=5,bottom_color=RED))
            else: w.write_url(0,c0+j,f"internal:'{ark}'!{MAAL.get(ark,'A1')}",F(font_size=9.5,**LB),t,f'Gå til {ark}')
    def net(sh,titel,tekst):                                       # ark på nettet af 12 kolonner
        w=ws[sh]; w.hide_gridlines(2); w.hide_row_col_headers(); w.set_column_pixels(0,0,28); w.set_column_pixels(1,12,86); w.set_column_pixels(13,13,28); menu(sh,1,12); w.freeze_panes(1,0)
        if titel: rk(sh,{1:22,2:42,3:24,4:14}); put(sh,2,1,titel,H1,12); put(sh,3,1,tekst,LEDE,12)
    def tabel(sh,titel,tekst,kol,bred):                            # almindelig tabel: rækkerne 1-3 er menu, titel og forklaring (kolonne A til bred), 4-5 er hoveder
        w=ws[sh]; w.hide_gridlines(2); menu(sh,0,kol); rk(sh,{1:38,2:36,3:24}); put(sh,1,0,titel,F(bold=True,font_size=20),bred); put(sh,2,0,tekst,F(font_color=MUTE,text_wrap=True,valign='top'),bred); w.freeze_panes(5,1)
    def note(sh,r,tekst,bred,px): put(sh,r,0,tekst,SMW,bred); rk(sh,{r:hoejde(tekst,px,9,6)})      # note under en tabel, px er bredden af kolonnerne
    PLADS=[(1,2),(4,5),(7,8),(10,11)]
    def baand(sh,r,hoejder):                                       # gråt bånd i hele arkets bredde
        for q,h in enumerate(hoejder):
            ws[sh].set_row_pixels(r+q,h)
            for c in range(14): ws[sh].write_blank(r+q,c,None,BX)
    def panel(sh,r,hoejder,etiketter):                             # bånd med op til fire felter. Etiketterne har kurvens farve og streg
        baand(sh,r,hoejder)
        for (a,b),(t,farve,streg) in zip(PLADS,etiketter): put(sh,r+1,a,t,F(bg_color=BOX,font_size=9.5,bold=True,font_color=farve,bottom=streg,bottom_color=farve),b)
    def kant(farve,streg): return dict(top=streg,top_color=farve)
    TYK,STIPLET=5,8
    Y1,YN=R0+1,R0+N                                                # excel-rækker med regelsæt
    Q="'Regler 2027-niveau'!"; K="'Knæk og trin'!"; FD='Figurdata!'
    MATCH=lambda celle: f'MATCH({celle},Regler!$A${Y1}:$A${YN},0)'
    margr=lambda e,loen: f'INDEX({K}$P{e}:$W{e},1+SUMPRODUCT(--({K}$I{e}:$O{e}<={loen})))'                                  # marginalskat ved en løn (2027-niveau) for den almindelige lønmodtager
    # ---------- persontyper: én lang tabel på Figurdata med alle regelsæt for hver type. Rækken er N*(type-1)+regelsættets nummer ----------
    LT={n:64+i for i,n in enumerate('type regel am k s b m mg t tg tt ttg pf bf bfmax jf jfg jfmax ef efmax _ b1 b2 b3 b4 b5 b6 b7 b8 _ n1 n2 n3 n4 n5 n6 n7 n8 _ t1 t2 t3 t4 t5 t6 t7 t8 t9 _ op fak'.split())}
    LG0=24; LV0=LG0+N*len(TYPER)+2      # LV0: første af de tre valgte kurver på arket Figur, regnet i det valgte niveau
    lt=lambda a,b=None: f'{FD}${cn(LT[a])}${LG0+1}:${cn(LT[b or a])}${LG0+N*len(TYPER)}'
    marg=lambda rk_,loen: f'INDEX({lt("t1","t9")},{rk_},1+SUMPRODUCT(--(INDEX({lt("n1","n8")},{rk_},0)<={loen})))'          # marginalskat ved en løn (2027-niveau) i række rk_ af den lange tabel
    TYPELISTE=f'{FD}$R$6:$R${5+len(TYPER)}'; NV=lambda i: f'{FD}$O${6+i}'; TN=lambda i: f'{FD}$P${6+i}'                      # navn og typenummer: 0-2 Figur, 3-5 Over tid, 6-8 Beregn
    def typevalg(sh,r,c,c2,valgt):
        put(sh,r,c,valgt,typefelt(),c2); ws[sh].data_validation(r,c,r,c,{'validate':'list','source':'='+TYPELISTE,'error_title':'Ukendt persontype','error_message':'Vælg en persontype fra listen.'})
    AARLISTE=f'=Regler!$A${Y1}:$A${YN}'; AARLISTE_INGEN=f'=Regler!$A${Y1}:$A${YN+1}'
    GB="'Grundbeløb'!"; GK={k:cn(7+q) for q,k in enumerate('mg tg ttg pf bfmax jfg jfmax eemax esmax'.split())}      # kolonnerne med grundbeløb
    N27=dict(mg=7,tg=9,ttg=11,pf=12,bfmax=14,jfg=16,jfmax=17,eemax=19,esmax=21)      # samme beløb på arket Regler 2027-niveau (0-indekseret)

    # ---------------- Regler ----------------
    sh='Regler'; w=ws[sh]
    cols=[('År',96,None),('Beløbs-\nniveau',72,None),('Regulerings-\ntal',84,None),('Reguleringstal\nuden nulre-\ngulering',94,None),('AM-bidrag','am',P2),('Særlig\npensions-\nopsparing','sp',P2),('Kommuneskat\n(før 2007 inkl.\namtsskat)','k',P3),('Sundheds-\nbidrag','s',P2),('Bundskat','b',P2),
      ('Mellemskat','m',P2),('Mellem-\nskattegrænse','mg',KR),('Topskat','t',P2),('Topskatte-\ngrænse','tg',KR),('Toptopskat','tt',P2),('Toptop-\nskattegrænse','ttg',KR),('Skatteloft','loft',P2),('Loftet gælder\ntil og med','lf',None),
      ('Person-\nfradrag','pf',KR),('Beskæftigelses-\nfradrag, sats','bf',P2),('Beskæftigelses-\nfradrag, maks.','bfmax',KR),('Jobfradrag,\nsats','jf',P2),('Jobfradrag\naf løn over','jfg',KR),('Jobfradrag,\nmaks.','jfmax',KR),('Enlige\nforsørgere,\nsats','ee',P2),('Enlige\nforsørgere,\nmaks.','eemax',KR),('Seniorer,\nsats','es',P2),('Seniorer,\nmaks.','esmax',KR),('Aftaler og bemærkninger',1240,None)]; AFTK=len(cols)-1
    tabel(sh,'Regler år for år','Blå satser er indtastet og kan rettes. Beløbene er i det niveau, der står i kolonne B, og regnes ud fra grundbeløbene på næste ark. Rosa felter er ændret siden året før ud over almindelig regulering; en nulregulering tæller med. Grænserne for mellem-, top- og toptopskat er personlig indkomst.',AFTK,12)
    grupper=[(0,3,'År og regulering'),(4,5,'Bidrag'),(6,8,'Skatter af al indkomst'),(9,14,'Skatter over en grænse'),(15,16,'Skatteloft'),(17,22,'Fradrag'),(23,26,'Ekstra beskæftigelsesfradrag'),(AFTK,AFTK,'')]
    start={a for a,_,_ in grupper if a}; sk=lambda c: dict(left=1,left_color=RULE) if c in start else {}
    for a,b,t in grupper:
        for c in range(a,b+1): w.write_blank(3,c,None,F(**sk(c)))
        w.write(3,a,t,F(font_size=9,font_color=MUTE,bold=True,**sk(a)))
    rk(sh,{4:52})
    for c,(h,k,nf) in enumerate(cols):
        w.write(4,c,h,F(bold=True,font_size=9,text_wrap=True,align='left' if c in(0,AFTK) else 'right',valign='bottom',**LN,**sk(c),**({'indent':1} if c==AFTK else {}))); w.set_column_pixels(c,c,k if isinstance(k,int) else 100 if k in('bf','bfmax','k') else 90)
    BASE=D['base']
    for i,y in enumerate(KEYS):
        r=R0+i; p={**BASE,**RULES[y]}; ov=dict(top=1,top_color=NAVY) if y=='Uden aftalen' else {}; rk(sh,{r:23})
        w.write(r,0,y,F(bold=True,align='left',**({'num_format':'0"*"'} if isinstance(y,int) and y>2026 else {}),**LB,**ov))
        lvl=y if isinstance(y,int) and y<=2027 else 2027; w.write(r,1,lvl,inp('0',**ov))
        if isinstance(y,int) and y<=2027: f(sh,r,2,f'={GB}C{r+1}',cal('0.0',font_color=MUTE)); f(sh,r,3,f'={GB}E{r+1}',cal('0.0',font_color=MUTE))
        else: w.write(r,2,'',F(**LB,**ov)); w.write(r,3,'',F(**LB,**ov))
        for c,(h,k,nf) in enumerate(cols):
            if not isinstance(k,str): continue
            if k in GK: f(sh,r,c,f'=ROUNDUP(ROUND({GB}{GK[k]}{r+1}*{GB}$C{r+1}/100,2),-2)',cal(nf,**ov,**sk(c)))      # lovens afrunding: op til hele 100 kr.
            elif k=='lf': w.write(r,c,'mellemskat' if p['lf']=='mellem' else 'topskat',inp('@',**ov,**sk(c)))
            else: w.write(r,c,p[k],inp(nf,**ov,**sk(c)))
        w.write(r,AFTK,AFT[y],F(font_size=9,font_color=MUTE,indent=1,**LB,**ov,**sk(AFTK)))
    aendret=wb.add_format({'bg_color':ROSA}); wb.define_name('Niveau2027',f"='Regler 2027-niveau'!$A$1:$V${YN}")
    for c,(h,k,nf) in enumerate(cols):                             # samme grænser for, hvad der tæller som en ændring, som på hjemmesiden (diff i index.html)
        if not isinstance(k,str): continue
        x,e=cn(c),Y1+1; nu,foer=f'{x}{e}',f'{x}{e-1}'
        if k=='lf': kr=f'={nu}<>{foer}'
        elif nf==KR: kr=f'=INDEX(Niveau2027,ROW(),{N27[k]+1})<>INDEX(Niveau2027,ROW()-1,{N27[k]+1})'      # ændret, når beløbet i 2027-niveau er et andet. Et navn, fordi en betinget formatering ikke må pege direkte på et andet ark
        else: kr=f'=ROUND(ABS({nu}-{foer}),7)>={0.0005 if k=="k" else 0.00005}'
        w.conditional_format(e-1,c,YN-2,c,{'type':'formula','criteria':kr,'format':aendret})
    r=R0+N; w.write(r,0,'Ingen',F(font_color=SVAG)); w.write(r,1,'Bruges kun i listerne på arket Figur',F(font_size=9,font_color=SVAG))
    note(sh,r+2,STJ+' Beløb for 2028–2030 er i 2027-niveau. »Uden aftalen« er gældende regler med beløb for 2027. Så er mellemskattegrænsen 659.900 kr. i stedet for 673.900 kr.',12,1150)
    note(sh,r+3,'Et beløb er lovens grundbeløb ganget med reguleringstallet og rundet op til hele 100 kr. (personskattelovens § 20). Reguleringstallet lå fast på 100,0 i 2010–2013 (nulregulering). Tallet uden nulregulering bruges til at regne ældre beløb om til 2027-niveau.',12,1150)
    r+=5; put(sh,r,0,'Lav og høj kommuneskat',F(bold=True,font_size=9),12); KOMR=r+2                      # KOMR: excel-rækken med den lave sats
    for q,(t,v,u) in enumerate(KOM): w.write(r+1+q,0,t,F(font_size=9)); w.write(r+1+q,1,v,inp(P2,font_size=9)); put(sh,r+1+q,2,u,F(font_size=9,font_color=MUTE,indent=1),12)
    note(sh,r+3,'Kan vælges som persontype på arkene Figur, Over tid og Beregn. Forskellen til gennemsnittet i 2027 bruges i alle år. Ret satsen for at regne på en bestemt kommune.',12,1150)

    # ---------------- Grundbeløb ----------------
    sh='Grundbeløb'; w=ws[sh]
    tabel(sh,'Grundbeløb og reguleringstal','Lovens grundbeløb er i 1987-niveau til og med 2009 og i 2010-niveau derefter. Blå tal er indtastet og kan rettes; resten af regnearket regner med dem. Rosa grundbeløb er ændret siden året før. På arket Kontrol sammenlignes de beregnede beløb med ministeriets for hvert år.',16,14)
    c1=[('År',96),('Grundbeløb\ni niveau',80),('Regulerings-\ntal',88),('Lønudvikling',88),('Reguleringstal\nuden nulre-\ngulering',98),('Faktor til\n2027-niveau',86),('Afrundes til\nhele 100 kr.',86),('Mellem-\nskattegrænse',96),('Topskatte-\ngrænse',90),('Toptop-\nskattegrænse',96),('Person-\nfradrag',86),('Beskæftigelses-\nfradrag, maks.',104),('Jobfradrag\naf løn over',86),('Jobfradrag,\nmaks.',86),('Enlige\nforsørgere,\nmaks.',86),('Seniorer,\nmaks.',86),('Kilde',330)]
    grupper=[(0,0,''),(1,3,'Regulering efter personskattelovens § 20'),(4,6,'Omregning til 2027-niveau'),(7,15,'Lovens grundbeløb'),(16,16,'')]; start={1,4,7,16}
    for a,b,t in grupper:
        for c in range(a,b+1): w.write_blank(3,c,None,F(**sk(c)))
        w.write(3,a,t,F(font_size=9,font_color=MUTE,bold=True,**sk(a)))
    rk(sh,{4:52})
    for c,(h,b) in enumerate(c1): w.write(4,c,h,F(bold=True,font_size=9,text_wrap=True,align='left' if c in(0,16) else 'right',valign='bottom',**LN,**sk(c),**({'indent':1} if c==16 else {}))); w.set_column_pixels(c,c,b)
    E27=R0+KEYS.index(2027)+1
    for i,y in enumerate(KEYS):
        r=R0+i; e=r+1; aar=isinstance(y,int); ny=not aar or y>2012; ov=dict(top=1,top_color=NAVY) if y in(2010,'Uden aftalen') else {}; rk(sh,{r:23}); f(sh,r,0,f'=Regler!A{e}',F(bold=True,align='left',**({'num_format':'0"*"'} if aar and y>2026 else {}),**LB,**ov))
        w.write(r,1,1987 if aar and y<2010 else 2010,cal('0',font_color=MUTE,**ov,**sk(1)))
        if aar and y<=2027: w.write(r,2,D['rt'][str(y)],inp('0.0',**ov))
        else: f(sh,r,2,f'=C${E27}',cal('0.0',font_color=MUTE,**ov))
        if aar and 2010<=y<=2027: w.write(r,3,D['loen'][str(y)]/100,inp('0.0 %',**ov))
        else: w.write_blank(r,3,None,F(**LB,**ov))
        if not aar or y>2027: w.write_blank(r,4,None,F(**LB,**ov,**sk(4)))
        else: f(sh,r,4,f'=C{e}' if y<2010 else f'=ROUND(E{r}*(1+D{e}),1)',cal('0.0',**ov,**sk(4)))      # § 20: reguleringstallet har én decimal
        f(sh,r,5,f'=C${E27}/100' if ny else f'=E${E27}/100' if y<2010 else f'=E${E27}/E{e}',cal('0.0000',**ov)); w.write(r,6,'op' if ny else 'nærmeste',F(align='right',font_color=MUTE,**LB,**ov))
        for k,x in GK.items():
            c=7+list(GK).index(k); w.write(r,c,RULES[y].get(k,0),inp(KR,**ov,**sk(c),**({'italic':True} if k=='mg' and y in MGPLAN else {})))
        if y in KILDE: w.write_url(r,16,f'{KILDE_URL}{KILDE[y]}-{KILDE[y]+1}',F(font_size=9,font_color=MUTE,underline=1,indent=1,**LB,**ov,**sk(16)),f'Beløbsgrænser {KILDE[y]}–{KILDE[y]+1}, svmn.dk'+(' (personfradrag: 2004–2005)' if y in (2001,2002,2003) else ''))
        else: w.write_url(r,16,'https://svmn.dk/media/pxscl3pa/aftaletekst-skattereform.pdf',F(font_size=9,font_color=MUTE,underline=1,indent=1,**LB,**ov,**sk(16)),'Aftale om skattereform, svmn.dk')
    for c in range(7,16): x,e=cn(c),Y1+1; w.conditional_format(e-1,c,YN-2,c,{'type':'formula','criteria':f'=AND({x}{e}<>{x}{e-1},$B{e}=$B{e-1})','format':aendret})
    note(sh,R0+N+1,'Årets beløb er grundbeløbet × reguleringstallet / 100, rundet op til hele 100 kr. Sådan gør loven, og beløbene står på arket Regler. Reguleringstallet stiger hvert år med lønudviklingen to år før og har én decimal. I 2010–2013 lå det fast på 100,0 (nulregulering), mens lønningerne steg.',15,1260)
    note(sh,R0+N+2,'Til 2027-niveau: Fra 2013 ganges grundbeløbet med reguleringstallet for 2027 og rundes op, som loven gør. Ældre regler følger reguleringstallet uden nulregulering (kolonne E): 287,0/100 til og med 2009 og 287,0 divideret med årets tal i 2010–2012. De afrundes til nærmeste 100 kr. Så bliver grænserne for 1998 de samme som i Skatteøkonomisk redegørelse 2025 og 2026.',15,1260)
    note(sh,R0+N+3,STJ+' Mellemskattegrænsens grundbeløb i 2027 og 2028 (kursiv) står ikke i en lov endnu. De er regnet tilbage fra aftalens 673.900 og 780.900 kr. i 2027-niveau.',15,1260)

    # ---------------- Regler 2027-niveau ----------------
    sh='Regler 2027-niveau'; w=ws[sh]
    tabel(sh,'Regler i 2027-niveau','Grundbeløbene ganges med faktoren i kolonne B og afrundes til hele 100 kr., så årene kan sammenlignes. Mellem- og topskat er satserne efter nedslag for skatteloftet. Rosa felter er ændret siden året før. Alt er formler. Vil du prøve en anden grænse, kan du skrive beløbet direkte her.',21,11)
    c2=[('År',96),('Faktor til\n2027-niveau',86),('AM-bidrag og\nsærlig pension',98),('Kommuneskat',94),('Sundheds-\nbidrag',86),('Bundskat',86),('Mellemskat\nefter skatteloft',104),('Mellem-\nskattegrænse',96),('Topskat\nefter skatteloft',104),('Topskatte-\ngrænse',90),('Toptopskat',86),('Toptop-\nskattegrænse',96),('Person-\nfradrag',86),('Beskæftigelses-\nfradrag, sats',104),('Beskæftigelses-\nfradrag, maks.',104),('Jobfradrag,\nsats',86),('Jobfradrag\naf løn over',86),('Jobfradrag,\nmaks.',86),('Enlige for-\nsørgere, sats',90),('Enlige for-\nsørgere, maks.',94),('Seniorer,\nsats',86),('Seniorer,\nmaks.',86)]
    grupper=[(0,1,'År'),(2,2,'Bidrag'),(3,5,'Skatter af al indkomst'),(6,11,'Skatter over en grænse'),(12,17,'Fradrag'),(18,21,'Ekstra beskæftigelsesfradrag')]; start={a for a,_,_ in grupper if a}
    for a,b,t in grupper:
        for c in range(a,b+1): w.write_blank(3,c,None,F(**sk(c)))
        w.write(3,a,t,F(font_size=9,font_color=MUTE,bold=True,**sk(a)))
    rk(sh,{4:40})
    for c,(h,b) in enumerate(c2): w.write(4,c,h,F(bold=True,font_size=9,text_wrap=True,align='right' if c else 'left',valign='bottom',**LN,**sk(c))); w.set_column_pixels(c,c,b)
    for i,y in enumerate(KEYS):
        r=R0+i; e=r+1; ov=dict(top=1,top_color=NAVY) if y=='Uden aftalen' else {}; rk(sh,{r:23}); f(sh,r,0,f'=Regler!A{e}',F(bold=True,align='left',**({'num_format':'0"*"'} if isinstance(y,int) and y>2026 else {}),**LB,**ov))
        f(sh,r,1,f'={GB}F{e}',cal('0.0000',font_color=MUTE,**ov)); b_=lambda k: f'=IF({GB}$G{e}="op",ROUNDUP(ROUND({GB}{GK[k]}{e}*$B{e},2),-2),ROUND({GB}{GK[k]}{e}*$B{e},-2))'
        fm={2:(f'=Regler!E{e}+Regler!F{e}',P2),3:(f'=Regler!G{e}',P3),4:(f'=Regler!H{e}',P2),5:(f'=Regler!I{e}',P2),
            6:(f'=IF(Regler!Q{e}="mellemskat",MAX(0,MIN(Regler!J{e},Regler!P{e}-D{e}-E{e}-F{e})),Regler!J{e})',P2),7:(b_('mg'),KR),
            8:(f'=IF(Regler!Q{e}="topskat",MAX(0,MIN(Regler!L{e},Regler!P{e}-D{e}-E{e}-F{e}-G{e})),Regler!L{e})',P2),9:(b_('tg'),KR),
            10:(f'=Regler!N{e}',P2),11:(b_('ttg'),KR),12:(b_('pf'),KR),13:(f'=Regler!S{e}',P2),14:(b_('bfmax'),KR),15:(f'=Regler!U{e}',P2),16:(b_('jfg'),KR),17:(b_('jfmax'),KR),18:(f'=Regler!X{e}',P2),19:(b_('eemax'),KR),20:(f'=Regler!Z{e}',P2),21:(b_('esmax'),KR)}
        for c,(x,nf) in fm.items(): f(sh,r,c,x,cal(nf,**ov,**sk(c)))
    for c in range(2,22):
        x,e=cn(c),Y1+1; nu,foer=f'{x}{e}',f'{x}{e-1}'
        if fm[c][1]==KR: kr=f'={nu}<>{foer}'
        else: kr=f'=ROUND(ABS({nu}-{foer}),7)>={0.0005 if c in(3,6,8) else 0.00005}'
        w.conditional_format(e-1,c,YN-2,c,{'type':'formula','criteria':kr,'format':aendret})
    note(sh,R0+N+1,STJ,11,1120)

    # ---------------- Knæk og trin ----------------
    sh='Knæk og trin'; w=ws[sh]
    tabel(sh,'Knæk og trin','Et knæk er den løn før arbejdsmarkedsbidrag (2027-niveau), hvor marginalskatten skifter. Knækkene sorteres, og marginalskatten beregnes midt på hvert trin. Det er kurverne på hjemmesidens tidslinje. De andre persontyper står til højre på arket Figurdata.',23,11)
    grupper=[(0,0,''),(1,7,'Knæk: løn før arbejdsmarkedsbidrag, 2027-niveau'),(8,14,'Knækkene i rækkefølge'),(15,22,'Marginalskat på hvert trin'),(23,23,'')]; start={1,8,15,23}
    for a,b,t in grupper:
        for c in range(a,b+1): w.write_blank(3,c,None,F(**sk(c)))
        w.write(3,a,t,F(font_size=9,font_color=MUTE,bold=True,**sk(a)))
    h3=['År','Person-\nfradrag','Jobfradrag','Maks.\njobfradrag','Maks. beskæf-\ntigelsesfradrag','Mellem-\nskattegrænse','Topskatte-\ngrænse','Toptop-\nskattegrænse']+[f'Knæk {n}' for n in range(1,8)]+[f'Trin {n}' for n in range(1,9)]+['Højeste\nmarginalskat']
    rk(sh,{4:40}); w.set_column_pixels(0,0,96); w.set_column_pixels(1,7,96); w.set_column_pixels(8,14,82); w.set_column_pixels(15,22,68); w.set_column_pixels(23,23,92)
    for c,h in enumerate(h3): w.write(4,c,h,F(bold=True,font_size=9,text_wrap=True,align='right' if c else 'left',valign='bottom',**LN,**sk(c)))
    KN=f'[={XM}]"–";#,##0'                                         # 3,5 mio. kr. er slutningen af aksen, ikke et knæk
    for i,y in enumerate(KEYS):
        r=R0+i; e=r+1; ov=dict(top=1,top_color=NAVY) if y=='Uden aftalen' else {}; rk(sh,{r:23}); f(sh,r,0,f'=Regler!A{e}',F(bold=True,align='left',**({'num_format':'0"*"'} if isinstance(y,int) and y>2026 else {}),**LB,**ov))
        kn=[f'={Q}M{e}*({Q}D{e}+{Q}E{e}+{Q}F{e})/(({Q}D{e}+{Q}E{e})*(1-{Q}C{e}-{Q}N{e})+{Q}F{e}*(1-{Q}C{e}))',
            f'=IF({Q}P{e}>0,{Q}Q{e},"")',f'=IF({Q}P{e}>0,{Q}Q{e}+{Q}R{e}/{Q}P{e},"")',f'=IF({Q}N{e}>0,{Q}O{e}/{Q}N{e},"")',
            f'=IF({Q}G{e}>0,{Q}H{e}/(1-{Q}C{e}),"")',f'=IF({Q}I{e}>0,{Q}J{e}/(1-{Q}C{e}),"")',f'=IF({Q}K{e}>0,{Q}L{e}/(1-{Q}C{e}),"")']
        for c,x in enumerate(kn): f(sh,r,1+c,x,cal('#,##0',**ov,**sk(1+c)))
        for n in range(1,8): f(sh,r,7+n,f'=IF(COUNT($B{e}:$H{e})>={n},SMALL($B{e}:$H{e},{n}),{XM})',cal(KN,**ov,**sk(7+n)))
        for n in range(1,9):
            lo='0' if n==1 else f'{cn(6+n)}{e}'; hi=str(XM) if n==8 else f'{cn(7+n)}{e}'; x=f'(({lo}+{hi})/2)'
            f(sh,r,14+n,(f'={Q}$C{e}+IF({x}>$B{e},({Q}$D{e}+{Q}$E{e})*(1-{Q}$C{e}-IF({Q}$N{e}>0,IF({x}<$E{e},{Q}$N{e},0),0)-IF({Q}$P{e}>0,IF(AND({x}>$C{e},{x}<$D{e}),{Q}$P{e},0),0))+{Q}$F{e}*(1-{Q}$C{e}),0)'
               f'+(1-{Q}$C{e})*(IF({Q}$G{e}>0,IF({x}>$F{e},{Q}$G{e},0),0)+IF({Q}$I{e}>0,IF({x}>$G{e},{Q}$I{e},0),0)+IF({Q}$K{e}>0,IF({x}>$H{e},{Q}$K{e},0),0))'),cal(P1,**ov,**sk(14+n)))
        f(sh,r,23,f'=MAX(P{e}:W{e})',cal(P1,bold=True,**ov,**sk(23)))
    for n in range(2,9): w.conditional_format(R0,14+n,R0+N-1,14+n,{'type':'formula','criteria':f'={cn(6+n)}{Y1}>={XM}','format':wb.add_format({'font_color':'#D5D3DC'})})
    note(sh,R0+N+1,STJ+' Marginalskat på trin, der ikke bruges, er grå og lig med den højeste.',11,1096)

    # ---------------- Figurdata: tallene bag figurerne ----------------
    # Hvert knæk har to punkter ved samme løn, ét før og ét efter, så kurverne springer lodret. Excel tegner kun to punkter på samme sted,
    # når aksen er en datoakse, så aksen regnes i "dage": 1 dag er 1.000 kr. op til 1 mio. kr. og derefter 10.000 kr. Aksen er dermed trykket sammen som på hjemmesiden
    sh='Figurdata'; w=ws[sh]; G0=24; g1=G0+1
    SP={n:i for i,n in enumerate('x sted k1 k2 k3 mindste fald stigning n1o n1u n2o n2u n3o n3u p1o p1u p2o p2u brud kilde _ fx fsted a98 a30 fmindste ffald fstigning fn98 fn30 fbrud fkilde _ aar o1 o2 o3 otop l400 l650 top slut4 slut6 sluttop _ hx hk1 hk2 hk3 hd3 _ plads12 stoed1 stoed2 pris _ nr plads over afstand sidste traek'.split())}      # kolonnerne
    HX=[2.5*i for i in range(401)]; B=lambda n: cn(SP[n]); omr=lambda n,antal=len(HX): f'${B(n)}${g1}:${B(n)}${G0+antal}'
    tabel(sh,'Tallene bag figurerne','Her er intet, du behøver at rette. Hvert knæk har to punkter ved samme løn, så kurverne springer lodret. Over 1 mio. kr. er aksen trykket sammen. #I/T betyder, at der ikke skal tegnes noget i punktet. Længst til højre står satser, knæk og trin for alle persontyper.',12,10)
    w.freeze_panes(1,1); w.set_column_pixels(0,0,210); w.set_column_pixels(1,LT['fak'],92); w.set_column_pixels(13,14,150); w.set_column_pixels(17,18,150); w.set_column_pixels(LT['type'],LT['type'],150); rk(sh,{3:14})
    F_KURVE,F_NIV,F_NAVN,F_TITEL,F_LOEN=['Figur!$B$8','Figur!$E$8','Figur!$H$8'],'Figur!$K$8',[NV(0),NV(1),NV(2)],'Figur!$D$11','Figur!$I$15'
    B_REGEL=['Beregn!$E$8','Beregn!$H$8','Beregn!$K$8']; O_LOEN=["$B$8","$E$8","$H$8"]; T0=12        # T0: første år på arket Over tid
    DL=F(font_size=9,font_color=MUTE); DN=lambda nf='General': F(font_size=9,num_format=nf,align='right'); DH=F(font_size=9,bold=True,align='right',valign='bottom',text_wrap=True,**LN); DHL=F(font_size=9,bold=True,valign='bottom',**LN)
    TR=lambda k: f'{FD}$B${6+k}'; fra=lambda k: f'{FD}$D${6+k}:$L${6+k}'; sats=lambda k: f'{FD}$D${11+k}:$L${11+k}'; opslag=lambda k,x: f'LOOKUP({x},{fra(k)},{sats(k)})'; her_=lambda t: t.replace(FD,'')
    for c,h in enumerate(['Trinene på kurverne','Række i den lange tabel','Niveau']+[f'Trin {n}' for n in range(1,10)]): w.write(4,c,h,DH if c else DHL)
    for k in range(5):                                             # tre valgte kurver, 1998 og 2030: først lønnen, hvor hvert trin begynder, så marginalskatten
        r=5+k; e=r+1; valgt=k<3; navn=her_(F_NAVN[k]) if valgt else f'"{(1998,2030)[k-3]}"'
        f(sh,r,0,f'="Løn fra, "&{navn}',DL); f(sh,r+5,0,f'="Marginalskat, "&{navn}',DL)
        f(sh,r,1,f'=IF({F_KURVE[k]}="Ingen",0,{MATCH(F_KURVE[k])}+{N}*({her_(TN(k))}-1))' if valgt else f'={MATCH((1998,2030)[k-3])}',DN())
        f(sh,r,2,f'={F_NIV}' if valgt else '=2027',DN('0'))
        for n in range(1,10):
            if n==1: w.write(r,3,0,DN('#,##0'))
            else: f(sh,r,2+n,f'=IF($B{e}=0,{XM},{cn(LT[f"n{n-1}"])}{LV0+k+1})' if valgt else f'=INDEX({her_(lt("n1","n8"))},$B{e},{n-1})',DN('#,##0'))
            f(sh,r+5,2+n,f'=IF($B{e}=0,NA(),{cn(LT[f"t{n}"])}{LV0+k+1})' if valgt else f'=INDEX({her_(lt("t1","t9"))},$B{e},{n})',DN(P1))
    # navn og persontype for det, der er valgt på de tre ark
    ens=lambda a,b: f'AND({a[0]}={a[1]},{a[1]}={a[2]})' if b is None else f'AND({a[0]}={a[1]},{a[1]}={a[2]},{b})'
    T_KURVE,T_LOEN,T_REGEL=[f'Figur!${c}$9' for c in 'BEH'],[f"'Over tid'!${c}$9" for c in 'BEH'],[f'Beregn!${c}$9' for c in 'EHK']; TLOK=her_(TYPELISTE)
    for c,h in ((13,'Valgt på arkene'),(14,'Navn i figuren'),(15,'Type nr.'),(17,'Persontyper')): w.write(4,c,h,DH if c==15 else DHL)
    for i,t in enumerate(TYPER): w.write(5+i,17,t,DL)
    aarnavn=lambda y: f'IF({y}="Uden aftalen","Uden aftalen",IF({y}>=2027,{y}&" med aftalen",{y}&""))'; Y_,N_=F_KURVE,[her_(TN(q)) for q in range(3)]
    kort=lambda n0,n1: f'IF(AND(MAX({n0}:{n1})>3,COUNTIF({n0}:{n1},2)+COUNTIF({n0}:{n1},3)=0),"Gennemsnit","{OEVRIGE}")'      # kort navn for den almindelige lønmodtager
    for q,(h,x) in enumerate([('Figur: samme persontype',f'AND(OR({Y_[1]}="Ingen",{N_[1]}={N_[0]}),OR({Y_[2]}="Ingen",{N_[2]}={N_[0]}))'),('Figur: samme regler',f'AND(OR({Y_[1]}<>"Ingen",{Y_[2]}<>"Ingen"),OR({Y_[1]}="Ingen",{Y_[1]}={Y_[0]}),OR({Y_[2]}="Ingen",{Y_[2]}={Y_[0]}))'),
        ('Figur: kort navn',kort(N_[0],N_[2])),('Figur: titel',f'{F_TITEL}&IF(OR({F_TITEL}<>"{VALG["titel"]}",SUM({N_[0]}:{N_[2]})=3),"",IF($S$12,", "&LOWER({T_KURVE[0]}),IF($S$13,IF({Y_[0]}="Uden aftalen",", regler uden aftalen",", regler i "&{aarnavn(Y_[0])}),"")))')]): w.write(11+q,17,h,DL); f(sh,11+q,18,'='+x,DL)
    for k in range(3):
        y,t,nr=F_KURVE[k],T_KURVE[k],her_(TN(k)); w.write(5+k,13,f'Figur, kurve {k+1}',DL); f(sh,5+k,15,f'=IF({y}="Ingen",1,MATCH({t},{TLOK},0))',DN())
        f(sh,5+k,14,f'=IF({y}="Ingen","",IF($S$12,{aarnavn(y)},IF($S$13,IF({nr}=1,$S$14,{t}),IF({nr}=1,{aarnavn(y)},{t}&IF({y}="Uden aftalen"," uden aftalen"," "&{y})))))',DL)
        l,t,nr=[f"'Over tid'!{c}" for c in O_LOEN],T_LOEN[k],[her_(TN(q)) for q in (3,4,5)]; kr_=f'FIXED({l[k]},0)&" kr."'; w.write(8+k,13,f'Over tid, løn {k+1}',DL); f(sh,8+k,15,f'=MATCH({t},{TLOK},0)',DN())
        f(sh,8+k,14,f'=IF({ens(nr,None)},{kr_},IF({ens(l,None)},IF({her_(TN(3+k))}=1,{kort(her_(TN(3)),her_(TN(5)))},{t}),{kr_}&" "&{t}))',DL)
        y,t=B_REGEL[k],T_REGEL[k]; w.write(11+k,13,f'Beregn, regler {k+1}',DL); f(sh,11+k,15,f'=MATCH({t},{TLOK},0)',DN())
        f(sh,11+k,14,f'={y}&IF({her_(TN(6+k))}=1,""," "&{t})',DL)
    f(sh,14,14,f'="Marginalskat fra 1998 til 2030"&IF({ens([her_(TN(q)) for q in (3,4,5)],her_(TN(3))+">1")},", "&LOWER({T_LOEN[0]}),"")',DL); w.write(14,13,'Over tid, titel',DL)
    w.write(16,0,'Beregn: rækker i den lange tabel og navne',DL)      # navnene står i en række ligesom tallene på Beregn, ellers læser Excel dem som tre niveauer på samme sted
    for j in range(3): f(sh,16,4+j,f'=$O${12+j}',DN())
    for j in range(3): f(sh,16,1+j,f'={MATCH(B_REGEL[j])}+{N}*({her_(TN(6+j))}-1)',DN())
    w.write(17,0,'Navn på kurve 1 og 2 står ved (1.000 kr.)',DL)
    for k in range(3): f(sh,17,2+k,f'=8.2*LEN({her_(F_NAVN[k])})+12',DN('0.0'))                                            # navnenes halve bredde i 1.000 kr.
    w.write(18,0,'Navn på kurve 3 står ved (1.000 kr.)',DL)
    w.write(19,0,'Prikkerne står ved (1.000 kr.)',DL); f(sh,19,1,f'=IF(N({F_LOEN})=0,-1,{F_LOEN}/1000)',DN('#,##0.0'))
    for k in range(2): f(sh,19,2+k,f'=IF({her_(TR(k))}=0,NA(),{opslag(k,F_LOEN)})',DN(P1))
    w.write(20,0,'Titel på den vandrette akse',DL); f(sh,20,1,f'="Løn før arbejdsmarkedsbidrag, 1.000 kr. ("&{F_NIV}&"-niveau)"',DL)
    hoved=dict(x='Løn, kr.',sted='Sted på aksen',k1='Kurve 1',k2='Kurve 2',k3='Kurve 3',mindste='Mindste af 1 og 2',fald='Fald',stigning='Stigning',n1o='Navn 1 over',n1u='Navn 1 under',n2o='Navn 2 over',n2u='Navn 2 under',n3o='Navn 3 over',n3u='Navn 3 under',p1o='Prik 1 over',p1u='Prik 1 under',p2o='Prik 2 over',p2u='Prik 2 under',
      brud='//',kilde='Usorteret løn',fx='Løn, kr.',fsted='Sted på aksen',a98='1998',a30='2030',fmindste='Mindste',ffald='Fald',fstigning='Stigning',fn98='Navn 1998',fn30='Navn 2030',fbrud='//',fkilde='Usorteret løn',aar='År',o1='Løn 1',o2='Løn 2',o3='Løn 3',otop='Højeste',l400='400.000 kr.',l650='650.000 kr.',top='Højeste',slut4='2030',slut6='2030',sluttop='2030',
      hx='Løn, 1.000 kr.',hk1='Kurve 1',hk2='Kurve 2',hk3='Kurve 3',hd3='Kurve 3 til nærmeste',plads12='Mulig plads, 1.000 kr.',stoed1='Navn 1 rammer en streg',stoed2='Navn 2 rammer en streg',pris='Pris',nr='Nr.',plads='Mulig plads, 1.000 kr.',over='Over kurven',afstand='Afstand til resten',sidste='Nr., hvis bedst',traek='Bedste i træk')
    for n,t in (('k1','Figur: kurver'),('mindste','Felter mellem kurve 1 og 2'),('n1o','Kurvernes navne'),('p1o','Prikker ved den valgte løn'),('brud','Akse'),('fx','Forsidens figur'),('aar','Over tid og forsidens nøgletal: to punkter pr. år'),('hx','Hjælp til at finde plads til navnene'),('plads12','Plads til navnene på kurve 1 og 2'),('nr','Plads til navnet på kurve 3')): w.write(22,SP[n],t,GR)
    w.set_row_pixels(23,30)
    for n,h in hoved.items(): w.write(23,SP[n],h,DH if SP[n] else DHL)
    p1,KRF=DN(P1),DN('#,##0')
    def punkter(kn,x_,sted_,kilde_,faste):                         # sorteret liste med knækkene to gange og de faste steder én gang. Returnerer antal rækker og en formel for en kurve i en række
        kil=[f'={cn(1+n)}${6+k}' for k in kn for n in range(3,11)]*2+faste
        for i,v in enumerate(kil):
            r=G0+i; e=r+1; f(sh,r,SP[kilde_],v,KRF) if isinstance(v,str) else w.write(r,SP[kilde_],v,KRF)
            f(sh,r,SP[x_],f'=SMALL({omr(kilde_,len(kil))},{i+1})',KRF if SP[x_] else F(font_size=9,num_format='#,##0',align='left')); x=f'${B(x_)}{e}'; f(sh,r,SP[sted_],f'=ROUND(IF({x}<=1000000,{x}/1000,1000+({x}-1000000)/10000),0)',DN('0'))
        def kurve(k,e): x=f'${B(x_)}{e}'; return her_(opslag(k,f'IF({x}=${B(x_)}{e-1},{x},MAX(0,{x}-0.001))'))      # første punkt ved et knæk er satsen før, næste er satsen efter
        return len(kil),kurve,lambda e,ved,v: f'IF(AND(${B(x_)}{e}={ved},${B(x_)}{e-1}<>${B(x_)}{e}),{v},NA())'
    N1,kurve,ved=punkter((0,1,2),'x','sted','kilde',[0,1000000,1400000,3500000,'=$B$18*1000','=MAX(0,$B$19*1000)','=MAX(0,$B$20*1000)'])
    for r in range(G0,G0+N1):
        e=r+1; K1,K2,K3=(f'{B(n)}{e}' for n in ('k1','k2','k3')); g=lambda n,formel: f(sh,r,SP[n],'='+formel,p1)
        for k in range(3): g(('k1','k2','k3')[k],f'IF({her_(TR(k))}=0,NA(),{kurve(k,e)})')
        g('mindste',f'IF($B$7=0,0,MIN({K1},{K2}))'); g('fald',f'IF($B$7=0,0,MAX({K2}-{K1},0))'); g('stigning',f'IF($B$7=0,0,MAX({K1}-{K2},0))')
        her=lambda n,x_: ved(e,f'$B${n}*1000',x_)
        g('n1o',her(18,f'IF($B$7=0,NA(),IF({K1}>{K2},$F$18,NA()))')); g('n1u',her(18,f'IF($B$7=0,$F$18,IF({K1}<={K2},$F$18,NA()))')); g('n2o',her(18,f'IF($B$7=0,NA(),IF({K1}<={K2},$G$18,NA()))')); g('n2u',her(18,f'IF($B$7=0,NA(),IF({K1}>{K2},$G$18,NA()))'))
        g('n3o',her(19,'IF($F$19,$J$19,NA())')); g('n3u',her(19,'IF($F$19,NA(),$J$19)'))
        g('p1o',her(20,'IF($B$7=0,$C$20,IF($C$20>$D$20,$C$20,NA()))')); g('p1u',her(20,'IF($B$7=0,NA(),IF($C$20<=$D$20,$C$20,NA()))')); g('p2o',her(20,'IF($B$7=0,NA(),IF($C$20<=$D$20,$D$20,NA()))')); g('p2u',her(20,'IF($B$7=0,NA(),IF($C$20>$D$20,$D$20,NA()))'))
        g('brud',ved(e,'1400000','0'))                             # her står //, som viser, at aksen er trykket sammen
    N2,kurve,ved=punkter((3,4),'fx','fsted','fkilde',[0,450000,1000000,1400000,3500000])
    for r in range(G0,G0+N2):
        e=r+1; U,V=f'{B("a98")}{e}',f'{B("a30")}{e}'; g=lambda n,formel: f(sh,r,SP[n],'='+formel,p1); g('a98',kurve(3,e)); g('a30',kurve(4,e))
        g('fmindste',f'MIN({U},{V})'); g('ffald',f'MAX({U}-{V},0)'); g('fstigning',f'MAX({V}-{U},0)'); g('fn98',ved(e,'450000',U)); g('fn30',ved(e,'450000',V)); g('fbrud',ved(e,'1400000','0'))
    N3=2*len(YEARS)                                                # reglerne gælder hele året, så hvert år har et punkt ved årets begyndelse og ét ved dets slutning
    for i in range(N3):
        r=G0+i; e=R0+i//2+1; w.write(r,SP['aar'],YEARS[i//2]+i%2,DN('0'))
        for n,c in (('o1','J'),('o2','K'),('o3','L'),('otop','M')): f(sh,r,SP[n],f"='Over tid'!{c}{T0+i//2+1}",p1)
        for n,l in (('l400',400000),('l650',650000)): f(sh,r,SP[n],f'={margr(e,l)}',p1)
        f(sh,r,SP['top'],f'={K}X{e}',p1)
        if i==N3-1:
            for n,k in (('slut4','l400'),('slut6','l650'),('sluttop','top')): f(sh,r,SP[n],f'={B(k)}{r+1}',p1)
    for i,x in enumerate(HX):                                      # kurverne for hver 2.500 kr., kun til at finde plads til navnene
        r=G0+i; e=r+1; w.write(r,SP['hx'],x,DN('#,##0.0')); h1,h2,h3=(f'{B(n)}{e}' for n in ('hk1','hk2','hk3'))
        for k in range(3): f(sh,r,SP[('hk1','hk2','hk3')[k]],f'={her_(opslag(k,f"$"+B("hx")+f"{e}*1000"))}',p1)
        f(sh,r,SP['hd3'],f'=IF($B$8=0,0,IF($B$7=0,ABS({h3}-{h1}),IF(AND(MIN(ABS({h3}-{h1}),ABS({h3}-{h2}))<0.002,OR({h3}>MAX({h1},{h2})-0.002,{h3}<MIN({h1},{h2})+0.002)),0.035,MIN(ABS({h3}-{h1}),ABS({h3}-{h2})))))',p1)      # 0,035: kurven følger den øverste eller nederste, så der er fri luft på den anden side
    w.conditional_format(5,2,G0+len(HX),LT['type']-3,{'type':'formula','criteria':'=ISNA(C6)','format':wb.add_format({'font_color':'#E3E1E8'})})
    # den lange tabel: satser, knæk og trin for hver persontype og hvert regelsæt. Den første type er de samme tal som på Knæk og trin
    w.write(22,LT['type'],'Persontyper: satser, knæk og trin (løn i 2027-niveau)',GR)
    for a,h in dict(type='Persontype',regel='Regler',am='AM-bidrag mv.',k='Kommuneskat',s='Sundhedsbidrag',b='Bundskat',m='Mellemskat',mg='Mellemskattegrænse',t='Topskat',tg='Topskattegrænse',tt='Toptopskat',ttg='Toptopskattegrænse',pf='Personfradrag',bf='Besk.fradrag, sats',bfmax='Besk.fradrag, maks.',
                    jf='Jobfradrag, sats',jfg='Jobfradrag fra',jfmax='Jobfradrag, maks.',ef='Ekstra fradrag, sats',efmax='Ekstra fradrag, maks.',b1='Personfradrag',b2='Jobfradrag',b3='Maks. jobfradrag',b4='Maks. besk.fradrag',b5='Mellemskattegrænse',b6='Topskattegrænse',b7='Toptopskattegrænse',b8='Maks. ekstra fradrag',
                    **{f'n{n}':f'Knæk {n}' for n in range(1,9)},**{f't{n}':f'Trin {n}' for n in range(1,10)},op='Rundes op',fak='Faktor').items(): w.write(23,LT[a],h,DHL if a in('type','regel') else DH)
    QK=dict(zip('am k s b m mg t tg tt ttg pf bf bfmax jf jfg jfmax'.split(),range(2,18)))                             # kolonnerne på Regler 2027-niveau
    beloeb=('mg','tg','ttg','pf','bfmax','jfg','jfmax','efmax')
    def knaek_og_trin(c_,g):                                       # knæk (b), knæk i rækkefølge (n) og marginalskat på hvert trin (t) i én række
        for n,formel in dict(b1='{pf}*({k}+{s}+{b})/(({k}+{s})*(1-{am}-{bf}-{ef})+{b}*(1-{am}))',b2='IF({jf}>0,{jfg},"")',b3='IF({jf}>0,{jfg}+{jfmax}/{jf},"")',b4='IF({bf}>0,{bfmax}/{bf},"")',b5='IF({m}>0,{mg}/(1-{am}),"")',b6='IF({t}>0,{tg}/(1-{am}),"")',b7='IF({tt}>0,{ttg}/(1-{am}),"")',b8='IF({ef}>0,{efmax}/{ef},"")').items(): g(n,formel.format(**c_),KRF)
        for n in range(1,9): g(f'n{n}',f'IF(COUNT({c_["b1"]}:{c_["b8"]})>={n},SMALL({c_["b1"]}:{c_["b8"]},{n}),{XM})',KRF)
        for n in range(1,10):
            lo='0' if n==1 else c_[f'n{n-1}']; hi=str(XM) if n==9 else c_[f'n{n}']; x=f'(({lo}+{hi})/2)'
            g(f't{n}',('{am}+IF({x}>{b1},({k}+{s})*(1-{am}-IF({bf}>0,IF({x}<{b4},{bf},0),0)-IF({jf}>0,IF(AND({x}>{b2},{x}<{b3}),{jf},0),0)-IF({ef}>0,IF({x}<{b8},{ef},0),0))+{b}*(1-{am}),0)'
                         '+(1-{am})*(IF({m}>0,IF({x}>{b5},{m},0),0)+IF({t}>0,IF({x}>{b6},{t},0),0)+IF({tt}>0,IF({x}>{b7},{tt},0),0))').format(x=x,**c_))
    for j,t in enumerate(TYPER):
        for i in range(N):
            r=LG0+j*N+i; e=r+1; q=R0+i+1; c_={n:f'${cn(k)}{e}' for n,k in LT.items()}; g=lambda n,formel,nf=p1: f(sh,r,LT[n],'='+formel,nf)
            f(sh,r,LT['type'],f'=$R${6+j}',DL); f(sh,r,LT['regel'],f'=Regler!A{q}',DL)
            for n,k in QK.items(): g(n,f'{Q}{cn(k)}{q}',KRF if n in beloeb else DN(P3))
            if j in(1,2): g('ef',f'{Q}{"SU"[j-1]}{q}',DN(P3)); g('efmax',f'{Q}{"TV"[j-1]}{q}',KRF)
            else: w.write(r,LT['ef'],0,DN(P3)); w.write(r,LT['efmax'],0,KRF)
            if j>2:                                                # en anden kommuneskat ændrer også, hvor meget skatteloftet skærer af mellem- og topskatten
                g('k',f'{Q}D{q}+Regler!$B${KOMR+j-3}-INDEX(Regler!$G${Y1}:$G${YN},{MATCH(2027)})',DN(P3))
                for n,sk_,loft in (('m','J','mellemskat'),('t','L','topskat')): g(n,f'IF(Regler!Q{q}="{loft}",MAX(0,MIN(Regler!{sk_}{q},Regler!P{q}-{c_["k"]}-{c_["s"]}-{c_["b"]}{"-"+c_["m"] if n=="t" else ""})),Regler!{sk_}{q})',DN(P3))
            if j==0:
                for n in range(1,8): g(f'b{n}',f'{K}{cn(n)}{q}',KRF); g(f'n{n}',f'{K}{cn(7+n)}{q}',KRF)
                for n in range(1,9): g(f't{n}',f'{K}{cn(14+n)}{q}')
                w.write(r,LT['b8'],'',KRF); w.write(r,LT['n8'],XM,KRF); g('t9',f'{K}W{q}'); continue
            knaek_og_trin(c_,g)
    # De tre valgte kurver i det valgte niveau. Er regler og niveau fra samme side af nulreguleringen, giver loven selv beløbet: grundbeløb × årets reguleringstal,
    # rundet op. Ellers regnes grundbeløbet om med reguleringstallet uden nulregulering og afrundes til nærmeste 100 kr. som på arket Regler 2027-niveau
    w.write(LV0-1,LT['type'],'Kurverne på arket Figur i det valgte niveau',GR); rt_=lambda kol,aar: f'INDEX({GB}${kol}${Y1}:${kol}${YN},{MATCH(aar)})'
    for k in range(3):
        r=LV0+k; e=r+1; c_={n:f'${cn(q)}{e}' for n,q in LT.items()}; nr=f'MAX(1,$B${6+k})'; y,L=c_['regel'],F_NIV; g=lambda n,formel,nf=p1: f(sh,r,LT[n],'='+formel,nf)      # er der ingen kurve, står 1998 her, men den tegnes ikke
        g('type',f'{T_KURVE[k]}',DL); g('regel',f'IF({F_KURVE[k]}="Ingen",1998,{F_KURVE[k]})',DL); g('op',f'OR(AND({rt_("G",y)}="op",{L}>=2014),AND({rt_("B",y)}=1987,{L}<=2009))',DN()); g('fak',f'IF({c_["op"]},{rt_("C",L)}/100,{rt_("F",y)}*{rt_("E",L)}/{rt_("E",2027)})',DN('0.0000'))
        for n in 'am k s b m t tt bf jf ef'.split(): g(n,f'INDEX({her_(lt(n))},{nr})',DN(P3))
        belob_=lambda gk: f'IF({c_["op"]},ROUNDUP(ROUND({rt_(GK[gk],y)}*{c_["fak"]},2),-2),ROUND({rt_(GK[gk],y)}*{c_["fak"]},-2))'; ty=her_(TN(k))
        for n in 'mg tg ttg pf bfmax jfg jfmax'.split(): g(n,belob_(n),KRF)
        g('efmax',f'IF({ty}=2,{belob_("eemax")},IF({ty}=3,{belob_("esmax")},0))',KRF); knaek_og_trin(c_,g)
    # Navnene på kurve 1 og 2 står over og under hinanden så tæt på 450.000 kr. som muligt, uden at de rammer en streg eller prikkerne
    PL=[160+10*i for i in range(80)]; q1,qN=G0+1,G0+len(PL); raekke_=lambda x: g1+round(x/2.5); vin=lambda x,n,h: f'INDEX({omr(n)},MATCH(MAX(0,{x}-{h}),{omr("hx")},1)):INDEX({omr(n)},MATCH({x}+{h},{omr("hx")},1))'
    for i,x in enumerate(PL):
        r=G0+i; e=r+1; a,b=(f'${B(n)}${raekke_(x)}' for n in ('hk1','hk2')); w.write(r,SP['plads12'],x,DN('#,##0.0'))
        hak=lambda d: f'IF({d}>0.012,1,IF({d}>0.004,0.3,0))'
        f(sh,r,SP['stoed1'],f'=IF(IF($B$7=0,FALSE,{a}>{b}),{hak(f'MAX({vin(x,"hk1","$C$18")})-{a}')},{hak(f'{a}-MIN({vin(x,"hk1","$C$18")})')})',DN())
        f(sh,r,SP['stoed2'],f'=IF($B$7=0,0,IF({a}>{b},{hak(f'{b}-MIN({vin(x,"hk2","$D$18")})')},{hak(f'MAX({vin(x,"hk2","$D$18")})-{b}')}))',DN())
        f(sh,r,SP['pris'],f'={B("stoed1")}{e}+{B("stoed2")}{e}+IF($B$20<0,0,IF(ABS({x}-$B$20)<MAX($C$18,$D$18)+45,1,0))+IF($B$7=0,0,IF(ABS({a}-{b})<0.004,0.6,0))+ABS({x}-450)/2000',DN('0.000'))
    PR=f'${B("pris")}${q1}:${B("pris")}${qN}'; f(sh,17,1,f'=INDEX(${B("plads12")}${q1}:${B("plads12")}${qN},MATCH(MIN({PR}),{PR},0))',DN('#,##0.0'))
    # Højden på navnene: den laveste (under) eller højeste (over) del af kurven inden for navnets bredde, så et lille hak ikke rammer teksten
    ved_=lambda n,x: f'INDEX({omr(n)},MATCH({x},{omr("hx")},0))'
    def hoej_(n,x,h,over): v=ved_(n,x); mx,mn=(f'{q}({vin(x,n,h)})' for q in ('MAX','MIN')); return f'IF({over},IF({mx}-{v}<=0.012,{mx},{v}),IF({v}-{mn}<=0.012,{mn},{v}))'
    a,b=ved_('hk1','$B$18'),ved_('hk2','$B$18')
    f(sh,17,5,f'={hoej_("hk1","$B$18","$C$18",f"IF($B$7=0,FALSE,{a}>{b})")}',DN(P1)); f(sh,17,6,f'=IF($B$7=0,NA(),{hoej_("hk2","$B$18","$D$18",f"{a}<={b}")})',DN(P1)); f(sh,18,9,f'=IF($B$19<0,NA(),{hoej_("hk3","$B$19","$E$18","$F$19")})',DN(P1))
    # Navnet på kurve 3 står dér, hvor kurven er længst fra de to andre. Er den øverst, må navnet gerne rage ud til venstre, ellers til højre
    MUL=[200+12.5*i for i in range(57)]; m1,mN=G0+1,G0+len(MUL); P_,O_,A_=(f'${B(n)}${m1}:${B(n)}${mN}' for n in ('plads','over','afstand'))
    for i,x in enumerate(MUL):
        r=G0+i; e=r+1; a,b,c=(f'${B(n)}${raekke_(x)}' for n in ('hk1','hk2','hk3')); w.write(r,SP['nr'],i+1,DN()); w.write(r,SP['plads'],x,DN('#,##0.0'))
        f(sh,r,SP['over'],f'=IF($B$8=0,FALSE,IF($B$7=0,{c}>{a},IF({c}>=MAX({a},{b}),TRUE,IF({c}<=MIN({a},{b}),FALSE,MAX({a},{b})-{c}>={c}-MIN({a},{b})))))',DN())
        afst=lambda fra_,til_: f'MIN(${B("hd3")}${raekke_(fra_)}:${B("hd3")}${raekke_(til_)})'
        f(sh,r,SP['afstand'],f'=IF($B$8=0,0,ROUND(IF({B("over")}{e},{afst(x-20,x+95)},{afst(x-95,x+20)})-IF(ABS({x}-$B$18)<$E$18+MAX($C$18,$D$18),0.06,0)-IF(AND($B$20>0,ABS({x}-$B$20)<$E$18+45),0.05,0)-IF({B("over")}{e},IF(MAX({vin(x,"hk3","$E$18")})-{c}>0.004,0.08,0),IF({c}-MIN({vin(x,"hk3","$E$18")})>0.004,0.08,0)),6))',DN('0.000'))
        f(sh,r,SP['sidste'],f'=IF({B("afstand")}{e}=$G$19,{B("nr")}{e},0)',DN()); f(sh,r,SP['traek'],f'=IF({B("afstand")}{e}=$G$19,1{"+"+B("traek")+str(e-1) if i else ""},0)',DN())
    # midten af de sidste pladser i træk med den største afstand
    f(sh,18,6,f'=MAX({A_})',DN('0.000')); f(sh,18,7,f'=MAX(${B("sidste")}${m1}:${B("sidste")}${mN})',DN()); f(sh,18,8,f'=INDEX(${B("traek")}${m1}:${B("traek")}${mN},$H$19)',DN())
    f(sh,18,1,f'=IF($B$8=0,-1,INDEX({P_},$H$19-INT(($I$19-1)/2)))',DN('#,##0.0'))
    for c,n in ((2,'hk3'),(3,'hk1'),(4,'hk2')): f(sh,18,c,f'=IF($B$19<0,NA(),INDEX({omr(n)},MATCH($B$19,{omr("hx")},0)))',DN(P1))
    f(sh,18,5,f'=IF($B$19<0,FALSE,INDEX({O_},MATCH($B$19,{P_},0)))',DN())

    def tal(r,c):                                                  # gemte tal til figurerne, så de også vises, før Excel har regnet
        v=vals.get(('Figurdata',r,c)); return v if isinstance(v,(int,float)) and not isinstance(v,bool) else None
    def serie(ch,kat,n,antal,**o):                                 # en kurve i Figurdata: kat er kolonnen med stedet på aksen
        if vals is not None: o.update(values_data=[tal(r,SP[n]) for r in range(G0,G0+antal)],categories_data=[tal(r,SP[kat]) for r in range(G0,G0+antal)])
        ch.add_series({'categories':['Figurdata',G0,SP[kat],G0+antal-1,SP[kat]],'values':['Figurdata',G0,SP[n],G0+antal-1,SP[n]],**o})
    def datoakse(ch,mindst,stoerst,trin,**o):                      # xlsxwriter skriver ikke selv, at aksen altid er en datoakse, og at enheden er dage
        ch.set_x_axis({'date_axis':True,'min':mindst,'max':stoerst,'major_unit':trin,'major_unit_type':'days','position_axis':'on_tick','major_tick_mark':'none','minor_tick_mark':'none',**o})
        ch._write_auto=lambda v: ch._xml_empty_tag('c:auto',[('val',0)]); ch._write_label_offset=lambda v: (ch._xml_empty_tag('c:lblOffset',[('val',v)]),ch._xml_empty_tag('c:baseTimeUnit',[('val','days')]))
    usynlig=dict(line={'none':True},marker={'type':'none'})
    def trinfigur(kol,bredde,hoej,titel=None,til=1250,trin=200):    # kol: hvad figuren viser, med navne på kolonnerne i Figurdata
        flade,linje=wb.add_chart({'type':'area','subtype':'stacked'}),wb.add_chart({'type':'line'}); kat,antal=kol['kat']; ny=lambda ch,n,**o: serie(ch,kat,n,antal,**o)
        ny(flade,kol['mindste'],name='Hjælp',fill={'none':True},border={'none':True})
        ny(flade,kol['fald'],name='Fald',fill={'color':GREY,'transparency':65},border={'none':True})
        ny(flade,kol['stigning'],name='Stigning',pattern={'pattern':'wide_upward_diagonal','fg_color':'#CF8FA2','bg_color':'#FBF1F4'},border={'none':True})
        for n,navn,farve,bred,streg in kol['kurver']: ny(linje,n,name=navn,line={'color':farve,'width':bred,'dash_type':streg},marker={'type':'none'})
        for n,navn,farve,plads in kol['navne']: ny(linje,n,name=navn,data_labels={'series_name':True,'position':plads,'font':fnt(10,True,farve)},**usynlig)
        for n,farve,plads in kol.get('prikker',[]): ny(linje,n,name='Valgt løn',line={'none':True},marker={'type':'circle','size':8,'fill':{'color':farve},'border':{'color':'#FFFFFF','width':1.25}},data_labels={'value':True,'num_format':P1,'position':plads,'font':fnt(10,True,farve)})
        if til>1000: ny(linje,kol['brud'],name=f"=Figurdata!${B('brud')}$24",data_labels={'series_name':True,'position':'center','font':fnt(11,True,NAVY)},**usynlig)
        flade.combine(linje); top=64 if titel else 34; bund=52
        if titel: flade.set_title({'name':'='+titel,'name_font':fnt(13,True,NAVY),'overlay':True,'layout':{'x':.012,'y':10/hoej}})
        else: flade.set_title({'none':True})
        datoakse(flade,0,til,trin,name=kol['titel'],name_font=fnt(),name_layout={'x':kol['tx'],'y':(hoej-22)/hoej},num_font=fnt(rotation=0),num_format='[=1200]"3 mio.";#,##0',line={'color':NAVY,'width':1.25},label_position='low')
        flade.set_y_axis({'name':'Marginalskat','name_font':fnt(rotation=0),'name_layout':{'x':.012,'y':(top-30)/hoej},'num_font':fnt(),'min':0,'max':.7,'major_unit':.1,'num_format':'0 %','major_gridlines':{'visible':True,'line':{'color':GRID,'width':1}},'line':{'none':True},'major_tick_mark':'none','minor_tick_mark':'none'})
        flade.set_plotarea({'layout':{'x':50/bredde,'y':top/hoej,'width':(bredde-50-20)/bredde,'height':(hoej-top-bund)/hoej}}); flade.set_legend({'none':True}); flade.set_size({'width':bredde,'height':hoej}); flade.set_chartarea({'border':{'none':True},'fill':{'color':'#FFFFFF'}})
        flade.show_na_as_empty_cell(); flade.show_blanks_as('gap'); return flade

    # ---------------- Figur ----------------
    sh='Figur'; w=ws[sh]; net(sh,'Lav en figur','Vælg regler og persontype i felterne. Figuren, noten og tabellen følger med og kan kopieres til et notat.')
    FARVER=[(RED,TYK),(NAVY,TYK),(GREY,STIPLET)]
    panel(sh,5,(12,24,34,26,12,32,14),[('Kurve 1',RED,TYK),('Kurve 2',NAVY,TYK),('Kurve 3',GREY,STIPLET),('Beløb i niveau for',MUTE,1)])
    for k,(a,b) in enumerate(PLADS[:3]):
        put(sh,7,a,VALG['kurver'][k],valgfelt(**kant(*FARVER[k])),b); w.data_validation(7,a,7,a,{'validate':'list','source':AARLISTE_INGEN if k else AARLISTE,'error_title':'Ukendt år','error_message':'Vælg et år fra listen.'})
        typevalg(sh,8,a,b,VALG['kurvetyper'][k])
    put(sh,7,10,VALG['niveau'],valgfelt(**kant(MUTE,1)),11); w.data_validation(7,10,7,10,{'validate':'list','source':[y for y in range(1998,2028) if not 2010<=y<=2013],'error_title':'Ukendt niveau','error_message':'Vælg et år fra listen. 2010–2013 er ikke med, fordi beløbsgrænserne ikke blev reguleret.'})
    w.set_selection(7,1,7,2)
    put(sh,10,1,'Figurens titel',F(bg_color=BOX,font_size=9.5,bold=True,font_color=MUTE),2); put(sh,10,3,VALG['titel'],valgfelt('@',align='left',indent=1),11)
    rk(sh,{12:20,13:28,14:32,15:12,16:34,17:34,18:34,19:34,20:12,21:24,22:194,23:10,24:22,25:24,26:36,27:22,28:8,29:26,30:24,**{31+n:24 for n in range(9)},40:30,41:36,42:22})
    M1,M2,M3=('='+n for n in F_NAVN)
    kol={'kat':('sted',N1),'brud':'brud','mindste':'mindste','fald':'fald','stigning':'stigning','kurver':[('k3',M3,GREY,2,'dash'),('k2',M2,NAVY,2.5,'solid'),('k1',M1,RED,2.5,'solid')],'titel':'=Figurdata!$B$21','tx':.25,
         'navne':[('n3o',M3,MUTE,'above'),('n3u',M3,MUTE,'below'),('n2o',M2,NAVY,'above'),('n2u',M2,NAVY,'below'),('n1o',M1,RED,'above'),('n1u',M1,RED,'below')],'prikker':[('p2o',NAVY,'above'),('p2u',NAVY,'below'),('p1o',RED,'above'),('p1u',RED,'below')]}
    w.insert_chart(13,1,trinfigur(kol,584,430,'Figurdata!$S$15'),{'object_position':2,'description':'Marginalskat efter løn for de valgte regler'})
    put(sh,13,8,'Aflæs figuren ved en løn',H3,12)
    put(sh,14,8,VALG['loen'],valgfelt(LOEN),9); w.data_validation(14,8,14,8,{'validate':'decimal','criteria':'between','minimum':0,'maximum':3499999,'error_title':'Løn','error_message':'Skriv en løn mellem 0 og 3.499.999 kr.'})
    put(sh,14,10,'Slet lønnen, hvis prikkerne ikke skal med.',F(font_size=9,font_color=MUTE,text_wrap=True,indent=1),12)
    for k in range(3):
        farve=(RED,NAVY,MUTE)[k]; put(sh,16+k,8,f'={F_NAVN[k]}',F(bold=True,font_size=11,font_color=farve,shrink=True,**LB),10)
        put(sh,16+k,11,f'=IF(OR(N($I$15)=0,{TR(k)}=0),"",{opslag(k,"$I$15")})',F(bold=True,font_size=16,font_color=farve,align='right',num_format=P1,**LB),12)
    put(sh,19,8,'Forskel mellem kurve 1 og 2',F(font_color=MUTE,**LB),10); put(sh,19,11,'=IF(OR(L17="",L18=""),"",(L17-L18)*100)',F(bold=True,align='right',num_format=PP,**LB),12)
    put(sh,21,8,'Note til figuren',H3,12)
    har=lambda nr,i0: f'OR({",".join(f"{TN(i0+k)}={nr}" for k in range(3))})'; kom_=lambda i0: f'MAX({",".join(TN(i0+k) for k in range(3))})>3'
    hvem=lambda i0,ens_: (f'IF(AND({",".join(f"OR({TN(i0+k)}=1,{TN(i0+k)}>3)" for k in range(3))}),"en ugift lønmodtager uden børn",IF({ens_},LOWER(INDEX({TYPELISTE},{TN(i0)})),"ugifte lønmodtagere"))&". Gennemsnitlig kommuneskat ekskl. kirkeskat"'
        f'&IF({kom_(i0)}," bortset fra kurver med lav og høj kommuneskat ("&FIXED(100*Regler!$B${KOMR},2)&" og "&FIXED(100*Regler!$B${KOMR+1},2)&" pct. i 2027)","")&"."'
        f'&IF({har(2,i0)}," Enlige forsørgere har et ekstra beskæftigelsesfradrag fra 2014.","")&IF({har(3,i0)}," Seniorer har højst fem år til folkepensionsalderen og et ekstra beskæftigelsesfradrag fra 2026.","")')
    put(sh,22,8,'="Anm.: Marginalskat af løn inkl. arbejdsmarkedsbidrag for "&'+hvem(0,FD+'$S$12')+f'&IF(AND({FD}$S$13,NOT({FD}$S$12)),IF(B8="Uden aftalen"," Regler uden aftalen."," Regler i "&{aarnavn("B8")}&"."),"")'+'&" Beløb er omregnet til "&K8&"-niveau med reguleringstallet i personskattelovens § 20. Aksen er trykket sammen over 1 mio. kr."'
      f'&IF(E8="Ingen",""," Gråt felt: "&IF({FD}$S$12,{F_NAVN[0]}&" er lavere end "&{F_NAVN[1]},"»"&{F_NAVN[0]}&"« er lavere end »"&{F_NAVN[1]}&"«")&". Skraveret felt: højere.")&IF(N(I15)=0,""," Prikker: løn på "&FIXED(I15,0)&" kr.")'
      '&IF(COUNTIFS(B8:H8,">=1999",B8:H8,"<=2001")>0," Særlig pensionsopsparing på 1 pct. er regnet med i 1999–2001.","")'
      f'&IF(OR(COUNTIF(B8:H8,">=2027")>0,COUNTIF(B8:H8,"Uden aftalen")>0)," Aftalen er {PLAN} (status pr. {DATO}).","")'
      '&" Kilde: Regnearket bag Marginalskattens historie, beregnet ud fra Skatte- og Vækstministeriets satser og beløbsgrænser."',F(font_size=9,font_color=MUTE,text_wrap=True,valign='top'),12)
    put(sh,24,1,'Klik på figuren, og kopiér den til Word eller PowerPoint. Den passer i bredden til en A4-side.',SM,12)
    put(sh,26,1,'Trin på kurverne',H2,12); put(sh,27,1,'Klar til en tabel i et notat. Løn før arbejdsmarkedsbidrag i det valgte niveau, afrundet til 100 kr.',LEDE,12)
    w.write(30,1,'Trin',HDL)
    for k in range(3):
        c0=2+3*k; farve,streg=FARVER[k]; put(sh,29,c0,f'={F_NAVN[k]}',F(bold=True,shrink=True,font_size=11,font_color=(RED,NAVY,MUTE)[k],align='right',bottom=streg,bottom_color=farve),c0+2)
        for j,h in enumerate(['Løn fra, kr.','Løn til, kr.','Marginalskat']): w.write(30,c0+j,h,HD)
        for n in range(1,10):
            r=30+n; w.write(r,1,n,YR); lo=f'{FD}${cn(2+n)}${6+k}'; hi=str(XM) if n==9 else f'{FD}${cn(3+n)}${6+k}'; tom=f'IF({TR(k)}=0,TRUE,{lo}>={hi})'
            f(sh,r,c0,f'=IF({tom},"",ROUND({lo},-2))',cal('#,##0')); f(sh,r,c0+1,f'=IF({tom},"",IF({hi}>={XM},"og derover",ROUND({hi},-2)))',cal('#,##0')); f(sh,r,c0+2,f'=IF({tom},"",{FD}${cn(2+n)}${11+k})',cal(P1,bold=True))
    put(sh,41,1,'Samme figur op til 1 mio. kr.',H2,12); put(sh,42,1,'Uden den del af aksen, der er trykket sammen.',LEDE,12)
    w.insert_chart(44,1,trinfigur(kol,584,400,'Figurdata!$S$15',til=1000,trin=100),{'object_position':2,'description':'Marginalskat efter løn op til 1 mio. kr. for de valgte regler'})

    # ---------------- Over tid ----------------
    sh='Over tid'; w=ws[sh]; net(sh,'Følg en løn over tid','Skriv tre lønninger, vælg persontyper, og se marginalskatten år for år.')
    O_FARVER=[(GREY,TYK),(RED,TYK),(NAVY,TYK)]
    panel(sh,5,(12,24,34,26,30),[('Løn 1',MUTE,TYK),('Løn 2',RED,TYK),('Løn 3',NAVY,TYK),('Højeste marginalskat',NAVY,STIPLET)])
    for k,(a,b) in enumerate(PLADS[:3]):
        put(sh,7,a,VALG['over_tid'][k],valgfelt(LOEN,**kant(*O_FARVER[k])),b); typevalg(sh,8,a,b,VALG['over_tid_typer'][k]); w.data_validation(7,a,7,a,{'validate':'decimal','criteria':'between','minimum':0,'maximum':3499999,'error_title':'Løn','error_message':'Skriv en løn mellem 0 og 3.499.999 kr.'})
    w.set_selection(7,1,7,2)
    put(sh,7,10,'beregnes',F(bg_color=BOX,font_size=9,font_color=MUTE,align='center',**kant(NAVY,STIPLET)),11)
    put(sh,9,1,'Løn før arbejdsmarkedsbidrag i 2027-niveau, under 3,5 mio. kr. Tallene gælder den samme relative løn i alle år.',F(font_size=9,font_color=MUTE,bg_color=BOX),12)
    rk(sh,{10:26,11:28,**{T0+i:21 for i in range(34)}})
    w.write(11,8,'År',F(bold=True,font_size=9,valign='bottom',bottom=TYK,bottom_color=RULE))
    TYPEHOVED=F(font_size=8,font_color=MUTE,align='right',valign='bottom',text_wrap=True)                              # persontypen over kolonnens hoved, når den ikke er den almindelige lønmodtager
    for k in range(3): f(sh,10,9+k,f'=IF({TN(3+k)}=1,"",{adr(8,PLADS[k][0])})',TYPEHOVED)
    for k in range(3): f(sh,11,9+k,f'=FIXED({adr(7,PLADS[k][0])},0)&" kr."',F(bold=True,font_size=9,align='right',valign='bottom',font_color=(MUTE,RED,NAVY)[k],bottom=TYK,bottom_color=O_FARVER[k][0]))
    w.write(11,12,'Højeste',F(bold=True,font_size=9,align='right',valign='bottom',bottom=STIPLET,bottom_color=NAVY))
    for i,y in enumerate(KEYS):
        r=T0+i; e=R0+i+1; ov=dict(top=1,top_color=NAVY) if y=='Uden aftalen' else {}; f(sh,r,8,f'=Regler!A{e}',F(bold=True,align='left',**({'num_format':'0"*"'} if isinstance(y,int) and y>2026 else {}),**LB,**ov))
        for c in range(3): f(sh,r,9+c,f'={marg(f"{N}*({TN(3+c)}-1)+{i+1}",O_LOEN[c])}',cal(P1,**ov))
        f(sh,r,12,f'={K}X{e}',cal(P1,**ov))
    ch=wb.add_chart({'type':'line'})
    for n,(farve,bred,streg) in zip(('o1','o2','o3','otop'),[(GREY,2.25,'solid'),(RED,2.5,'solid'),(NAVY,2.25,'solid'),(NAVY,1.75,'dash')]):
        serie(ch,'aar',n,N3,name='Højeste marginalskat' if n=='otop' else '='+NV(2+int(n[1])),line={'color':farve,'width':bred,'dash_type':streg})
    B_,H_=584,430; ch.set_title({'name':'=Figurdata!$O$15','name_font':fnt(13,True,NAVY),'overlay':True,'layout':{'x':.012,'y':10/H_}})
    datoakse(ch,1998,2031,4,num_font=fnt(rotation=0),num_format='0',line={'color':NAVY,'width':1.25},label_position='low')
    ch.set_y_axis({'name':'Marginalskat','name_font':fnt(rotation=0),'name_layout':{'x':.012,'y':68/H_},'num_font':fnt(),'min':.3,'max':.7,'major_unit':.1,'num_format':'0 %','major_gridlines':{'visible':True,'line':{'color':GRID,'width':1}},'line':{'none':True},'major_tick_mark':'none'})
    ch.set_plotarea({'layout':{'x':50/B_,'y':96/H_,'width':(B_-70)/B_,'height':(H_-96-30)/H_}}); ch.set_legend({'position':'top','font':fnt(9,False,NAVY),'layout':{'x':.0,'y':32/H_,'width':.98,'height':36/H_}}); ch.set_size({'width':B_,'height':H_}); ch.set_chartarea({'border':{'none':True},'fill':{'color':'#FFFFFF'}})
    w.insert_chart(11,1,ch,{'object_position':2,'description':'Marginalskat 1998–2030 ved de valgte lønninger og den højeste marginalskat'})
    r=T0+20; put(sh,r,1,'Fra 1998 til 2030',H3,6); r+=1
    put(sh,r,1,'Løn',HDL,2); w.write(r,3,1998,HD); w.write(r,4,2030,HD); put(sh,r,5,'Ændring',HD,6)
    for k in range(4):
        r+=1; x='JKLM'[k]; put(sh,r,1,f'={NV(3+k)}' if k<3 else 'Højeste marginalskat',F(bold=True,font_color=(MUTE,RED,NAVY,NAVY)[k],shrink=True,**LB),2); a,b=f'{x}{T0+1}',f'{x}{T0+33}'
        f(sh,r,3,f'={a}',cal(P1)); f(sh,r,4,f'={b}',cal(P1,bold=True)); put(sh,r,5,f'=({b}-{a})*100',cal(PP),6)
    r+=2; put(sh,r,1,'Note til figuren',H3,6)
    put(sh,r+1,1,'="Anm.: Marginalskat inkl. arbejdsmarkedsbidrag ved samme relative løn i alle år (2027-niveau) for "&'+hvem(3,f'AND({TN(3)}={TN(4)},{TN(4)}={TN(5)})')+f'&" I 1999–2001 er særlig pensionsopsparing på 1 pct. regnet med. 2027–2030 følger {PLAN} (status pr. {DATO}). Aksen begynder ved 30 pct."'
      '&" Kilde: Regnearket bag Marginalskattens historie, beregnet ud fra Skatte- og Vækstministeriets satser og beløbsgrænser."',F(font_size=9,font_color=MUTE,text_wrap=True,valign='top'),6,T0+33)
    put(sh,T0+35,1,STJ+' »Uden aftalen« er gældende regler med beløb for 2027.',SM,12)

    # ---------------- Beregn ----------------
    sh='Beregn'; w=ws[sh]; net(sh,'Beregn skatten af en løn','Vælg en løn, tre regelsæt og persontyper. Beregningen er den samme, som ligger bag kurverne.')
    panel(sh,5,(12,24,34,26,30),[('Løn',MUTE,1),('Regler 1',MUTE,1),('Regler 2',MUTE,1),('Regler 3',MUTE,1)])
    put(sh,7,1,VALG['beregn'],valgfelt(LOEN,**kant(MUTE,1)),2); w.data_validation(7,1,7,1,{'validate':'decimal','criteria':'between','minimum':0,'maximum':3499999,'error_title':'Løn','error_message':'Skriv en løn mellem 0 og 3.499.999 kr.'})
    for k,(a,b) in enumerate(PLADS[1:]): put(sh,7,a,VALG['regler'][k],valgfelt(**kant(MUTE,1)),b); typevalg(sh,8,a,b,VALG['beregn_typer'][k]); w.data_validation(7,a,7,a,{'validate':'list','source':AARLISTE,'error_title':'Ukendt år','error_message':'Vælg et år fra listen.'})
    put(sh,9,1,'Løn før arbejdsmarkedsbidrag. Alle beløb er i 2027-niveau, så årene sammenlignes ved samme relative løn.',F(font_size=9,font_color=MUTE,bg_color=BOX),12)
    w.set_selection(7,1,7,2); KOL='EFG'; REGEL=['$E$8','$H$8','$K$8']; LOEN_='$B$8'
    names=[('am','AM-bidrag og særlig pensionsopsparing',P2),('k','Kommune- og amtsskat',P3),('s','Sundhedsbidrag',P2),('b','Bundskat',P2),('m','Mellemskat efter skatteloft',P2),('mg','Mellemskattegrænse (personlig indkomst)',KR),('t','Topskat efter skatteloft',P2),('tg','Topskattegrænse (personlig indkomst)',KR),
      ('tt','Toptopskat',P2),('ttg','Toptopskattegrænse (personlig indkomst)',KR),('pf','Personfradrag',KR),('bf','Beskæftigelsesfradrag, sats',P2),('bfmax','Beskæftigelsesfradrag, maks.',KR),('ef','Ekstra beskæftigelsesfradrag, sats',P2),('efmax','Ekstra beskæftigelsesfradrag, maks.',KR),('jf','Jobfradrag, sats',P2),('jfg','Jobfradrag af løn over',KR),('jfmax','Jobfradrag, maks.',KR)]
    cal0=21; reg0=cal0+19                                          # første række i beregningen og i reglerne
    linj=[('loen','Løn før arbejdsmarkedsbidrag',LOEN_,'Den valgte løn'),('amk','AM-bidrag og særlig pensionsopsparing','{loen}*{am}','Løn × sats'),('pi','Personlig indkomst','{loen}-{amk}','Løn − bidrag'),
      ('bfk','Beskæftigelsesfradrag','MIN({bf}*{loen},{bfmax})','Løn × sats, højst det maksimale fradrag'),('efk','Ekstra beskæftigelsesfradrag','MIN({ef}*{loen},{efmax})','Enlige forsørgere og seniorer: løn × sats, højst det maksimale fradrag'),
      ('jfk','Jobfradrag','MIN({jf}*MAX(0,{loen}-{jfg}),{jfmax})','Løn over grænsen × sats, højst det maksimale fradrag'),('si','Skattepligtig indkomst','{pi}-{bfk}-{efk}-{jfk}','Personlig indkomst − fradragene'),
      ('kom','Kommuneskat og sundhedsbidrag','({k}+{s})*{si}','Af skattepligtig indkomst, før personfradrag'),('bund','Bundskat','{b}*{pi}','Af personlig indkomst, før personfradrag'),
      ('pfv','Skatteværdi af personfradrag','-MIN(({k}+{s}+{b})*{pf},{kom}+{bund})','Personfradrag × (kommuneskat + sundhedsbidrag + bundskat)'),
      ('mel','Mellemskat','{m}*MAX(0,{pi}-{mg})','Af personlig indkomst over grænsen'),('top','Topskat','{t}*MAX(0,{pi}-{tg})','Af personlig indkomst over grænsen'),('ttop','Toptopskat','{tt}*MAX(0,{pi}-{ttg})','Af personlig indkomst over grænsen'),
      ('ialt','Skat i alt','{amk}+SUM({kom}:{ttop})','Bidrag og skatter')]
    skat100='({v}*{am}+MAX(0,({k}+{s})*({v}*(1-{am})-MIN({bf}*{v},{bfmax})-MIN({ef}*{v},{efmax})-MIN({jf}*MAX(0,{v}-{jfg}),{jfmax}))+{b}*{v}*(1-{am})-({k}+{s}+{b})*{pf})+{m}*MAX(0,{v}*(1-{am})-{mg})+{t}*MAX(0,{v}*(1-{am})-{tg})+{tt}*MAX(0,{v}*(1-{am})-{ttg}))'
    put(sh,11,1,'Resultat',F(bold=True,font_size=9,valign='bottom',**LN),3); rk(sh,{10:24,11:24,12:46,13:46,14:36,15:36,16:26,17:12,18:32,19:24,20:20})
    st=lambda **k: F(bold=True,align='right',**LB,**k)
    for r,(a,b) in zip(range(12,16),[('Marginalskat','\nSkatten af den sidst tjente krone'),('Gennemsnitsskat','\nDen samlede skat i procent af lønnen'),('Skat i alt','  inkl. arbejdsmarkedsbidrag'),('Tilbage efter skat','')]):
        fm=F(text_wrap=True,**LB)
        if b: rig(sh,r,1,[F(bold=True,font_size=12 if r<14 else 11,font_color=RED if r==12 else NAVY),a,F(font_size=9,font_color=MUTE),b],fm,3)
        else: put(sh,r,1,a,F(bold=True,font_size=11,**LB),3)
    put(sh,18,1,'Beregningen linje for linje',H2,12); put(sh,20,1,'Kr.',HDL,3); put(sh,20,7,'Sådan beregnes det',F(bold=True,font_size=9,valign='bottom',indent=2,**LN),12)
    put(sh,reg0-3,1,'Reglerne i beregningen',H2,12); put(sh,reg0-2,1,'Fra arket Regler 2027-niveau.',LEDE,3); put(sh,reg0-1,1,'2027-niveau',HDL,3); rk(sh,{reg0-4:20,reg0-3:36,reg0-2:26,reg0-1:22})
    for j,(_,t,x,forkl) in enumerate(linj):
        sidst=j==len(linj)-1; ov=dict(top=1,top_color=NAVY) if sidst else {}; rk(sh,{cal0+j:23}); put(sh,cal0+j,1,t,F(bold=sidst,**LB,**ov),3); put(sh,cal0+j,7,forkl,F(font_size=9,font_color=MUTE,indent=2,**LB,**ov),12)
    KO=cal0+len(linj); put(sh,KO,1,'Kontrol: skat af de næste 100 kr.',F(font_color=MUTE,**LB),3); put(sh,KO,7,'Skal svare til marginalskatten, medmindre et knæk ligger inden for de 100 kr.',F(font_size=9,font_color=MUTE,indent=2,**LB),12); rk(sh,{KO:23})
    for j,(_,t,_) in enumerate(names): rk(sh,{reg0+j:23}); put(sh,reg0+j,1,t,T,3)
    for i in range(3):
        c=KOL[i]; idx=f'{FD}${"BCD"[i]}$17'; A={n:f'{c}{reg0+j+1}' for j,(n,_,_) in enumerate(names)}; A.update({n:f'{c}{cal0+j+1}' for j,(n,_,_,_) in enumerate(linj)})
        for r in (11,20,reg0-1):
            f(sh,r,4+i,f'=IF({REGEL[i]}="Uden aftalen","Uden aftalen",{REGEL[i]})',F(bold=True,font_size=11 if r==11 else 9,align='right',valign='bottom',shrink=True,**LN)); f(sh,r-1,4+i,f'=IF({TN(6+i)}=1,"",{REGEL[i].replace("8","9")})',TYPEHOVED)
        for j,(n,_,nf) in enumerate(names): f(sh,reg0+j,4+i,f"=INDEX({lt(n)},{idx})",cal(nf))
        for j,(n,_,x,_) in enumerate(linj): f(sh,cal0+j,4+i,'='+x.format(**A),cal(KR,**({'bold':True,'top':1,'top_color':NAVY} if n=='ialt' else {})))
        f(sh,12,4+i,f'={marg(idx,LOEN_)}',st(font_size=16,font_color=RED,num_format=P1)); f(sh,13,4+i,f'=IF({A["loen"]}=0,0,{A["ialt"]}/{A["loen"]})',st(font_size=16,num_format=P1))
        f(sh,14,4+i,f'={A["ialt"]}',st(font_size=11,num_format='#,##0')); f(sh,15,4+i,f'={A["loen"]}-{A["ialt"]}',st(font_size=11,num_format='#,##0'))
        f(sh,KO,4+i,f'=({skat100.format(v=f"({LOEN_}+100)",**A)}-{A["ialt"]})/100',cal(P1,font_color=MUTE))
    put(sh,16,1,f'=IF(COUNTIF(E8:K8,">=2027")>0,"{STJ[2:]}","")',F(font_size=9,font_color=MUTE,valign='bottom'),12)
    ch=wb.add_chart({'type':'column'})
    for r,t,farve in ((12,'Marginalskat',RED),(13,'Gennemsnitsskat',NAVY)): ch.add_series({'name':t,'categories':['Figurdata',16,4,16,6],'values':['Beregn',r,4,r,6],'fill':{'color':farve},'border':{'none':True},'gap':70,'overlap':-6,'data_labels':{'value':True,'num_format':P1,'position':'outside_end','font':fnt(9,True,farve)}})
    ch.set_x_axis({'num_font':fnt(9,True,NAVY),'line':{'color':NAVY,'width':1.25},'major_tick_mark':'none'}); ch.set_y_axis({'visible':False,'min':0,'max':.75,'major_gridlines':{'visible':False}}); ch.set_title({'none':True})
    ch.set_legend({'position':'top','font':fnt(9,False,NAVY)}); ch.set_size({'width':470,'height':190}); ch.set_chartarea({'border':{'none':True},'fill':{'color':'#FFFFFF'}}); w.insert_chart(11,7,ch,{'x_offset':34,'object_position':2,'description':'Marginalskat og gennemsnitsskat for de tre regelsæt'})

    # ---------------- Aftaler ----------------
    sh='Aftaler'; w=ws[sh]; net(sh,'Aftaler og ændringer','Ordnet efter det år, ændringerne begynder at virke. Beløb er i aftalens prisniveau, og grænser er personlig indkomst.'); rk(sh,{5:24})
    put(sh,5,1,'Virker i',HDL); put(sh,5,2,'Aftale eller ændring',HDL,4); put(sh,5,5,'Hvad den ændrede',F(bold=True,font_size=9,valign='bottom',indent=1,**LN),12)
    for i,x in enumerate(D['rf']):
        r=7+2*i; rk(sh,{r-1:8}); top=F(text_wrap=True,valign='top',**LB); nf=F(font_size=9,font_color=MUTE); dele=[F(bold=True),x['what']]; ren=x['what']; pct=x['nm'].find(' ('); navn=x['nm'] if pct<0 or x['nm'].count('(')>1 else x['nm'][:pct]; tid='' if navn==x['nm'] else x['nm'][pct:]
        for l in x['li']:
            dele+=[F(),'\n•  '+l['t']]; ren+='\n•  '+l['t']
            if l['nf']: t='  '+l['nf'].replace(' ','\u00a0'); dele+=[nf,t]; ren+=t
        w.write(r,1,x['when'],F(font_color=MUTE,valign='top',**LB)); nd=[F(bold=True,font_size=11),navn]+([F(font_size=10,font_color=MUTE),tid] if tid else [])+([F(font_size=9,font_color=RED if 'vedtaget' in x['ag'] else MUTE,bold='vedtaget' in x['ag']),'\n'+x['ag']] if x['ag'] else [])
        rig(sh,r,2,nd,top,4) if len(nd)>2 else put(sh,r,2,navn,F(bold=True,font_size=11,text_wrap=True,valign='top',**LB),4)
        rig(sh,r,5,dele,F(text_wrap=True,valign='top',indent=1,**LB),12); rk(sh,{r:max(hoejde(ren,8*86-10,10,8),hoejde(navn+tid,3*86-8,11,8,True)+(16 if x['ag'] else 0))})
    put(sh,7+2*len(D['rf']),1,'Samme oversigt som på hjemmesiden. Navnene følger Skatteøkonomisk redegørelse 2026, boks 3A.1. De fire aftaler til sidst ændrer ikke figuren.',SM,12)

    # ---------------- Kontrol ----------------
    sh='Kontrol'; w=ws[sh]; net(sh,'Kontrol af beregningerne','Regnearket sammenlignes med ministeriets tal og med hjemmesidens egen beregning.')
    ix=lambda y: KEYS.index(y)+1; kn=lambda col,y: f'={K}{col}{R0+ix(y)}'; m_=lambda y,wg: margr(R0+ix(y),wg)
    lovens=lambda k,y,niv: f'ROUNDUP(ROUND({GB}{GK[k]}{R0+ix(y)}*{GB}$C{R0+ix(niv)}/100,2),-2)'; am_=lambda y: f'(1-{Q}C{R0+ix(y)})'      # beløbet i et andet års niveau, som loven regner det
    gammel=lambda k,y,niv: f'ROUND({GB}{GK[k]}{R0+ix(y)}*{GB}$E{R0+ix(niv)}/100,-2)'                                                       # 1987-grundbeløb i et nyere niveau
    chk=[('Topskattegrænse 1998, løn i 2027-niveau',kn('G',1998),592700,'kr'),('Mellemskattegrænse 1998, løn i 2027-niveau',kn('F',1998),327800,'kr'),('Jobfradrag begynder 2030, løn i 2027-niveau',kn('C',2030),242100,'kr'),('Maks. jobfradrag 2030, løn i 2027-niveau',kn('D',2030),313200,'kr'),
      ('Maks. beskæftigelsesfradrag 2030, løn i 2027-niveau',kn('E',2030),511400,'kr'),('Mellemskattegrænse uden aftalen, løn i 2027-niveau',kn('F','Uden aftalen'),717300,'kr'),('Topskattegrænse 2030, løn i 2027-niveau',kn('G',2030),870100,'kr'),
      ('Topskattegrænse 1998, løn i 2025-niveau','='+gammel('tg',1998,2025)+'/'+am_(1998),549600,'kr'),('Mellemskattegrænse 1998, løn i 2025-niveau','='+gammel('mg',1998,2025)+'/'+am_(1998),304000,'kr'),('Maks. beskæftigelsesfradrag 2026, løn i 2025-niveau',f"={lovens('bfmax',2026,2025)}/Regler!S{R0+ix(2026)}",473700,'kr'),
      ('Mellemskattegrænse 2026, løn i 2025-niveau','='+lovens('mg',2026,2025)+'/'+am_(2026),665000,'kr'),('Topskattegrænse 2026, løn i 2025-niveau','='+lovens('tg',2026,2025)+'/'+am_(2026),806700,'kr'),('Toptopskattegrænse 2026, løn i 2025-niveau','='+lovens('ttg',2026,2025)+'/'+am_(2026),2688800,'kr'),
      ('Højeste marginalskat 1998',f'={K}X{R0+ix(1998)}',.614,'p'),('Højeste marginalskat uden aftalen',f'={K}X{R0+ix("Uden aftalen")}',.605,'p'),('Marginalskat 2030 ved 650.000 kr. i løn','='+m_(2030,650000),.421,'p'),
      ('Ændring 1998–2030 ved 400.000 kr. i løn',f'={m_(2030,400000)}-{m_(1998,400000)}',-.111,'p'),('Ændring 1998–2030 ved 650.000 kr. i løn',f'={m_(2030,650000)}-{m_(1998,650000)}',-.193,'p'),
      ('Ændring siden 1998 ved 800.000 kr. i løn, uden aftalen',f'={m_("Uden aftalen",800000)}-{m_(1998,800000)}',-.124,'p'),('Ændring siden 1998 ved 3 mio. kr. i løn, uden aftalen',f'={m_("Uden aftalen",3000000)}-{m_(1998,3000000)}',-.009,'p'),
      ('Skatteloftets nedslag i 2027 ved høj kommuneskat',f'=Regler!J{R0+ix(2027)}-{FD}{cn(LT["m"])}{LG0+4*N+ix(2027)}',.0124,'p2')]
    GRAE=[(y,{k:(MGPLAN[y] if k=='mg' and y in MGPLAN else 0 if k=='ttg' and y==2028 else 100*v[29 if y=='Uden aftalen' else min(y-1998,29)]) for k,v in OFF.items()}) for y in [*range(1998,2029),'Uden aftalen']]
    a0=13; g0=a0+len(chk)+6; b0=g0+len(GRAE)+6; d0=b0+len(MIN)+6; c0=d0+len(ENLIG)+6   # første datarække i de fem sammenligninger
    VU=F(align='right',**LB)
    for h_,t,u in ((a0,'Mod Skatteøkonomisk redegørelse 2025 og 2026','2026: kapitel 3 (2027-niveau). 2025: figur 5.2 (2025-niveau). Ministeriet afrunder til 100 kr. og 0,1 procentpoint. OK betyder, at regnearket giver præcis samme tal, når det afrundes på samme måde. Den sidste linje er fra ministeriets oversigt over kommuneskatter i 2027.'),
                   (g0,'Mod ministeriets beløbsgrænser for hvert år','Ministeriets beløb i hvert års kroner. Regnearket regner dem ud fra lovens grundbeløb og reguleringstal, og de skal være helt ens. 2027 og 2028 er med aftalen, og 2028 er i 2027-niveau.'),
                   (b0,'Mod ministeriets marginalskat for hvert år','Marginalskatteprocenter siden 1993, inkl. arbejdsmarkedsbidrag. Ministeriets laveste er uden jobfradrag, så her vises marginalskatten ved 200.000 kr. i løn. Grænsen for OK er 0,1 procentpoint.'),
                   (d0,'Mod ministeriets marginalskat for enlige forsørgere','Centrale skattesatser i skattelovgivningen, inkl. arbejdsmarkedsbidrag. Laveste marginalskat uden jobfradrag (200.000 kr. i løn) og med jobfradrag (280.000 kr. i løn). Grænsen for OK er 0,1 procentpoint.'),
                   (c0,'Mod hjemmesidens beregning',f'Samme regler ({DATO}), så her kontrolleres kun formlerne.')):
        put(sh,h_-3,1,t,H2,12); put(sh,h_-2,1,u,F(font_color=MUTE,text_wrap=True,valign='top'),12); rk(sh,{h_-4:26,h_-3:36,h_-2:hoejde(u,12*86,10,8),h_-1:50 if h_==d0 else 26 if h_==a0 else 36})
    put(sh,a0-1,1,'Størrelse',HDL,4)
    for j,h in enumerate(['Regnearket','Ministeriet','Forskel','Vurdering']): w.write(a0-1,5+j,h,HD)
    for i,(nm,x,v,u) in enumerate(chk):
        r=a0+i; e=r+1; nf='#,##0;"−"#,##0' if u=='kr' else '0.0 %;"−"0.0 %' if u=='p' else '0.00 %'; rk(sh,{r:22}); put(sh,r,1,nm,T,4); f(sh,r,5,x,cal(nf)); w.write(r,6,v,inp(nf)); f(sh,r,7,f'=F{e}-G{e}' if u=='kr' else f'=ROUND(F{e}-G{e},4)',cal('#,##0;"−"#,##0;0' if u=='kr' else '0.00 %;"−"0.00 %;0.00 %')); f(sh,r,8,f'=IF(ROUND(F{e},{dict(kr=-2,p=3,p2=4)[u]})=G{e},"OK","Tjek")',VU)
    w.write(g0-1,1,'År',HDL); RK=dict(mg='K',tg='M',ttg='O',pf='R',bfmax='T',jfg='V',jfmax='W',eemax='Y',esmax='AA')              # kolonnerne på arket Regler
    for j,h in enumerate(['Mellem-\nskattegrænse','Topskatte-\ngrænse','Toptop-\nskattegrænse','Person-\nfradrag','Besk.fradrag,\nmaks.','Jobfradrag\naf løn over','Jobfradrag,\nmaks.','Enlige for-\nsørg., maks.','Seniorer,\nmaks.','Største\nforskel','Vurdering']): w.write(g0-1,2+j,h,HD)
    for i,(y,v) in enumerate(GRAE):
        r=g0+i; e=r+1; ov=dict(top=1,top_color=NAVY) if y=='Uden aftalen' else {}; rk(sh,{r:22}); w.write(r,1,y,F(bold=True,align='left',**({'num_format':'0"*"'} if isinstance(y,int) and y>2026 else {}),**LB,**ov))
        for j,k in enumerate(GK): w.write(r,2+j,v[k],inp(KR,**ov))
        f(sh,r,11,'=MAX('+','.join(f'ABS(Regler!{RK[k]}{R0+ix(y)}-{cn(2+j)}{e})' for j,k in enumerate(GK))+')',cal('#,##0',**ov)); f(sh,r,12,f'=IF(L{e}=0,"OK","Tjek")',F(align='right',**LB,**ov))
    w.write(b0-1,1,'År',HDL)
    for j,h in enumerate(['Laveste,\nregnearket','Laveste,\nministeriet','Højeste,\nregnearket','Højeste,\nministeriet','Største\nforskel','Vurdering']): w.write(b0-1,2+j,h,HD)
    for i,(y,(lav,hoej)) in enumerate(MIN.items()):
        r=b0+i; e=r+1; rk(sh,{r:22}); w.write(r,1,y,YR); f(sh,r,2,'='+m_(y,200000),cal(P2)); w.write(r,3,lav/100,inp(P1)); f(sh,r,4,f'={K}X{R0+ix(y)}',cal(P2)); w.write(r,5,hoej/100,inp(P1)); f(sh,r,6,f'=MAX(ABS(C{e}-D{e}),ABS(E{e}-F{e}))',cal('0.00 %')); f(sh,r,7,f'=IF(G{e}<=0.001,"OK","Tjek")',VU)
    w.write(d0-1,1,'År',HDL); me=lambda y,wg: marg(N+ix(y),wg)
    for j,h in enumerate(['Uden\njobfradrag,\nregnearket','Uden\njobfradrag,\nministeriet','Med\njobfradrag,\nregnearket','Med\njobfradrag,\nministeriet','Største\nforskel','Vurdering']): w.write(d0-1,2+j,h,HD)
    for i,(y,m) in enumerate(ENLIG.items()):
        r=d0+i; e=r+1; rk(sh,{r:22}); w.write(r,1,y,YR); f(sh,r,2,'='+me(y,200000),cal(P2)); w.write(r,3,m[0]/100,inp(P1))
        if len(m)>1: f(sh,r,4,'='+me(y,280000),cal(P2)); w.write(r,5,m[1]/100,inp(P1))
        else: w.write(r,4,'–',VU); w.write(r,5,'–',VU)
        f(sh,r,6,f'=MAX(ABS(C{e}-D{e}),IF(ISNUMBER(E{e}),ABS(N(E{e})-N(F{e})),0))',cal('0.00 %')); f(sh,r,7,f'=IF(G{e}<=0.001,"OK","Tjek")',VU)
    w.write(c0-1,1,'År',HDL); G={(y,wg):m for y,wg,m in D['grid']}
    for j,t in enumerate(['300.000 kr.','600.000 kr.','900.000 kr.','3 mio. kr.']):
        for q,u in enumerate(('regneark','side')): w.write(c0-1,2+2*j+q,f'{t}\n{u}',HD)
    w.write(c0-1,10,'Største\nforskel',HD); w.write(c0-1,11,'Vurdering',HD)
    for i,y in enumerate(YEARS):
        r=c0+i; e=r+1; rk(sh,{r:22}); w.write(r,1,y,YR)
        for j,wg in enumerate([300000,600000,900000,3000000]): f(sh,r,2+2*j,'='+m_(y,wg),cal(P2)); w.write(r,3+2*j,round(G[(y,wg)],10),inp(P2))
        f(sh,r,10,f'=MAX(ABS(C{e}-D{e}),ABS(E{e}-F{e}),ABS(G{e}-H{e}),ABS(I{e}-J{e}))',cal('0.0000 %')); f(sh,r,11,f'=IF(K{e}<0.000001,"OK","Tjek")',VU)
    omr=(f'I{a0+1}:I{a0+len(chk)}',f'M{g0+1}:M{g0+len(GRAE)}',f'H{b0+1}:H{b0+len(MIN)}',f'H{d0+1}:H{d0+len(ENLIG)}',f'L{c0+1}:L{c0+len(YEARS)}'); tot=len(chk)+len(GRAE)+len(MIN)+len(ENLIG)+len(YEARS); ok='+'.join(f'COUNTIF({o},"OK")' for o in omr)
    baand(sh,5,(12,44,24,12))
    put(sh,6,1,f'=IF({ok}={tot},"Alt OK","Tjek")',F(bold=True,font_size=24,bg_color=BOX),4); put(sh,6,5,f'={ok}',F(bold=True,font_size=24,bg_color=BOX,align='right',num_format=f'0" af {tot}"'),7); put(sh,6,8,'sammenligninger stemmer',F(font_size=11,bg_color=BOX,indent=1),12)
    put(sh,7,1,'Retter du satser eller grundbeløb, melder kontrollen Tjek. Det er meningen.',F(font_size=9,font_color=MUTE,bg_color=BOX),12)
    daarlig=wb.add_format({'bg_color':ROSA,'font_color':RED,'bold':True})
    for o in omr+('B7',): w.conditional_format(o,{'type':'cell','criteria':'==','value':'"Tjek"','format':daarlig})

    # ---------------- Metode ----------------
    sh='Metode'; w=ws[sh]; net(sh,'Metode og kilder','Forudsætningerne er de samme som på hjemmesiden.'); r=5
    def sek(t,foer=26):
        nonlocal r; rk(sh,{r:foer,r+1:38}); put(sh,r+1,1,t,F(bold=True,font_size=15,**LN),12); r+=2
    def raekke(a,b,url=None):
        nonlocal r; rk(sh,{r:6,r+1:hoejde(b,10*86,10,8)}); r+=1; put(sh,r,1,a,F(bold=True,text_wrap=True,valign='top',**LB),2)
        put(sh,r,3,b,F(text_wrap=True,valign='top',**LB,**({'underline':1} if url else {})),12,url=url); r+=1
    sek('Forudsætninger',4)
    for a,b in [('Person','Ugift lønmodtager uden børn og uden andre indkomster eller fradrag, som i ministeriets beregninger, medmindre en anden persontype er valgt. Kurverne gælder også andre lønmodtagere, fx forældre i par, når begge bruger deres egne fradrag.'),('Løn','Før arbejdsmarkedsbidrag og uden pensionsindbetalinger.'),
      ('Marginalskat','Skatten af den sidst tjente krone, beregnet ud fra satserne i skatteskalaen (skalamarginalskatten). Ministeriet offentliggør også en faktisk marginalskat, som er højere.'),('Gennemsnitsskat','Den samlede skat inkl. arbejdsmarkedsbidrag i procent af lønnen, beregnet med de samme regler.'),
      ('Med i beregningen','Arbejdsmarkedsbidrag, kommune- og amtsskat, sundhedsbidrag, bund-, mellem-, top- og toptopskat, personfradrag, beskæftigelses- og jobfradrag, det skrå skatteloft og særlig pensionsopsparing i 1999–2001.'),
      ('Ikke med','Kirkeskat. Heller ikke aftrapning af grøn check, børne- og ungeydelse, boligstøtte og tilskud til daginstitution eller moms og afgifter. For enlige forsørgere kan aftrapning hæve den samlede marginalprocent.'),
      ('Enlige forsørgere','Som øvrige lønmodtagere, men med det ekstra beskæftigelsesfradrag til enlige forsørgere fra 2014.'),
      ('Seniorer','Lønmodtagere med højst fem år til folkepensionsalderen og det ekstra beskæftigelsesfradrag til seniorer fra 2026. Det er på 8,5 pct. og stiger til 10 pct. i 2030.'),
      ('Kommuneskat','Landsgennemsnit ekskl. kirkeskat, før 2007 inkl. amtsskat og med færre decimaler. Fra 2026 bruges 25,05 pct. som i Skatteøkonomisk redegørelse 2026. Lav og høj kommuneskat er den laveste og højeste sats i 2027, og forskellen til gennemsnittet bruges i alle år.'),
      ('2027-niveau','Beløb regnes fra lovens grundbeløb, som ganges med reguleringstallet i personskattelovens § 20. For regler fra 2013 og frem er det reguleringstallet for 2027 (141,3), og der rundes op til hele 100 kr. som i loven. Ældre regler regnes om med det tal, 2027 ville have haft uden nulreguleringen i 2010–2013 (287,0, når 1987 er 100), og afrundes til nærmeste 100 kr. Reguleringstallet følger omtrent lønudviklingen, så årene sammenlignes ved samme relative løn, ikke ved samme købekraft.'),
      ('2027–2030','Følger Aftale om skattereform (november 2026). Den er ikke vedtaget. Et lovudkast, der bl.a. afskaffer mellemskatten, er i høring til 11. januar 2027. Toptopskatten skal afskaffes i et senere lovforslag. Beløb for 2028–2030 er i 2027-niveau.'),
      ('Uden aftalen','Gældende regler med beløb for 2027. Satser og grænser er de samme som i 2027 med aftalen bortset fra mellemskattegrænsen, som er 659.900 kr. i stedet for 673.900 kr.'),
      ('Nulregulering','Beløbene blev ikke reguleret i 2010–2013, mens lønningerne steg. Grænserne falder derfor i 2027-niveau i de år.'),
      ('Andre niveauer','Vælges et andet niveau end 2027 på arket Figur, regnes beløbene ud fra grundbeløbene med reguleringstallet for det år.')]: raekke(a,b)
    sek('Kilder')
    for a,b,u in [('Satser og grænser til 2024','Skatte- og Vækstministeriet: Centrale skattesatser i skattelovgivningen (tidsserier) og tilsvarende tidsserier for beløbsgrænser','https://svmn.dk/tal-og-metode/satser/tidsserier/centrale-skattesatser-i-skattelovgivningen-2018-2024'),
      ('Satser 2025 og 2026','Skatte- og Vækstministeriet: Centrale skattesatser i skattelovgivningen 2025','https://svmn.dk/tal-og-metode/satser/tidsserier/centrale-skattesatser-i-skattelovgivningen-2025'),
      ('Grundbeløb og beløbsgrænser','Skatte- og Vækstministeriet: Beløbsgrænser, der reguleres efter personskattelovens § 20 (link for hvert år på arket Grundbeløb)',"internal:'Grundbeløb'!Q5"),
      ('Gældende regler i 2027','Skatte- og Vækstministeriet: Personskatteloven, satser og beløbsgrænser for 2026 og 2027','https://svmn.dk/tal-og-metode/satser/satser-og-beloebsgraenser-i-lovgivningen/personskatteloven'),
      ('Reguleringstal','Skatte- og Vækstministeriet: Reguleringstallet i PSL § 20 – en historisk oversigt','https://svmn.dk/tal-og-metode/satser/skattehistorik/reguleringstallet-i-psl-20-en-historisk-oversigt'),
      ('Lønudvikling 2010–2013','Finansministeriet: Bekendtgørelser om satsreguleringsprocenten og tilpasningsprocenten, her for finansåret 2012','https://www.retsinformation.dk/api/pdf/138575'),
      ('Marginalskat pr. år','Skatte- og Vækstministeriet: Marginalskatteprocenter siden 1993','https://svmn.dk/tal-og-metode/satser/tidsserier/marginalskatteprocenter-siden-1993'),
      ('Kommuneskat fra 2007','Skatte- og Vækstministeriet: Kommuneskatter, gennemsnitsprocenter siden 2007','https://svmn.dk/tal-og-metode/satser/statistik-i-kommunerne/kommuneskatter-gennemsnitsprocenter-siden-2007'),
      ('Kommuneskat før 2007','Skatte- og Vækstministeriet: Kommuneskatter, gennemsnitsprocenter 1977–2006. 1998 er fra Indenrigsministeriet, Det kommunale budget 1999','https://svmn.dk/tal-og-metode/satser/statistik-i-kommunerne/kommuneskatter-gennemsnitsprocenter-1977-2006'),
      ('Lav og høj kommuneskat','Skatte- og Vækstministeriet: Kommuneskatteprocenter og grundskyldspromiller, top 20, 2027','https://svmn.dk/tal-og-metode/satser/statistik-i-kommunerne/kommuneskatteprocenter-og-grundskyldspromiller-top-20-2027'),
      ('Aftaler og kontroltal','Skatte- og Vækstministeriet: Skatteøkonomisk redegørelse 2026, kapitel 3 og boks 3A.1','https://svmn.dk/media/gilfc2rp/skatteoekonomisk-redegoerelse-2026.pdf'),
      ('Kontroltal i 2025-niveau','Skatte- og Vækstministeriet: Skatteøkonomisk redegørelse 2025, figur 5.2','https://svmn.dk/media/0ykkq4f0/skatteoekonomisk-redegoerelse-2025.pdf'),
      ('Aftalen fra november 2026','Skatte- og Vækstministeriet: Aftale om skattereform, aftaletekst','https://svmn.dk/media/pxscl3pa/aftaletekst-skattereform.pdf'),
      ('Satser med aftalen','Skatte- og Vækstministeriet: Aftale om skattereform, faktaark om ændringer i satser og beløbsgrænser','https://svmn.dk/media/5hwcagey/faktaark_-aendringer-i-satser-og-beloebsgraenser.pdf'),
      ('Lovudkast i høring','Høringsportalen: Lov om ændring af personskatteloven, selskabsskatteloven m.fl.','https://hoeringsportalen.dk/Hearing/Details/71954'),
      ('Ekstra fradrag','Skatte- og Vækstministeriet: Ligningsloven, satser og beløbsgrænser for enlige forsørgere og seniorer','https://svmn.dk/tal-og-metode/satser/satser-og-beloebsgraenser-i-lovgivningen/ligningsloven'),
      ('Seniorers fradrag','Skatte- og Vækstministeriet: Faktaark om det ekstra beskæftigelsesfradrag til seniorer (finansloven for 2026)','https://svmn.dk/media/03khnv2x/fl26-faktaark-om-forhoejelse-og-udvidelser-af-det-ekstra-beskaeftigelsesfradrag-til-seniorer.pdf'),
      ('Fradrag i 2022 og 2023','Skatte- og Vækstministeriet: Lovforslag L 204 (2021-22), midlertidigt højere maksimalt beskæftigelsesfradrag','https://svmn.dk/love/lovforslag/lovforslag-2021-22/l-204-forslag-til-lov-om-aendring-af-lov-om-afgift-af-elektricitet-og-ligningsloven'),
      ('Personfradrag i 2001','Folketinget: Lovforslag L 52 (2000-01), uændret personfradrag','https://folketingstidende.dk/samling/20001/lovforslag/L52/20001_L52_som_fremsat.pdf')]: raekke(a,b,u)

    # ---------------- Forside ----------------
    sh='Forside'; w=ws[sh]; net(sh,None,None)
    rk(sh,{1:28,2:28,3:16,4:96,5:12,6:92,7:58,8:20,9:14,10:50,11:22,12:22,13:22,14:18,15:36,16:26,17:42,18:12,19:28,20:44,21:10,22:4,23:12,24:28,25:44,26:10,27:30,28:26,29:8,30:32,31:28,32:22,33:26})
    put(sh,2,1,'Personskat 1998–2030',F(bold=True,font_size=10.5,font_color='#FFFFFF',bg_color=RED,align='center'),2)
    put(sh,4,1,'Marginalskattens\nhistorie i tal',F(bold=True,font_size=30,text_wrap=True,valign='top'),6)
    put(sh,6,1,'Regnearket bag hjemmesiden. Lav dine egne figurer, beregn skatten af en løn, og slå reglerne op år for år. Tallene her gælder en lønmodtager i en gennemsnitskommune. Du kan også vælge enlige forsørgere og seniorer.',F(font_size=12,font_color=MUTE,text_wrap=True,valign='top'),6)
    put(sh,7,1,'Se hjemmesiden  →',F(bold=True,font_color=RED,valign='top'),2,url=SIDE,tip=SIDE); put(sh,7,3,'Nyeste version på GitHub  →',F(bold=True,font_color=RED,valign='top'),5,url='https://github.com/jcaggebo/marginalskat',tip='https://github.com/jcaggebo/marginalskat')
    rig(sh,2,7,[F(bold=True,font_size=11,font_color=RED),'1998 mod 2030',F(bold=True,font_size=11),' · Alle reformer, inkl. Aftale om skattereform (november 2026), ikke vedtaget'],F(text_wrap=True,valign='top'),12,3)
    w.insert_chart(4,7,trinfigur({'kat':('fsted',N2),'brud':'fbrud','mindste':'fmindste','fald':'ffald','stigning':'fstigning','kurver':[('a98','1998',NAVY,2.5,'solid'),('a30','2030',RED,2.5,'solid')],'navne':[('fn98','1998',NAVY,'above'),('fn30','2030',RED,'below')],'titel':'Løn, 1.000 kr. (2027-niveau)','tx':.36},516,276),{'object_position':2,'description':'Marginalskat efter løn i 1998 og 2030. Kurven for 2030 ligger under kurven for 1998 på næsten alle lønniveauer'})
    for c in range(1,13): w.write_blank(9,c,None,F(top=2,top_color=NAVY))
    def udvikling(n,slut):                                         # lille kurve 1998–2030 uden akser
        ch=wb.add_chart({'type':'line'}); serie(ch,'aar',n,N3,name='Marginalskat',line={'color':RED,'width':1.75})
        serie(ch,'aar',slut,N3,name='2030',line={'none':True},marker={'type':'circle','size':6,'fill':{'color':RED},'border':{'color':'#FFFFFF','width':1}})
        datoakse(ch,1998,2031,4,visible=False); ch.set_y_axis({'visible':False,'min':.33,'max':.67,'major_gridlines':{'visible':False}}); ch.set_title({'none':True}); ch.set_legend({'none':True}); ch.set_size({'width':150,'height':46}); ch.set_plotarea({'layout':{'x':.03,'y':.06,'width':.92,'height':.88}}); ch.set_chartarea({'border':{'none':True},'fill':{'none':True}}); return ch
    for j,(n,t) in enumerate([(('l400','slut4'),'Marginalskat ved en løn på 400.000 kr. i 2030'),(('l650','slut6'),'Marginalskat ved en løn på 650.000 kr. i 2030'),(('top','sluttop'),'Højeste marginalskat i 2030, hvis aftalen vedtages')]):
        c=1+4*j; v=dict(left=1,left_color=RULE,indent=1) if j else {}; a,b=(f'{FD}${B(n[0])}${G0+q}' for q in (1,N3))
        put(sh,10,c,f'={b}',F(bold=True,font_size=30,align='left',num_format=P1,**v),c+1); w.insert_chart(10,c+2,udvikling(*n),{'x_offset':4,'y_offset':2,'object_position':2,'description':t.split(' i 2030')[0]+' år for år 1998–2030'})
        put(sh,11,c,t,F(font_color=MUTE,**v),c+3); put(sh,12,c,f'={a}',F(font_color=MUTE,align='left',num_format='"1998: "0.0 %',**v),c+3); put(sh,13,c,f'=({b}-{a})*100',F(bold=True,align='left',num_format='+0.0" procentpoint siden 1998";"−"0.0" procentpoint siden 1998"',**v),c+3)
    put(sh,15,1,f'Beløb er i 2027-niveau, så 1998 og 2030 sammenlignes ved samme relative løn. 2030 forudsætter {PLAN} (status pr. {DATO}). De små kurver viser udviklingen år for år.',SMW,12)
    put(sh,17,1,'Hvad vil du?',H2,12)
    kort=[('Figur','Lav en figur','Sammenlign op til tre år eller persontyper, og kopiér figur, note og tabel til et notat.'),('Over tid','Følg en løn over tid','Se marginalskatten år for år ved tre lønninger, du selv vælger.'),('Beregn','Beregn skatten af en løn','Marginalskat, gennemsnitsskat og skat i alt, regnet ud linje for linje.'),
          ('Regler','Slå reglerne op','Satser og beløbsgrænser for hvert år. Det, der er ændret siden året før, er markeret.'),('Aftaler','Se aftalerne','Hvilke aftaler der har ændret skatten, og hvad de ændrede.'),('Kontrol','Kontrollér tallene',f'=Kontrol!F7&" af {tot} sammenligninger med ministeriets tal og hjemmesiden stemmer."')]
    for j,(ark,t,b) in enumerate(kort):
        c=1+4*(j%3); r=18+5*(j//3); hv=dict(bg_color=BOX,**({'right':TYK,'right_color':'#FFFFFF'} if j%3<2 else {}))
        put(sh,r,c,'',F(**hv),c+3); put(sh,r+1,c,t+'  →',F(bold=True,font_size=13,indent=1,**hv),c+3,url=f"internal:'{ark}'!{MAAL.get(ark,'A1')}",tip=f'Gå til {ark}'); put(sh,r+2,c,b,F(font_color=MUTE,text_wrap=True,valign='top',indent=1,**hv),c+3); put(sh,r+3,c,'',F(**hv),c+3)
    put(sh,28,1,'Farver',H3,12)
    for c,v,fm,t in ((1,2030,valgfelt(),'Felter, du udfylder'),(4,.1201,F(font_color=BLUE,num_format=P2,align='right'),'Indtastede tal'),(7,.421,F(num_format=P1,align='right'),'Beregnede tal'),(10,.055,F(num_format=P2,align='right',bg_color=ROSA),'Ændret siden året før')): put(sh,30,c,v,fm); put(sh,30,c+1,t,F(font_color=MUTE,indent=1),c+2)
    put(sh,32,1,f'Status pr. {DATO}. Lavet af {NAVN}. Ikke udgivet eller godkendt af Skatte- og Vækstministeriet.',SM,12)

    # ---------------- udskrift ----------------
    for n,w in ws.items():
        w.ignore_errors({k:'A1:AZ600' for k in ('formula_range','formula_differs','empty_cell_reference','number_stored_as_text')+(('eval_error',) if n=='Figurdata' else ())})      # ingen grønne trekanter
        w.set_paper(9); w.set_margins(.45,.45,.5,.6); w.set_footer(f'&L&"Arial"&8Marginalskattens historie i tal, status pr. {DATO}&R&"Arial"&8&A, side &P')
        if n in ('Regler','Grundbeløb','Regler 2027-niveau','Knæk og trin','Figurdata'): w.set_landscape(); w.repeat_rows(3,4); w.repeat_columns(0,0)
        else: w.set_portrait()
        if n=='Regler': w.set_print_scale(46); w.set_v_pagebreaks([23])
        elif n=='Kontrol': w.set_print_scale(57); w.set_h_pagebreaks([b0-4,c0-4])
        else: w.fit_to_pages(1,0)
    ws['Forside'].activate(); wb.close()

def beregn(path):                                                  # LibreOffice regner formlerne med danske tal- og tekstformater
    import openpyxl
    with tempfile.TemporaryDirectory() as t:
        b=os.path.join(t,'b.xlsx'); openpyxl.load_workbook(path).save(b)      # uden gemte værdier, så alt regnes igen
        profil=os.path.join(t,'profil','user'); os.makedirs(profil)
        open(os.path.join(profil,'registrymodifications.xcu'),'w').write('<?xml version="1.0" encoding="UTF-8"?>\n<oor:items xmlns:oor="http://openoffice.org/2001/registry"><item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooSetupSystemLocale" oor:op="fuse"><value>da</value></prop></item></oor:items>')
        subprocess.run(['soffice','-env:UserInstallation=file://'+os.path.join(t,'profil'),'--headless','--convert-to','xlsx','--outdir',os.path.join(t,'ud'),b],check=True,capture_output=True)
        v=openpyxl.load_workbook(os.path.join(t,'ud','b.xlsx'),data_only=True)
    return {(s.title,c.row-1,c.column-1):c.value for s in v for rk in s.iter_rows() for c in rk if c.value is not None}

def lav(ud):
    with tempfile.TemporaryDirectory() as t: a=os.path.join(t,'a.xlsx'); build(a); vals=beregn(a)
    fejl=[k for k,x in vals.items() if isinstance(x,str) and x.startswith('#') and not (k[0]=='Figurdata' and x=='#N/A')]      # #N/A på Figurdata betyder: tegn ikke noget her
    if fejl: sys.exit(f'Formelfejl: {fejl[:5]}')
    build(ud,vals); return vals

if __name__=='__main__':
    print('marginalskat.xlsx er bygget. Kontrol:',lav(os.path.join(HER,'marginalskat.xlsx')).get(('Kontrol',6,1)))
