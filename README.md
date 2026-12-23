# Marginalskattens historie 1998–2030

En side, der viser, hvordan skattereformerne siden 1998 har ændret marginalskatten for en dansk lønmodtager. Det er skatten af den sidst tjente krone ved forskellige lønniveauer. Et afsnit viser også udviklingen i gennemsnitsskatten, dvs. den samlede skat i procent af lønnen.

Hele siden ligger i `index.html`, også skriften. Den henter intet udefra og kan åbnes direkte i en browser. Lavet af Jens Christian Bendixen Aggebo som privatperson. Siden er ikke udgivet eller godkendt af Skatte- og Vækstministeriet, og det står også øverst på siden, i delebilledet og i regnearkets noter.

## Offentlig adresse

Siden ligger på https://jcaggebo.github.io/marginalskat/ (GitHub Pages). Hvert push til `main` opdaterer den inden for få minutter.

`ikon.png` er ikonet i browserens fane og på hjemmeskærmen. `delebillede.png` (1200 × 630) vises, når linket deles. Det viser 1998 og 2030 som figuren i toppen, skriver »ikke vedtaget« og nævner afsenderen. Billedet er sidens egen figur. Lav det om, når reglerne ændres, eller når aftalen er vedtaget.

## Indhold

1. **Tidslinjen.** Hvert år fra 1998 til 2029 er et stop, og til sidst kommer en sammenligning af 1998 og 2030. En fast figur skifter ved hvert stop. Den grå kurve viser altid året før, og den stiplede kurve viser 1998. De store år (1998, 2002, 2004, 2009, 2010, 2013, 2018, 2022, 2025, 2026 og 2029) har et kort med reformen, hvornår den blev aftalt og indfaset. De øvrige år viser, hvad der indfases, og de konkrete ændringer. Slutkortet viser ændringen fra 1998 til reglerne i 2030 fordelt på lønniveau. 2030 er med Aftale om skattereform (november 2026), som ikke er vedtaget.

   Prikkerne markerer kun knæk, der er nye, flyttet eller forsvundet siden året før som følge af en aftale. Topskattegrænsen får derfor ingen prik i 2029, hvor kun satsen ændres. Almindelig regulering, kommuneskat og særlig pensionsopsparing giver ingen prik. Nulregulering tæller med, fordi den er aftalt. Tabellen `AFTALT` i `index.html` viser, hvilken aftale der står bag det meste af ændringen, og skal udvides, når der kommer nye aftaler. Hvad der ellers sker i et lille år, står i `EVENTS` og `HEAD`. Farvede felter tegnes og forklares kun, når de er store nok til at kunne ses. Slutfigurens eneste stigning er altid med, fordi teksten omtaler den. Listerne med årets ændringer er bredere og viser alle ændringer i reglerne ud over almindelig regulering. Kommuneskatten vises, når den ændrer sig mindst 0,05 procentpoint.

   Årstallene er links, så man kan sende et link til et bestemt år (`#y2010`). Aftalens navn på et kort åbner reformen i oversigten, og hver reform har links tilbage til tidslinjen.
2. **Gennemsnitsskat.** En figur med gennemsnitsskatten hvert år fra 1998 til 2030, en tabel og to korte tekster. Den røde kurve er 650.000 kr. eller den løn, man følger i en af de andre figurer. De to andre er til sammenligning. Lønnen vælges i figurens overskrift, og et tryk på figuren vælger et år. Så skriver teksten under figuren, hvad der ændrede skatten det år. Den bruger tidslinjens overskrift for året, undtagen i de år, hvor noget andet betyder mere for gennemsnitsskatten. De tekster står i `GAARSAG` i `index.html` og skal rettes, når reglerne ændres. Aksen begynder ved 30 pct., fordi ændringerne ellers er svære at se, og lavere ved de laveste lønninger. Det står i noten under figuren. Tabellen har også ændringen i marginalskatten, så de to kan sammenlignes.
3. **Enlige forsørgere og seniorer.** Et kort afsnit om de to grupper, der har et ekstra beskæftigelsesfradrag. To ens figurer sammenligner hver gruppe med øvrige lønmodtagere efter reglerne i 2030 og med 1998 (stiplet). Tabellen viser marginalskatten ved 400.000 kr. i udvalgte år og ændringen fra 1998 til 2030. Øvrige lønmodtagere er alle uden et ekstra fradrag, fx forældre i par. Det er dem, resten af siden viser. Satser og grundbeløb står i `EKSTRA` i `index.html`.
4. **Reformerne én for én.** Udfoldelig oversigt over 17 reformer og justeringer, ordnet efter det år, hvor de begynder at virke. Til sidst er fire aftaler, der ikke ændrer figuren, samlet i ét punkt. Alle har de konkrete ændringer, og de største har også en figur før og efter og en beregnet liste over ændrede satser og grænser. Følger man en løn, viser hver figur ændringen ved den. Teksten bruger aftalernes prisniveau og personlig indkomst, mens figurer og lister bruger 2027-niveau og løn.
5. **Metode og kilder.** Antagelser, skatteregler for alle år, kilder og et link til regnearket.

## Regneark

`marginalskat.xlsx` er dokumentation og supplement til siden. Det regner kurverne ud med formler fra de samme skatteregler og har også et regelsæt uden Aftale om skattereform (november 2026). »Uden aftalen« er gældende regler i 2030 med beløb i 2027-niveau, så seniorers ekstra fradrag er 10 pct. både med og uden aftalen. Farver, figurer og menu er som på siden. Skriften er Arial, fordi et regneark ikke kan have sidens skrift med.

- *Forside*: 1998 mod 2030, de tre nøgletal og genveje til resten.
- *Figur* og *Over tid*: Man vælger selv år, lønninger og persontyper og kopierer figuren og en færdig note til et notat. Titlen nævner selv årene. Et tomt felt tæller som »Ingen« eller »Lønmodtagere«, og uden en løn tegnes der ingen prik eller kurve. Navne og tal i figuren får automatisk den plads, hvor de rammer færrest kurver og andre tekster (længst til højre i figurernes tal på *Figurdata*).
- *Over tid* har to figurer med hver sin tabel og note: marginalskatten og længere nede gennemsnitsskatten ved de samme lønninger.
- *Beregn*: marginalskat, gennemsnitsskat og skat i alt for én løn, regnet ud linje for linje.
- Persontypen vælges i det lille felt under hvert år eller hver løn: lønmodtagere, enlige forsørgere, seniorer og en kommune med lav eller høj kommuneskat. Sammenlignes de første med de to næste, hedder de øvrige lønmodtagere, som på siden. De to kommuneskatter er den laveste og højeste sats i 2027 (`KOM` i `byg_regneark.py`). De kan rettes nederst på arket *Regler*, og forskellen til gennemsnittet i 2027 bruges i alle år.
- *Regler*, *Grundbeløb*, *Regler 2027-niveau* og *Knæk og trin*: alle regler og mellemregninger. Grundbeløb og reguleringstal er indtastet på arket *Grundbeløb* med kilde for hvert år. Årets beløb og beløbene i 2027-niveau er formler. Rosa felter er ændret siden året før, præcis som i sidens lister (`diff` i `index.html`). Vil man prøve en anden grænse, rettes grundbeløbet på arket *Grundbeløb* (beløbet i 2027-niveau divideret med 1,413), så følger alle ark med.
- *Aftaler* og *Metode*: reformoversigten, forudsætninger og kilder.
- *Kontrol*: sammenligning med Skatteøkonomisk Redegørelse 2025 og 2026, med ministeriets beløbsgrænser for hvert år (`OFF` i `byg_regneark.py`), med ministeriets laveste og højeste marginalskat for hvert år 1998–2026 (`MIN`) og den laveste med jobfradrag 2018–2025 (`MINJOB`), med ministeriets marginalskat for enlige forsørgere 2014–2025 og med siden, både marginalskatten (også for enlige forsørgere og seniorer) og gennemsnitsskatten. Til sidst sammenlignes de valgte kurver på arket *Figur* med *Knæk og trin*. Retter man en sats eller et grundbeløb, så resultatet ændrer sig, skriver arket »Tjek«.
- *Figurdata*: punkterne bag figurerne og længst til højre satser, knæk og trin for alle persontyper. Hvert knæk har to punkter ved samme løn, så kurverne springer lodret. Det kræver, at aksen er en datoakse. `#I/T` er med vilje og betyder, at der ikke tegnes noget i punktet.

Linket på siden henter filen fra GitHub (`main`), så en ny version er tilgængelig, når den er pushet. Regnearket dannes af `byg_regneark.py`, som læser regler, reformtekster og statusdato i `index.html`. Kør scriptet igen, når regler, aftaler eller status ændres. Det, der er valgt, når regnearket åbnes, står i `VALG` i scriptet.

## Før hvert push

Et push udgiver også siden på den offentlige adresse.

1. Kør `python3 byg_regneark.py`. Den skal skrive "Kontrol: Alt OK".
2. Tjek statusdatoen. Kommandoen skal give én linje; er der to, er en dato glemt:

   ```
   grep -ohiE 'pr\. [0-9]+\. [a-zæøå]+ 20[0-9]{2}' index.html README.md | sort | uniq -c
   ```
3. Er aftalen vedtaget eller ændret, så søg efter "ikke vedtaget" og "11. januar 2027" i `index.html`, `README.md` og `byg_regneark.py`.

## Sprog

- Aftaler nævnes med ministeriets navn og (måned år), som i Skatteøkonomisk Redegørelse 2026, boks 3A.1: "Forårspakke 2.0 (marts 2009)". I figurens overskrift og andre korte steder kan datoen udelades. Det gælder ikke Aftale om skattereform, som altid har dato, fordi der er to: juni 2012 og november 2026.
- Forskelle i marginalskat og gennemsnitsskat er i procentpoint, også på arket *Kontrol*. De regnes på de præcise tal, ikke på de afrundede, og kan derfor afvige 0,1 fra forskellen mellem de viste tal.
- En aftale "indgås" og "gennemføres", og en lov "vedtages".
- Noter til figurer i regnearket begynder "Anm.: Figuren viser skalamarginalskatten …", og kilden står på sin egen linje. Titlen nævner de år, figuren viser.
- Skatter og fradrag "indføres" og "afskaffes", og grænser "hæves", "sættes op" eller "nulreguleres".
- "Loft" bruges kun om skatteloftet. Fradragene har et "maksimalt" beløb. "Trin" bruges kun om skattetrin, og reformers etaper hedder "første del" og "anden del".

## Beregning

Kurverne regnes ud i browseren ud fra skattereglerne for hvert år:

- arbejdsmarkedsbidrag
- kommuneskat (før 2007 inkl. amtsskat) og sundhedsbidrag
- bund-, mellem-, top- og toptopskat
- personfradrag, beskæftigelsesfradrag og jobfradrag
- det skrå skatteloft, jf. personskattelovens § 19 (i 2026–2028 kun for bund-, mellem- og kommuneskat, fra 2029 igen med topskat)

Mellem to knækpunkter stiger skatten lineært. Marginalskatten på hvert trin er derfor skattestigningen delt med lønforskellen. Gennemsnitsskatten er den samlede skat inkl. arbejdsmarkedsbidrag delt med lønnen (`gns`).

Antagelser:

- Ugift lønmodtager uden børn og uden andre indkomster eller fradrag, som i ministeriets beregninger. Kurven gælder også andre lønmodtagere, fx forældre i par. Er de gift, kan den ene dog overtage den andens ubrugte personfradrag og før 2010 også ubrugt bundfradrag i mellemskatten. Enlige forsørgere og seniorer adskiller sig kun ved det ekstra beskæftigelsesfradrag. En enlig forsørger er her en lønmodtager, der får ekstra børnetilskud (ligningslovens § 9 J), og en senior er en lønmodtager med højst fem år til folkepensionsalderen. Aftrapning af ydelser er ikke med.
- Landsgennemsnitlig kommuneskat ekskl. kirkeskat. For 2007–2025 er det ministeriets gennemsnit med tre decimaler. Før 2007 findes kun én decimal (1998: to). For 2026 og frem bruges 25,05 pct. som i Skatteøkonomisk Redegørelse 2026.
- Løn er før arbejdsmarkedsbidrag og uden pensionsindbetalinger. Figuren viser skalamarginalskatten, ikke ministeriets faktiske marginalskat, som bl.a. medregner kirkeskat.
- Særlig pensionsopsparing (1 pct.) er med i 1999–2001.
- Kronebeløb er i 2027-niveau og regnes fra lovens grundbeløb (se nedenfor). Reguleringstallet følger omtrent lønudviklingen, så årene sammenlignes ved samme relative løn, ikke samme købekraft.
- 2027–2030 følger Aftale om skattereform (november 2026). Aftalen er indgået, men loven er ikke vedtaget (status pr. 22. december 2026). Et lovudkast, der bl.a. afskaffer mellemskatten, er i høring til 11. januar 2027. Toptopskatten skal afskaffes i et senere lovforslag. Figuren forudsætter aftalen.
- Grænser for mellem-, top- og toptopskat vises som løn før arbejdsmarkedsbidrag, ligesom figurens akse. Tabellen i metodeafsnittet viser dem som personlig indkomst.

### Beløbsgrænser

Beløb, der reguleres efter personskattelovens § 20, står i `RULES` og `EKSTRA` som lovens grundbeløb: 1987-niveau til og med 2009 og 2010-niveau derefter. Fremskriv aldrig et afrundet årsbeløb.

- Årets beløb er grundbeløbet × reguleringstallet (`RT`) / 100, rundet op til hele 100 kr. Det giver ministeriets beløb for hvert år (`aarsbeloeb`).
- Regler fra 2013 og frem i 2027-niveau: grundbeløbet × 1,413 (reguleringstallet for 2027), rundet op, som loven gør (`i2027`).
- Regler til og med 2012 i 2027-niveau: Reguleringstallet lå fast på 100,0 i 2010–2013, mens lønningerne steg. Derfor bruges det tal, der ville have været uden nulreguleringen (`RU`): Fra 2009 stiger det med lønudviklingen (`LOEN`) og har én decimal, som loven siger. Det er 287,0 i 2027. Beløbene afrundes til nærmeste 100 kr. Så bliver grænserne for 1998 præcis de samme som ministeriets i både 2025- og 2027-niveau.
- Grundbeløbene for mellemskatten i 2027 og 2028 (476.900 og 552.600 kr.) står ikke i en lov endnu. De er regnet tilbage fra aftalens 673.900 og 780.900 kr. Ret dem, når loven er vedtaget.

Modellen rammer ministeriets laveste og højeste marginalskat for hvert år 1998–2026 og den laveste med jobfradrag 2018–2025 inden for 0,1 procentpoint. For enlige forsørgere rammer den ministeriets laveste marginalskat for hvert år 2014–2025 inden for 0,05 procentpoint, både uden og med jobfradrag. De 13 løngrænser, der er sammenlignet med *Skatteøkonomisk Redegørelse* 2025 og 2026, rammes præcist, når de afrundes til 100 kr. som hos ministeriet.

*Skatteøkonomisk Redegørelse* 2023 (side 27–28) har ca. 280.000 og 506.000 kr. for reglerne i 1998 i 2023-niveau, hvor metoden giver 282.600 og 511.000 kr. Årsagen er ikke kendt. I 2025- og 2026-udgaven er tallene ens, og forskellen ændrer ingen tal på siden.

## Kilder

Alle kilder er offentlige og helst fra Skatte- og Vækstministeriet. Private firmaer bruges ikke som kilde.

- Skatte- og Vækstministeriet: tidsserier for centrale skattesatser (1994–2001, 2002–2009, 2010–2017, 2018–2024 og 2025–2026) og beløbsgrænser (til 2024).
- Skatte- og Vækstministeriet: *Beløbsgrænser i skattelovgivningen, der reguleres efter personskattelovens § 20*, for to år ad gangen fra 1998–1999 til 2026–2027 (grundbeløb og årsbeløb). Links for hvert år står på arket *Grundbeløb*.
- Skatte- og Vækstministeriet: *Personskatteloven*, gældende satser og beløbsgrænser for 2026 og 2027.
- Skatte- og Vækstministeriet: *Reguleringstallet i PSL § 20 – en historisk oversigt*.
- Finansministeriet: bekendtgørelser om satsreguleringsprocenten og tilpasningsprocenten for 2010–2013. Lønudviklingen i årene med nulregulering er 2,0 pct. plus tilpasningsprocenten.
- Skatte- og Vækstministeriet: *Marginalskatteprocenter siden 1993*.
- Skatte- og Vækstministeriet: *Kommuneskatter – gennemsnitsprocenter siden 2007* og *1977–2006*. 1998: Indenrigsministeriet, *Det kommunale budget 1999*.
- Skatte- og Vækstministeriet: *Skatteøkonomisk Redegørelse 2026*, kapitel 3 og boks 3A.1.
- Skatteministeriet: *Skatteøkonomisk Redegørelse 2025*, figur 5.2, og *2023*, side 27–28.
- Skatte- og Vækstministeriet: *Aftale om skattereform* (november 2026), aftaletekst og faktaark om ændringer i satser og beløbsgrænser.
- Skatte- og Vækstministeriet: *Ligningsloven*, satser og beløbsgrænser for 2026 og 2027 (enlige forsørgere og seniorer).
- Skatte- og Vækstministeriet: faktaark om det ekstra beskæftigelsesfradrag til seniorer (finansloven for 2026).
- Folketinget: lovforslag L 194 (2011-12) om det ekstra beskæftigelsesfradrag til enlige forsørgere, der får ekstra børnetilskud.
- Folketinget: L 157 (2007-08), L 74 (2009-10) og L 77 (2010-11) om lavere bundskat efter skattestoppet i 2009–2011.
- Statsministeriet: *Det politiske grundlag for firkløverregeringen* (juni 2026), side 45, om nulregulering i to år. Den er ikke besluttet og ikke regnet med.
- Skatte- og Vækstministeriet: *Kommuneskatteprocenter og grundskyldspromiller, top 20, 2027* (kun regnearket).
- Skatte- og Vækstministeriet: lovforslag L 204 (2021-22) om midlertidigt højere maksimalt beskæftigelsesfradrag i 2022 og 2023.
- Folketinget: lovforslag L 52 (2000-01) om uændret personfradrag i 2001.
- Høringsportalen: Lov om ændring af personskatteloven, selskabsskatteloven m.fl. (høringsfrist 11. januar 2027).

## Udseende

Bevægelsen følger reglerne: Grænser glider til siden, satser går op og ned, og prikkerne følger kurven. Kurven er derfor beskrevet som et grundniveau og et hop ved hvert knæk (`hopFor` i koden). Et skift begynder altid, hvor kurven er lige nu, også når man ruller hurtigt. Slutfiguren begynder ved 1998 og falder på plads ved 2030. Alle animationer slås fra, hvis brugeren har valgt reduceret bevægelse.

Alle figurer med løn på aksen bruges på samme måde (`lonfigur`) og følger den samme løn. Et tryk vælger lønnen, et træk til siden (eller piletasterne) flytter den, og krydset eller Esc fjerner den. Linjen og tallene bliver stående, mens man ruller ned gennem siden. Med musen vises tallene også, når man holder den over figuren. I hovedfiguren viser mærket over linjen også gennemsnitsskatten ved lønnen. I de andre figurer får begge kurver et tal, og mærket viser ændringen fra før til efter eller forskellen til øvrige lønmodtagere. Figuren om gennemsnitsskat har de samme greb (`trykbar`), men der vælger man et år, og den følger samme løn.

Flytter man lønnen, tegnes de synlige figurer med det samme og resten, når lønnen ligger stille (`foelg`). Tal og navne placeres automatisk, så de ikke dækker kurverne eller hinanden (`placeNotes`). Er der ikke plads til alle navne ved siden af tallene, udelades de sidste.

Årstallet over figuren på tidslinjen tæller til det nye år og er også en menu med alle år. Drejes telefonen, bliver man ved det samme år.

Figuren i toppen (1998 mod 2030), figurerne for enlige forsørgere og seniorer og reformernes figurer tegnes af samme funktion som hovedfiguren (`tegnFast`), så alle figurer altid har samme formatering: overskrift, forklaring, akser, skrift og, for de små figurer, samme højde (`--figh`). Teksten i figurerne følger læserens skriftstørrelse. I reformernes figurer viser prikker og navne de grænser og fradrag, som netop den reform har ændret (`AFTALT`).

Farverne er navy `#14143c`, vinrød `#97082e`, lavendelgrå `#72728a` og boksfarven `#f0eded`. Stigninger er skraverede, så de kan skelnes fra fald ved nedsat farvesyn. Skriften er Archivo (SIL Open Font License), som ligger i `index.html` skåret til én bredde, vægt 400–700 og dansk tekst. Browsere, der ikke kender `light-dark()`, får det lyse tema.

For skærmlæsere har hvert år en skjult sætning med alle trin på kurven.

Ved udskrift, og når siden gemmes som PDF, vises slutfiguren én gang, tidslinjen som tekst, figuren om gennemsnitsskat uden valgt år og alle reformer foldet ud med deres figur. De små figurer er uden den løn, man følger. Tabellen med skatteregler pr. år er udeladt, fordi den er for bred til papir. Den står i regnearket.

Kører JavaScript ikke, eller fejler scriptet, før figuren er tegnet, vises en besked øverst i stedet for tomme felter.

En opdeling af faldet 1998–2030 i syv trin, som i ministeriets figur 3.2, er prøvet og fravalgt. Koden ligger i git-historikken til og med commit `c5fffa6` (søg efter `OPDELING`).
