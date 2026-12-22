# Marginalskattens historie 1998–2030

En side, der viser, hvordan skattereformerne siden 1998 har ændret marginalskatten for en dansk lønmodtager. Det er skatten af den sidst tjente krone ved forskellige lønniveauer.

Hele siden ligger i `index.html`, også skriften. Den henter intet udefra og kan åbnes direkte i en browser. Lavet af Jens Christian Bendixen Aggebo. Siden er ikke udgivet eller godkendt af Skatte- og Vækstministeriet.

## Offentlig adresse

Siden ligger på https://jcaggebo.github.io/marginalskat/ (GitHub Pages). Hvert push til `main` opdaterer den inden for få minutter.

`ikon.png` er ikonet i browserens fane og på hjemmeskærmen. `delebillede.png` (1200 × 630) vises, når linket deles. Det viser 1998 og 2026, så det ikke afhænger af Aftale om skattereform (november 2026).

## Indhold

1. **Tidslinjen.** Hvert år fra 1998 til 2029 er et stop, og til sidst kommer en sammenligning af 1998 og 2030. En fast figur skifter ved hvert stop. Den grå kurve viser altid året før, og den stiplede kurve viser 1998. De store år (1998, 2002, 2004, 2009, 2010, 2013, 2018, 2022, 2025, 2026 og 2029) har et kort med reformen, hvornår den blev aftalt og indfaset. De øvrige år viser, hvad der indfases, og de konkrete ændringer. Slutkortet viser ændringen fra 1998 til reglerne i 2030 fordelt på lønniveau. 2030 er med Aftale om skattereform (november 2026), som ikke er vedtaget.

   Prikkerne markerer kun knæk, der er nye, flyttet eller forsvundet siden året før som følge af en aftale. Almindelig regulering, afrunding, kommuneskat og særlig pensionsopsparing giver ingen prik. Nulregulering tæller med, fordi den er aftalt. Tabellen `AFTALT` i `index.html` viser, hvilken aftale der står bag det meste af ændringen, og skal udvides, når der kommer nye aftaler. Hvad der ellers sker i et lille år, står i `EVENTS` og `HEAD`. Farvede felter tegnes kun, når de er brede nok til at kunne ses, og ikke når de kun skyldes afrunding. Listerne med årets ændringer er bredere og viser alle ændringer i reglerne ud over almindelig regulering og afrunding. Kommuneskatten vises, når den ændrer sig mindst 0,05 procentpoint.

   Årstallene er links, så man kan sende et link til et bestemt år (`#y2010`). Aftalens navn på et kort åbner reformen i oversigten, og hver reform har links tilbage til tidslinjen.
2. **Enlige forsørgere og seniorer.** Et kort afsnit om de to grupper, der har et ekstra beskæftigelsesfradrag. Figuren sammenligner en enlig forsørger med lønmodtageren uden børn efter reglerne i 2030, og tabellen viser marginalskatten ved 400.000 kr. i udvalgte år. Satser og maksimale fradrag står i `EKSTRA` i `index.html`.
3. **Reformerne én for én.** Udfoldelig oversigt over 17 reformer og justeringer, ordnet efter det år, hvor de begynder at virke. Til sidst er fire aftaler, der ikke ændrer figuren, samlet i ét punkt. Alle har de konkrete ændringer, og de største har også en figur før og efter og en beregnet liste over ændrede satser og grænser. Teksten bruger aftalernes prisniveau og personlig indkomst, mens figurer og lister bruger 2027-niveau og løn.
4. **Metode og kilder.** Antagelser, skatteregler for alle år, kilder og et link til regnearket.

## Regneark

`marginalskat.xlsx` er dokumentation og supplement til siden. Det regner kurverne ud med formler fra de samme skatteregler og har også et regelsæt uden Aftale om skattereform (november 2026). Farver, figurer og menu er som på siden. Skriften er Arial, fordi et regneark ikke kan have sidens skrift med.

- *Forside*: 1998 mod 2030, de tre nøgletal og genveje til resten.
- *Figur* og *Over tid*: Man vælger selv år, lønninger og persontyper og kopierer figuren og en færdig note til et notat.
- *Beregn*: marginalskat, gennemsnitsskat og skat i alt for én løn, regnet ud linje for linje.
- Persontypen vælges i det lille felt under hvert år eller hver løn: lønmodtager uden børn, enlig forsørger, senior og en kommune med lav eller høj kommuneskat. De to kommuneskatter er den laveste og højeste sats i 2027 (`KOM` i `byg_regneark.py`). De kan rettes nederst på arket *Regler*, og forskellen til gennemsnittet i 2027 bruges i alle år.
- *Regler*, *Regler 2027-niveau* og *Knæk og trin*: alle regler og mellemregninger. Rosa felter er ændret siden året før efter de samme grænser som på siden (`diff` i `index.html`).
- *Aftaler* og *Metode*: reformoversigten, forudsætninger og kilder.
- *Kontrol*: sammenligning med Skatteøkonomisk redegørelse 2026, med ministeriets laveste og højeste marginalskat for hvert år 1998–2026, med ministeriets marginalskat for enlige forsørgere 2014–2025 og med siden.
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

- Aftaler nævnes med ministeriets navn og (måned år), som i Skatteøkonomisk redegørelse 2026, boks 3A.1: "Forårspakke 2.0 (marts 2009)". I figurens overskrift og andre korte steder kan datoen udelades. Det gælder ikke Aftale om skattereform, som altid har dato, fordi der er to: juni 2012 og november 2026.
- Forskelle i marginalskat er i procentpoint.
- Skatter og fradrag "indføres" og "afskaffes", og grænser "hæves", "sættes op" eller "nulreguleres".
- "Loft" bruges kun om skatteloftet. Fradragene har et "maksimalt" beløb. "Trin" bruges kun om skattetrin, og reformers etaper hedder "første del" og "anden del".

## Beregning

Kurverne regnes ud i browseren ud fra skattereglerne for hvert år:

- arbejdsmarkedsbidrag
- kommuneskat (før 2007 inkl. amtsskat) og sundhedsbidrag
- bund-, mellem-, top- og toptopskat
- personfradrag, beskæftigelsesfradrag og jobfradrag
- det skrå skatteloft (fra 2026 kun for bund-, mellem- og kommuneskat, jf. personskattelovens § 19)

Mellem to knækpunkter stiger skatten lineært. Marginalskatten på hvert trin er derfor skattestigningen delt med lønforskellen.

Antagelser:

- Ugift lønmodtager uden børn og uden andre indkomster eller fradrag. Enlige forsørgere og seniorer adskiller sig kun ved det ekstra beskæftigelsesfradrag. En senior er en lønmodtager med højst fem år til folkepensionsalderen. Aftrapning af ydelser er ikke med.
- Landsgennemsnitlig kommuneskat ekskl. kirkeskat. For 2007–2025 er det ministeriets gennemsnit med tre decimaler. Før 2007 findes kun én decimal (1998: to). For 2026 og frem bruges 25,05 pct. som i Skatteøkonomisk redegørelse 2026.
- Løn er før arbejdsmarkedsbidrag og uden pensionsindbetalinger. Figuren viser skalamarginalskatten, ikke ministeriets faktiske marginalskat.
- Særlig pensionsopsparing (1 pct.) er med i 1999–2001.
- Kronebeløb er omregnet til 2027-niveau med reguleringstallet i personskattelovens § 20, som omtrent følger lønudviklingen. Årene sammenlignes altså ved samme relative løn, ikke samme købekraft. For 2010–2013, hvor reguleringen var suspenderet, bruges den underliggende reguleringsprocent.
- 2027–2030 følger Aftale om skattereform (november 2026). Den er ikke vedtaget (status pr. 22. december 2026). Et lovudkast, der bl.a. afskaffer mellemskatten, er i høring til 11. januar 2027. Toptopskatten skal afskaffes i et senere lovforslag. Figuren forudsætter aftalen.
- Grænser for mellem-, top- og toptopskat vises som løn før arbejdsmarkedsbidrag, ligesom figurens akse. Tabellen i metodeafsnittet viser dem som personlig indkomst.

Modellen rammer ministeriets laveste og højeste marginalskat for hvert år 1998–2026 inden for 0,1 procentpoint. Ministeriets laveste er uden jobfradrag. For enlige forsørgere rammer den ministeriets laveste marginalskat for hvert år 2014–2025 inden for 0,05 procentpoint, både uden og med jobfradrag. Knækpunkterne svarer til figur 3.1 i *Skatteøkonomisk redegørelse 2026* inden for ca. 300 kr.

## Kilder

Alle kilder er offentlige og helst fra Skatte- og Vækstministeriet. Private firmaer bruges ikke som kilde.

- Skatte- og Vækstministeriet: tidsserier for centrale skattesatser (til 2024 og 2025–2026) og beløbsgrænser (til 2024).
- Skatte- og Vækstministeriet: *Beløbsgrænser i skattelovgivningen, der reguleres efter personskattelovens § 20*, 2025–2026 og 2026–2027.
- Skatte- og Vækstministeriet: *Personskatteloven*, gældende satser og beløbsgrænser for 2026 og 2027.
- Skatte- og Vækstministeriet: *Reguleringstallet i PSL § 20 – en historisk oversigt*.
- Skatte- og Vækstministeriet: *Marginalskatteprocenter siden 1993*.
- Skatte- og Vækstministeriet: *Kommuneskatter – gennemsnitsprocenter siden 2007* og *1977–2006*. 1998: Indenrigsministeriet, *Det kommunale budget 1999*.
- Skatte- og Vækstministeriet: *Skatteøkonomisk redegørelse 2026*, kapitel 3 og boks 3A.1.
- Skatte- og Vækstministeriet: *Skatteøkonomisk redegørelse 2025*, figur 5.2.
- Skatte- og Vækstministeriet: *Aftale om skattereform* (november 2026), aftaletekst og faktaark om ændringer i satser og beløbsgrænser.
- Skatte- og Vækstministeriet: *Ligningsloven*, satser og beløbsgrænser for 2026 og 2027 (enlige forsørgere og seniorer).
- Skatte- og Vækstministeriet: faktaark om det ekstra beskæftigelsesfradrag til seniorer (finansloven for 2026).
- Skatte- og Vækstministeriet: *Kommuneskatteprocenter og grundskyldspromiller, top 20, 2027* (kun regnearket).
- Skatte- og Vækstministeriet: lovforslag L 204 (2021-22) om midlertidigt højere maksimalt beskæftigelsesfradrag i 2022 og 2023.
- Folketinget: lovforslag L 52 (2000-01) om uændret personfradrag i 2001.
- Høringsportalen: Lov om ændring af personskatteloven, selskabsskatteloven m.fl. (høringsfrist 11. januar 2027).

## Udseende

Bevægelsen følger reglerne: Grænser glider til siden, satser går op og ned, og prikkerne følger kurven. Kurven er derfor beskrevet som et grundniveau og et hop ved hvert knæk (`hopFor` i koden). Et skift begynder altid, hvor kurven er lige nu, også når man ruller hurtigt. Slutfiguren begynder ved 1998 og falder på plads ved 2030. Alle animationer slås fra, hvis brugeren har valgt reduceret bevægelse.

Et tryk på figuren vælger en løn. Linjen og tallet bliver stående, mens man ruller gennem årene. Et træk til siden (eller piletasterne) flytter lønnen, og krydset eller Esc fjerner den. Årstallet over figuren tæller til det nye år og er også en menu med alle år. Drejes telefonen, bliver man ved det samme år.

Figuren i toppen (1998 mod 2030) og reformernes figurer tegnes af samme funktion som hovedfiguren (`tegnFast`), så alle figurer altid har samme formatering. I reformernes figurer viser prikker og navne de grænser og fradrag, som netop den reform har ændret (`AFTALT`).

Farverne følger Skatteministeriets figurer: navy `#14143c`, vinrød `#97082e`, lavendelgrå `#72728a` og boksfarven `#f0eded`. Stigninger er skraverede, så de kan skelnes fra fald ved nedsat farvesyn. Skriften er Archivo (SIL Open Font License), som ligger i `index.html` skåret til én bredde, vægt 400–700 og dansk tekst. Browsere, der ikke kender `light-dark()`, får det lyse tema.

For skærmlæsere har hvert år en skjult sætning med alle trin på kurven.

Ved udskrift, og når siden gemmes som PDF, vises slutfiguren én gang, tidslinjen som tekst og alle reformer foldet ud med deres figur. Tabellen med skatteregler pr. år er udeladt, fordi den er for bred til papir. Den står i regnearket.

Kører JavaScript ikke, eller fejler scriptet, før figuren er tegnet, vises en besked øverst i stedet for tomme felter.

En opdeling af faldet 1998–2030 i syv trin, som i ministeriets figur 3.2, er prøvet og fravalgt. Koden ligger i git-historikken til og med commit `c5fffa6` (søg efter `OPDELING`).
