# Marginalskattens historie 1998–2030

En side, der viser, hvordan skattereformerne siden 1998 har ændret marginalskatten for en dansk lønmodtager. Det er skatten af den sidst tjente krone ved forskellige lønniveauer.

Hele siden ligger i `index.html`. Den har ingen afhængigheder ud over Google Fonts og kan åbnes direkte i en browser.

## Indhold

1. **Tidslinjen.** Hvert år fra 1998 til 2029 er et stop, og til sidst kommer en sammenligning af 1998 og 2030. En fast figur skifter ved hvert stop. Den grå kurve viser altid året før, og den stiplede kurve viser 1998. De store år har et kort med reformen, hvornår den blev aftalt og indfaset, og et nøgletal for reformens samlede effekt. De øvrige år viser, hvad der indfases, og de konkrete ændringer. Prikkerne markerer alle knæk på kurven, som er nye, er forsvundet eller har flyttet sig siden året før – både synlige flytninger (mindst 2.000 kr.) og flytninger, der skyldes ændrede regler. Kun bittesmå flytninger, der alene skyldes afrunding af regulerede beløb til 100 kr., markeres ikke. Listerne med årets ændringer bruger samme princip.
2. **Reformerne én for én.** Udfoldelig oversigt over 19 reformer og justeringer. Hver har de konkrete ændringer, en figur før og efter og en beregnet liste over ændrede satser og grænser.
3. **År for år.** En lille figur for hvert år 1998–2029 med ændringen fra året før. En knap åbner den reform, der ændrede kurven.
4. **Metode og kilder.** Antagelser, skatteregler for alle år og kilder.

## Beregning

Kurverne regnes ud i browseren ud fra skattereglerne for hvert år:

- arbejdsmarkedsbidrag
- kommuneskat (før 2007 inkl. amtsskat) og sundhedsbidrag
- bund-, mellem-, top- og toptopskat
- personfradrag, beskæftigelsesfradrag og jobfradrag
- det skrå skatteloft

Mellem to knækpunkter stiger skatten lineært. Marginalskatten på hvert trin er derfor skattestigningen delt med lønforskellen.

Antagelser:

- Ugift lønmodtager uden børn og uden andre indkomster eller fradrag.
- Landsgennemsnitlig kommuneskat ekskl. kirkeskat. For 2026 og frem bruges 25,05 pct. som i Skatteøkonomisk redegørelse 2026.
- Særlig pensionsopsparing (1 pct.) er med i 1999–2001.
- Kronebeløb er omregnet til 2027-niveau med reguleringstallet i personskattelovens § 20. For 2010–2013, hvor reguleringen var suspenderet, bruges den underliggende reguleringsprocent.
- 2027–2030 følger aftalen om skattereform af 12. november 2026. Det er en politisk aftale, som endnu ikke er vedtaget (status pr. 19. december 2026). Figuren forudsætter aftalen.
- Grænser for mellem-, top- og toptopskat vises som løn før AM-bidrag, ligesom figurens akse. Tabellen i metodeafsnittet viser dem som personlig indkomst.

Modellen rammer Skatteministeriets laveste og højeste marginalskat for hvert år inden for ca. 0,1 procentpoint. Knækpunkterne svarer til figur 3.1 i *Skatteøkonomisk redegørelse 2026* inden for ca. 300 kr.

## Kilder

- Skatteministeriet: tidsserier for centrale skattesatser og beløbsgrænser.
- Skatteministeriet: *Reguleringstallet i PSL § 20 – en historisk oversigt*.
- Skatteministeriet: *Skatteøkonomisk redegørelse 2026*, kapitel 3 og boks 3A.1.
- Skatteministeriet: *Marginal- og gennemsnitsskatter i Danmark*, figur 5.2.
- Skattestyrelsen: satser for bund-, mellem-, top- og toptopskat.
- PwC: omtale af aftalen om skattereform af 12. november 2026.

## Udseende

Figurens prikker glider med, når et knæk flytter sig, og nøgletallene tæller op, når et stort år nås. På telefon kan man trykke på figuren for at se tallene ved en bestemt løn. Alle animationer slås fra, hvis brugeren har valgt reduceret bevægelse.

Farverne følger Skatteministeriets figurer: navy `#14143c`, vinrød `#97082e`, lavendelgrå `#72728a` og boksfarven `#f0eded`. Skriften er Archivo fra Google Fonts (SIL Open Font License).

Sidst i tidslinjen kan en opdeling af faldet 1998–2030 i syv trin, som i ministeriets figur 3.2, slås til ved at sætte `OPDELING = true` i `index.html`.
