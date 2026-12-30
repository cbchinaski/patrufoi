<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/img/wordmark-dark-940.png">
    <img src="docs/img/wordmark-940.png" alt="PatruFoi" width="420">
  </picture>
</p>

<p align="center">
  <b>O suită de birou offline pentru elevi, începători și calculatoare mai vechi.</b><br>
  Documente, PDF, prezentări și foi de calcul. Fără cont, fără telemetrie, fără AI în aplicație, fără internet.
</p>

<p align="center">
  <a href="README.md">English</a> ·
  <a href="docs/qa/README.md">Cum a fost testată (în engleză)</a> ·
  <a href="CHANGELOG.md">Istoric</a> ·
  <a href="LICENSE">Licență MIT</a>
</p>

<p align="center">
  <a href="https://github.com/cbchinaski/patrufoi/actions/workflows/ci.yml"><img src="https://github.com/cbchinaski/patrufoi/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
</p>

![Un proiect școlar deschis în PatruFoi Scriitor](docs/img/screenshots/writer.png)

## Cum a început

PatruFoi a pornit din două idei separate, fiecare dintr-o nevoie practică a mea:

- **Un editor Markdown cu două moduri de lucru.** Voiam să editez același fișier `.md` fie vizual, ca într-un procesor
  de text, fie direct în codul sursă.
- **Un program PDF cu care să pot semna.** Adăugarea unei semnături pe un document nu ar trebui să ceară un abonament.

Prima decizie de produs a fost să le unesc într-o singură aplicație: un loc în care deschid, editez și semnez
documentele de zi cu zi.

Ideea proiectului s-a dezvoltat și prin prisma implicării mele în Asociația VitalEdu, care, printre altele, îi ajută pe
copii, mai ales pe cei din medii mai puțin favorizate, să țină pasul cu colegii la școală. Acolo am văzut o nevoie care se
repeta: o suită de tip Office gratuită, ușor de instalat și ușor de înțeles rapid de către utilizatori începători, fără
telemetrie și fără conectare la internet. Mai mult, aplicațiile trebuiau să meargă adesea pe un calculator mai vechi al
familiei.

Era o problemă bine delimitată, iar dezvoltarea cu ajutorul AI o făcea realizabilă pentru un singur om. Am hotărât că
merită efortul. Am adăugat în plan prezentările și foile de calcul, iar nevoia a devenit o listă de cerințe concrete:

- **Fără cont și fără internet:** aplicația blochează orice cerere spre exterior.
- **Calculatoare modeste:** inclusiv cu Windows 10 pe 32 de biți.
- **Instalare simplă:** fără drepturi de administrator, cu o variantă portabilă.
- **Pentru începători:** interfață în română și șabloane de pornire.
- **Fișiere obișnuite:** `.docx`, `.pdf`, `.pptx` și `.xlsx`, pe care profesorul le poate deschide în Microsoft Office.

Numele vine de la trifoiul cu patru foi: câte una pentru fiecare modul.

Sunt QA, nu programator. Eu am definit produsul, am luat deciziile și l-am testat; codul l-au scris modele AI, sub
îndrumarea mea. [Mai jos](#cum-am-folosit-ai) scrie cum.

## Patru module

| | |
|---|---|
| ![Foaie de calcul cu buget și grafic](docs/img/screenshots/sheets.png) | **Tabel**<br>`.xlsx` și `.csv`, formule între foi, grafice, tabele pivot, formatare condiționată, filtre, stiluri de tabel. |
| ![Prezentare cu grafic](docs/img/screenshots/slides.png) | **Prezentări**<br>`.pptx`, teme, grafice, tabele, forme, tranziții, note și modul prezentator. |
| ![PDF cu o propoziție evidențiată](docs/img/screenshots/pdf.png) | **PDF**<br>Citești, cauți, evidențiezi, desenezi, semnezi, completezi formulare. Rotești, reordonezi, extragi și combini pagini. Faci PDF din poze. |
| ![Ecranul de start](docs/img/screenshots/home.png) | **Scriitor**, în imaginea de sus<br>`.docx` cu pagini reale, Markdown editat vizual sau ca sursă și text simplu (`.txt`). Tabele, imagini, antet și subsol, corectură în română și bară de diacritice. |

Cele 32 de șabloane acoperă referate, scrisori, CV-uri, bugete, orare și prezentări.

## Decizii de proiectare

- **Offline prin construcție.** Aplicația blochează orice cerere spre exterior. Un test automat înregistrează jurnalul de
  rețea al Chromium și verifică dacă a ieșit ceva din calculator.
- **Fișierul tău original e respectat.** La cele mai multe editări, salvarea unui `.docx` sau `.xlsx` schimbă doar ce ai
  modificat. Când nu se poate, aplicația îți spune.
- **Nimic nu se pierde pe tăcute.** Salvare atomică, salvare automată locală, recuperare și avertismente.
- **Acces limitat la fișiere.** Aplicația deschide doar ce ai ales tu, ce ai deschis cu dublu-clic sau ce ai folosit recent.

E construită cu Electron, React și TypeScript, cu un motor Rust pentru PDF și `.xlsx`.

## Cum a fost testată

| Metodă | Ce a acoperit |
|---|---|
| **Automat** | 166 de teste Playwright pe aplicația reală, 837 de teste unitare, 115 teste Rust |
| **Manual și exploratoriu** | Sarcini de zi cu zi, făcute de mână de la început la sfârșit; ce am găsit a devenit reparație, funcție sau test |
| **Comparație cu Microsoft Office** | Fișiere publice reale, deschise, modificate și salvate în PatruFoi, apoi verificate în Word, Excel și PowerPoint |
| **Calculatoare reale** | Un laptop modest de acasă și o mașină virtuală curată, cu Windows 10 pe 32 de biți, 2 GB RAM și fără rețea |

![Același registru în PatruFoi și în Microsoft Excel](docs/img/screenshots/compare-excel.png)

*Un registru creat în PatruFoi și același fișier randat de Excel. Diferă culorile implicite ale graficului și
separatorii numerelor; datele, formulele și așezarea se păstrează.*

Comparația cu Office a schimbat produsul. Primele versiuni refăceau foaia de calcul la fiecare salvare și pierdeau, fără
să spună, imagini, tabele și reguli de formatare. De aici a pornit un motor nou de salvare. La verificarea de după, pe
45 de registre reale, toate cele 88 de comparații cu aceeași modificare făcută în Excel s-au potrivit.

**[Povestea completă a testării](docs/qa/README.md)** (în engleză): metoda, cifrele, limitele lor și șase bug-uri.

## O lună de dezvoltare

| Când (2026) | Ce s-a întâmplat | Teste cap-coadă |
|---|---|---:|
| 24 noiembrie | Primul commit; numele, sigla și cele patru module | 0 |
| 25 noiembrie | 0.3.0, primele pachete pilot | 26 |
| 28 noiembrie | 0.6.2, verificată pe o mașină curată pe 32 de biți, cu 2 GB RAM | 62 |
| 30 noiembrie | Măsurători pe un laptop modest de acasă; folosirea reală dictează funcțiile următoare | 75 |
| 19–20 decembrie | Două audituri complete de utilizare; testele unitare cresc de la 108 la 268 într-o noapte | 104 |
| 22 decembrie | Comparația cu Office; salvarea `.xlsx` și `.docx` e regândită | 139 |
| 23 decembrie | 1.0.0, prima versiune publică: tabele pivot, șabloane, slide-uri ca în PowerPoint | 165 |

285 de commituri, făcute în 11 zile diferite. Istoricul de lucru rămâne privat; depozitul pornește de la prima versiune publică.

## Cum am folosit AI

Deschis și ca parte centrală a proiectului.

- **Partea mea:** problema, cerințele, prioritățile, deciziile de produs, testarea manuală și exploratorie, trierea
  bug-urilor și hotărârea că o versiune e destul de bună.
- **Modelele:** Claude, Gemini și Qwen, ultimul rulat local pe calculatorul meu, au scris cod, teste și recenzii tehnice.
- **Regula:** rezultatul era verificat față de un brief scris, adesea de alt model decât cel care îl scrisese. Nu ajungea
  să pară corect: trebuia să treacă testele și să se deschidă corect în aplicații reale. O parte a fost respinsă și refăcută.
- **Orchestrarea:** am făcut și o unealtă separată, din care pun sarcini la coadă pentru modelul local, îi țin rezultatul
  în carantină și îl accept sau îl resping după verificare. PatruFoi e unul dintre proiectele conduse prin ea.

Aplicația finală nu conține AI și nu are nevoie de el.

## Instalare

PatruFoi merge pe Windows 10 și 11.

**Recomandat:** [instalează din Microsoft Store](https://apps.microsoft.com/detail/9NPD4J6MMTH3). E gratuit, pachetul e semnat de
Microsoft, iar actualizările vin prin Store.

**Alternativ:** ia installerul sau arhiva portabilă `.zip` din [Releases](../../releases). Nu ai nevoie de drepturi de
administrator.

> [!NOTE]
> Installerul de pe GitHub nu e semnat digital, deci Windows SmartScreen poate afișa „Windows protected your PC”. Verifică dacă
> l-ai descărcat de pe această pagină, apoi alege **More info → Run anyway**. Dacă Smart App Control e pornit în Windows 11,
> poate bloca aplicațiile nesemnate fără această opțiune. Te rog să nu îl oprești doar pentru PatruFoi.

## Construire din surse

Pașii sunt în [README-ul în engleză](README.md#build-from-source).

## Limitări cunoscute

- Interfața e doar în română.
- Fișierele Office complexe pot arăta diferit. Macrocomenzile nu sunt acceptate; linkurile din `.pptx` se pierd la salvare, cu avertisment.
- Unele tabele pivot avansate se salvează ca valori simple.
- Ultima verificare completă pe o mașină curată pe 32 de biți e de la 0.6.2; versiunile noi mai au nevoie de ea.
- Câteva fișiere din cod sunt prea mari și trebuie împărțite, începând cu modulul Tabel.

## Licență

[MIT](LICENSE), Claudiu Banu. Componentele terțe sunt în [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md), iar licențele
dicționarelor în [resources/dictionaries/LICENSES.md](resources/dictionaries/LICENSES.md).

PatruFoi e un proiect independent, fără legătură cu Microsoft. Microsoft, Word, Excel, PowerPoint și Windows sunt mărci
ale grupului de companii Microsoft.
