# Istoric modificări (Changelog)

## [1.0.6] — 2027-01-02

Listele derulante din fișierele făcute în Excel, verificate și în Excel.

- Listele luate de pe altă foaie sau dintr-un nume definit își arată opțiunile. Cele făcute cu o formulă, de exemplu `INDIRECT`, acceptă orice valoare.
- Când o valoare nu e în listă, mesajul rămâne pe ecran. Înainte, textul dispărea fără explicație.
- Listele cu alerta de eroare oprită în Excel acceptă orice text.
- Când adaugi, schimbi sau ștergi o listă, celelalte își păstrează mesajele de ajutor și de eroare și stilul alertei.
- Într-o listă lungă, luată dintr-un interval, sunt acceptate și valorile de după primele 1000.

## [1.0.5] — 2027-01-02

- Tabel: un singur caracter scris într-o celulă ascunsă, urmat de Enter, nu se mai pierde.

## [1.0.4] — 2027-01-02

Corecturi pentru probleme găsite în folosirea de zi cu zi a aplicației, nu de testele automate. Fiecare are acum și un test.

- Tabel: textul scris sau lipit într-o celulă se păstrează când dai clic în altă celulă, pe un antet sau pe altă foaie.
- Tabel: la fel și pentru textul scris sau lipit în bara de formule.

## [1.0.3] — 2027-01-01

- Tabel: liste derulante în celule, cu opțiuni scrise de tine sau luate dintr-un interval. Poți bloca valorile care nu sunt în listă.
- Listele derulante se păstrează la salvarea în `.xlsx`.

## [1.0.2] — 2026-12-24

- Scriitor deschide și salvează fișiere text (`.txt`, până la 2 MB), fără formatare. Codarea și sfârșiturile de rând rămân cele din fișier; un text vechi Windows-1250 trece la UTF-8 doar dacă scrii o literă care nu există acolo, de exemplu „ș” cu virgulă.
- Fișierele `.txt` rămân ale programului tău obișnuit; PatruFoi apare la „Deschide cu”.

## [1.0.1] — 2026-12-24

Aceleași funcții ca în 1.0.0, cu bibliotecile și unealta de construire actualizate și o corectură în Scriitor.

- Scriitor: pe un calculator lent, literele tastate imediat după schimbarea filei și apăsarea unui buton nu se mai pierd.
- `electron-builder` 26 și versiuni reparate pentru bibliotecile semnalate de Dependabot; `npm audit` arată 0 vulnerabilități.
- `image-size`, adusă de biblioteca pentru PowerPoint și nefolosită de PatruFoi, nu mai intră în pachetul instalat.

## [1.0.0] — 2026-12-23

Prima versiune publică. Adună tot ce s-a schimbat după 0.9.2, inclusiv versiunile interne 0.9.3–0.13.2.

### Tabel
- Salvarea unui `.xlsx` schimbă doar ce ai modificat și păstrează restul fișierului. Când fișierul trebuie refăcut, PatruFoi te întreabă întâi.
- Tabele pivot, salvate ca pivot adevărat. Unele, mai avansate, se salvează ca valori.
- Imaginile, formele, formatarea condiționată și stilurile de tabel apar în foaie.
- Fonturi, culori, borduri, „Formatează ca tabel”, text pe mai multe rânduri și înălțimi de rând reglabile.
- Mai multe tipuri de grafice: bare, arie, inel și XY.
- Rânduri și coloane ascunse, respectate și în grafice, la tipărire și în `SUBTOTAL`.
- Rânduri și coloane întregi se selectează din antet; navigare cu `Ctrl` + săgeți.
- Butoane de aliniere sus, la mijloc și jos.
- Meniul de clic dreapta rămâne întreg pe ecranele mici.
- Registrele mari se recalculează și se salvează mai repede.

### Scriitor
- Documentele Word arată mai aproape de original: stiluri, liste, tabele, antet și subsol, casete de text.
- Salvarea unui `.docx` schimbă doar ce ai modificat și păstrează restul fișierului.
- Graficele și comentariile din documente se văd, fără să poată fi modificate.
- Un document semnat digital cere acordul tău înainte de salvare.
- Copia de recuperare se actualizează în timp ce scrii, inclusiv în modul „Sursă .md”.

### Prezentări
- Tabele, grafice, forme, grupuri și conectori, salvate ca obiecte PowerPoint.
- Fundalurile și formatarea din temă apar la deschidere.
- Note pentru vorbitor, care se văd și în timpul prezentării.
- Mărimea reală a slide-ului, de exemplu 4:3, se păstrează.
- Ștergerea unui slide sau a unei casete poate fi anulată.

### PDF
- Fișierele protejate cer parola la deschidere.
- Titlul original al documentului se păstrează la salvare.

### Comun
- Galerie cu 32 de șabloane.
- Avertisment înainte ca o salvare să piardă conținut din fișierul original.
- Salvarea reîncearcă singură când fișierul e blocat pentru scurt timp.
- Salvarea nu mai așteaptă actualizarea listei „Recente”.
- Pe un calculator lent nu se mai pierd litere tastate imediat după un clic pe bara de unelte.
- Folderele folosite ultima dată sunt ținute minte separat pentru documente și imagini.
- Installer în română.

## [0.9.2] — 2026-12-20

### Prezentări
- Imaginile din prezentările salvate cu PowerPoint 2010 sau mai nou apar la deschidere, la locul și la mărimea lor (înainte lipseau aproape toate).
- Casetele de text din aceste prezentări își păstrează poziția, în loc să primească una implicită.

### Comun
- La închidere, PatruFoi termină de salvat mărimea ferestrei și setările înainte să iasă: nu mai rămân fișiere temporare în profil, iar fereastra se redeschide la mărimea lăsată.

## [0.9.1] — 2026-12-20

Reparații după auditul complet al versiunii 0.9.0.

### Tabel
- La sortare, formulele urmează rândurile lor; „850,5” e acceptat ca număr.
- Funcții noi: căutare și text, de exemplu `CONCAT` și `LEN`.
- Un text care începe cu „#” (de exemplu „#1 elev”) nu mai e tratat ca eroare: nu mai apare cu roșu, intră în calcule și în grafice.
- La exportul CSV, celulele care încep cu `=`, `+`, `-` sau `@` rămân text, ca protecție la formule periculoase.

### Scriitor
- „Caută” găsește și fără diacritice: „pesti” găsește „pești”.
- Un titlu scris doar cu majuscule („REFERAT”) propune numele „Referat.docx”.
- `Tab` în liste nu mai scoate cursorul din editor.
- Documentele `.docx` salvate sunt marcate în română, ca Word să verifice ortografia în română.

### PDF
- Un fișier text redenumit `.pdf` sau un PDF copiat doar pe jumătate primește un mesaj clar în română și nu mai intră în „Fișiere recente”.
- Semnătura nu se mai salvează implicit; mesajele de eroare sunt în română.

### Prezentări
- Taste noi în modul Prezintă: `Enter`, `N`/`P`, `Home`/`End`, rotița mouse-ului; `F5` pornește prezentarea.
- Textul din forme apare peste tot; mărimea fontului, liniile și transparența rămân la salvare.
- Prezentările `.pptx` salvate sunt marcate în română.

### Comun
- Dublu-clic pe un fișier `.pptx` deschide PatruFoi.
- Mesaje în română când un fișier lipsește, e blocat sau e stricat.
- Fișierele temporare rămase de la o închidere bruscă se șterg singure la pornire.
- În „Fișiere recente”, căile nu mai arată numele contului de Windows și prefixul `\\?\`; calea completă apare la trecerea cu mouse-ul.

## [0.9.0] — 2026-12-19

### Tabel
- Grafice cu mai multe serii (de exemplu „Previzionat vs Real”), cu legendă; se mută și se redimensionează în foaie și se păstrează în `.xlsx` (dimensiunea rămâne la redeschidere).
- Lățimile coloanelor se salvează și se citesc din `.xlsx`; coloanele folosite primesc lățime, deci valorile nu mai apar ca `########` în Excel. Dublu-clic pe marginea coloanei o potrivește automat; „Lățime coloană…” și „Potrivește lățimea coloanelor” în meniul „Rânduri și coloane”.
- `.xlsx` păstrează și rezultatul formulelor (previzualizările nu mai arată zerouri). Buton „Exportă CSV” cu confirmare: CSV conține valorile, nu formulele, iar documentul rămâne `.xlsx`.
- `Ctrl+D` și `Ctrl+R` umplu în jos și la dreapta; lipirea unui rând într-o selecție mai mare se repetă; `Tab…Enter` revine în coloana de start; erorile de formulă (`#CIRC!`, `#REF!` etc.) au explicații.

### Scriitor
- Imaginea nouă intră pe rând propriu, plafonată la 55% din înălțimea paginii; „Centrat” o centrează, iar cadrul și mânerul stau pe imagine. Butoanele „Wrap stânga/dreapta” au fost scoase (nu funcționau).
- Șabloane fără text provizoriu: un câmp gol dispare cu tot cu etichetă; fiecare șablon are doar câmpurile lui.
- Paletă de culori cu „Culori recente”; `Esc` închide fără să aplice; stiluri noi: Titlu 4, Subtitlu, Citat, Cod (păstrate în `.docx`).
- Numele implicit la salvare vine din primul Titlu 1 (la Tabel și Prezentări, din titlu); PDF-ul exportat are titlul documentului, iar „Combină” păstrează titlul; exporturile apar în „Fișiere recente”.

### PDF
- „Adaugă pagină goală” (după pagina curentă sau la final); adnotările se selectează, se mută și se șterg în modul Selectare; Anulează/Refă în bara PDF.
- Semnătura se plasează mai mică; zoom limitat la 125% la deschidere, pași de 10%, `Ctrl` + rotiță; bara de unelte nu mai sare între unelte.

### Prezentări
- Formatarea din casete se păstrează la înlocuirea textului; aranjamentul „Titlu + imagine” are slot de imagine; formele se editează (text la dublu-clic, culoare, contur).
- Tranziții noi „Ștergere” și „Acoperire”, cu durată 0,3 / 0,7 / 1,5 s scrisă exact în `.pptx`.

### Comun
- Dialogurile de fișiere pornesc din ultimul folder folosit; ecranul de start e mai lat pe ecrane mari; fereastra pornește maximizată la prima rulare.

## [0.8.0] — 2026-12-19

### Scriitor
- Tabelele lungi se rup corect la sfârșit de pagină; sfârșiturile de pagină se păstrează la deschiderea și salvarea `.docx` și la lipire (în celulele de tabel nu se lipesc).
- Lipirea din alte aplicații (Ctrl+V) merge sigur în Scriitor și în Tabel.
- Markdown mai fidel: text tăiat, bare verticale în celule, alinierea coloanelor, liste de sarcini, note de subsol (și pe mai multe rânduri), indentarea listelor, citate fără spații în plus. Un fișier `.md` nemodificat nu mai e rescris la salvare.
- Mod „Markdown curat” în meniu, la scurtături și la lipire.

### PDF
- Cardul PDF din Home deschide un ecran de start cu „Deschide un PDF” și „Creează PDF din poze”, în loc să ceară imediat un fișier.
- Rotirea rapidă urmată de Anulează nu mai poate închide modulul PDF.

### Prezentări
- Tranziții între slide-uri, păstrate și la exportul și importul `.pptx`.
- Textele implicite din casete sunt doar indicații: nu se exportă și nu se lipesc de textul tău; casetele goale nu apar la prezentare și la export.
- Listele cu buline și numerotate se văd din nou corect; o casetă golită își păstrează forma; bulina unei liste goale e gri.

### Tabel
- Inserare și ștergere de rânduri și coloane; o formulă care pierde celula arată `#REF!`.
- Formule între foi (de exemplu `Foaie2!A1`), actualizate la redenumirea sau ștergerea foii și păstrate în `.xlsx`; lanțurile lungi de foi se calculează corect.

### Comun
- Fereastra „Despre” nu mai arată Prezentări și Tabel ca „în curând”.
- Aplicația citește și scrie doar fișierele alese de tine (dialog, Explorer, fișiere recente); căile de rețea și `..` din imaginile Markdown sunt blocate.
- Mai rezistentă la fișiere blocate temporar, la salvarea automată, la stick-uri protejate la scriere și la căderea ferestrei; în varianta portabilă, fișierele de lucru PDF stau lângă aplicație.
- Lista completă a licențelor terților (`THIRD_PARTY_NOTICES.md`) e inclusă în pachet.
- Electron 43.8.13.

## [0.7.0] — 2026-11-28

- **0.7 Prezentări**: controale de dimensiune font (`14–72 px`) și culoare text în bara de formatare, 4 forme geometrice (`rect`, `circle`, `arrow`, `line`) randate în editor/miniaturi/tipărire/prezentare și exportate în `.pptx`, plus ștergere (`Delete`/`Backspace`) și mutare fină (`Arrow` / `Shift+Arrow`) pentru casetele selectate.
- **0.7 Tabel**: completare automată prin tragere (drag-to-fill handle cu `shiftFormulaReferences` și serii numerice), grafice offline SVG (`Coloane`, `Linii`, `Plăcintă`) din selecție, operatorul `&` și funcțiile școlare `COUNTIF`, `SUMIF`, `AVERAGEIF`, `AND`, `OR`, `IFERROR`, `TODAY`, `INT`, `MOD`, `SQRT`, `POWER`.
- **0.7 Comun**: ghid rapid de 60 de secunde la prima pornire (4 carduri „Asta e PatruFoi…”) cu `tutorialSeen` salvat local și buton „Trimite profesorului” (export PDF + deschidere directă în folder) în Scriitor, Prezentări și Tabel.

## [0.6.2] — 2026-11-28 („Se deschide cum a fost trimis”)

- **R8 (Scriitor — import `.docx` fidel)**: adăugat `src/main/docx-style-restore.ts` (a doua trecere peste `word/document.xml` și `word/styles.xml`) care păstrează alinierea (`w:jc`), `w:pStyle`, mărimea fontului (`w:sz`), culoarea textului (`w:color`) și evidențierea (`w:highlight` / `w:shd`) (+ test de simetrie `57`).
- **R9 (Tabel — date, celule unite, stiluri `styles.xml`, zerouri și zecimale `ro-RO`)**: `xlsx_read` / `xlsx_write` păstrează datele calendaristice (`dd.mm.yyyy`), celulele unite (`merges`), stilurile din `styles.xml` (aldin, aliniere, fundal, format număr), zerourile de la început (`"0722…"`), erorile Excel (`#DIV/0!` etc.) și afișarea zecimalelor cu virgulă (`Intl.NumberFormat('ro-RO')`) (+ test smoke `58`).
- **R6 + R11 (Prezentări — moștenire `.pptx` și fidelitate la salvare)**: `importPptxToDeck` urmărește relațiile `slide → slideLayout → slideMaster` pentru pozițiile placeholderelor (cu fallback pe rol + avertisment) și aplică scalare uniformă cu bandă pentru 4:3; `exportSlidesToPptx` salvează `themeId` în `docProps/custom.xml`, marchează titlurile cu `<p:ph type="title"/>`, convertește corect `px → pt` (`px × 72 / 128`) și parsează inline run-urile (`<br>`, `<strong>`, `<em>`, `<u>`, `<ol>`) (+ test smoke `59`).
- **R10 + R13 + R12 (Tabel — CSV Excel RO, funcții Excel și referințe la Copy/Paste)**: `csv-io.ts` păstrează delimitatorul (`;` implicit), scrie zecimalele cu virgulă la `;`, convertește `"3,5"` la import și decodează Windows-1250 când UTF-8 e invalid; `ROUND` rotunjește simetric departe de zero cu compensare float, comparațiile sunt case-insensitive și tratează celula goală `=0` ca `TRUE`; Copy/Paste ajustează referințele relative păstrând `$A$1` (+ teste smoke `60–61`).

## [0.6.1] — 2026-11-28 („Nu pierde nimic”)

- **R14 (Motor Rust cu CRT static)**: adăugat `native/patrufoi-core/.cargo/config.toml` (`+crt-static`) astfel încât `patrufoi-core.exe` (`x64` și `ia32`) să nu mai depindă de `VCRUNTIME140.dll` pe Windows 10 curat; `scripts/build-native.mjs` și `scripts/check-arch.mjs` eșuează build-ul dacă detectează `VCRUNTIME140.dll` în binar.
- **M2 + R1 + R4 (Ciclu de viață unitar, salvare sincronă în Tabel, auto-save și `onSaveBeforeClose` în Prezentări și Tabel)**: extras hook-ul comun `useDocumentLifecycle` (`dirty`, titlu, leave-guard, `onSaveBeforeClose`, auto-save cu `kind` + `data`), `applyPendingEdit()` sincron la `Ctrl+S`/închidere în Tabel, și recuperare pe Home pentru toate cele 3 module editabile (+ teste smoke 51–53).
- **R5 (Prezentări — protecție la suprascriere `.pptx` importat)**: primul `Ctrl+S` după un import cu avertismente cere „Salvează o copie… / Suprascrie / Anulează” (implicit copie).
- **R2 + R3 (Tabel — formule OOXML și `IF` lazy)**: re-serializare formule din tokeni cu `,` și `.` înainte de scrierea `.xlsx` + verificare în Rust pentru `;` neîncadrat în ghilimele; evaluare lazy a ramurilor în `IF` (ex. `=IF(C5=0;0;B2/C5)` nu mai întoarce `#DIV/0!`) (+ teste smoke 54–55).
- **R17 + R18 (Backend și Rust — scrieri atomice și timeout)**: unificate scrierile atomice în `src/main/fs-safe.ts` (`writeFileAtomic` / `copyFileAtomic`) și `save_pdf_atomic` în `pdf_ops.rs`; adăugat timeout `120_000` ms în `rust-core.ts` și transmitere prin `--json` pentru `pdf from-images`.
- **R7 (Prezentări — control memorie imagini)**: redimensionare automată max 1920 px / JPEG 85% la inserare și import `.pptx`, istoric Undo/Redo bazat pe referințe `pf-img://` în `Map` (fără copii base64 duplicate) și montare on-demand a deck-ului de tipărire doar la export PDF.
- **M4 (Teste fișiere pe disc)**: completate testele `51`, `53`, `54` (`.xlsx`) și `56` (`.csv`, `.pptx`) cu verificare directă pe fișierul salvat via `JSZip` / `fs.readFileSync`.

## [0.6.0] — 2026-11-27 („PatruFoi Tabel”)

- **X0 (Spike UniverJS — respins)**: măsurat `@univerjs/presets` pe `2 000 × 20` celule cu `SUM` (`+287,2 MB` peste Home, `3 216 ms`, `6 657 kB` JS); conform auditului, s-a ales grila virtualizată proprie + Rust.
- **S6-1 (Motor I/O `.xlsx` și `.csv`)**: adăugate `calamine 0.38` (citire `.xlsx` cu valori și formule) și `rust_xlsxwriter 0.104` (scriere atomică `.xlsx` cu stiluri, lățimi coloane și formule) în `patrufoi-core` (`xlsx_ops.rs`, +2 teste `cargo test`), plus `csv-io.ts` (auto-detecție `,`/`;`/`\t` și BOM UTF-8).
- **S6-2 (Motor de formule minimal 100% offline)**: `sheets-engine.ts` cu `SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `IF`, `ROUND`, `ABS`, operații aritmetice/comparații, referințe `A1` și intervale `A1:B10`, detecție cicluri `#CIRC!` și formatare numerică.
- **S6-3 (PatruFoi Tabel — grilă virtualizată `SheetsWorkspace`)**: încărcare leneșă (`24,27 kB` JS), doar rândurile vizibile în DOM, bară de formule (`fx`), navigare săgeți/`Tab`/`Enter`/`F2`, redimensionare coloane, formatare celulă (Aldin, Aliniere, Fundal, General/Număr/Procent/Monedă), foi multiple, Undo/Redo, protecție modificări nesalvate și asocieri `.xlsx`/`.csv`.

## [0.5.0] — 2026-11-27 („Prezentări și proiectul complet”)

- **K2 (extindere EN offline)**: incluse local și dicționarele oficiale engleză `en-US-10-2.bdic` și `en-GB-10-2.bdic` (SCOWL, licență permisivă MIT-like/BSD, ~452 KB fiecare) — toate cele 4 limbi (RO, EN-US, EN-UK, FR) funcționează acum 100% offline, fără dependență de pachetele Windows.
- **P-01 (Scriitor — paginare ultima pagină)**: adăugat filler pe ultima pagină (`pf-last-page-filler`) în `PaginationExtension` și limitat `maxWidth` la lățimea utilă a paginii în `ResizableImageExtension`, astfel încât redimensionarea unei imagini să nu mai micșoreze/lățească pagina.
- **P-02 (Import `.docx` — stiluri comune Word)**: extins `styleMap` din `docx-io.ts` pentru stilurile uzuale din Word (`Main Title`, `No Spacing`, `Body Text` / `BodyText1`, `List Paragraph`, `toc 1–4`, `Heading 4–6`, `Caption`, stiluri de caracter `Strong`/`Emphasis`/`Hyperlink`/`* Char`) și traduse în română eventualele avertismente rămase.
- **P-03 (Tooltip-uri rapide pe ribbon și barele de unelte)**: adăugată componenta `InstantTooltipHost` (~120 ms la mouse over, poziționare automată, fără dublare cu tooltip-ul lent al sistemului) pe ribbon-ul Scriitor, bara PDF și antetul Home, plus traduse/completate toate denumirile în română (`Anulează`, `Refă`, `Aldin`, `Cursiv`, `Stil paragraf`).
- **F16 (PDF Fill & Sign — Semnătură)**: adăugat butonul **Semnătură** în bara PatruFoi PDF și dialogul `PdfSignatureModal` cu 3 file (**Semnăturile mele**, **Desenează** cu 3 culori de cerneală și decupare automată a marginilor, **Importă imagine** PNG/JPG/WebP cu opțiune de eliminare a fundalului alb); semnăturile se salvează local în `patrufoi-signatures.json` pentru reutilizare și se plasează pe pagina curentă ca ștampilă PDF mutabilă și redimensionabilă (salvată direct în fișierul `.pdf` la Salvare).
- **P-04 (PDF — butoane directe de rotire pe bară)**: adăugate butoane cu iconiță **Rotește pagina la stânga (−90°)** și **Rotește pagina la dreapta (+90°)** direct pe bara principală din PatruFoi PDF (lângă afișarea pe 2 pagini), păstrând și opțiunile complete (inclusiv „Rotește toate”) în meniul **Pagini ▾**.
- **P-05 (PDF → Scriitor cu tabele)**: „Text în Scriitor” reconstruiește acum structura paginii din pozițiile textului (pdf.js `getTextContent`, 100% local, fără AI) — modulul nou `pdf-text-layout.ts` grupează textul pe rânduri, detectează blocurile cu coloane aliniate și le transformă în **tabele editabile** (cu celule pe mai multe rânduri unite și rânduri-titlu pe toată lățimea), iar titlurile cu font mare devin subtitluri; extragerea text simplă din motorul Rust rămâne ca rezervă.
- **P-06 (Scriitor — click în zona goală a paginii)**: corectată o regresie din P-01 — click pe spațiul gol de sub text (filler-ul ultimei pagini) sau pe benzile antet/subsol dintre pagini mută acum cursorul la cea mai apropiată poziție de text, ca în Word, iar tastarea funcționează imediat.
- **P-07 (Installer NSIS cu alegerea căii)**: dezactivat `oneClick` și activat `allowToChangeInstallationDirectory` în `package.json` (`perMachine: false` păstrat pentru instalare fără drepturi de administrator) + `build/installer.nsh`, astfel încât kitul de instalare să afișeze întotdeauna ecranul cu calea propusă (`%LOCALAPPDATA%\Programs\PatruFoi`) și alegerea altui folder, chiar și peste o instalare existentă.
- **I8 (Încărcare leneșă și registrul de module)**: adăugat registrul comun `src/shared/modules-registry.ts` (folosit atât de `detectKindFromPath` și filtrele `file:open-dialog` din `ipc.ts`, cât și de `src/renderer/modules/registry.ts`), iar `WordEditor` și `PdfWorkspace` se încarcă prin `React.lazy` + `Suspense` („Se deschide…”); `index-*.js` a scăzut la **277,3 KB** (de la 1,33 MB), cu chunk-uri separate pentru Scriitor și PDF.
- **P-08 (Scriitor — închidere casetă dicționar + majuscule diacritice pe ribbon)**: caseta „Dicționare active” din bara de jos se închide acum la click în afara ei sau cu `Escape`; pe bara de diacritice din ribbon a fost adăugat butonul **Aa** (comută între `ă â î ș ț` și `Ă Â Î Ș Ț`, sincronizat și cu `CapsLock`/`Shift`), iar **click dreapta** pe orice literă de pe bară inserează direct majuscula.
- **I7 (Scriitor — paginarea blocurilor mai înalte decât pagina)**: `computeBreaks` din `PaginationExtension.ts` numără toate paginile peste care se întinde un bloc înalt (de ex. un tabel cu 80 de rânduri), afișează pe ecran eticheta discretă `.pf-oversized-notice` („continuă pe pagina următoare la tipărire”, ascunsă la tipărire), iar CSS-ul `@media print` adaugă `thead { display: table-header-group }` pe lângă `table { break-inside: auto }` și `tr { break-inside: avoid }`.
- **F1 (Scriitor — Cuprins automat din H1–H3)**: adăugat nodul atom `tableOfContents` (`TableOfContentsExtension.tsx`) și butonul **Cuprins** în fila Inserare; listează titlurile `H1–H3` cu numărul de pagină calculat de `PaginationExtension`, are buton **Actualizează** și click pentru navigare la titlu, iar la export `.docx` scrie câmpul `TableOfContents` (`TOC \o "1-3"`) cu intrările curente memorate.
- **F2 (Home — Șabloane școlare și personale)**: adăugate 5 șabloane JSON ProseMirror în `src/renderer/templates/` (**Referat**, **Proiect**, **Fișă de lucru**, **Scrisoare**, **CV simplu**), cardul **„Din șablon”** pe Home și dialogul `TemplateModal` cu formular rapid pentru completarea câmpurilor (școală, materie, titlu, nume, clasă, profesor) înainte de deschiderea în Scriitor.
- **F6 (Scriitor — Legendă la imagine)**: buton **Legendă** în bara imaginii selectate (`ResizableImageExtension.tsx`) care numerotează automat (`Figura 1. `, `Figura 2. `) într-un `<figure>` / `<figcaption>` editabil inline, iar la exportul `.docx` scrie sub imagine un paragraf cu stilul oficial `Caption`.
- **F13 (Home + PDF — Poze → PDF)**: card **„Creează PDF din poze”** pe Home + dialogul `ImagesToPdfModal` (alegere poze JPG/PNG, reordonare ↑ / ↓, format A4 sau dimensiunea pozei) și comanda nativă Rust `patrufoi-core pdf from-images` (crate-ul `image` + `lopdf`, rotire automată după EXIF, redimensionare max 1600 px, compresie JPEG 80%).
- **I2 (Treapta 1 — import `.docx` cu setări de pagină, antet și subsol)**: mutat `jszip` în `dependencies`, iar `importDocxToHtml` citește acum `w:pgSz`, `w:pgMar`, `w:titlePg`, `header*.xml` și `footer*.xml` (`PAGE` / `NUMPAGES`, aliniere, text) și le aplică automat în Scriitor.
- **Q1–Q5 (Calitate și zero rețea)**: adăugat testul **Q1** cu `--log-net-log` (verifică 0 cereri HTTP(S) externe la deschiderea `.docx` și `.pdf` + tastare 5 s), legat `npm run test:native` (`cargo test`) în `npm run test:smoke` (**Q4**), și adăugat testul **Q5** pentru `tests/fixtures/real/` (protejat prin `.gitignore`).
- **S5-1 (Prezentări — planșă și casete)**: activat modulul **PatruFoi Prezentări** în `registry.ts` (încărcare leneșă `React.lazy`), panou stânga cu miniaturi și `+ Slide`, planșă DOM `1280 × 720` scalată automat cu `transform: scale()`, casete de text TipTap (ortografie, diacritice, formatare) și casete imagine mutabile/redimensionabile.
- **S5-2 + S5-3 (Prezentări — teme, layout-uri, rearanjare și duplicare)**: adăugate selectorul de 6 teme, selectorul de 5 layout-uri (`Titlu`, `Titlu + text`, `Titlu + imagine`, `Două coloane`, `Doar imagine`), rearanjare prin drag-and-drop și săgeți ↑ / ↓, plus buton „Duplică slide”.
- **S5-4 + S5-5 (Prezentări — mod prezentare și export PDF)**: buton **Prezintă** (ecran complet `setFullScreen`, navigare cu săgeți/`Space`/click/`Esc`) și **Exportă PDF** (`1280 × 720`, 1 slide pe pagină prin `printToPDF`).
- **S5-6 + S5-7 (Prezentări — export și import `.pptx`)**: export `.pptx` atomic cu `pptxgenjs` (MIT, 100% offline: teme, casete de text cu formatare și aliniere, liste cu puncte, imagini) și import `.pptx` cu `JSZip` din `ppt/slides/slideN.xml` (poziții EMU → px, texte, imagini, avertisment pentru elemente complexe).
- **Diacritice extinse (`5ddf12b`)**: butonul **`Aa`** din bara de diacritice transformă selecția în majuscule/minuscule (păstrând formatarea), iar bara de diacritice (`ă â î ș ț`, `Aa`, „Repară diacriticele” și `Alt+A/Q/I/S/T`) este disponibilă și în **PatruFoi Prezentări**.

## [0.3.0] — 2026-11-25 („Gata pentru teme”)

- **I4**: corectări în motorul nativ Rust (`native/patrufoi-core/src/pdf_ops.rs`): materializarea atributelor moștenite (`Resources`, `MediaBox`, `CropBox`, `Rotate`) înainte de reparentare și rotire, ordine deterministă a paginilor la `merge` (`Vec`), îmbinarea câmpurilor `/AcroForm /Fields` cu `NeedAppearances true`, compresie `doc.compress()` la salvare, 4 teste unitare `cargo test` și script `npm run test:native`.
- **I9**: dialog React „Combină PDF-uri” (`PdfMergeDialog`) cu lista fișierelor (cel curent primul), reordonare ↑ / ↓, ștergere ✕ și „Adaugă PDF…”, înlocuind `pdf:merge-dialog` cu `pdf:pick-files` și `pdf:merge`; întreabă de modificările nesalvate din documentul curent înainte de combinare.
- **D2+D8**: ecran Home cu numele și iconițele PatruFoi (`modul-*.svg` 40 px light/dark) în rândul „Creează” (**Scriitor · Prezentări · Tabel**), rând separat „Deschide sau transformă” („Deschide fișier” + „Deschide PDF”), etichete „În curând” și toast prietenos pentru modulele viitoare (fără jargon tehnic), și fișiere recente cu iconiță 20 px și cale trunchiată la mijloc.
- **D6**: curățată microcopia din toate modulele și dialogurile native (eliminat „Rust”, „patrufoi-core”, „Markdown”, „Light / Dark”, „faza următoare” și filtrele în engleză; puncte de suspensie tipografice `…` peste tot).
- **D3**: rafinări în PatruFoi Scriitor — iconița `modul-scriitor` (20 px, `title="PatruFoi Scriitor"`) în bara de titlu, separare clară între grupurile din fila Acasă, meniu **Simbol ▾** (15 simboluri matematice și tipografice) și comutator cu bifă „Numere de pagină” în fila Inserare, etichetă „Tipărește” vizibilă la ≥ 1280 px și stare curată în bara de jos („Salvat la HH:MM” / „Nesalvat”, fără „Pregătit”).
- **D4**: reorganizare PatruFoi PDF — bară de sus grupată cu meniurile **Pagini ▾** (Rotește la dreapta, Combină PDF-uri…) și **Exportă ▾** (Exportă text (.md)), eliminate butoanele „Combină” și „Text/MD” din bara principală, bară de jos curată („Pagina X din Y · mărime KB/MB”, fără „Gata” sau detalii tehnice), filă activă discretă în panoul lateral (`bg-accent/12 text-accent`).
- **F3**: bară de diacritice românești (`ă â î ș ț`, cu `Shift` pentru majuscule `Ă Â Î Ș Ț`) în fila Acasă din PatruFoi Scriitor + scurtături `Alt+A`, `Alt+Q` (`â`), `Alt+I`, `Alt+S`, `Alt+T` (și `Alt+Shift+...` pentru majuscule, fără interferență cu `AltGr`).
- **F4**: corectare automată a diacriticelor cu sedilă (`Ş/ş/Ţ/ţ` → `Ș/ș/Ț/ț` cu virgulă) la import `.docx` și la lipire (`transformPastedText` / `transformPastedHTML`), plus buton **„Repară diacriticele”** în fila Acasă pentru tot documentul (inclusiv antet și subsol, într-un singur pas Undo).
- **F5**: buton **Tabel ▾** cu grilă interactivă `1×1 … 8×10` în fila Inserare din PatruFoi Scriitor (înlocuiește „Tabel 3×3” fix).
- **F11**: toast cu butonul **„Arată în folder”** după Salvare, Salvează ca și Export PDF în PatruFoi Scriitor (deschide Explorer pe fișier prin `shell.showItemInFolder`, 100% local).
- **F12**: tipărire PDF în PatruFoi PDF — buton **Tipărește** în bara de sus + scurtătură `Ctrl+P`, păstrând adnotările și formularele completate (`saveDocument()`), prin fereastră ascunsă izolată offline (`pdf:print`), distrusă automat după tipărire.
- **F14**: extragere / împărțire pagini în PatruFoi PDF — selecție multiplă `Ctrl`/`Shift` pe miniaturi, bară de selecție cu buton „Extrage” și acțiunea **„Extrage paginile selectate…”** în meniul `Pagini ▾` (`pdf:extract-pages`, reutilizează `reorder` pe o copie fără a modifica documentul curent).
- **F15**: rotire stânga (`−90°`), rotire selecție multiplă și **„Rotește toate”** în PatruFoi PDF — `patrufoi-core pdf rotate` acceptă o pagină, listă `p1,p2,…` sau `all` cu `±90°` (+ test unitar Rust și opțiuni în meniul `Pagini ▾`).
- **F18**: acțiunea **„Text în Scriitor”** în meniul `Exportă ▾` din PatruFoi PDF (`pdf:extract-text` + reparare sedile) deschide textul extras pe pagini direct într-un document nou din PatruFoi Scriitor; exportul `.md` rămâne în același meniu.
- **F19**: fereastră modală **Setări** (buton rotiță pe Home): temă Deschis/Întunecat, **mărimea interfeței (`100 / 115 / 130%`)** prin `webContents.setZoomFactor` salvată în `patrufoi-store.json` și restaurată la pornire, salvare automată locală și limbi de corectare ortografică.
- **F20**: ghid **Ajutor rapid (offline)** cu 10 întrebări frecvente și tabelul scurtăturilor de tastatură, accesibil din butonul `?` din Home, din ribbon-ul Scriitor, din bara PDF și cu tasta **`F1`**.
- **F21+F22**: fereastră **Despre PatruFoi** (buton `i` pe Home) cu versiunea citită din `app.getVersion()`, cele 4 module, descriere pentru elevi și adulți („fără internet, fără cont, fără AI”), lista licențelor terților și secțiunea „Versiune nouă?” fără rețea cu copiere link `github.com/cbchinaski/patrufoi`.

## [0.2.0] — prima versiune PatruFoi

- Prima versiune a identității **PatruFoi** (module: PatruFoi Scriitor, PatruFoi PDF, PatruFoi Prezentări, PatruFoi Tabel) și identitatea vizuală.
- Corectări critice inițiale (P0-1, P0-2, P0-3): pornire modul PDF, paginare imediată la deschiderea `.docx`, sesiune PDF izolată cu Undo și salvare explicită.
- **I1**: eliminată cursa la pornire (`did-finish-load` vs React) prin `app:take-pending-file`, astfel încât fișierele deschise din Explorer să nu se mai piardă.
- **I3**: salvare `.docx` atomică (`.patrufoi.tmp` + `rename`) și mesaj clar când fișierul e blocat sau doar-citire (`EBUSY`/`EPERM`).
- **K1**: antet, subsol și numere de pagină (inclusiv „Ascunde pe pag. 1”) în exportul PDF și la tipărire prin casete CSS `@page`, cu margini unificate (fără dublare).
- **K2**: dicționare locale RO și FR incluse în `resources/dictionaries/` (cu `LICENSES.md` verificat) și blocare completă a traficului de rețea (verificată prin `--log-net-log`).
- **I5**: corectura ortografică pornește implicit doar pe română (`['ro']`), cu migrare automată din vechea listă de 4 limbi.
- **I6**: eliminat meniul implicit și blocate `Ctrl+R`/`F5`/`Ctrl+Shift+I` în aplicația împachetată; titlul ferestrei reflectă documentul și starea nesalvată.
- **M**: întărită verificarea căii `app://`, zoom implicit „Potrivește lățimea” în PDF, buton de ștergere miniatură doar la hover/selecție, iconițe de modul în lista de recente și text actualizat pe Home.
- **K3**: pachete Windows `x64` și `ia32` (`nsis` fără drepturi de administrator + `zip` portabil cu `portable.txt` → folder `date/`), motor Rust compilat pe ambele arhitecturi și verificat PE (`scripts/build-native.mjs`, `scripts/check-arch.mjs`), asocieri `.docx` și `.pdf` cu iconițe de modul.
