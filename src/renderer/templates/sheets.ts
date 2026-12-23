/** Șabloanele de Tabel. Datele sunt de exemplu; lunile și anii se iau din data creării. */
import type { SheetWorkbook } from '@shared/types';
import { capitalize, excelSerial, MONTHS, monthYear } from './dates';
import { PALETTES, SheetBuilder, toWorkbook, type ColumnKind } from './sheet-kit';

export interface SheetTemplate {
  id: string;
  category: 'Buget' | 'Tabele' | 'Grafice';
  title: string;
  description: string;
  fileName: (now: Date) => string;
  build: (now: Date) => SheetWorkbook;
}

const file = (name: string) => `${name}.xlsx`;

/** Rândurile de la `first` în jos, câte unul pentru fiecare element. */
function fill<T>(items: T[], first: number, write: (item: T, row: number, index: number) => void): number {
  items.forEach((item, i) => write(item, first + i, i));
  return first + items.length - 1;
}

function familyBudget(now: Date): SheetWorkbook {
  const s = new SheetBuilder('Buget lunar', PALETTES.blue, [220, 130, 130, 130, 30]);
  s.title(`Bugetul familiei – ${monthYear(now)}`, 'Scrie sumele planificate și cele realizate; totalurile și diferențele se calculează singure.', 'D');
  const kinds: ColumnKind[] = ['text', 'lei', 'lei', 'lei'];

  s.header(4, 'A', ['Venituri', 'Planificat', 'Realizat', 'Diferență']);
  const incomes: [string, number, number][] = [
    ['Salariu 1', 6500, 6500],
    ['Salariu 2', 5200, 5350],
    ['Alocații și ajutoare', 600, 600],
    ['Alte venituri', 400, 250],
  ];
  const lastIn = fill(incomes, 5, ([name, plan, real], r) => s.row(r, 'A', kinds, [name, plan, real, `=C${r}-B${r}`]));
  const totalIn = lastIn + 1;
  s.total(totalIn, 'A', kinds, ['Total venituri', `=SUM(B5:B${lastIn})`, `=SUM(C5:C${lastIn})`, `=C${totalIn}-B${totalIn}`]);

  const head = totalIn + 2;
  s.header(head, 'A', ['Cheltuieli', 'Planificat', 'Realizat', 'Economie']);
  const expenses: [string, number, number][] = [
    ['Chirie sau rată', 2800, 2800],
    ['Utilități', 900, 1040],
    ['Mâncare', 2600, 2480],
    ['Transport', 700, 640],
    ['Sănătate', 300, 180],
    ['Educație', 500, 500],
    ['Timp liber', 800, 930],
    ['Economii', 1500, 1500],
  ];
  const first = head + 1;
  const last = fill(expenses, first, ([name, plan, real], r) => s.row(r, 'A', kinds, [name, plan, real, `=B${r}-C${r}`]));
  const total = last + 1;
  s.total(total, 'A', kinds, ['Total cheltuieli', `=SUM(B${first}:B${last})`, `=SUM(C${first}:C${last})`, `=B${total}-C${total}`]);

  s.total(total + 2, 'A', kinds, ['Sold (venituri − cheltuieli)', `=B${totalIn}-B${total}`, `=C${totalIn}-C${total}`, `=C${total + 2}-B${total + 2}`]);

  s.chart({
    kind: 'bar',
    title: 'Cheltuieli: planificat și realizat',
    at: 'F4',
    size: [560, 380],
    categories: `A${first}:A${last}`,
    series: [
      [`B${head}`, `B${first}:B${last}`],
      [`C${head}`, `C${first}:C${last}`],
    ],
    legend: 'bottom',
    showValues: false,
  });
  return toWorkbook(file(`Buget familie ${monthYear(now)}`), s);
}

function categoryBudget(now: Date): SheetWorkbook {
  const s = new SheetBuilder('Pe categorii', PALETTES.green, [180, 130, 130, 130, 90, 110, 30]);
  s.title(`Cheltuieli pe categorii – ${monthYear(now)}`, 'Pune o limită pentru fiecare categorie și trece cât ai cheltuit.', 'F');
  const kinds: ColumnKind[] = ['text', 'lei', 'lei', 'lei', 'pct', 'center'];
  s.header(4, 'A', ['Categorie', 'Limită', 'Cheltuit', 'Rămas', 'Folosit', 'Stare']);
  const rows: [string, number, number][] = [
    ['Mâncare', 2500, 2310],
    ['Locuință', 3200, 3200],
    ['Transport', 700, 815],
    ['Sănătate', 400, 220],
    ['Îmbrăcăminte', 500, 360],
    ['Timp liber', 700, 640],
    ['Cadouri', 300, 390],
  ];
  const last = fill(rows, 5, ([name, limit, spent], r) =>
    s.row(r, 'A', kinds, [name, limit, spent, `=B${r}-C${r}`, `=IF(B${r}=0,0,C${r}/B${r})`, `=IF(D${r}<0,"Depășit","În limită")`]),
  );
  const total = last + 1;
  s.total(total, 'A', kinds, ['Total', `=SUM(B5:B${last})`, `=SUM(C5:C${last})`, `=B${total}-C${total}`, `=IF(B${total}=0,0,C${total}/B${total})`, `=IF(D${total}<0,"Depășit","În limită")`]);
  s.pair(total + 2, 'A', 'B', 'Categorii depășite', `=COUNTIF(F5:F${last},"Depășit")`, 'int');
  s.chart({
    kind: 'doughnut',
    title: 'Unde se duc banii',
    at: 'H4',
    size: [460, 320],
    categories: `A5:A${last}`,
    series: [['C4', `C5:C${last}`]],
  });
  return toWorkbook(file(`Cheltuieli pe categorii ${monthYear(now)}`), s);
}

function projectBudget(now: Date): SheetWorkbook {
  const s = new SheetBuilder('Buget proiect', PALETTES.slate, [50, 240, 130, 90, 120, 130, 30]);
  s.title(`Buget de proiect – ${now.getFullYear()}`, 'Cantitate × preț unitar = total. Rezerva se calculează din procentul de mai jos.', 'F');
  const kinds: ColumnKind[] = ['int', 'text', 'text', 'int', 'lei', 'lei'];
  s.header(4, 'A', ['Nr.', 'Resursă sau activitate', 'Categorie', 'Cantitate', 'Preț unitar', 'Total']);
  const rows: [string, string, number, number][] = [
    ['Analiză și planificare', 'Servicii', 3, 800],
    ['Proiectare', 'Servicii', 5, 750],
    ['Echipamente', 'Materiale', 4, 1250],
    ['Licențe de programe', 'Materiale', 6, 220],
    ['Instruire', 'Alte costuri', 2, 900],
    ['Transport', 'Alte costuri', 8, 120],
    ['Promovare', 'Alte costuri', 1, 1500],
  ];
  const last = fill(rows, 5, ([name, cat, qty, price], r, i) =>
    s.row(r, 'A', kinds, [i + 1, name, cat, qty, price, `=D${r}*E${r}`]),
  );
  const sub = last + 1;
  const sumKinds: ColumnKind[] = ['text', 'lei'];
  s.total(sub, 'E', sumKinds, ['Subtotal', `=SUM(F5:F${last})`]);
  s.pair(sub + 1, 'B', 'C', 'Rezervă pentru neprevăzute', 0.1, 'pct');
  s.total(sub + 1, 'E', sumKinds, ['Rezervă', `=F${sub}*C${sub + 1}`]);
  s.total(sub + 2, 'E', sumKinds, ['Total', `=F${sub}+F${sub + 1}`]);

  const head = sub + 4;
  s.header(head, 'B', ['Categorie', 'Total']);
  const end = fill(['Servicii', 'Materiale', 'Alte costuri'], head + 1, (cat, r) =>
    s.row(r, 'B', ['text', 'lei'], [cat, `=SUMIF(C5:C${last},"${cat}",F5:F${last})`]),
  );
  s.chart({
    kind: 'bar',
    title: 'Costuri pe categorii',
    at: 'H4',
    size: [440, 300],
    categories: `B${head + 1}:B${end}`,
    series: [[`C${head}`, `C${head + 1}:C${end}`]],
    legend: 'none',
  });
  return toWorkbook(file(`Buget proiect ${now.getFullYear()}`), s);
}

function tripBudget(now: Date): SheetWorkbook {
  // Vacanța de vară: anul acesta până în iunie, apoi anul următor.
  const year = now.getMonth() > 5 ? now.getFullYear() + 1 : now.getFullYear();
  const s = new SheetBuilder('Vacanță', PALETTES.amber, [220, 130, 130, 140, 30]);
  s.title(`Buget de vacanță – ${year}`, 'Folosește-l și pentru o petrecere sau alt eveniment: schimbă numele cheltuielilor.', 'D');
  const kinds: ColumnKind[] = ['text', 'lei', 'lei', 'lei'];
  s.header(4, 'A', ['Cheltuială', 'Estimat', 'Plătit', 'De plătit']);
  const rows: [string, number, number][] = [
    ['Transport', 2200, 1100],
    ['Cazare', 4200, 1400],
    ['Mâncare', 2100, 0],
    ['Bilete și excursii', 900, 150],
    ['Asigurare de călătorie', 180, 180],
    ['Cumpărături și suveniruri', 500, 0],
  ];
  const last = fill(rows, 5, ([name, est, paid], r) => s.row(r, 'A', kinds, [name, est, paid, `=B${r}-C${r}`]));
  const total = last + 1;
  s.total(total, 'A', kinds, ['Total', `=SUM(B5:B${last})`, `=SUM(C5:C${last})`, `=SUM(D5:D${last})`]);
  s.pair(total + 2, 'A', 'B', 'Număr de persoane', 4, 'int');
  s.pair(total + 3, 'A', 'B', 'Număr de zile', 7, 'int');
  s.pair(total + 4, 'A', 'B', 'Cost pe persoană', `=IF(B${total + 2}=0,0,B${total}/B${total + 2})`, 'lei');
  s.pair(total + 5, 'A', 'B', 'Cost pe zi', `=IF(B${total + 3}=0,0,B${total}/B${total + 3})`, 'lei');
  s.chart({
    kind: 'pie',
    title: 'Structura cheltuielilor estimate',
    at: 'F4',
    size: [480, 320],
    categories: `A5:A${last}`,
    series: [['B4', `B5:B${last}`]],
  });
  return toWorkbook(file(`Buget vacanță ${year}`), s);
}

function inventory(now: Date): SheetWorkbook {
  const s = new SheetBuilder('Inventar', PALETTES.slate, [80, 200, 130, 70, 70, 80, 110, 120, 100]);
  s.title(`Inventar – ${monthYear(now)}`, 'Când stocul ajunge la minim, în ultima coloană apare „Comandă”.', 'I');
  const kinds: ColumnKind[] = ['center', 'text', 'text', 'center', 'int', 'int', 'lei', 'lei', 'center'];
  s.header(4, 'A', ['Cod', 'Articol', 'Categorie', 'U.M.', 'Stoc', 'Stoc minim', 'Preț unitar', 'Valoare', 'Stare']);
  const rows: [string, string, string, number, number, number][] = [
    ['Hârtie A4', 'Birotică', 'top', 24, 10, 24.5],
    ['Pixuri albastre', 'Birotică', 'buc', 15, 30, 2.4],
    ['Toner imprimantă', 'Consumabile', 'buc', 3, 2, 289],
    ['Markere pentru tablă', 'Birotică', 'set', 6, 8, 32],
    ['Dosare cu șină', 'Arhivare', 'buc', 120, 50, 1.6],
    ['Baterii AA', 'Consumabile', 'set', 4, 5, 18.9],
    ['Săpun lichid', 'Curățenie', 'l', 12, 5, 11.5],
    ['Prosoape de hârtie', 'Curățenie', 'bax', 7, 3, 46],
  ];
  const last = fill(rows, 5, ([name, cat, unit, stock, min, price], r, i) =>
    s.row(r, 'A', kinds, [`A-${String(i + 1).padStart(3, '0')}`, name, cat, unit, stock, min, price, `=E${r}*G${r}`, `=IF(E${r}<=F${r},"Comandă","În stoc")`]),
  );
  const total = last + 1;
  s.total(total, 'A', ['text', 'text', 'text', 'text', 'int', 'text', 'text', 'lei', 'text'], ['Total', null, null, null, `=SUM(E5:E${last})`, null, null, `=SUM(H5:H${last})`, null]);
  s.pair(total + 2, 'B', 'C', 'Articole de comandat', `=COUNTIF(I5:I${last},"Comandă")`, 'int');
  return toWorkbook(file(`Inventar ${monthYear(now)}`), s);
}

function tasks(now: Date): SheetWorkbook {
  const s = new SheetBuilder('Sarcini', PALETTES.blue, [50, 250, 130, 100, 100, 100, 60, 90]);
  s.title('Lista de sarcini', 'Starea poate fi „De făcut”, „În lucru” sau „Gata”. Sumarul de jos se actualizează singur.', 'H');
  const kinds: ColumnKind[] = ['int', 'text', 'text', 'center', 'date', 'date', 'int', 'center'];
  s.header(4, 'A', ['Nr.', 'Sarcină', 'Responsabil', 'Stare', 'Început', 'Termen', 'Zile', 'Prioritate']);
  const day = (offset: number) => excelSerial(now.getFullYear(), now.getMonth(), now.getDate() + offset);
  const rows: [string, string, string, number, number, string][] = [
    ['Stabilirea obiectivelor', 'Persoana A', 'Gata', -10, -7, 'Mare'],
    ['Planul de lucru', 'Persoana B', 'Gata', -7, -3, 'Mare'],
    ['Strângerea materialelor', 'Persoana C', 'În lucru', -3, 4, 'Medie'],
    ['Prima variantă', 'Persoana A', 'În lucru', 0, 9, 'Mare'],
    ['Verificare și corecturi', 'Persoana B', 'De făcut', 9, 14, 'Medie'],
    ['Pregătirea prezentării', 'Persoana C', 'De făcut', 12, 18, 'Mică'],
    ['Predarea finală', 'Persoana A', 'De făcut', 18, 21, 'Mare'],
  ];
  const last = fill(rows, 5, ([name, who, state, from, to, priority], r, i) =>
    s.row(r, 'A', kinds, [i + 1, name, who, state, day(from), day(to), `=F${r}-E${r}`, priority]),
  );
  const sum = last + 2;
  fill(['De făcut', 'În lucru', 'Gata'], sum, (state, r) =>
    s.pair(r, 'B', 'C', state, `=COUNTIF(D5:D${last},"${state}")`, 'int'),
  );
  s.pair(sum + 3, 'B', 'C', 'Procent finalizat', `=IF(COUNTA(B5:B${last})=0,0,C${sum + 2}/COUNTA(B5:B${last}))`, 'pct');
  return toWorkbook(file('Sarcini'), s);
}

const letter = (col: number) => String.fromCharCode(65 + col);

function attendance(now: Date): SheetWorkbook {
  // Primele 12 zile de luni până vineri ale lunii.
  const days: number[] = [];
  for (let d = 1; days.length < 12; d++) {
    const weekday = new Date(now.getFullYear(), now.getMonth(), d).getDay();
    if (weekday !== 0 && weekday !== 6) days.push(d);
  }
  const s = new SheetBuilder('Prezență', PALETTES.green, [50, 180, ...days.map(() => 46), 90, 80, 90]);
  const firstDay = 'C';
  const lastDay = letter(1 + days.length);
  const [present, absent, rate] = [2, 3, 4].map((k) => letter(days.length + k));
  s.title(`Catalog de prezență – ${monthYear(now)}`, 'Scrie P pentru prezent și A pentru absent. Numerele de sus sunt zilele lunii.', rate!);
  s.header(4, 'A', ['Nr.', 'Numele elevului', ...days.map((d) => String(d)), 'Prezențe', 'Absențe', 'Prezență']);
  const kinds: ColumnKind[] = ['int', 'text', ...days.map((): ColumnKind => 'center'), 'int', 'int', 'pct'];
  const students = Array.from({ length: 12 }, (_, i) => `Elev ${i + 1}`);
  const last = fill(students, 5, (name, r, i) =>
    s.row(r, 'A', kinds, [
      i + 1,
      name,
      ...days.map((_, d) => ((i * 7 + d * 5) % 17 === 3 ? 'A' : 'P')),
      `=COUNTIF(${firstDay}${r}:${lastDay}${r},"P")`,
      `=COUNTIF(${firstDay}${r}:${lastDay}${r},"A")`,
      `=IF(${present}${r}+${absent}${r}=0,0,${present}${r}/(${present}${r}+${absent}${r}))`,
    ]),
  );
  const total = last + 1;
  s.total(total, 'A', ['text', 'text', ...days.map((): ColumnKind => 'int'), 'int', 'int', 'pct'], [
    null,
    'Prezenți în zi',
    ...days.map((_, d) => `=COUNTIF(${letter(2 + d)}5:${letter(2 + d)}${last},"P")`),
    `=SUM(${present}5:${present}${last})`,
    `=SUM(${absent}5:${absent}${last})`,
    `=IF(${present}${total}+${absent}${total}=0,0,${present}${total}/(${present}${total}+${absent}${total}))`,
  ]);
  return toWorkbook(file(`Prezență ${monthYear(now)}`), s);
}

function timetable(): SheetWorkbook {
  const s = new SheetBuilder('Orar', PALETTES.amber, [120, 150, 150, 150, 150, 150]);
  s.title('Orarul săptămânii', 'Înlocuiește materiile cu cele din orarul tău.', 'F');
  s.header(4, 'A', ['Ora', 'Luni', 'Marți', 'Miercuri', 'Joi', 'Vineri']);
  const kinds: ColumnKind[] = ['center', 'center', 'center', 'center', 'center', 'center'];
  const rows: string[][] = [
    ['8:00 – 8:50', 'Română', 'Matematică', 'Engleză', 'Matematică', 'Română'],
    ['9:00 – 9:50', 'Matematică', 'Română', 'Istorie', 'Română', 'Biologie'],
    ['10:00 – 10:50', 'Engleză', 'Fizică', 'Matematică', 'Geografie', 'Matematică'],
    ['11:10 – 12:00', 'Biologie', 'Informatică', 'Română', 'Fizică', 'Engleză'],
    ['12:10 – 13:00', 'Geografie', 'Sport', 'Muzică', 'Informatică', 'Desen'],
    ['13:10 – 14:00', 'Sport', 'Dirigenție', 'Tehnologie', 'Franceză', 'Franceză'],
  ];
  const colors: Record<string, string> = {
    Română: '#fee2e2', Matematică: '#dbeafe', Engleză: '#ede9fe', Franceză: '#ede9fe', Sport: '#dcfce7',
    Biologie: '#dcfce7', Fizică: '#cffafe', Informatică: '#cffafe', Istorie: '#fef3c7', Geografie: '#fef3c7',
  };
  fill(rows, 5, (values, r) => {
    s.row(r, 'A', kinds, values);
    values.forEach((v, c) => colors[v] && s.fill(`${letter(c)}${r}`, { bg: colors[v] }));
    s.fill(`A${r}`, { bold: true });
    s.height(r, 36);
  });
  return toWorkbook(file('Orar'), s);
}

function invoices(now: Date): SheetWorkbook {
  const s = new SheetBuilder('Facturi', PALETTES.blue, [90, 100, 130, 190, 120, 110, 120, 80]);
  s.title(`Facturi și cheltuieli cu TVA – ${monthYear(now)}`, 'Schimbă cota de TVA din B3 dacă ai altă cotă. La „Plătit” scrie Da sau Nu.', 'H');
  s.pair(3, 'A', 'B', 'Cota TVA', 0.21, 'pct');
  const kinds: ColumnKind[] = ['center', 'date', 'text', 'text', 'lei', 'lei', 'lei', 'center'];
  s.header(5, 'A', ['Nr.', 'Data', 'Furnizor', 'Descriere', 'Valoare netă', 'TVA', 'Total', 'Plătit']);
  const rows: [number, string, string, number, string][] = [
    [2, 'Furnizor A', 'Papetărie', 420, 'Da'],
    [5, 'Furnizor B', 'Energie electrică', 860.5, 'Da'],
    [9, 'Furnizor C', 'Internet și telefonie', 195, 'Da'],
    [12, 'Furnizor D', 'Reparații', 1250, 'Nu'],
    [16, 'Furnizor A', 'Consumabile imprimantă', 578, 'Nu'],
    [21, 'Furnizor E', 'Curățenie', 700, 'Da'],
  ];
  const last = fill(rows, 6, ([d, who, what, net, paid], r, i) =>
    s.row(r, 'A', kinds, [`F-${String(i + 1).padStart(3, '0')}`, excelSerial(now.getFullYear(), now.getMonth(), d), who, what, net, `=ROUND(E${r}*$B$3,2)`, `=E${r}+F${r}`, paid]),
  );
  const total = last + 1;
  s.total(total, 'A', ['text', 'text', 'text', 'text', 'lei', 'lei', 'lei', 'text'], ['Total', null, null, null, `=SUM(E6:E${last})`, `=SUM(F6:F${last})`, `=SUM(G6:G${last})`, null]);
  s.pair(total + 2, 'C', 'D', 'Rămas de plată', `=SUMIF(H6:H${last},"Nu",G6:G${last})`, 'lei');
  return toWorkbook(file(`Facturi ${monthYear(now)}`), s);
}

function monthlyTrend(now: Date): SheetWorkbook {
  const year = now.getFullYear();
  const s = new SheetBuilder('Evoluție', PALETTES.blue, [150, 130, 130, 130, 30]);
  s.title(`Evoluție lunară – ${year}`, 'Graficul urmărește tabelul: schimbă cifrele și se redesenează.', 'D');
  const kinds: ColumnKind[] = ['text', 'lei', 'lei', 'lei'];
  s.header(4, 'A', ['Luna', 'Venituri', 'Cheltuieli', 'Rezultat']);
  const incomes = [12400, 12100, 12900, 13200, 13050, 13600, 14100, 13400, 13900, 14300, 14500, 15800];
  const costs = [10900, 10400, 11200, 10800, 11500, 11900, 12800, 12300, 11400, 11700, 12000, 13900];
  const last = fill(MONTHS, 5, (month, r, i) =>
    s.row(r, 'A', kinds, [capitalize(month), incomes[i]!, costs[i]!, `=B${r}-C${r}`]),
  );
  s.total(last + 1, 'A', kinds, ['Total', `=SUM(B5:B${last})`, `=SUM(C5:C${last})`, `=SUM(D5:D${last})`]);
  s.total(last + 2, 'A', kinds, ['Media pe lună', `=AVERAGE(B5:B${last})`, `=AVERAGE(C5:C${last})`, `=AVERAGE(D5:D${last})`]);
  s.chart({
    kind: 'line',
    title: `Venituri și cheltuieli în ${year}`,
    at: 'F4',
    size: [640, 340],
    categories: `A5:A${last}`,
    series: [
      ['B4', `B5:B${last}`],
      ['C4', `C5:C${last}`],
    ],
    legend: 'bottom',
    showValues: false,
  });
  return toWorkbook(file(`Evoluție lunară ${year}`), s);
}

function comparison(now: Date): SheetWorkbook {
  const year = now.getFullYear();
  const s = new SheetBuilder('Comparație', PALETTES.green, [170, 120, 120, 120, 100, 30]);
  s.title(`Comparație ${year - 1} – ${year}`, 'Compară două perioade: diferența și variația se calculează singure.', 'E');
  const kinds: ColumnKind[] = ['text', 'int', 'int', 'int', 'pct'];
  s.header(4, 'A', ['Trimestru', `Anul ${year - 1}`, `Anul ${year}`, 'Diferență', 'Variație']);
  const rows: [string, number, number][] = [
    ['Trimestrul I', 320, 365],
    ['Trimestrul II', 410, 455],
    ['Trimestrul III', 380, 362],
    ['Trimestrul IV', 470, 540],
  ];
  const last = fill(rows, 5, ([name, a, b], r) =>
    s.row(r, 'A', kinds, [name, a, b, `=C${r}-B${r}`, `=IF(B${r}=0,0,D${r}/B${r})`]),
  );
  const t = last + 1;
  s.total(t, 'A', kinds, ['Total', `=SUM(B5:B${last})`, `=SUM(C5:C${last})`, `=C${t}-B${t}`, `=IF(B${t}=0,0,D${t}/B${t})`]);
  s.chart({
    kind: 'bar',
    title: `Trimestre: ${year - 1} față de ${year}`,
    at: 'G4',
    size: [520, 320],
    categories: `A5:A${last}`,
    series: [
      ['B4', `B5:B${last}`],
      ['C4', `C5:C${last}`],
    ],
    legend: 'bottom',
  });
  return toWorkbook(file(`Comparație ${year - 1}-${year}`), s);
}

function structure(now: Date): SheetWorkbook {
  const s = new SheetBuilder('Structură', PALETTES.amber, [220, 140, 110, 30]);
  s.title(`Structura veniturilor – ${now.getFullYear()}`, 'Ponderea fiecărei surse din total, cu grafic circular.', 'C');
  const kinds: ColumnKind[] = ['text', 'lei', 'pct'];
  s.header(4, 'A', ['Sursă', 'Sumă', 'Pondere']);
  const rows: [string, number][] = [
    ['Vânzări de produse', 48000],
    ['Servicii', 27500],
    ['Abonamente', 14200],
    ['Cursuri', 8300],
    ['Alte surse', 4000],
  ];
  const total = 5 + rows.length;
  const last = fill(rows, 5, ([name, value], r) =>
    s.row(r, 'A', kinds, [name, value, `=IF($B$${total}=0,0,B${r}/$B$${total})`]),
  );
  s.total(total, 'A', kinds, ['Total', `=SUM(B5:B${last})`, `=SUM(C5:C${last})`]);
  s.chart({
    kind: 'pie',
    title: 'Ponderea surselor',
    at: 'E4',
    size: [480, 320],
    categories: `A5:A${last}`,
    series: [['B4', `B5:B${last}`]],
  });
  return toWorkbook(file(`Structura veniturilor ${now.getFullYear()}`), s);
}

export const SHEET_TEMPLATES: SheetTemplate[] = [
  { id: 'buget-familie', category: 'Buget', title: 'Buget lunar de familie', description: 'Venituri, cheltuieli planificate și realizate, sold și grafic.', fileName: (d) => file(`Buget familie ${monthYear(d)}`), build: familyBudget },
  { id: 'buget-categorii', category: 'Buget', title: 'Cheltuieli pe categorii', description: 'Limită pe categorie, cât a rămas și ce s-a depășit.', fileName: (d) => file(`Cheltuieli pe categorii ${monthYear(d)}`), build: categoryBudget },
  { id: 'buget-proiect', category: 'Buget', title: 'Buget de proiect', description: 'Cantități, prețuri, rezervă și total pe categorii.', fileName: (d) => file(`Buget proiect ${d.getFullYear()}`), build: projectBudget },
  { id: 'buget-vacanta', category: 'Buget', title: 'Buget de vacanță sau eveniment', description: 'Estimat și plătit, cost pe persoană și pe zi.', fileName: (d) => file(`Buget vacanță ${d.getMonth() > 5 ? d.getFullYear() + 1 : d.getFullYear()}`), build: tripBudget },
  { id: 'inventar', category: 'Tabele', title: 'Inventar', description: 'Stoc, preț, valoare și ce trebuie comandat.', fileName: (d) => file(`Inventar ${monthYear(d)}`), build: inventory },
  { id: 'sarcini', category: 'Tabele', title: 'Sarcini cu stare și termen', description: 'Cine face, până când, și cât e gata.', fileName: () => file('Sarcini'), build: tasks },
  { id: 'prezenta', category: 'Tabele', title: 'Catalog de prezență', description: 'Prezențe și absențe pe zile, cu procente.', fileName: (d) => file(`Prezență ${monthYear(d)}`), build: attendance },
  { id: 'orar', category: 'Tabele', title: 'Orar', description: 'Săptămâna de luni până vineri, colorată pe materii.', fileName: () => file('Orar'), build: timetable },
  { id: 'facturi-tva', category: 'Tabele', title: 'Facturi și cheltuieli cu TVA', description: 'Valoare netă, TVA, total și ce e de plată.', fileName: (d) => file(`Facturi ${monthYear(d)}`), build: invoices },
  { id: 'grafic-evolutie', category: 'Grafice', title: 'Evoluție lunară', description: '12 luni de venituri și cheltuieli, cu grafic de linii.', fileName: (d) => file(`Evoluție lunară ${d.getFullYear()}`), build: monthlyTrend },
  { id: 'grafic-comparatie', category: 'Grafice', title: 'Comparație între două perioade', description: 'Coloane alăturate, diferență și variație.', fileName: (d) => file(`Comparație ${d.getFullYear() - 1}-${d.getFullYear()}`), build: comparison },
  { id: 'grafic-structura', category: 'Grafice', title: 'Structură pe surse', description: 'Ponderi din total, cu grafic circular.', fileName: (d) => file(`Structura veniturilor ${d.getFullYear()}`), build: structure },
];
