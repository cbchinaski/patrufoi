/** Șabloanele de Prezentări. Textele sunt îndrumări de completat; anii se iau din data creării. */
import type { SlideDeck, SlideThemeId } from '@shared/types';
import { schoolYear } from './dates';
import { deckKit } from './slide-kit';

export interface SlideTemplate {
  id: string;
  category: string;
  title: string;
  description: string;
  themeId: SlideThemeId;
  fileName: (now: Date) => string;
  build: (now: Date, themeId: SlideThemeId) => SlideDeck;
}

const file = (name: string) => `${name}.pptx`;
type Kit = ReturnType<typeof deckKit>;

function template(
  id: string,
  title: string,
  description: string,
  themeId: SlideThemeId,
  name: (now: Date) => string,
  slides: (k: Kit, now: Date) => SlideDeck['slides'],
): SlideTemplate {
  return {
    id,
    category: 'Prezentări',
    title,
    description,
    themeId,
    fileName: (now) => file(name(now)),
    build: (now, chosen) => {
      const k = deckKit(chosen);
      return k.deck(file(name(now)), slides(k, now));
    },
  };
}

export const SLIDE_TEMPLATES: SlideTemplate[] = [
  template('proiect-scolar', 'Proiect școlar', 'Obiective, etape, rezultate, fotografii și concluzii.', 'forest-green', () => 'Proiect școlar', (k, now) => [
    k.cover('Titlul proiectului', 'Disciplina · Clasa', `Echipa: numele elevilor · Anul școlar ${schoolYear(now)}`),
    k.bullets('De ce am ales tema', ['Ce întrebare vrem să lămurim', 'De ce este importantă pentru noi', 'Ce știam deja despre subiect'], 'Sfat: o idee pe rând, cât mai scurt.'),
    k.timeline('Cum am lucrat', [['Pasul 1', 'Ne-am documentat și am strâns informații'], ['Pasul 2', 'Am împărțit sarcinile în echipă'], ['Pasul 3', 'Am făcut experimentul sau produsul'], ['Pasul 4', 'Am pregătit prezentarea']]),
    k.photos('Din timpul lucrului', ['Ce se vede în prima fotografie', 'Ce se vede în a doua fotografie']),
    k.chart('Rezultate', { type: 'bar', categories: ['Varianta A', 'Varianta B', 'Varianta C'], series: [{ name: 'Valori măsurate', values: [12, 19, 15] }], legend: 'none' }, ['Înlocuiește cifrele cu ale voastre', 'Spune ce arată graficul', 'Care rezultat v-a surprins']),
    k.bullets('Concluzii', ['Ce am aflat', 'Ce am face altfel data viitoare', 'Unde putem folosi ce am învățat']),
    k.closing('Vă mulțumim!', ['Întrebări?', 'Surse: cărți, articole și site-uri consultate']),
  ]),
  template('prezentare-referat', 'Referat', 'Cuprins, context, idei principale, comparație și bibliografie.', 'burgundy', () => 'Referat prezentare', (k, now) => [
    k.cover('Tema referatului', 'Disciplina · Clasa', `Numele elevului · Anul școlar ${schoolYear(now)}`),
    k.bullets('Cuprins', ['Introducere', 'Context', 'Ideile principale', 'Comparație', 'Concluzii']),
    k.bullets('Introducere', ['Despre ce este vorba, în două propoziții', 'De ce merită știut', 'Ce vei afla din prezentare']),
    k.timeline('Context', [['Început', 'Cum a apărut fenomenul sau ideea'], ['Schimbare', 'Momentul care a contat cel mai mult'], ['Astăzi', 'Cum arată lucrurile acum']]),
    k.columns('Comparație', ['Avantaje', ['Primul avantaj', 'Al doilea avantaj', 'Un exemplu concret']], ['Limite', ['Prima limită', 'A doua limită', 'Un exemplu concret']]),
    k.bullets('Concluzii', ['Ideea principală, spusă simplu', 'Ce cred eu despre temă', 'O întrebare pentru colegi']),
    k.bullets('Bibliografie', ['Autor, titlu, editură, an', 'Autor, „Titlul articolului”, publicație, an', 'Adresa site-ului și data consultării']),
  ]),
  template('raport-stare', 'Raport de stare', 'Cifre mari, progres, grafic, riscuri și pași următori.', 'classic-blue', (d) => `Raport de stare ${d.getFullYear()}`, (k, now) => [
    k.cover('Raport de stare', 'Numele proiectului', `Perioada raportată · ${now.getFullYear()}`),
    k.numbers('Pe scurt', [['75%', 'din activități încheiate'], ['12', 'sarcini terminate în perioadă'], ['3', 'riscuri urmărite']], 'Într-o frază: proiectul este în grafic, întârziat sau în avans, și de ce.'),
    k.table('Stadiul activităților', [['Activitate', 'Responsabil', 'Termen', 'Stare'], ['Analiză', 'Persoana A', 'săptămâna 2', 'Gata'], ['Realizare', 'Persoana B', 'săptămâna 6', 'În lucru'], ['Testare', 'Persoana C', 'săptămâna 8', 'De făcut'], ['Lansare', 'Persoana A', 'săptămâna 10', 'De făcut']], [460, 260, 220, 180]),
    k.chart('Progres față de plan', { type: 'line', categories: ['Săpt. 1', 'Săpt. 2', 'Săpt. 3', 'Săpt. 4', 'Săpt. 5'], series: [{ name: 'Realizat', values: [8, 20, 35, 52, 68] }, { name: 'Planificat', values: [10, 25, 40, 55, 70] }], showValues: false }, ['Unde suntem față de plan', 'De unde vine diferența', 'Cum recuperăm']),
    k.columns('Riscuri și decizii', ['Riscuri', ['Riscul și efectul lui', 'Ce facem ca să îl reducem', 'Cine îl urmărește']], ['Decizii necesare', ['Ce trebuie hotărât', 'Variantele posibile', 'Până când']]),
    k.bullets('Pași următori', ['Ce livrăm în perioada următoare', 'Cine răspunde de fiecare livrare', 'Data următorului raport']),
  ]),
  template('propunere', 'Propunere', 'Problemă, soluție, plan, buget și beneficii.', 'clean-white', (d) => `Propunere ${d.getFullYear()}`, (k, now) => [
    k.cover('Titlul propunerii', 'Pentru cine este și ce rezolvă', `Autor sau echipă · ${now.getFullYear()}`),
    k.bullets('Problema', ['Ce nu merge astăzi', 'Cine este afectat și cât de des', 'Ce se întâmplă dacă nu schimbăm nimic']),
    k.columns('Soluția propusă', ['Ce facem', ['Prima măsură', 'A doua măsură', 'A treia măsură']], ['Ce nu facem', ['Ce rămâne în afara propunerii', 'Ce se poate adăuga mai târziu']]),
    k.timeline('Plan de lucru', [['Luna 1', 'Pregătire și stabilirea echipei'], ['Luna 2', 'Prima variantă și testare'], ['Luna 3', 'Corecturi pe baza observațiilor'], ['Luna 4', 'Punere în folosință']]),
    k.table('Buget estimat', [['Cheltuială', 'Detalii', 'Sumă (lei)'], ['Materiale', 'ce se cumpără', '4.000'], ['Servicii', 'ce se comandă', '6.500'], ['Rezervă', '10% din total', '1.050'], ['Total', '', '11.550']], [360, 520, 240]),
    k.numbers('Beneficii', [['30%', 'timp economisit'], ['2x', 'mai multe persoane ajutate'], ['4 luni', 'până la primele rezultate']], 'Explică de unde vin cifrele și cum le veți măsura.'),
    k.closing('Ce vă cerem', ['Aprobarea propunerii și a bugetului', 'O persoană de contact', 'Data până la care așteptăm răspunsul']),
  ]),
  template('plan-lectie', 'Plan de lecție', 'Obiective, desfășurare pe minute, activități și temă.', 'warm-amber', () => 'Plan de lecție', (k, now) => [
    k.cover('Titlul lecției', 'Disciplina · Clasa', `Profesor · Anul școlar ${schoolYear(now)}`),
    k.bullets('La finalul orei vei ști', ['Să explici noțiunea cu vorbele tale', 'Să recunoști un exemplu', 'Să rezolvi singur un exercițiu']),
    k.table('Desfășurarea lecției', [['Etapă', 'Ce facem', 'Minute'], ['Început', 'Întrebări din lecția trecută', '5'], ['Predare', 'Noțiunea nouă, cu exemple', '15'], ['Exersare', 'Lucru în perechi', '20'], ['Încheiere', 'Ce am reținut', '10']], [260, 680, 180]),
    k.columns('Noțiunea nouă', ['Definiție', ['Explicația pe scurt', 'Cuvintele-cheie']], ['Exemple', ['Un exemplu din viața de zi cu zi', 'Un exemplu din manual', 'Un contraexemplu']]),
    k.bullets('Exercițiu în perechi', ['Citiți cerința de două ori', 'Rezolvați pe caiet', 'Comparați cu perechea vecină'], 'Timp de lucru: 10 minute.'),
    k.closing('Tema pentru acasă', ['Exercițiile de la pagina din manual', 'O întrebare pe care o mai ai despre lecție']),
  ]),
  template('prezentare-produs', 'Prezentare de produs', 'Ce problemă rezolvă, funcții, cifre, comparație și preț.', 'slate-dark', () => 'Prezentare de produs', (k) => [
    k.cover('Numele produsului', 'Promisiunea într-o singură frază', 'Prezentator · Data'),
    k.bullets('Problema clientului', ['Ce îi ia prea mult timp', 'Ce îl costă prea mult', 'Ce a încercat și nu a mers']),
    k.photos('Cum arată', ['Vedere de ansamblu', 'Detaliul care contează', 'Produsul în folosință']),
    k.numbers('De ce merită', [['3x', 'mai rapid'], ['40%', 'costuri mai mici'], ['24/7', 'disponibil']], 'Păstrează doar cifrele pe care le poți dovedi.'),
    k.table('Comparație', [['Caracteristică', 'Produsul nostru', 'Varianta obișnuită'], ['Instalare', '10 minute', '2 ore'], ['Funcționare fără internet', 'Da', 'Nu'], ['Asistență', 'Inclusă', 'Contra cost']], [500, 310, 310]),
    k.columns('Preț', ['Varianta de bază', ['Preț pe lună', 'Ce include', 'Pentru cine este potrivită']], ['Varianta completă', ['Preț pe lună', 'Tot ce e în cea de bază', 'Funcții în plus']]),
    k.closing('Încercați-l', ['Pasul următor: o demonstrație de 15 minute', 'Date de contact']),
  ]),
  template('eveniment', 'Eveniment', 'Invitație, program, loc, ce să aduci și confirmare.', 'warm-amber', (d) => `Eveniment ${d.getFullYear()}`, (k, now) => [
    k.cover('Numele evenimentului', 'Ziua, data și ora', `Locul de întâlnire · ${now.getFullYear()}`),
    k.bullets('Despre eveniment', ['Cu ce ocazie ne adunăm', 'Pentru cine este', 'Ce vom face împreună']),
    k.timeline('Program', [['10:00', 'Primirea invitaților'], ['10:30', 'Deschiderea și prezentările'], ['12:00', 'Activități pe grupe'], ['13:30', 'Masa și încheierea']]),
    k.photos('Locul', ['Adresa și cum se ajunge']),
    k.columns('De știut', ['Ce să aduci', ['Haine comode', 'O sticlă cu apă', 'Voie bună']], ['Organizatori', ['Cine răspunde de program', 'Cine răspunde de masă', 'Telefon de contact']]),
    k.closing('Vă așteptăm!', ['Confirmați participarea până la data limită', 'Persoana de contact și telefonul']),
  ]),
  template('album', 'Album foto', 'Locuri pentru fotografii, cu legende scurte.', 'clean-white', (d) => `Album ${d.getFullYear()}`, (k, now) => [
    k.cover('Albumul nostru', 'Vacanța, clasa sau echipa', String(now.getFullYear())),
    k.photos('Începutul', ['Unde și când a fost făcută fotografia']),
    k.photos('Oameni', ['Cine apare aici', 'Cine apare aici']),
    k.photos('Locuri', ['Primul loc', 'Al doilea loc', 'Al treilea loc']),
    k.photos('Momente', ['Cel mai amuzant moment', 'Cel mai frumos moment']),
    k.closing('Pe data viitoare!', ['Ce ne-a plăcut cel mai mult', 'Unde mergem data următoare']),
  ]),
];
