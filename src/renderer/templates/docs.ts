/** Șabloanele de Scriitor adăugate după primele cinci. Anii se iau din data creării. */
import type { ProseMirrorNode } from '@shared/types';
import { schoolYear } from './dates';
import type { DocumentTemplate, TemplateField } from './index';

type Node = ProseMirrorNode;
/** `**text**` devine îngroșat. */
const inline = (s: string): Node[] =>
  s
    .split('**')
    .map((part, i): Node | null => (part ? { type: 'text', text: part, ...(i % 2 ? { marks: [{ type: 'bold' }] } : {}) } : null))
    .filter((n): n is Node => n !== null);

const p = (s = '', textAlign?: 'center' | 'right' | 'justify'): Node => ({
  type: 'paragraph',
  ...(textAlign ? { attrs: { textAlign } } : {}),
  ...(s ? { content: inline(s) } : {}),
});
const h = (level: 1 | 2, s: string, center = level === 1): Node => ({
  type: 'heading',
  attrs: { level, ...(center ? { textAlign: 'center' } : {}) },
  content: inline(s),
});
const items = (list: string[]): Node[] => list.map((s) => ({ type: 'listItem', content: [p(s)] }));
const ul = (list: string[]): Node => ({ type: 'bulletList', content: items(list) });
const ol = (list: string[]): Node => ({ type: 'orderedList', content: items(list) });

/** Tabel cu antet; lățimile sunt în px și încap pe o pagină A4. */
const table = (widths: number[], rows: string[][]): Node => ({
  type: 'table',
  content: rows.map((row, r) => ({
    type: 'tableRow',
    content: row.map((value, c) => ({
      type: r === 0 ? 'tableHeader' : 'tableCell',
      attrs: { colwidth: [widths[c]] },
      content: [p(value)],
    })),
  })),
});

/** Semnături una lângă alta: stânga și dreapta. */
const signatures = (left: string, right: string): Node[] => [
  table([300, 300], [[left, right], ['Semnătura: ……………………', 'Semnătura: ……………………']]),
];

const DOTS = '……………………';
/** Câmp care, necompletat, lasă loc de scris de mână. */
const field = (key: string, label: string, placeholder: string): TemplateField => ({
  key,
  label,
  placeholder,
  defaultValue: '',
  blank: DOTS,
});

const make = (
  id: string,
  title: string,
  description: string,
  suggestedFileName: string,
  fields: TemplateField[],
  content: Node[],
): DocumentTemplate => ({ id, title, description, suggestedFileName, fields, doc: { type: 'doc', content } });

export function moreDocumentTemplates(now: Date): DocumentTemplate[] {
  const year = now.getFullYear();
  return [
    make('proces-verbal', 'Proces-verbal', 'Participanți, ordinea de zi, discuții, hotărâri și semnături.', `Proces-verbal ${year}.docx`,
      [field('organizatie', 'Instituția sau asociația', 'ex. Asociația de proprietari'), field('loc', 'Locul întâlnirii', 'ex. sala de ședințe'), field('subiect', 'Subiectul întâlnirii', 'ex. organizarea activităților')],
      [
        p('**{{organizatie}}**'),
        h(1, 'PROCES-VERBAL'),
        p(`Nr. ……… din ……… / ${year}`, 'center'),
        p('Încheiat astăzi, ………………, la întâlnirea desfășurată în {{loc}}, având ca subiect {{subiect}}.', 'justify'),
        h(2, 'Participanți'),
        table([60, 320, 220], [['Nr.', 'Nume și prenume', 'Funcția'], ['1', '', ''], ['2', '', ''], ['3', '', '']]),
        h(2, 'Ordinea de zi'),
        ol(['Primul punct de discutat', 'Al doilea punct de discutat']),
        h(2, 'Discuții'),
        p('Se notează pe scurt, pentru fiecare punct, ce s-a propus și de către cine.', 'justify'),
        h(2, 'Hotărâri'),
        table([60, 300, 140, 100], [['Nr.', 'Hotărârea', 'Responsabil', 'Termen'], ['1', '', '', ''], ['2', '', '', '']]),
        ...signatures('**Președinte de ședință**', '**Secretar**'),
      ]),
    make('oferta', 'Ofertă de preț', 'Produse sau servicii cu prețuri, condiții și valabilitate.', `Ofertă ${year}.docx`,
      [field('furnizor', 'Numele ofertantului', 'numele firmei sau al persoanei'), field('client', 'Numele clientului', 'cui îi trimiți oferta'), field('obiect', 'Obiectul ofertei', 'ex. zugrăvirea unui apartament')],
      [
        p('**{{furnizor}}**'),
        p('Adresă, telefon, e-mail'),
        p(`Data: ……… / ${year}`, 'right'),
        h(1, 'OFERTĂ DE PREȚ'),
        p('Către: **{{client}}**'),
        p('Vă mulțumim pentru interes. Vă propunem următoarea ofertă pentru {{obiect}}.', 'justify'),
        table([50, 250, 80, 110, 110], [['Nr.', 'Produs sau serviciu', 'Cant.', 'Preț unitar (lei)', 'Valoare (lei)'], ['1', '', '', '', ''], ['2', '', '', '', ''], ['3', '', '', '', ''], ['', '**Total fără TVA**', '', '', ''], ['', '**TVA**', '', '', ''], ['', '**Total de plată**', '', '', '']]),
        h(2, 'Condiții'),
        ul(['Termen de execuție sau de livrare: ……… zile de la confirmare.', 'Plata: avans ………%, restul la predare.', 'Garanție: ……… luni.', 'Oferta este valabilă 30 de zile de la data de mai sus.']),
        p('Pentru întrebări ne puteți contacta oricând. Așteptăm răspunsul dumneavoastră.'),
        p(),
        p('Cu stimă,'),
        p('**{{furnizor}}**'),
      ]),
    make('contract-servicii', 'Contract simplu de servicii', 'Model orientativ între două părți: obiect, preț, obligații, încetare.', `Contract de servicii ${year}.docx`,
      [field('prestator', 'Prestator', 'cine face lucrarea'), field('beneficiar', 'Beneficiar', 'cine plătește lucrarea'), field('obiect', 'Obiectul contractului', 'ex. realizarea unui site')],
      [
        h(1, 'CONTRACT DE PRESTĂRI SERVICII'),
        p(`Nr. ……… din ……… / ${year}`, 'center'),
        p('Model orientativ: verifică-l cu un specialist în drept înainte de semnare.', 'center'),
        h(2, '1. Părțile'),
        p('**Prestator:** {{prestator}}, cu adresa ……………………, telefon ……………………'),
        p('**Beneficiar:** {{beneficiar}}, cu adresa ……………………, telefon ……………………'),
        h(2, '2. Obiectul contractului'),
        p('Prestatorul se obligă să execute pentru Beneficiar următoarele servicii: {{obiect}}.', 'justify'),
        h(2, '3. Durata'),
        p('Contractul începe la data de ……… și se încheie la data de ………. Se poate prelungi prin act adițional.', 'justify'),
        h(2, '4. Prețul și plata'),
        p('Prețul serviciilor este de ……… lei. Plata se face în termen de ……… zile de la recepția lucrării, prin virament sau numerar.', 'justify'),
        h(2, '5. Obligațiile părților'),
        p('Prestatorul execută serviciile cu grijă și la termen. Beneficiarul dă informațiile necesare, verifică lucrarea și plătește la termen.', 'justify'),
        h(2, '6. Încetare și dispoziții finale'),
        p('Contractul încetează la expirarea duratei, prin acordul părților sau prin notificare scrisă cu ……… zile înainte, dacă una dintre părți nu își respectă obligațiile.', 'justify'),
        p('Modificările se fac în scris. Neînțelegerile se rezolvă amiabil sau de instanțele competente. Contractul are două exemplare, câte unul pentru fiecare parte.', 'justify'),
        ...signatures('**Prestator**', '**Beneficiar**'),
      ]),
    make('cerere', 'Cerere', 'Cerere către o instituție, cu motivare, anexe, dată și semnătură.', 'Cerere.docx',
      [field('destinatar', 'Către cine', 'ex. Directorului școlii'), field('nume', 'Numele solicitantului', 'numele și prenumele'), field('solicitare', 'Ce soliciți', 'ex. eliberarea unei adeverințe')],
      [
        p('**Către {{destinatar}}**'),
        p(),
        h(1, 'CERERE'),
        p(),
        p('Subsemnatul/Subsemnata {{nume}}, cu domiciliul în ……………………, telefon ……………………, vă rog să aprobați {{solicitare}}.', 'justify'),
        p('Solicit acest lucru deoarece ………………………………………………………………………………………………', 'justify'),
        p('Anexez la cerere:'),
        ul(['primul document', 'al doilea document']),
        p('Vă mulțumesc.'),
        p(),
        p(`Data: ……… / ${year}`),
        p('Semnătura: ……………………', 'right'),
      ]),
    make('invitatie', 'Invitație', 'Invitație pe o pagină, cu data, locul și confirmarea.', 'Invitație.docx',
      [field('eveniment', 'Evenimentul', 'ex. serbarea de sfârșit de an'), field('gazda', 'Cine invită', 'ex. clasa a V-a'), field('cand', 'Data și ora', `ex. 14 iunie ${year}, ora 17`), field('unde', 'Locul', 'ex. sala festivă')],
      [
        p(),
        p(),
        h(1, 'INVITAȚIE'),
        p('Cu drag, vă invităm la', 'center'),
        h(2, '{{eveniment}}', true),
        p(),
        p('**Când:** {{cand}}', 'center'),
        p('**Unde:** {{unde}}', 'center'),
        p(),
        p('Prezența dumneavoastră ne va face mare bucurie. Vă rugăm să confirmați participarea până la data de ……… la numărul ……………………', 'center'),
        p(),
        p('Vă așteptăm!', 'center'),
        p('**{{gazda}}**', 'center'),
      ]),
    make('plan-de-lectie', 'Plan de lecție', 'Competențe, resurse și desfășurarea pe etape, cu timp.', 'Plan de lecție.docx',
      [field('materie', 'Disciplina', 'ex. Biologie'), field('clasa', 'Clasa', 'ex. a VI-a B'), field('lectie', 'Titlul lecției', 'ex. Fotosinteza'), field('profesor', 'Profesor', 'numele profesorului')],
      [
        h(1, 'PLAN DE LECȚIE'),
        p(`Anul școlar ${schoolYear(now)}`, 'center'),
        p('**Disciplina:** {{materie}}'),
        p('**Clasa:** {{clasa}}'),
        p('**Lecția:** {{lectie}}'),
        p('**Profesor:** {{profesor}}'),
        p('**Durata:** 50 de minute'),
        h(2, 'Obiective'),
        ul(['Elevii vor explica noțiunea nouă cu propriile cuvinte.', 'Elevii vor da cel puțin un exemplu.', 'Elevii vor rezolva un exercițiu de aplicare.']),
        h(2, 'Metode și materiale'),
        p('Conversație, explicație, lucru în perechi. Manual, fișe de lucru, tablă.'),
        h(2, 'Desfășurarea lecției'),
        table([120, 190, 190, 70], [['Etapa', 'Ce face profesorul', 'Ce fac elevii', 'Timp'], ['Organizare', 'Face prezența', 'Își pregătesc materialele', '2 min'], ['Recapitulare', 'Pune întrebări', 'Răspund', '8 min'], ['Predare', 'Explică și dă exemple', 'Ascultă și notează', '20 min'], ['Exersare', 'Îndrumă grupele', 'Lucrează în perechi', '15 min'], ['Încheiere', 'Dă tema', 'Spun ce au reținut', '5 min']]),
        h(2, 'Tema pentru acasă'),
        p('Exercițiile ……… de la pagina ……… din manual.'),
      ]),
    make('raport-activitate', 'Raport de activitate', 'Rezumat, activități, rezultate, probleme și plan.', `Raport de activitate ${year}.docx`,
      [field('titlu', 'Activitatea sau proiectul', 'ex. cercul de lectură'), field('autor', 'Întocmit de', 'numele sau echipa'), field('perioada', 'Perioada', `ex. ianuarie – iunie ${year}`)],
      [
        h(1, 'RAPORT DE ACTIVITATE'),
        h(2, '{{titlu}}', true),
        p('**Întocmit de:** {{autor}}'),
        p('**Perioada:** {{perioada}}'),
        { type: 'horizontalRule' },
        h(2, '1. Rezumat'),
        p('În trei sau patru propoziții: ce s-a urmărit, ce s-a realizat și ce urmează.', 'justify'),
        h(2, '2. Activități desfășurate'),
        ul(['Prima activitate și data ei', 'A doua activitate și data ei']),
        h(2, '3. Rezultate'),
        table([300, 150, 150], [['Indicator', 'Planificat', 'Realizat'], ['Activități organizate', '', ''], ['Participanți', '', ''], ['Materiale realizate', '', '']]),
        h(2, '4. Probleme întâmpinate'),
        p('Ce nu a mers, de ce și cum s-a rezolvat.', 'justify'),
        h(2, '5. Plan pentru perioada următoare'),
        ol(['Primul obiectiv', 'Al doilea obiectiv']),
        p(`Data: ……… / ${year}          Semnătura: ……………………`),
      ]),
  ];
}
