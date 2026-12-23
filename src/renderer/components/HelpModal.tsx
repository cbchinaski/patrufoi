import React, { useEffect } from 'react';
import { CircleHelp, Keyboard, X } from 'lucide-react';

interface HelpModalProps {
  onClose: () => void;
}

const FAQ_ITEMS: Array<{ q: string; a: string }> = [
  {
    q: '1. Cum pun numere de pagină, antet și subsol în referat?',
    a: 'În PatruFoi Scriitor, deschide fila „Inserare” și apasă „Antet și subsol” pentru a scrie textul de sus/jos și a alege formatul (de exemplu „Pagina 1 din N”). Bifează „Ascunde pe pag. 1” dacă prima pagină este coperta.',
  },
  {
    q: '2. Cum trimit tema profesorului (Word sau PDF)?',
    a: 'Salvează documentul (.docx) cu Ctrl+S sau apasă butonul „PDF” din dreapta sus ca să obții un fișier care arată la fel pe orice telefon sau calculator. După salvare, apasă „Arată în folder” ca să găsești imediat fișierul.',
  },
  {
    q: '3. Cum scriu cu diacritice (ă, â, î, ș, ț) pe o tastatură englezească?',
    a: 'Folosește cele 5 butoane de diacritice din fila „Acasă” (ține apăsat Shift pentru majuscule Ă Â Î Ș Ț) sau scurtăturile Alt+A (ă), Alt+Q (â), Alt+I (î), Alt+S (ș), Alt+T (ț).',
  },
  {
    q: '4. Textul copiat are litere cu sedilă (ş, ţ) sau greșeli subliniate — ce fac?',
    a: 'PatruFoi repară automat sedilele la lipire și la deschiderea fișierelor .docx. Dacă ai deja sedile într-un document, apasă butonul „Repară diacriticele” de lângă bara de diacritice din fila „Acasă”.',
  },
  {
    q: '5. Cum inserez un tabel sau o poză în document?',
    a: 'În fila „Inserare”, apasă „Tabel” și alege din grilă câte rânduri și coloane vrei, sau apasă „Imagine” ca să alegi o poză din calculator. Poți redimensiona poza trăgând de colțul ei.',
  },
  {
    q: '6. Cum trimit doar câteva pagini dintr-un PDF lung?',
    a: 'În PatruFoi PDF, ține apăsat Ctrl (pentru pagini separate) sau Shift (pentru un interval, de ex. paginile 3–5) și dă click pe miniaturile din stânga, apoi apasă „Extrage” sau meniul „Pagini → Extrage paginile selectate…”.',
  },
  {
    q: '7. Am o fișă PDF scanată culcat — cum o rotesc?',
    a: 'Deschide meniul „Pagini” din bara de sus și alege „Rotește la dreapta”, „Rotește la stânga” sau „Rotește toate”, apoi salvează fișierul cu Ctrl+S.',
  },
  {
    q: '8. Cum unesc mai multe fișiere PDF într-unul singur?',
    a: 'În PatruFoi PDF, deschide meniul „Pagini → Combină PDF-uri…”, adaugă celelalte fișiere, așază-le în ordinea dorită cu săgețile ↑ și ↓, apoi apasă „Combină și salvează…”.',
  },
  {
    q: '9. Cum scot textul dintr-un PDF ca să-l editez în Scriitor?',
    a: 'În PatruFoi PDF, deschide meniul „Exportă → Text în Scriitor”. Textul se deschide direct într-un document nou, împărțit pe pagini.',
  },
  {
    q: '10. S-a oprit curentul sau am închis aplicația din greșeală — am pierdut tema?',
    a: 'Nu. PatruFoi păstrează automat o copie locală de siguranță. Când redeschizi aplicația, documentul apare pe ecranul principal în secțiunea „Documente recuperate” — apasă „Restaurează”.',
  },
];

const SHORTCUTS: Array<{ keys: string; desc: string }> = [
  { keys: 'F1', desc: 'Deschide / închide acest ghid de ajutor' },
  { keys: 'Ctrl + S / Ctrl + Shift + S', desc: 'Salvează / Salvează ca…' },
  { keys: 'Ctrl + O / Ctrl + P', desc: 'Deschide fișier / Tipărește' },
  { keys: 'Ctrl + F', desc: 'Caută (și înlocuiește în Scriitor)' },
  { keys: 'Ctrl + Z / Ctrl + Y', desc: 'Anulează / Refă' },
  { keys: 'Ctrl + B / I / U', desc: 'Aldin / Cursiv / Subliniat (Scriitor)' },
  { keys: 'Ctrl + Enter', desc: 'Pagină nouă (Scriitor)' },
  { keys: 'Alt + A / Q / I / S / T', desc: 'Diacritice ă â î ș ț (+ Shift pentru majuscule)' },
  { keys: 'N (în prezentare)', desc: 'Arată / ascunde notele vorbitorului (Prezentări)' },
  { keys: 'V / H / D / T', desc: 'Selectare / Evidențiere / Desen / Text (PDF)' },
];

export const HelpModal: React.FC<HelpModalProps> = ({ onClose }) => {
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-label="Ajutor"
        data-testid="pf-help-modal"
        className="w-full max-w-2xl max-h-[85vh] flex flex-col rounded-xl border border-line bg-surface text-ink shadow-xl overflow-hidden"
      >
        {/* Header */}
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-line shrink-0">
          <div className="flex items-center gap-2">
            <CircleHelp className="w-4 h-4 text-accent" />
            <h2 className="text-sm font-semibold">Ajutor rapid PatruFoi (offline)</h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer"
            title="Închide (Esc)"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-5 space-y-6 text-xs">
          {/* 10 FAQ items */}
          <section className="space-y-2">
            <h3 className="text-xs font-semibold uppercase tracking-wider text-ink-2">
              Întrebări frecvente
            </h3>
            <div className="space-y-1.5">
              {FAQ_ITEMS.map((item) => (
                <details
                  key={item.q}
                  className="group rounded-lg border border-line bg-surface-2/35 px-3.5 py-2.5"
                >
                  <summary className="font-medium text-ink cursor-pointer select-none list-none flex items-center justify-between gap-2">
                    <span>{item.q}</span>
                    <span className="text-ink-3 text-[11px] group-open:rotate-180 transition-transform">
                      ▾
                    </span>
                  </summary>
                  <p className="mt-2 text-ink-2 leading-relaxed">{item.a}</p>
                </details>
              ))}
            </div>
          </section>

          {/* Keyboard shortcuts */}
          <section className="space-y-2">
            <div className="flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wider text-ink-2">
              <Keyboard className="w-3.5 h-3.5" />
              <span>Scurtături de tastatură</span>
            </div>
            <div className="rounded-lg border border-line divide-y divide-line overflow-hidden">
              {SHORTCUTS.map((s) => (
                <div
                  key={s.keys}
                  className="flex items-center justify-between gap-4 px-3.5 py-2 bg-surface"
                >
                  <span className="text-ink-2">{s.desc}</span>
                  <kbd className="px-2 py-0.5 rounded border border-line-strong bg-surface-2 text-[11px] font-mono text-ink shrink-0">
                    {s.keys}
                  </kbd>
                </div>
              ))}
            </div>
          </section>
        </div>

        {/* Footer */}
        <div className="flex items-center justify-between px-5 py-3 border-t border-line bg-surface-2/40 shrink-0">
          <span className="text-[11px] text-ink-2">
            Apasă oricând <kbd className="px-1.5 py-0.5 rounded border border-line bg-surface font-mono">F1</kbd> pentru acest ghid.
          </span>
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-1.5 rounded-lg bg-accent text-white text-xs font-medium hover:opacity-90 cursor-pointer transition"
          >
            Închide
          </button>
        </div>
      </div>
    </div>
  );
};
