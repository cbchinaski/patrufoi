import React, { useState } from 'react';
import { ChevronLeft, ChevronRight, FolderCheck, Layers, ShieldCheck, Sparkles, X } from 'lucide-react';

interface OnboardingModalProps {
  onFinish: () => void;
}

const CARDS = [
  {
    icon: Sparkles,
    title: 'Asta e PatruFoi — suita ta 100% offline',
    body: 'Patru module simple pentru școală și birou: Scriitor (.docx), PDF, Prezentări (.pptx) și Tabel (.xlsx / .csv). Fără cont, fără internet, fără AI.',
  },
  {
    icon: Layers,
    title: 'Lucrezi direct cu fișierele tale',
    body: 'Deschizi teme de la profesor și le salvezi fără să le strici: la prima salvare după un import cu avertismente, PatruFoi îți propune o copie curată.',
  },
  {
    icon: ShieldCheck,
    title: 'Diacritice corecte și recuperare automată',
    body: 'Ai bară rapidă pentru ă â î ș ț, reparare automată a sedilelor (ş/ţ → ș/ț) și salvare automată locală ca să nu pierzi munca dacă se oprește curentul.',
  },
  {
    icon: FolderCheck,
    title: 'Gata de predat: „Trimite profesorului”',
    body: 'Când ai terminat tema, apasă „Trimite profesorului” ca să exporți PDF-ul final și să deschizi direct folderul cu fișierul pregătit.',
  },
];

export const OnboardingModal: React.FC<OnboardingModalProps> = ({ onFinish }) => {
  const [step, setStep] = useState(0);
  const card = CARDS[step];
  const Icon = card.icon;
  const isLast = step === CARDS.length - 1;

  return (
    <div
      data-testid="pf-onboarding-modal"
      className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4"
    >
      <div className="w-full max-w-lg rounded-2xl border border-line-strong bg-surface shadow-2xl overflow-hidden">
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-line">
          <span className="text-xs font-semibold uppercase tracking-wide text-accent">
            Ghid rapid · {step + 1} / {CARDS.length}
          </span>
          <button
            type="button"
            data-testid="pf-onboarding-skip-btn"
            onClick={onFinish}
            className="inline-flex items-center gap-1 text-xs text-ink-2 hover:text-ink cursor-pointer"
          >
            <span>Sari peste</span>
            <X className="w-3.5 h-3.5" />
          </button>
        </div>

        <div className="p-6 space-y-4">
          <div className="w-11 h-11 rounded-xl bg-accent/12 text-accent flex items-center justify-center">
            <Icon className="w-6 h-6" />
          </div>
          <h2 className="text-lg font-bold text-ink">{card.title}</h2>
          <p className="text-sm leading-relaxed text-ink-2">{card.body}</p>
        </div>

        <div className="px-5 py-3.5 border-t border-line bg-surface-2/60 flex items-center justify-between">
          <div className="flex items-center gap-1.5">
            {CARDS.map((c, idx) => (
              <span
                key={c.title}
                className={`h-2 rounded-full transition-all ${
                  idx === step ? 'w-6 bg-accent' : 'w-2 bg-line-strong'
                }`}
              />
            ))}
          </div>
          <div className="flex items-center gap-2">
            {step > 0 && (
              <button
                type="button"
                data-testid="pf-onboarding-prev-btn"
                onClick={() => setStep((s) => Math.max(0, s - 1))}
                className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg border border-line bg-surface text-xs font-medium text-ink hover:bg-surface-2 cursor-pointer"
              >
                <ChevronLeft className="w-3.5 h-3.5" />
                <span>Înapoi</span>
              </button>
            )}
            <button
              type="button"
              data-testid="pf-onboarding-next-btn"
              onClick={() => {
                if (isLast) {
                  onFinish();
                } else {
                  setStep((s) => Math.min(CARDS.length - 1, s + 1));
                }
              }}
              className="inline-flex items-center gap-1 px-4 py-1.5 rounded-lg bg-accent text-white text-xs font-medium hover:opacity-95 cursor-pointer"
            >
              <span>{isLast ? 'Începe' : 'Înainte'}</span>
              {!isLast && <ChevronRight className="w-3.5 h-3.5" />}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
