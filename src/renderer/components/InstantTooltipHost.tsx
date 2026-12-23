import React, { useEffect, useRef, useState } from 'react';

interface TipState {
  text: string;
  left: number;
  top: number;
}

interface InstantTooltipHostProps {
  children: React.ReactNode;
  className?: string;
}

/**
 * Displays a crisp, fast (~120ms) floating tooltip on hover for any descendant
 * button/select/label carrying a `title` attribute, without duplicating markup
 * or firing the slow native OS tooltip at the same time.
 */
export const InstantTooltipHost: React.FC<InstantTooltipHostProps> = ({
  children,
  className,
}) => {
  const hostRef = useRef<HTMLDivElement | null>(null);
  const activeElRef = useRef<HTMLElement | null>(null);
  const timerRef = useRef<number | null>(null);
  const [tip, setTip] = useState<TipState | null>(null);

  const restoreNativeTitle = () => {
    const el = activeElRef.current;
    if (el) {
      const saved = el.getAttribute('data-pf-orig-title');
      if (saved !== null) {
        el.setAttribute('title', saved);
        el.removeAttribute('data-pf-orig-title');
      }
      activeElRef.current = null;
    }
  };

  const hideTip = () => {
    if (timerRef.current !== null) {
      window.clearTimeout(timerRef.current);
      timerRef.current = null;
    }
    restoreNativeTitle();
    setTip(null);
  };

  useEffect(() => {
    return () => {
      if (timerRef.current !== null) window.clearTimeout(timerRef.current);
      restoreNativeTitle();
    };
  }, []);

  const handleMouseOver = (e: React.MouseEvent<HTMLDivElement>) => {
    const rawTarget = e.target as HTMLElement | null;
    const target = rawTarget?.closest('[title], [data-pf-orig-title]') as HTMLElement | null;
    if (!target || !hostRef.current?.contains(target)) {
      hideTip();
      return;
    }
    if (target === activeElRef.current) return;

    hideTip();
    const text = (target.getAttribute('title') ?? target.getAttribute('data-pf-orig-title') ?? '').trim();
    if (!text) return;

    target.setAttribute('data-pf-orig-title', text);
    target.removeAttribute('title');
    activeElRef.current = target;

    const rect = target.getBoundingClientRect();
    const centerX = rect.left + rect.width / 2;
    const clampedX = Math.max(12, Math.min(window.innerWidth - 12, centerX));
    const belowY = rect.bottom + 6;
    const top = belowY + 30 > window.innerHeight ? Math.max(8, rect.top - 32) : belowY;

    timerRef.current = window.setTimeout(() => {
      setTip({ text, left: clampedX, top });
      timerRef.current = null;
    }, 120);
  };

  return (
    <div
      ref={hostRef}
      className={className}
      onMouseOver={handleMouseOver}
      onMouseLeave={hideTip}
      onMouseDown={hideTip}
    >
      {children}
      {tip && (
        <div
          role="tooltip"
          data-testid="pf-instant-tooltip"
          style={{ left: `${tip.left}px`, top: `${tip.top}px` }}
          className="no-print pointer-events-none fixed z-50 -translate-x-1/2 px-2 py-1 rounded-md bg-slate-900 text-slate-50 dark:bg-slate-100 dark:text-slate-900 text-[11px] font-medium shadow-md whitespace-nowrap max-w-[280px] truncate"
        >
          {tip.text}
        </div>
      )}
    </div>
  );
};
