import React, { useEffect, useRef, useState } from 'react';
import { FolderOpen, PenLine, RotateCcw, Trash2, X } from 'lucide-react';
import type { SavedSignature } from '@shared/types';

interface PdfSignatureModalProps {
  onClose: () => void;
  onPlaceSignature: (dataUrl: string) => void;
}

type ModalTab = 'saved' | 'draw' | 'import';

const INK_COLORS = [
  { hex: '#1E293B', label: 'Negru / Antracit' },
  { hex: '#1D4ED8', label: 'Albastru stilou' },
  { hex: '#B91C1C', label: 'Roșu' },
] as const;

/** Trim transparent margins around drawn strokes so the placed signature fits tightly. */
function trimCanvasToDataUrl(canvas: HTMLCanvasElement): string | null {
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;
  const { width, height } = canvas;
  const data = ctx.getImageData(0, 0, width, height).data;
  let minX = width;
  let minY = height;
  let maxX = -1;
  let maxY = -1;

  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const alpha = data[(y * width + x) * 4 + 3];
      if (alpha > 8) {
        if (x < minX) minX = x;
        if (y < minY) minY = y;
        if (x > maxX) maxX = x;
        if (y > maxY) maxY = y;
      }
    }
  }
  if (maxX < minX || maxY < minY) return null;

  const pad = 12;
  const sx = Math.max(0, minX - pad);
  const sy = Math.max(0, minY - pad);
  const sw = Math.min(width - sx, maxX - minX + 1 + pad * 2);
  const sh = Math.min(height - sy, maxY - minY + 1 + pad * 2);

  const out = document.createElement('canvas');
  out.width = sw;
  out.height = sh;
  const outCtx = out.getContext('2d');
  if (!outCtx) return null;
  outCtx.drawImage(canvas, sx, sy, sw, sh, 0, 0, sw, sh);
  return out.toDataURL('image/png');
}

/** Convert near-white pixels to transparent for photographed paper signatures. */
function removeWhiteBackground(dataUrl: string): Promise<string> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const maxDim = 900;
      const scale = Math.min(1, maxDim / Math.max(img.width, img.height));
      const w = Math.max(1, Math.round(img.width * scale));
      const h = Math.max(1, Math.round(img.height * scale));
      const canvas = document.createElement('canvas');
      canvas.width = w;
      canvas.height = h;
      const ctx = canvas.getContext('2d');
      if (!ctx) {
        resolve(dataUrl);
        return;
      }
      ctx.drawImage(img, 0, 0, w, h);
      const imgData = ctx.getImageData(0, 0, w, h);
      const px = imgData.data;
      for (let i = 0; i < px.length; i += 4) {
        const r = px[i];
        const g = px[i + 1];
        const b = px[i + 2];
        const lum = 0.299 * r + 0.587 * g + 0.114 * b;
        if (lum > 235) {
          px[i + 3] = 0;
        } else if (lum > 200) {
          px[i + 3] = Math.round(((235 - lum) / 35) * px[i + 3]);
        }
      }
      ctx.putImageData(imgData, 0, 0);
      resolve(trimCanvasToDataUrl(canvas) ?? canvas.toDataURL('image/png'));
    };
    img.onerror = () => resolve(dataUrl);
    img.src = dataUrl;
  });
}

export const PdfSignatureModal: React.FC<PdfSignatureModalProps> = ({
  onClose,
  onPlaceSignature,
}) => {
  const [savedList, setSavedList] = useState<SavedSignature[]>([]);
  const [tab, setTab] = useState<ModalTab>('draw');
  const [inkColor, setInkColor] = useState<string>(INK_COLORS[1].hex);
  const [hasDrawn, setHasDrawn] = useState<boolean>(false);
  const [saveForLater, setSaveForLater] = useState<boolean>(false);
  const [signatureName, setSignatureName] = useState<string>('');

  const [importedRaw, setImportedRaw] = useState<string | null>(null);
  const [importedProcessed, setImportedProcessed] = useState<string | null>(null);
  const [stripWhiteBg, setStripWhiteBg] = useState<boolean>(true);

  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const drawingRef = useRef<boolean>(false);
  const lastPtRef = useRef<{ x: number; y: number } | null>(null);

  useEffect(() => {
    void window.patrufoi.pdfListSignatures().then((list) => {
      setSavedList(list);
      if (list.length > 0) setTab('saved');
    });
  }, []);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  useEffect(() => {
    if (!importedRaw) {
      setImportedProcessed(null);
      return;
    }
    if (!stripWhiteBg) {
      setImportedProcessed(importedRaw);
      return;
    }
    let alive = true;
    void removeWhiteBackground(importedRaw).then((out) => {
      if (alive) setImportedProcessed(out);
    });
    return () => {
      alive = false;
    };
  }, [importedRaw, stripWhiteBg]);

  const getCanvasPoint = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const canvas = canvasRef.current!;
    const rect = canvas.getBoundingClientRect();
    return {
      x: ((e.clientX - rect.left) * canvas.width) / rect.width,
      y: ((e.clientY - rect.top) * canvas.height) / rect.height,
    };
  };

  const handlePointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    canvas.setPointerCapture(e.pointerId);
    drawingRef.current = true;
    const pt = getCanvasPoint(e);
    lastPtRef.current = pt;
    const ctx = canvas.getContext('2d');
    if (ctx) {
      ctx.fillStyle = inkColor;
      ctx.beginPath();
      ctx.arc(pt.x, pt.y, 1.8, 0, Math.PI * 2);
      ctx.fill();
    }
    setHasDrawn(true);
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!drawingRef.current || !canvasRef.current || !lastPtRef.current) return;
    const ctx = canvasRef.current.getContext('2d');
    if (!ctx) return;
    const pt = getCanvasPoint(e);
    ctx.strokeStyle = inkColor;
    ctx.lineWidth = 3.2;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    ctx.moveTo(lastPtRef.current.x, lastPtRef.current.y);
    ctx.lineTo(pt.x, pt.y);
    ctx.stroke();
    lastPtRef.current = pt;
  };

  const handlePointerUp = () => {
    drawingRef.current = false;
    lastPtRef.current = null;
  };

  const clearCanvas = () => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    ctx?.clearRect(0, 0, canvas.width, canvas.height);
    setHasDrawn(false);
  };

  const handlePickImage = async () => {
    const res = await window.patrufoi.pickImageAsDataUrl();
    if (res.canceled || !res.dataUrl) return;
    setImportedRaw(res.dataUrl);
  };

  const handleConfirmDrawOrImport = async () => {
    let finalDataUrl: string | null = null;
    if (tab === 'draw') {
      if (!canvasRef.current) return;
      finalDataUrl = trimCanvasToDataUrl(canvasRef.current);
    } else if (tab === 'import') {
      finalDataUrl = importedProcessed;
    }
    if (!finalDataUrl) return;

    if (saveForLater) {
      const label = signatureName.trim() || `Semnătură ${savedList.length + 1}`;
      const updated = await window.patrufoi.pdfSaveSignature(label, finalDataUrl);
      setSavedList(updated);
    }
    onPlaceSignature(finalDataUrl);
    onClose();
  };

  const handleDeleteSaved = async (id: string) => {
    const updated = await window.patrufoi.pdfDeleteSignature(id);
    setSavedList(updated);
    if (updated.length === 0) setTab('draw');
  };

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
        aria-label="Semnătură PDF"
        data-testid="pf-signature-modal"
        className="w-full max-w-lg rounded-xl border border-line bg-surface text-ink shadow-xl overflow-hidden"
      >
        {/* Header */}
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-line">
          <div className="flex items-center gap-2">
            <PenLine className="w-4 h-4 text-accent" />
            <h2 className="text-sm font-semibold">Semnătură pe document</h2>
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

        {/* Tabs */}
        <div className="flex border-b border-line px-4 pt-2 gap-1 text-xs">
          <button
            type="button"
            onClick={() => setTab('saved')}
            className={`px-3 py-1.5 rounded-t-md font-medium cursor-pointer transition ${
              tab === 'saved'
                ? 'bg-accent/12 text-accent border-b-2 border-accent'
                : 'text-ink-2 hover:text-ink hover:bg-surface-2'
            }`}
          >
            Semnăturile mele ({savedList.length})
          </button>
          <button
            type="button"
            onClick={() => setTab('draw')}
            className={`px-3 py-1.5 rounded-t-md font-medium cursor-pointer transition ${
              tab === 'draw'
                ? 'bg-accent/12 text-accent border-b-2 border-accent'
                : 'text-ink-2 hover:text-ink hover:bg-surface-2'
            }`}
          >
            Desenează
          </button>
          <button
            type="button"
            onClick={() => setTab('import')}
            className={`px-3 py-1.5 rounded-t-md font-medium cursor-pointer transition ${
              tab === 'import'
                ? 'bg-accent/12 text-accent border-b-2 border-accent'
                : 'text-ink-2 hover:text-ink hover:bg-surface-2'
            }`}
          >
            Importă imagine
          </button>
        </div>

        {/* Body */}
        <div className="p-5 space-y-4 text-xs">
          {tab === 'saved' && (
            <div className="space-y-2.5">
              {savedList.length === 0 ? (
                <div className="py-8 text-center text-ink-2 space-y-2">
                  <p>Nu ai încă nicio semnătură salvată local.</p>
                  <p className="text-[11px] opacity-80">
                    Desenează una nouă sau importă o imagine (PNG/JPG) și bifează „Salvează pentru
                    data viitoare”.
                  </p>
                </div>
              ) : (
                <div className="grid grid-cols-1 gap-2 max-h-64 overflow-y-auto">
                  {savedList.map((sig) => (
                    <div
                      key={sig.id}
                      data-testid="pf-saved-signature-item"
                      className="flex items-center justify-between gap-3 p-2.5 rounded-lg border border-line bg-surface-2/35 hover:border-accent transition"
                    >
                      <button
                        type="button"
                        onClick={() => {
                          onPlaceSignature(sig.dataUrl);
                          onClose();
                        }}
                        className="flex-1 flex items-center gap-3 text-left cursor-pointer min-w-0"
                        title="Plasează această semnătură pe pagina curentă"
                      >
                        <div className="w-28 h-12 rounded border border-line bg-white flex items-center justify-center p-1 shrink-0 overflow-hidden">
                          <img
                            src={sig.dataUrl}
                            alt={sig.name}
                            className="max-w-full max-h-full object-contain"
                          />
                        </div>
                        <div className="min-w-0">
                          <div className="font-medium text-ink truncate">{sig.name}</div>
                          <div className="text-[11px] text-ink-2">
                            Click pentru a plasa pe pagină
                          </div>
                        </div>
                      </button>
                      <button
                        type="button"
                        onClick={() => void handleDeleteSaved(sig.id)}
                        title="Șterge semnătura salvată"
                        className="p-1.5 rounded text-red-600 dark:text-red-400 hover:bg-red-500/15 cursor-pointer shrink-0"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}

          {tab === 'draw' && (
            <div className="space-y-3">
              <div className="flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <span className="text-ink-2">Culoare cerneală:</span>
                  {INK_COLORS.map((c) => (
                    <button
                      key={c.hex}
                      type="button"
                      onClick={() => setInkColor(c.hex)}
                      style={{ backgroundColor: c.hex }}
                      title={c.label}
                      className={`w-5 h-5 rounded-full border cursor-pointer ${
                        inkColor === c.hex
                          ? 'ring-2 ring-accent ring-offset-1 border-white'
                          : 'border-line-strong'
                      }`}
                    />
                  ))}
                </div>
                <button
                  type="button"
                  onClick={clearCanvas}
                  className="inline-flex items-center gap-1 px-2 py-1 rounded border border-line hover:bg-surface-2 text-ink-2 hover:text-ink cursor-pointer"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  Șterge
                </button>
              </div>

              <div className="rounded-lg border-2 border-dashed border-line-strong bg-white overflow-hidden">
                <canvas
                  ref={canvasRef}
                  data-testid="pf-signature-canvas"
                  width={520}
                  height={180}
                  onPointerDown={handlePointerDown}
                  onPointerMove={handlePointerMove}
                  onPointerUp={handlePointerUp}
                  onPointerCancel={handlePointerUp}
                  className="w-full h-44 block cursor-crosshair touch-none"
                />
              </div>
              <p className="text-[11px] text-ink-2">
                Desenează semnătura cu mouse-ul sau touchpad-ul. După plasare o poți muta și
                redimensiona direct pe pagină.
              </p>
            </div>
          )}

          {tab === 'import' && (
            <div className="space-y-3">
              <button
                type="button"
                onClick={() => void handlePickImage()}
                className="w-full py-2.5 px-4 rounded-lg border border-dashed border-line-strong hover:border-accent bg-surface-2/40 hover:bg-surface-2 inline-flex items-center justify-center gap-2 font-medium text-ink cursor-pointer transition"
              >
                <FolderOpen className="w-4 h-4" />
                <span>Alege imagine semnătură (PNG, JPG, WebP)…</span>
              </button>

              {importedProcessed && (
                <div className="space-y-2">
                  <div className="h-36 rounded-lg border border-line bg-white flex items-center justify-center p-3 overflow-hidden">
                    <img
                      src={importedProcessed}
                      alt="Previzualizare semnătură"
                      className="max-w-full max-h-full object-contain"
                    />
                  </div>
                  <label className="flex items-center gap-2 cursor-pointer text-ink-2">
                    <input
                      type="checkbox"
                      checked={stripWhiteBg}
                      onChange={(e) => setStripWhiteBg(e.target.checked)}
                      className="accent-blue-600 cursor-pointer"
                    />
                    <span>Elimină fundalul alb (util pentru semnături fotografiate pe hârtie)</span>
                  </label>
                </div>
              )}
            </div>
          )}

          {(tab === 'draw' || tab === 'import') && (
            <div className="pt-3 border-t border-line space-y-2.5">
              <label className="flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={saveForLater}
                  onChange={(e) => setSaveForLater(e.target.checked)}
                  className="accent-blue-600 cursor-pointer"
                />
                <span className="text-ink">Salvează local pentru data viitoare</span>
              </label>
              {saveForLater && (
                <input
                  type="text"
                  value={signatureName}
                  onChange={(e) => setSignatureName(e.target.value)}
                  placeholder="Nume semnătură (ex. Semnătura mea)…"
                  className="w-full px-2.5 py-1.5 rounded border border-line-strong bg-surface text-ink focus:outline-none focus:border-accent"
                />
              )}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex items-center justify-end gap-2 px-5 py-3 border-t border-line bg-surface-2/40">
          <button
            type="button"
            onClick={onClose}
            className="px-3.5 py-1.5 rounded-lg border border-line bg-surface hover:bg-surface-2 text-ink-2 hover:text-ink text-xs font-medium cursor-pointer"
          >
            Anulează
          </button>
          {(tab === 'draw' || tab === 'import') && (
            <button
              type="button"
              disabled={tab === 'draw' ? !hasDrawn : !importedProcessed}
              onClick={() => void handleConfirmDrawOrImport()}
              className="px-4 py-1.5 rounded-lg bg-accent text-white text-xs font-medium hover:opacity-90 disabled:opacity-40 cursor-pointer transition"
            >
              Plasează pe pagină
            </button>
          )}
        </div>
      </div>
    </div>
  );
};
