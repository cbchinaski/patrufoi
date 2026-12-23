export interface DownscaledImageResult {
  dataUrl: string;
  naturalWidth: number;
  naturalHeight: number;
}

function hasAlphaChannel(ctx: CanvasRenderingContext2D, width: number, height: number): boolean {
  const { data } = ctx.getImageData(0, 0, width, height);
  const totalPixels = width * height;
  // Sample up to ~25,000 pixels across the image to keep transparency check fast on slow CPUs
  const pixelStep = Math.max(1, Math.floor(totalPixels / 25_000));
  for (let p = 0; p < totalPixels; p += pixelStep) {
    if (data[p * 4 + 3] < 255) {
      return true;
    }
  }
  return false;
}

export async function downscaleDataUrl(
  dataUrl: string,
  maxWidth = 2000,
): Promise<DownscaledImageResult> {
  const img = await new Promise<HTMLImageElement>((resolve, reject) => {
    const el = new Image();
    el.onload = () => resolve(el);
    el.onerror = () => reject(new Error('Imaginea nu a putut fi decodată.'));
    el.src = dataUrl;
  });

  const srcW = img.naturalWidth || img.width || 1;
  const srcH = img.naturalHeight || img.height || 1;
  const mimeMatch = dataUrl.match(/^data:(image\/[a-z0-9.+-]+);/i);
  const mime = mimeMatch ? mimeMatch[1].toLowerCase() : '';
  const isDocxNativeFormat = mime === 'image/png' || mime === 'image/jpeg' || mime === 'image/jpg';

  if (srcW <= maxWidth && isDocxNativeFormat) {
    return {
      dataUrl,
      naturalWidth: srcW,
      naturalHeight: srcH,
    };
  }

  const targetW = Math.min(srcW, maxWidth);
  const targetH = Math.max(1, Math.round((srcH * targetW) / srcW));

  const canvas = document.createElement('canvas');
  canvas.width = targetW;
  canvas.height = targetH;
  const ctx = canvas.getContext('2d');
  if (!ctx) {
    return { dataUrl, naturalWidth: srcW, naturalHeight: srcH };
  }
  ctx.drawImage(img, 0, 0, targetW, targetH);

  const isJpeg = mime === 'image/jpeg' || mime === 'image/jpg';
  const keepPng = !isJpeg && hasAlphaChannel(ctx, targetW, targetH);
  const outUrl = keepPng ? canvas.toDataURL('image/png') : canvas.toDataURL('image/jpeg', 0.85);

  return {
    dataUrl: outUrl,
    naturalWidth: targetW,
    naturalHeight: targetH,
  };
}
