import { AssetSchema, MAX_ASSET_ENCODED_BYTES, WARN_ASSET_ENCODED_BYTES, type Asset, type AssetMime } from '../core/assets/schema';

/**
 * Editor-only image pipeline (D-044). The file never leaves the browser: it is decoded with createImageBitmap, drawn
 * to a canvas at a bounded size and re-encoded (WebP, falling back to JPEG, or PNG when the browser cannot encode WebP
 * and the image has transparency). Re-encoding drops EXIF/GPS metadata and anything appended to the original file.
 * The asset id is a SHA-256 prefix of the encoded bytes, so the same image is stored once.
 */
export const ACCEPTED_UPLOAD_TYPES = ['image/png', 'image/jpeg', 'image/webp'] as const;
export const MAX_UPLOAD_BYTES = 25 * 1024 * 1024;

export interface CompressOptions {
  /** Longest edge in CSS pixels after resizing. */
  maxDimension?: number;
  /** Aim for at most this many encoded bytes (soft); the 1 MB hard cap is enforced. */
  targetEncodedBytes?: number;
}

export class ImageUploadError extends Error {}

function canvasOf(w: number, h: number): HTMLCanvasElement {
  const c = document.createElement('canvas');
  c.width = w;
  c.height = h;
  return c;
}

function toBlob(canvas: HTMLCanvasElement, type: string, quality?: number): Promise<Blob | null> {
  return new Promise((resolve) => canvas.toBlob((b) => resolve(b), type, quality));
}

function blobToBase64(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result).replace(/^data:[^,]*,/, ''));
    r.onerror = () => reject(new ImageUploadError('The image could not be read.'));
    r.readAsDataURL(blob);
  });
}

const lin = (c: number) => {
  const s = c / 255;
  return s <= 0.04045 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
};

/** Average WCAG relative luminance (0..1) and whether any pixel is transparent, from a 32x32 sample. */
function sample(bitmap: ImageBitmap): { luminance: number; alpha: boolean } {
  const c = canvasOf(32, 32);
  const ctx = c.getContext('2d');
  if (!ctx) return { luminance: 0.5, alpha: false };
  ctx.drawImage(bitmap, 0, 0, 32, 32);
  const d = ctx.getImageData(0, 0, 32, 32).data;
  let sum = 0;
  let alpha = false;
  for (let i = 0; i < d.length; i += 4) {
    const a = (d[i + 3] ?? 255) / 255;
    if (a < 1) alpha = true;
    // transparent pixels are judged against white (the page background behind them)
    const mixc = (v: number) => (v ?? 0) * a + 255 * (1 - a);
    sum += 0.2126 * lin(mixc(d[i] ?? 0)) + 0.7152 * lin(mixc(d[i + 1] ?? 0)) + 0.0722 * lin(mixc(d[i + 2] ?? 0));
  }
  return { luminance: Math.round((sum / (d.length / 4)) * 1000) / 1000, alpha };
}

async function sha256Prefix(base64: string): Promise<string> {
  const bin = atob(base64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
  const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', bytes));
  return [...digest.slice(0, 8)].map((b) => b.toString(16).padStart(2, '0')).join('');
}

export async function compressImage(file: Blob & { name?: string }, opts: CompressOptions = {}): Promise<Asset> {
  if (!(ACCEPTED_UPLOAD_TYPES as readonly string[]).includes(file.type)) throw new ImageUploadError('Use a PNG, JPEG or WebP image. SVG and other formats are not supported.');
  if (file.size > MAX_UPLOAD_BYTES) throw new ImageUploadError('The file is larger than 25 MB. Resize it before uploading.');
  let bitmap: ImageBitmap;
  try {
    bitmap = await createImageBitmap(file, { imageOrientation: 'from-image' });
  } catch {
    throw new ImageUploadError('The file is not a readable image.');
  }
  try {
    const { luminance, alpha } = sample(bitmap);
    const target = opts.targetEncodedBytes ?? WARN_ASSET_ENCODED_BYTES;
    let maxDim = opts.maxDimension ?? 1600;
    let best: { base64: string; mime: AssetMime; width: number; height: number } | null = null;
    for (let round = 0; round < 6; round += 1) {
      const scale = Math.min(1, maxDim / Math.max(bitmap.width, bitmap.height));
      const w = Math.max(1, Math.round(bitmap.width * scale));
      const h = Math.max(1, Math.round(bitmap.height * scale));
      const canvas = canvasOf(w, h);
      const ctx = canvas.getContext('2d');
      if (!ctx) throw new ImageUploadError('This browser cannot process images.');
      ctx.imageSmoothingQuality = 'high';
      ctx.drawImage(bitmap, 0, 0, w, h);
      for (const q of [0.82, 0.72, 0.6]) {
        let blob = await toBlob(canvas, 'image/webp', q);
        if (!blob || blob.type !== 'image/webp') blob = await toBlob(canvas, alpha ? 'image/png' : 'image/jpeg', alpha ? undefined : q);
        if (!blob) continue;
        const mime = blob.type as AssetMime;
        const base64 = await blobToBase64(blob);
        if (!best || base64.length < best.base64.length) best = { base64, mime, width: w, height: h };
        if (base64.length <= target) break;
      }
      if (best && best.base64.length <= target) break;
      maxDim = Math.round(maxDim * 0.75);
    }
    if (!best) throw new ImageUploadError('The image could not be encoded.');
    if (best.base64.length > MAX_ASSET_ENCODED_BYTES) throw new ImageUploadError('Even after compression the image is larger than 1 MB. Use a smaller or simpler image.');
    const id = `a_${await sha256Prefix(best.base64)}`;
    const label = (file.name ?? 'image').replace(/[\r\n]/g, ' ').slice(0, 200);
    const parsed = AssetSchema.safeParse({ id, mime: best.mime, width: best.width, height: best.height, base64: best.base64, label, luminance });
    if (!parsed.success) throw new ImageUploadError('The encoded image failed validation.');
    return parsed.data;
  } finally {
    bitmap.close();
  }
}
