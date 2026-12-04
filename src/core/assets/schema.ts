import { z } from 'zod';

/**
 * Embedded raster images (v0.6 Phase 3, D-043/D-044). A project stores each image once, keyed by a SHA-256 prefix;
 * the exporter embeds it as a `data:image/...;base64,` URI, which the unchanged CSP (`img-src data:`) allows.
 * All caps are measured on the ENCODED base64 string, because those are the bytes that count against the 10 MB HTML
 * limit. SVG and every non-raster type are refused; uploads are always re-encoded in the editor.
 */
export const ASSET_MIME = ['image/png', 'image/jpeg', 'image/webp'] as const;
export type AssetMime = (typeof ASSET_MIME)[number];

const MB = 1024 * 1024;
/** Per asset, encoded bytes: hard limit and soft warning (owner decision 2026-12-04). */
export const MAX_ASSET_ENCODED_BYTES = 1 * MB;
export const WARN_ASSET_ENCODED_BYTES = 300 * 1024;
/** All embedded images in one exported page, encoded bytes (each <img> usage counts; a CSS background once). */
export const MAX_EMBEDDED_ENCODED_BYTES = 5 * MB;
export const WARN_EMBEDDED_ENCODED_BYTES = 2.5 * MB;
/** Final HTML soft warning; the 10 MB hard limit is MAX_HTML_BYTES. */
export const WARN_HTML_BYTES = 8 * MB;
export const MAX_ASSETS = 40;
export const MAX_ASSET_DIMENSION = 4096;

const BASE64 = /^[A-Za-z0-9+/]+={0,2}$/;

/** The file signature in the first decoded bytes must match the declared type (no polyglots or mislabelled data). */
export function sniffMime(base64: string): AssetMime | null {
  if (base64.startsWith('iVBORw0KGgo')) return 'image/png';
  if (base64.startsWith('/9j/')) return 'image/jpeg';
  if (base64.startsWith('UklGR')) {
    try {
      const head = atob(base64.slice(0, 16));
      if (head.slice(0, 4) === 'RIFF' && head.slice(8, 12) === 'WEBP') return 'image/webp';
    } catch {
      return null;
    }
  }
  return null;
}

export const AssetIdSchema = z.string().regex(/^a_[0-9a-f]{16}$/);

export const AssetSchema = z
  .object({
    id: AssetIdSchema,
    mime: z.enum(ASSET_MIME),
    width: z.number().int().min(1).max(MAX_ASSET_DIMENSION),
    height: z.number().int().min(1).max(MAX_ASSET_DIMENSION),
    base64: z.string().min(8).max(MAX_ASSET_ENCODED_BYTES).regex(BASE64),
    /** Editor-only name (the original file name, trimmed). Never exported. */
    label: z.string().max(200).optional(),
    /** Average luminance 0..1, measured at upload, used to pick the scrim for image backgrounds. No pixel data. */
    luminance: z.number().min(0).max(1).optional(),
  })
  .refine((a) => a.base64.length % 4 === 0, { message: 'Image data is not valid base64.' })
  .refine((a) => sniffMime(a.base64) === a.mime, { message: 'Image data does not match its declared type (PNG, JPEG or WebP only).' });
export type Asset = z.infer<typeof AssetSchema>;

export function dataUri(a: Pick<Asset, 'mime' | 'base64'>): string {
  return `data:${a.mime};base64,${a.base64}`;
}

/** An allowed embedded image URI: raster type, base64, nothing else (validator and scanExport share this). */
export const DATA_IMAGE_URI = /^data:image\/(?:png|jpeg|webp);base64,[A-Za-z0-9+/]+={0,2}$/;

export function formatBytes(n: number): string {
  if (n >= MB) return `${(n / MB).toFixed(2)} MB`;
  if (n >= 1024) return `${Math.round(n / 1024)} KB`;
  return `${n} B`;
}
