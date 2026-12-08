export interface DecodedLogo {
  type: 'png' | 'jpg';
  base64: string;
  data: Uint8Array;
  width: number; // px
  height: number; // px
}

/** Template logo (JPEG data URL, ≤ 600×200, Phase 4b) or, when empty, the placeholder (PNG). */
export function decodeLogo(dataUrl: string): DecodedLogo {
  const m = /^data:image\/(png|jpe?g);base64,(.*)$/.exec(dataUrl);
  const type = !m || m[1] === 'png' ? 'png' : 'jpg';
  const base64 = m ? m[2] : LOGO_PNG_BASE64;
  const data = Uint8Array.from(atob(base64), (ch) => ch.charCodeAt(0));
  const [width, height] = imageSize(data, type === 'png') ?? [70, 70];
  return { type, base64, data, width, height };
}

/** Fit inside a box, keeping the aspect ratio. */
export function fitLogo(logo: DecodedLogo, maxW: number, maxH: number): { width: number; height: number } {
  const k = Math.min(maxW / logo.width, maxH / logo.height);
  return { width: Math.round(logo.width * k * 100) / 100, height: Math.round(logo.height * k * 100) / 100 };
}

/** Pixel size from the PNG IHDR or the JPEG SOF marker (no image decoding needed). */
function imageSize(b: Uint8Array, png: boolean): [number, number] | null {
  if (png) return b.length > 24 ? [(b[16] << 24) | (b[17] << 16) | (b[18] << 8) | b[19], (b[20] << 24) | (b[21] << 16) | (b[22] << 8) | b[23]] : null;
  for (let i = 2; i + 9 < b.length; ) {
    if (b[i] !== 0xff) return null;
    const marker = b[i + 1];
    const len = (b[i + 2] << 8) | b[i + 3];
    if (marker >= 0xc0 && marker <= 0xc3) return [(b[i + 7] << 8) | b[i + 8], (b[i + 5] << 8) | b[i + 6]];
    i += 2 + len;
  }
  return null;
}

// PixelPrint placeholder logo (70x70 RGB PNG). Phase 4 branding replaces it with the client's logo.
// Regenerate with: node scripts/make-icon.mjs --rgb
export const LOGO_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAEYAAABGCAIAAAD+THXTAAAAjElEQVR4nO3UQQ2AMBBE0TrBEX5QgwtcoAnOHPYCIe00r/kC+jLJtmXdJqt1/wES0hwhJYSUEFJCSM+u3x4SEhISEtJn0n6crxuUNOFKSEhISAXJEU9YCQkJCakgOeIJKyEhISEVJEc8YSUkJCSkguSIJ6yEhISEhITUlTRmSAkhJYSUEFJCSAlNSLoBRmsibW31Dz8AAAAASUVORK5CYII=';

/**
 * A chosen image as a logo: shrunk to fit 600 × 200 px, a JPEG on white (small enough to save,
 * and pdfmake embeds JPEGs without the slow alpha-channel path). Throws when still too large.
 */
export async function shrinkLogo(file: Blob, maxChars = 150_000): Promise<{ dataUrl: string; width: number; height: number }> {
  const bitmap = await createImageBitmap(file);
  const scale = Math.min(1, 600 / bitmap.width, 200 / bitmap.height);
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(bitmap.width * scale));
  canvas.height = Math.max(1, Math.round(bitmap.height * scale));
  const g = canvas.getContext('2d')!;
  g.fillStyle = '#FFFFFF';
  g.fillRect(0, 0, canvas.width, canvas.height);
  g.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
  const dataUrl = canvas.toDataURL('image/jpeg', 0.92);
  if (dataUrl.length > maxChars) throw new Error(`the logo is too large after shrinking (${Math.round(dataUrl.length / 1024)} KB). Try a simpler image`);
  return { dataUrl, width: canvas.width, height: canvas.height };
}
