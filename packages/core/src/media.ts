const EXTENSIONS: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
};

/** The MIME type for image files that browsers can show. */
export const imageMime = (path: string): string | undefined =>
  EXTENSIONS[path.split('.').pop()!.toLowerCase()];

export function toDataUrl(bytes: Uint8Array, mime: string): string {
  let binary = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  }
  return `data:${mime};base64,${btoa(binary)}`;
}

/** Image types Word can open. The type comes from the bytes, not from the label. */
function sniff(b: Uint8Array): { ext: string; mime: string } | null {
  const starts = (...sig: number[]) => sig.every((v, i) => b[i] === v);
  if (starts(0x89, 0x50, 0x4e, 0x47)) return { ext: 'png', mime: 'image/png' };
  if (starts(0xff, 0xd8, 0xff)) return { ext: 'jpeg', mime: 'image/jpeg' };
  if (starts(0x47, 0x49, 0x46, 0x38)) return { ext: 'gif', mime: 'image/gif' };
  if (starts(0x42, 0x4d)) return { ext: 'bmp', mime: 'image/bmp' };
  return null;
}

export function fromDataUrl(url: string) {
  const m = /^data:image\/[\w.+-]+;base64,([\w+/=\s]+)$/.exec(url);
  if (!m) return null;
  try {
    const bytes = Uint8Array.from(atob(m[1]!), (c) => c.charCodeAt(0));
    const type = sniff(bytes);
    return type && { bytes, ...type, ...imageSize(bytes, type.ext) };
  } catch {
    return null;
  }
}

/** Pixel size from the file header. */
function imageSize(b: Uint8Array, ext: string): { width: number; height: number } {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  try {
    if (ext === 'png') return { width: v.getUint32(16), height: v.getUint32(20) };
    if (ext === 'gif') return { width: v.getUint16(6, true), height: v.getUint16(8, true) };
    if (ext === 'bmp') {
      return { width: v.getInt32(18, true), height: Math.abs(v.getInt32(22, true)) };
    }
    for (let i = 2; i < b.length; ) {
      const marker = v.getUint8(i + 1);
      if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
        return { width: v.getUint16(i + 7), height: v.getUint16(i + 5) };
      }
      i += 2 + v.getUint16(i + 2);
    }
  } catch {
    // Truncated file: fall through to a default size.
  }
  return { width: 300, height: 200 };
}
