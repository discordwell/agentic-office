// A picture's size in pixels from its header: PNG's IHDR, a JPEG's first SOF segment, a GIF's logical screen. Any
// other format, or a header that ends early, gives null.

const PNG = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
/** SOF0 to SOF15 but DHT (C4), JPG (C8) and DAC (CC), which share the range. */
const SOF = new Set([0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf]);

function jpeg(b: Uint8Array, v: DataView): { w: number; h: number } | null {
  let p = 2;
  while (p + 9 < b.length) {
    if (b[p] !== 0xff) return null;
    const marker = b[p + 1] ?? 0;
    if (marker === 0xff) {
      p++;
      continue;
    }
    const length = v.getUint16(p + 2);
    if (SOF.has(marker)) return { w: v.getUint16(p + 7), h: v.getUint16(p + 5) };
    p += 2 + length;
  }
  return null;
}

export function pixelSize(b: Uint8Array): { readonly w: number; readonly h: number } | null {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  if (b.length >= 24 && PNG.every((x, i) => b[i] === x))
    return { w: v.getUint32(16), h: v.getUint32(20) };
  if (b.length >= 4 && b[0] === 0xff && b[1] === 0xd8) return jpeg(b, v);
  if (b.length >= 10 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46)
    return { w: v.getUint16(6, true), h: v.getUint16(8, true) };
  return null;
}

/** Whether the bytes are an SVG file's. */
export function isSvg(b: Uint8Array): boolean {
  const head = new TextDecoder().decode(b.subarray(0, 65_536));
  return /^\s*(?:(?:<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!DOCTYPE(?:[^>[]|\[[\s\S]*?\])*>)\s*)*<(?:[\w.-]+:)?svg[\s/>]/iu.test(head);
}
