// A font's ToUnicode CMap (ISO 32000-2 9.10.3): bfchar and bfrange entries read into code to text, for the codes
// `width` bytes long. The glyph check inverts it: a character with no code is one the font cannot draw.
import type { ObjectDoc, PdfValue } from "../objects/index.ts";

/** A destination's hex digits as UTF-16BE code units; a short one is padded to a whole unit. */
function utf16(hex: string): string {
  const padded = hex.length % 4 === 0 ? hex : hex.padStart(hex.length + 4 - (hex.length % 4), "0");
  let out = "";
  for (let i = 0; i < padded.length; i += 4)
    out += String.fromCharCode(Number.parseInt(padded.slice(i, i + 4), 16));
  return out;
}

function bfchar(body: string, width: number, out: Map<number, string>): void {
  for (const m of body.matchAll(/<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]*)>/gu)) {
    const src = m[1] ?? "";
    if (src.length !== width * 2) continue;
    out.set(Number.parseInt(src, 16), utf16(m[2] ?? ""));
  }
}

function bfrange(body: string, width: number, out: Map<number, string>): void {
  const re = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(<[0-9A-Fa-f]*>|\[[^\]]*\])/gu;
  for (const m of body.matchAll(re)) {
    const lo = m[1] ?? "";
    if (lo.length !== width * 2) continue;
    const first = Number.parseInt(lo, 16);
    const last = Math.min(Number.parseInt(m[2] ?? "", 16), first + 65535);
    const dst = m[3] ?? "";
    if (dst.startsWith("[")) {
      const items = [...dst.matchAll(/<([0-9A-Fa-f]*)>/gu)].map((x) => utf16(x[1] ?? ""));
      items.forEach((text, k) => {
        if (first + k <= last) out.set(first + k, text);
      });
      continue;
    }
    const start = dst.slice(1, -1);
    const head = start.slice(0, -4);
    const tail = Number.parseInt(start.slice(-4) || "0", 16);
    for (let c = first; c <= last; c++)
      out.set(c, utf16(`${head}${(tail + c - first).toString(16).padStart(4, "0")}`));
  }
}

/** Code to text for the codes `width` bytes long; empty when there is no readable map. */
export function toUnicodeMap(
  doc: ObjectDoc,
  value: PdfValue | null,
  width: 1 | 2,
): Map<number, string> {
  const out = new Map<number, string>();
  if (value === null) return out;
  const ref = value.t === "ref" ? value.v : null;
  const data = ref === null ? null : doc.decoded(ref);
  if (!(data instanceof Uint8Array)) return out;
  const text = new TextDecoder("latin1").decode(data);
  for (const m of text.matchAll(/beginbfchar([\s\S]*?)endbfchar/gu)) bfchar(m[1] ?? "", width, out);
  for (const m of text.matchAll(/beginbfrange([\s\S]*?)endbfrange/gu))
    bfrange(m[1] ?? "", width, out);
  return out;
}
