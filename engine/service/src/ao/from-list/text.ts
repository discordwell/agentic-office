// The letters of a list in a plain text file (.csv, .tsv), whatever program wrote it: UTF-8 with or without its mark,
// UTF-16 with or without, else Windows-1252, the reading Excel in the west writes a .csv in.
import { decodeUtf8 } from "../../core/xml/index.ts";

export interface ListText {
  readonly text: string;
  readonly as: "UTF-8" | "UTF-16" | "Windows-1252";
  /** A word whose letters Windows-1252 gives, by which a person sees whether that reading is right. */
  readonly odd: string | null;
}

/** Of bytes with no mark, whether every other one is empty, as UTF-16 writes plain letters; which half is. */
function wideOf(bytes: Uint8Array): "utf-16le" | "utf-16be" | null {
  const n = Math.min(bytes.length, 4096) & ~1;
  if (n < 4) return null;
  const empty = [0, 0];
  for (let k = 0; k < n; k++) if (bytes[k] === 0) empty[k & 1] = (empty[k & 1] ?? 0) + 1;
  const [even = 0, odd = 0] = empty.map((x) => x / (n / 2));
  if (odd > 0.4 && even < 0.1) return "utf-16le";
  return even > 0.4 && odd < 0.1 ? "utf-16be" : null;
}

const marked = (bytes: Uint8Array, ...mark: number[]): boolean => mark.every((b, k) => bytes[k] === b);

/** The file's letters, or null for bytes that are no text. */
export function listText(bytes: Uint8Array): ListText | null {
  const wide = marked(bytes, 0xff, 0xfe) ? "utf-16le" : marked(bytes, 0xfe, 0xff) ? "utf-16be" : wideOf(bytes);
  if (wide !== null) return plain({ text: new TextDecoder(wide).decode(bytes), as: "UTF-16", odd: null });
  const own = decodeUtf8(bytes, marked(bytes, 0xef, 0xbb, 0xbf) ? 3 : 0);
  if (own !== null) return plain({ text: own, as: "UTF-8", odd: null });
  const text = new TextDecoder("windows-1252").decode(bytes);
  return plain({ text, as: "Windows-1252", odd: /[\p{L}\p{N}'-]*[^\u0000-\u007f][^\s,;"|]*/u.exec(text)?.[0] ?? null });
}

/** Whether the bytes are rows of plain values: letters, and no web page or other markup, which begins with <. */
export function isPlainList(bytes: Uint8Array): boolean {
  const text = listText(bytes)?.text;
  return text !== undefined && !/^\ufeff?\s*</u.test(text) && !/[\u0001-\u0008\u000e-\u001a]/u.test(text.slice(0, 4096));
}

const plain = (t: ListText): ListText | null => (t.text.includes("\u0000") ? null : t);
