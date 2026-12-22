// The VML shapes that draw a sheet's notes: each one's place in the part's text, and its x:Row, x:Column and x:Anchor,
// which count from 0. VML is read as text: it need not be well formed.
export interface NoteShape {
  /** Its place in the part's text. */
  readonly from: number;
  readonly to: number;
  readonly body: string;
}

const SHAPE = /<((?:[\w.-]+:)?)shape\b(?:[^>"']|"[^"]*"|'[^']*')*>/gu;

export function noteShapes(text: string): NoteShape[] {
  const out: NoteShape[] = [];
  for (const m of text.matchAll(SHAPE)) {
    if (m[0].endsWith("/>")) continue;
    const close = `</${m[1] ?? ""}shape>`;
    const end = text.indexOf(close, m.index);
    if (end < 0) continue;
    const to = end + close.length;
    const body = text.slice(m.index, to);
    if (/ObjectType\s*=\s*["']Note["']/u.test(body)) out.push({ from: m.index, to, body });
  }
  return out;
}

/** The text of a shape's x:Row, x:Column or x:Anchor, and its place in the part's; null where it has none. */
export function boxField(
  shape: NoteShape,
  name: "Row" | "Column" | "Anchor",
): { readonly value: string; readonly from: number; readonly to: number } | null {
  const m = new RegExp(`(<(?:[\\w.-]+:)?${name}(?:\\s[^>]*)?>)([^<]*)(</(?:[\\w.-]+:)?${name}>)`, "u").exec(shape.body);
  if (m === null) return null;
  const from = shape.from + m.index + (m[1] ?? "").length;
  const value = m[2] ?? "";
  return { value, from, to: from + value.length };
}
