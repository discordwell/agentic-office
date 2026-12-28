// A show operator written again with the letters it keeps where they are to stand, those taken out gone, and new ones
// among them. Its strings become one TJ array whose numbers set each letter in its place, whatever its font's widths,
// and the last number leaves the text matrix where the old operator left it, so what follows is drawn as before.
import { num } from "../fill/appearance.ts";
import type { DrawFont } from "../fill/fonts.ts";
import { advance, type Show, type TextState } from "../content/walk.ts";

/** New letters a show operator draws before its glyph `before`: each one's place along text space from its start. */
export interface PutLetters {
  readonly before: number;
  /** The font's name in the resources of the content, where it is not the operator's own. */
  readonly named: string | null;
  readonly font: DrawFont;
  readonly narrow: number;
  readonly letters: readonly { readonly code: number | null; readonly x: number }[];
}
export interface ShowChange {
  /** How far each glyph moves along text space; null for one taken out. */
  readonly moves: readonly (number | null)[];
  readonly puts: readonly PutLetters[];
}

/** The least a number of a TJ array moves a letter by, in thousandths of an em; less is a rounding's. */
const LEAST = 0.5;

/** A number the content already holds, written as it reads. */
export const exact = (n: number): string => n.toFixed(6).replace(/\.?0+$/u, "");
const hex = (n: number, digits: number): string => n.toString(16).padStart(digits, "0");

/** The strings and numbers of one TJ array, set letter by letter. */
class Strings {
  private readonly items: string[] = [];
  private run: number[] = [];
  /** Where the next letter would start. */
  pen: number;
  private readonly state: TextState;
  private readonly font: DrawFont;
  constructor(state: TextState, font: DrawFont, pen: number) {
    [this.state, this.font, this.pen] = [state, font, pen];
  }
  private flush(): void {
    if (this.run.length > 0)
      this.items.push(`<${this.run.map((c) => hex(c, this.font.twoByte ? 4 : 2)).join("")}>`);
    this.run = [];
  }
  to(x: number): void {
    const per = this.state.size * this.state.scale;
    const n = per === 0 ? 0 : (-(x - this.pen) * 1000) / per;
    if (Math.abs(n) < LEAST) return;
    this.flush();
    this.items.push(num(n));
    this.pen = x;
  }
  letter(code: number, x: number): void {
    this.to(x);
    this.run.push(code);
    this.pen += advance(this.state, this.font, code);
  }
  written(): string {
    this.flush();
    return this.items.length === 0 ? "" : `[${this.items.join("")}] TJ`;
  }
}

/** What the operator does before it shows: the next line's start, and the spaces `"` sets. */
function before(s: Show): string[] {
  if (s.op === "'") return ["T*"];
  if (s.op !== '"') return [];
  return [`${exact(s.state.wordSpace)} Tw ${exact(s.state.charSpace)} Tc T*`];
}

/** `name` as a content stream writes it. */
export const nameWritten = (name: string): string =>
  `/${[...new TextEncoder().encode(name)]
    .map((b) => (/[\w.+-]/u.test(String.fromCharCode(b)) ? String.fromCharCode(b) : `#${hex(b, 2)}`))
    .join("")}`;

/** The operator with `change` made, as the operators that take its place. */
export function rewritten(s: Show, change: ShowChange): string {
  const font = s.state.font;
  if (font === null) throw new Error("a show operator with no font is not written again");
  const out = before(s);
  let line = new Strings(s.state, font, 0);
  const put = (p: PutLetters): void => {
    const state = { ...s.state, scale: s.state.scale * p.narrow };
    const own = p.named === null;
    if (own && p.narrow === 1) {
      for (const l of p.letters) if (l.code !== null) line.letter(l.code, l.x);
      return;
    }
    out.push(line.written());
    const words = new Strings(state, p.font, line.pen);
    for (const l of p.letters) if (l.code !== null) words.letter(l.code, l.x);
    if (!own) out.push(`${nameWritten(p.named ?? "")} ${exact(s.state.size)} Tf`);
    if (p.narrow !== 1) out.push(`${num(state.scale * 100)} Tz`);
    out.push(words.written());
    if (p.narrow !== 1) out.push(`${exact(s.state.scale * 100)} Tz`);
    if (!own) out.push(`${nameWritten(font.name)} ${exact(s.state.size)} Tf`);
    line = new Strings(s.state, font, words.pen);
  };
  s.glyphs.forEach((g, k) => {
    for (const p of change.puts) if (p.before === k) put(p);
    const move = change.moves[k] ?? null;
    if (move !== null) line.letter(g.code, g.x + move);
  });
  for (const p of change.puts) if (p.before >= s.glyphs.length) put(p);
  line.to(s.width);
  out.push(line.written());
  return out.filter((x) => x !== "").join(" ");
}

/**
 * The operator without some of its glyphs, all it holds besides as it stands: one gap as wide as they were in the place
 * of each run of them. A number for each letter would tell by its width which it was.
 */
export function thinned(s: Show, gone: ReadonlySet<number>): string {
  const { font, size, scale } = s.state;
  if (font === null) throw new Error("a show operator with no font is not written again");
  const per = size * scale;
  const items: string[] = [];
  let run: number[] = [];
  let gap: number | null = null;
  const flush = (): void => {
    if (run.length > 0) items.push(`<${run.map((c) => hex(c, font.twoByte ? 4 : 2)).join("")}>`);
    run = [];
  };
  const shut = (to: number): void => {
    if (gap === null || per === 0) return;
    items.push(exact(((gap - to) * 1000) / per));
    gap = null;
  };
  // Letters and the numbers between them in the order they stand: a number between two that go is a part of the gap.
  const all = s.parts.flatMap((part, p): ({ readonly k: number } | { readonly n: number })[] => (part.t === "num" ? [{ n: part.v }] : s.glyphs.flatMap((g, k) => (g.part === p ? [{ k }] : []))));
  for (const x of all) {
    if ("n" in x) {
      if (gap !== null) continue;
      flush();
      items.push(exact(x.n));
      continue;
    }
    const g = s.glyphs[x.k];
    if (g === undefined) continue;
    if (gone.has(x.k)) {
      flush();
      gap ??= g.x;
      continue;
    }
    shut(g.x);
    run.push(g.code);
  }
  shut(s.width);
  flush();
  return [...before(s), `[${items.join(" ")}] TJ`].join(" ");
}
