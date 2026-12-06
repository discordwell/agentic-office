// The figures a block changed in place: a number, date or amount the turn wrote over another of its kind, where the
// words around them stayed. Any other figure that left or arrived is no change of a figure the card can name: a
// moved sentence, a deadline cut while another is added, or a typed list number the list now computes.
import type { ChangeCard } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";

const MONTH =
  "(?:January|February|March|April|May|June|July|August|September|October|November|December|" +
  "Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec)(?!\\p{L})\\.?";
const DAY = "\\d{1,2}(?:st|nd|rd|th)?(?!\\p{N})";
/** A date that names its month, whole: "16 July 2027", "July 16, 2027", "16 July" or "July 2027". */
const DATE = `${DAY} ${MONTH}(?: \\d{4})?|${MONTH} ${DAY}(?:,? \\d{4})?|${MONTH} \\d{4}`;
/** A figure: a date as one, or a number with its currency, separators and percent sign, or a date written with
 * digits, never the digits of a word such as a label "P2". */
const FIGURE = new RegExp(
  `(?<![\\p{L}\\p{N}])(?:${DATE}|[$€£]?\\d[\\d,.:/]*\\d%?|[$€£]?\\d%?)`,
  "gu",
);
const IS_DATE = new RegExp(`^(?:${DATE})$`, "u");
/** A replaced stretch with more other words than this on a side is a rewrite, not a figure written over. */
const AROUND = 2;

interface Token {
  readonly text: string;
  readonly figure: boolean;
}

/** A text as words and figures, a figure one token however many words it spans. */
function tokens(text: string): Token[] {
  const out: Token[] = [];
  let at = 0;
  const words = (s: string): void => {
    for (const w of s.split(/\s+/u)) if (w !== "") out.push({ text: w, figure: false });
  };
  for (const m of text.matchAll(FIGURE)) {
    words(text.slice(at, m.index));
    out.push({ text: m[0], figure: true });
    at = m.index + m[0].length;
  }
  words(text.slice(at));
  return out;
}

/** "date", "money", "percent" or "number": a figure is only written over by one of its kind. */
function kindOf(f: string): string {
  if (IS_DATE.test(f)) return "date";
  if (/^[$€£]/u.test(f)) return "money";
  return f.endsWith("%") ? "percent" : "number";
}

/** The stretches two token lists differ in, between tokens they share: [deleted, inserted]. */
function stretches(a: readonly Token[], b: readonly Token[]): [Token[], Token[]][] {
  const n = a.length;
  const m = b.length;
  const t: number[][] = Array.from({ length: n + 1 }, () => Array.from({ length: m + 1 }, () => 0));
  const at = (i: number, j: number): number => t[i]?.[j] ?? 0;
  for (let i = n - 1; i >= 0; i--)
    for (let j = m - 1; j >= 0; j--)
      (t[i] as number[])[j] =
        a[i]?.text === b[j]?.text ? at(i + 1, j + 1) + 1 : Math.max(at(i + 1, j), at(i, j + 1));
  const out: [Token[], Token[]][] = [];
  let cur: [Token[], Token[]] = [[], []];
  const close = (): void => {
    if (cur[0].length + cur[1].length > 0) out.push(cur);
    cur = [[], []];
  };
  let [i, j] = [0, 0];
  while (i < n || j < m) {
    if (i < n && j < m && a[i]?.text === b[j]?.text) {
      close();
      [i, j] = [i + 1, j + 1];
    } else if (j >= m || (i < n && at(i + 1, j) >= at(i, j + 1))) cur[0].push(a[i++] as Token);
    else cur[1].push(b[j++] as Token);
  }
  close();
  return out;
}

/** The figures of one block written over in place, each paired with the one of its kind that replaced it. */
export function figuresOf(
  anchor: AnchorId,
  before: string,
  after: string,
): ChangeCard["figures"][number][] {
  return stretches(tokens(before), tokens(after)).flatMap(([was, now]) => {
    const words = (ts: readonly Token[]): number => ts.filter((t) => !t.figure).length;
    if (words(was) > AROUND || words(now) > AROUND) return [];
    const gone = was.filter((t) => t.figure).map((t) => t.text);
    const came = now.filter((t) => t.figure).map((t) => t.text);
    return [...new Set(gone.map(kindOf))].flatMap((kind) => {
      const g = gone.filter((f) => kindOf(f) === kind);
      const c = came.filter((f) => kindOf(f) === kind);
      return g.length === c.length
        ? g.map((f, k) => ({ anchor, before: f, after: c[k] ?? "" }))
        : [];
    });
  });
}
