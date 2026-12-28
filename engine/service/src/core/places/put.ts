// The words of a part's runs written over: some of a text's letters, a whole text, or a field with its markers, each
// place in the run it stood in, so in that run's look. A run that is left with nothing goes.
import { child, children, type Named } from "../wml/index.ts";
import { wAt, type W } from "../revisions/write/xml.ts";
import { elementRange, escapeText, type XmlSplice } from "../xml/index.ts";
import type { Atom } from "./words.ts";

/** What a file cannot hold: XML has no sign for them. */
const UNWRITTEN = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/gu;

/** The content of a run that shows these words: a line break and a tab as elements of their own. */
export function contentOf(w: W, words: string): string {
  return words
    .replace(/\r\n?/gu, "\n")
    .replace(UNWRITTEN, "")
    .split(/([\n\t])/u)
    .filter((x) => x !== "")
    .map((x) => (x === "\n" ? `<${w.el("br")}/>` : x === "\t" ? `<${w.el("tab")}/>` : `<${w.el("t")} xml:space="preserve">${escapeText(x)}</${w.el("t")}>`))
    .join("");
}

interface Cut {
  readonly from: number;
  readonly to: number;
  readonly words: string;
  /** They are words of a field's code. */
  readonly code: boolean;
}

export class Words {
  readonly #n: Named;
  readonly #cuts = new Map<Atom, Cut[]>();
  readonly #bared = new Map<number, Set<string>>();
  readonly #kept = new Set<number>();

  constructor(n: Named) {
    this.#n = n;
  }

  /** The letters from `from` to `to` of a text become `words`. */
  cut(a: Atom, from: number, to: number, words: string): void {
    this.#cuts.set(a, [...(this.#cuts.get(a) ?? []), { from, to, words, code: false }]);
  }

  /** The element goes, and `words` stand in its place; `code`: in the code of a field. */
  set(a: Atom, words: string, code = false): void {
    this.#cuts.set(a, [{ from: 0, to: a.text.length, words, code }]);
  }

  /** A property of a run, as its highlight, that goes. */
  bare(run: number, property: string): void {
    this.#bared.set(run, (this.#bared.get(run) ?? new Set()).add(property));
  }

  #written(a: Atom, words: string): string {
    const w = wAt(this.#n.t, a.run);
    if (this.#cuts.get(a)?.[0]?.code !== true || words === "") return contentOf(w, words);
    return `<${w.el("instrText")} xml:space="preserve">${escapeText(words.replaceAll(/["\n\t]/gu, " "))}</${w.el("instrText")}>`;
  }

  /** The run keeps its properties, whatever else asks for one to go. */
  keep(run: number): void {
    this.#kept.add(run);
  }

  splices(): XmlSplice[] {
    const n = this.#n;
    const texts = new Map([...this.#cuts].map(([a, cuts]) => [a.el, wordsAfter(a, cuts)] as const));
    const runs = Map.groupBy(this.#cuts.keys(), (a) => a.run);
    const gone = new Set([...runs.keys()].filter((run) => children(n, run).every((c) => n.name[c] === "w:rPr" || texts.get(c) === "")));
    return [
      ...[...gone].map((run) => ({ ...elementRange(n.t, run), text: "" })),
      ...[...this.#cuts.keys()].filter((a) => !gone.has(a.run)).map((a) => ({ ...elementRange(n.t, a.el), text: this.#written(a, texts.get(a.el) ?? "") })),
      ...[...this.#bared].flatMap(([run, names]) => {
        const rPr = gone.has(run) || this.#kept.has(run) ? -1 : child(n, run, "w:rPr");
        return rPr < 0 ? [] : children(n, rPr).flatMap((c) => (names.has(n.name[c] ?? "") ? [{ ...elementRange(n.t, c), text: "" }] : []));
      }),
    ];
  }
}

/** A text after the cuts made in it; a marker of a field shows nothing of its own. */
function wordsAfter(a: Atom, cuts: readonly Cut[]): string {
  const own = a.kind === "text" ? a.text : "";
  let [out, at] = ["", 0];
  for (const c of cuts.toSorted((x, y) => x.from - y.from)) {
    out += own.slice(at, c.from) + c.words;
    at = c.to;
  }
  return out + own.slice(at);
}
