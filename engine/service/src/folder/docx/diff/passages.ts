// A passage typed in another language than the document's, several lines or one of many words, is marked in it before
// the lines are compared, as [lang fr-FR] at the head of each would, so Word checks its words in their own language. One
// judge tells it, by its sentences' small words (core/starters/language.ts). Names, single words and titles in quotes
// or italics tell nothing; a line that says its own language is left at its word; and a document whose own text is in
// the passage's language, though marked in another, stays as marked.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderLine, FolderNote, LineAt } from "@agentic-office/contracts/folder";
import { countried, isLangWord, tokensMatchText } from "@agentic-office/contracts/marks";
import { languageOfProse, languageOfWords, leansTo } from "../../../core/index.ts";
import { inLook } from "../parse/word-look.ts";
import { isPropertiesLine, readProperties } from "../render/properties.ts";
import { asItWas, isBody, type BaseView } from "./base.ts";
import { likeness } from "./cells.ts";

type Tokens = readonly InlineToken[];
type Row = Extract<FolderLine, { readonly kind: "row" }>;

/** Some words of the file: a line's, or a cell's, `k` by its place in the row. */
interface Piece {
  readonly at: LineAt;
  readonly k: number | null;
  readonly text: string;
  /** Typed in this save, with no language of their own. */
  readonly fresh: boolean;
}
/** Pieces in one language, which it marks them in. */
interface Passage {
  readonly pieces: readonly Piece[];
  readonly language: string;
}

/** A line of so many words is a passage alone. */
const MANY = 20;
/** The most words of a line that tells no language and stands inside a passage, as a heading or a name does. */
const FEW = 12;
/** Small words enough to lean to a language on one line, which its passage then holds to the whole test. */
const LEAN = 2;
const QUOTED = /["“„«‹][^"“”„«»‹›]{1,80}["”“»›]/gu;

const languageAt = (tokens: Tokens): string[] =>
  tokens.flatMap((t) => {
    if (t.t === "link") return languageAt(t.children);
    return "look" in t && t.look?.lang !== undefined ? [t.look.lang] : [];
  });

/** A paragraph's words but those in italics and short ones in quotes, as a title is written. */
function prose(tokens: Tokens): string {
  const words = (ts: Tokens): string =>
    ts
      .map((t) =>
        t.t === "link" ? words(t.children) : t.t === "text" && !t.marks.includes("i") ? t.text : " ",
      )
      .join("");
  return words(tokens).replace(QUOTED, " ");
}

const countOf = (text: string): number => text.match(/\p{L}+/gu)?.length ?? 0;
const primary = (tag: string): string => {
  const [first = ""] = tag.toLowerCase().split("-");
  return first === "no" || first === "nn" ? "nb" : first;
};

/** The passages in a run of pieces that stand one under another, `own` the document's language. */
function passagesIn(pieces: readonly Piece[], own: string): Passage[] {
  const out: Passage[] = [];
  const lean = pieces.map((p) => (p.fresh ? languageOfWords(p.text, LEAN) : null));
  let from = 0;
  for (let i = 0; i < pieces.length; i++) {
    const tag = lean[i] ?? null;
    if (tag === null || tag === own) continue;
    let leaning = 1;
    // The last line one way from the line `i` that is of the passage: those between may be a heading or a name.
    const reach = (step: 1 | -1, stop: number): number => {
      let last = i;
      for (let j = i + step; j !== stop; j += step) {
        const p = pieces[j];
        if (p?.fresh !== true) break;
        if (leansTo(p.text, tag)) [last, leaning] = [j, leaning + 1];
        else if ((lean[j] ?? null) !== null || countOf(p.text) > FEW) break;
      }
      return last;
    };
    const [start, end] = [reach(-1, from - 1), reach(1, pieces.length)];
    const held = pieces.slice(start, end + 1);
    const text = held.map((p) => p.text).join("\n");
    if ((leaning > 1 || countOf(text) >= MANY) && languageOfProse(text) === tag)
      out.push({ pieces: held, language: tag });
    [i, from] = [end, end + 1];
  }
  return out;
}

/** The passages of a table's rows: the whole of a new table's words, else column by column, as a translation stands. */
function passagesOf(rows: readonly (readonly Piece[])[], own: string): Passage[] {
  const all = rows.flat();
  const whole = languageOfProse(all.map((p) => p.text).join("\n"));
  const said = all.map((p) => languageOfWords(p.text, LEAN));
  if (whole !== null && whole !== own && all.every((p, i) => p.fresh && (said[i] ?? whole) === whole))
    return [{ pieces: all.filter((p) => countOf(p.text) > 0), language: whole }];
  const width = Math.max(0, ...rows.map((r) => r.length));
  return Array.from({ length: width }, (_, k) =>
    passagesIn(rows.flatMap((r) => r.filter((p) => p.k === k)), own),
  ).flat();
}

/** Whether words typed over `was` are others: a line rewritten in another language keeps few of its own. */
const others = (was: string | null, now: string): boolean => was === null || likeness(was, now) < 0.5;

const joined = (paras: readonly Tokens[]): string => paras.map(tokensMatchText).join("\n");

/** The document's language, as styles.md's last line names it, that of its Latin words first; null for none. */
function languageOf(styles: string | undefined): string | null {
  const line = (styles ?? "").split("\n").findLast(isPropertiesLine);
  const tag = line === undefined ? undefined : readProperties(line)?.language?.split(",")[0]?.trim();
  return tag === undefined || tag === "" ? null : tag;
}

/** The body's lines, the words of each passage in another language than `styles` names marked in it. */
export function markPassages(
  view: BaseView,
  files: ReadonlyMap<string, readonly FolderLine[]>,
  styles: string | undefined,
  notes: FolderNote[],
): ReadonlyMap<string, readonly FolderLine[]> {
  const document = languageOf(styles);
  if (document === null) return files;
  const own = primary(document);
  const entries = [...view.entries.values()].filter((e) => e.group === "body").map((e) => e.line);
  let words: ReadonlySet<string> | null = null;
  const held = (text: string): boolean => {
    words ??= new Set(entries.flatMap((l) => (l.kind === "block" ? [tokensMatchText(l.text)] : [])));
    return words.has(text);
  };
  const lineWas = (l: FolderLine): FolderLine | undefined =>
    l.kind === "attach" || l.anchor === "new" ? undefined : view.entries.get(l.anchor)?.line;
  const linePiece = (l: Extract<FolderLine, { readonly kind: "block" }>): Piece => {
    const was = lineWas(l);
    if (was?.kind === "block" && was.text === l.text) return { at: l.at, k: null, text: "", fresh: false };
    const text = tokensMatchText(l.text);
    const typed = l.anchor === "new" ? !held(text) : others(was?.kind === "block" ? tokensMatchText(was.text) : null, text);
    const says = l.meta.some(isLangWord) || languageAt(l.text).length > 0;
    return { at: l.at, k: null, text: prose(l.text), fresh: typed && !says };
  };
  const cellPieces = (l: Row): Piece[] => {
    const was = lineWas(l);
    if (was?.kind === "row" && was.cells === l.cells) return l.cells.map((_, k) => ({ at: l.at, k, text: "", fresh: false }));
    return l.cells.map((cell, k): Piece => {
      const before = was?.kind === "row" ? joined(was.cells[k] ?? []) : null;
      const fresh = others(before, joined(cell)) && cell.every((p) => languageAt(p).length === 0);
      return { at: l.at, k, text: cell.map(prose).join("\n"), fresh };
    });
  };
  const found: Passage[] = [];
  for (const [path, lines] of files) {
    if (!isBody(path) || asItWas(view, path, lines)) continue;
    let blocks: Piece[] = [];
    let rows: Piece[][] = [];
    const close = (): void => {
      // A passage is of new words alone.
      if (blocks.some((p) => p.fresh)) found.push(...passagesIn(blocks, own));
      if (rows.some((r) => r.some((p) => p.fresh))) found.push(...passagesOf(rows, own));
      [blocks, rows] = [[], []];
    };
    for (const l of lines) {
      if (l.kind === "attach" || (l.kind === "row" && l.nested === true)) continue;
      if (l.kind === "fixed" || (l.kind === "row" ? blocks : rows).length > 0) close();
      if (l.kind === "block") blocks.push(linePiece(l));
      else if (l.kind === "row") rows.push(cellPieces(l));
    }
    close();
  }
  if (found.length === 0) return files;
  // A document marked in another language than its text is in reads as one: its new lines stay as its old ones are.
  const text = entries.flatMap((l) =>
    l.kind === "block" ? [prose(l.text)] : l.kind === "row" ? l.cells.flat().map(prose) : [],
  );
  const spoken = languageOfWords(text.join("\n"));
  // A language the document marks some words in already is marked as there, fr-CA for one.
  const marked = [...entries, ...[...files.values()].flat()].flatMap((l) =>
    l.kind === "block"
      ? [...l.meta.filter(isLangWord).map((w) => w.slice("lang ".length)), ...languageAt(l.text)]
      : l.kind === "row"
        ? l.cells.flat().flatMap(languageAt)
        : [],
  );
  const tags = new Map<string, string>();
  const lineKey = (at: LineAt, k: number | null): string => `${at.file}:${at.line}:${k ?? ""}`;
  for (const { pieces, language } of found) {
    if (language === spoken) continue;
    const tag = marked.find((m) => primary(m) === language) ?? countried(language);
    for (const p of pieces) tags.set(lineKey(p.at, p.k), tag);
    for (const line of new Set(pieces.map((p) => p.at)))
      notes.push({ note: "passage_language", at: line, language: tag, document });
  }
  const mark = (l: FolderLine): FolderLine => {
    if (l.kind === "row") {
      const cells = l.cells.map((cell, k) => {
        const tag = tags.get(lineKey(l.at, k));
        return tag === undefined ? cell : cell.map((p) => inLook(p, { look: { lang: tag }, marks: [] }));
      });
      return { ...l, cells };
    }
    const tag = l.kind === "block" ? tags.get(lineKey(l.at, null)) : undefined;
    return l.kind !== "block" || tag === undefined ? l : { ...l, meta: [...l.meta, `lang ${tag}`] };
  };
  return tags.size === 0
    ? files
    : new Map([...files].map(([path, lines]) => [path, isBody(path) ? lines.map(mark) : lines]));
}
