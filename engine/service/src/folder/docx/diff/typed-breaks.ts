// The spaces an agent types to set a new ↵ apart, "**Day** ↵ **Time**", taken off before the lines are compared: no
// words of the line, they would start the next line one space in. A break the file has itself keeps its spaces, and so
// do several after a new one, which indent the next line by hand.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderLine } from "@agentic-office/contracts/folder";
import { matchText, tokensMatchText } from "@agentic-office/contracts/marks";
import { readAttach } from "../parse/attach.ts";
import { asItWas, type BaseView } from "./base.ts";
import { mapped } from "./line.ts";
import { freshIn } from "./quotes.ts";
import { unitsOf, type Unit } from "./units.ts";

type Tokens = readonly InlineToken[];

const isSpace = (u: Unit | undefined): boolean => u?.kind === "text" && u.ch === " ";

/** The units of `now` that set a new break apart: the spaces before it, and one alone after it. */
function apart(base: Tokens | null, now: Tokens): Set<number> {
  const units = unitsOf(now);
  const out = new Set<number>();
  if (!units.some((u) => u.kind === "break")) return out;
  const fresh = base === null ? () => true : freshIn(base, now);
  units.forEach((u, i) => {
    if (u.kind !== "break" || !fresh(i)) return;
    for (let k = i - 1; isSpace(units[k]); k--) out.add(k);
    if (isSpace(units[i + 1]) && !isSpace(units[i + 2])) out.add(i + 1);
  });
  return out;
}

/** A paragraph without the spaces that set its new breaks apart, its text as typed, and which breaks lost some. */
interface Closed {
  readonly text: Tokens;
  readonly typed: string;
  readonly breaks: ReadonlySet<number>;
}

function closed(base: Tokens | null, now: Tokens): Closed {
  const drop = apart(base, now);
  const breaks = new Set<number>();
  let i = 0;
  let nth = 0;
  const left = (ts: Tokens): InlineToken[] =>
    ts.flatMap((t): InlineToken[] => {
      if (t.t === "link") return [{ ...t, children: left(t.children) }];
      if (t.t !== "text") {
        if (t.t === "line_break" && (drop.has(i - 1) || drop.has(i + 1))) breaks.add(nth);
        if (t.t === "line_break") nth++;
        i++;
        return [t];
      }
      const text = Array.from(t.text, (ch) => (drop.has(i++) ? "" : ch)).join("");
      return text === "" ? [] : [{ ...t, text }];
    });
  return { text: drop.size === 0 ? now : left(now), typed: tokensMatchText(now), breaks };
}

/** A new comment's ↳ line, the words it quotes of the line above read as that line's `paras` are. */
function quoted(raw: string, paras: readonly Closed[]): string {
  const fact = readAttach(raw);
  if (fact.k !== "new_comment" || !fact.quote.includes("↵")) return raw;
  const words = matchText(fact.quote);
  const on = paras.find((p) => p.breaks.size > 0 && p.typed.includes(words));
  if (on === undefined) return raw;
  let nth = on.typed.slice(0, on.typed.indexOf(words)).split("↵").length - 1;
  const quote = fact.quote.replace(/ *↵(?: (?! ))?/gu, (m) => (on.breaks.has(nth++) ? "↵" : m));
  return `comment on "${quote}"${fact.nth === undefined ? "" : ` #${fact.nth}`}: ${fact.text}`;
}

/**
 * The agent's lines without the spaces typed beside their new breaks. A paragraph without its anchor whose words are
 * one of the document's is that one, moved or its anchor left out, and stays as it reads.
 */
export function closeBreaks(
  view: BaseView,
  files: ReadonlyMap<string, readonly FolderLine[]>,
): Map<string, readonly FolderLine[]> {
  let words: ReadonlySet<string> | null = null;
  const own = (text: string): boolean => {
    words ??= new Set([...view.entries.values()].flatMap(({ line }) => (line.kind === "block" ? [tokensMatchText(line.text)] : [])));
    return words.has(text);
  };
  /** The paragraphs of the line read last, which the ↳ lines under it quote. */
  let above: readonly Closed[] = [];
  const read = (l: FolderLine): FolderLine => {
    if (l.kind === "attach") {
      const raw = quoted(l.raw, above);
      return raw === l.raw ? l : { ...l, raw };
    }
    above = [];
    const base = l.anchor === "new" ? undefined : view.entries.get(l.anchor)?.line;
    if (l.kind === "block") {
      if (base?.kind === "block" && base.text === l.text) return l;
      if (base === undefined && own(tokensMatchText(l.text))) return l;
      const para = closed(base?.kind === "block" ? base.text : null, l.text);
      above = [para];
      return { ...l, text: para.text };
    }
    if (l.kind !== "row" || (base?.kind === "row" && base.cells === l.cells)) return l;
    const was = base?.kind === "row" ? base.cells : [];
    const cells = l.cells.map((place, p) =>
      place.map((para, j) => closed(was[p]?.[j] ?? null, para)),
    );
    above = cells.flat();
    return { ...l, cells: cells.map((place) => place.map((c) => c.text)) };
  };
  return new Map(
    [...files].map(([path, lines]) => {
      above = [];
      return [path, asItWas(view, path, lines) ? lines : mapped(lines, read)];
    }),
  );
}
