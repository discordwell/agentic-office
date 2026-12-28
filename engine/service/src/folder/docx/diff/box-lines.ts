// A text box's line, ⟦text box: "…" · "…"⟧, a paragraph in each pair of quotes: words changed in the quotes are written
// in the box (set_box, core constructs/box.ts), in the body, a header or footer, and a table's cell. A link there,
// [words](address), takes other words and another address. A paragraph that holds a field or a picture, or stands in a
// table, keeps its words, and no paragraph and no link is added or taken out.
import type { InlineToken, OpaqueBlock } from "@agentic-office/contracts";
import type { LineAt } from "@agentic-office/contracts/folder";
import { targetsIn, wordsAlone } from "@agentic-office/contracts/marks";
import type { AnchorId, BoxWords, DocOp } from "@agentic-office/types";
import type { BaseEntry, BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import { readOnly, type Refusal } from "./problems.ts";
import type { Seq } from "./seq.ts";

const BOX = /^⟦text box: "(.*)"(?: · kept as is)?⟧$/su;
/** Signs a text line writes a look with, which a box's quotes would print. */
const LOOK = /\*\*|~~|<\/?(?:u|sup|sub)>/u;

/** What stands between two paragraphs of a text box's line. */
const NEXT = '" · "';

/** The words in a text box's quotes, a paragraph each; null for any other line. */
export const quotesIn = (raw: string): string[] | null => BOX.exec(raw)?.[1]?.split(NEXT) ?? null;

/** A text box's line with `now` in its quotes. */
export const withQuotes = (raw: string, now: readonly string[]): string =>
  raw.replace((quotesIn(raw) ?? []).join(NEXT), () => now.join(NEXT));

const isBox = (b: BaseEntry["block"] | undefined): b is OpaqueBlock =>
  b?.kind === "opaque" && b.plain !== undefined;

/** What the agent's line of a text box writes in it, or why it cannot; null where it writes nothing. */
export function boxRead(
  b: BaseEntry["block"] | undefined,
  was: string,
  now: string,
): { readonly words: readonly BoxWords[] } | { readonly refused: Refusal } | null {
  const [had, has] = [quotesIn(was), quotesIn(now)];
  if (!isBox(b) || had === null || has === null || was === now) return null;
  const said = (words: string) => ({ refused: readOnly(`{${b.anchor}} is a text box: ${words}`) });
  if (had.length !== has.length)
    return said(
      `its line quotes ${had.length} of its paragraphs, each in its own "…" with " · " between, and a save adds none and takes none out: change the words in the quotes, "" for a paragraph left empty.`,
    );
  const words = has.flatMap((text, k) =>
    text === had[k] ? [] : [{ paragraph: k + 1, was: had[k] ?? "", text }],
  );
  const held = words.find((w) => b.plain?.includes(w.paragraph - 1) !== true);
  if (held !== undefined)
    return said(
      `"${held.was}" stands there with a field, a picture or a table, which a save keeps with its words: leave those as they were, and say in your reply that they are changed in Word.`,
    );
  const links = words.find((w) => w.text !== "" && targetsIn(w.text).length !== targetsIn(w.was).length);
  if (links !== undefined)
    return said(
      targetsIn(links.text).length > targetsIn(links.was).length
        ? "a save gives a link there another address, and makes no new one: write the words without [ ]( ), and say in your reply that their link is made in Word."
        : `a save gives a link there other words and another address, and takes none off: keep each link of "${links.was}" as [words](address), and say in your reply that it is taken off in Word.`,
    );
  if (words.some((w) => LOOK.test(wordsAlone(w.text)) && !LOOK.test(wordsAlone(w.was))))
    return said("the words in its quotes are plain, and ** or a tag there would be printed: write the words alone.");
  return words.length === 0 ? null : { words };
}

const boxOp = (anchor: AnchorId, words: readonly BoxWords[]): DocOp => ({ op: "set_box", anchor, words });

/** The changes of a file's text box lines that kinds.ts let pass. */
export function boxLines(seq: Seq, out: Collect): void {
  for (const e of seq.entries) {
    if (e.refused || e.base === null || e.line.kind !== "fixed" || e.base.line.kind !== "fixed") continue;
    if (e.line.raw === e.base.line.raw) continue;
    const read = boxRead(e.base.block, e.base.line.raw, e.line.raw);
    if (read === null || !("words" in read)) continue;
    const { anchor } = e.base;
    const ops = [boxOp(anchor, read.words)];
    out.change(out.key(e.line.at), { c: "format", anchor, at: e.line.at, ops });
  }
}

type Part = readonly InlineToken[];
/** A cell's paragraph that is one token alone, as an object of its own is; "" for any other. */
export const tokenOf = (p: Part | undefined): string => {
  const [t, ...more] = p ?? [];
  return t?.t === "atom" && more.length === 0 ? t.token : "";
};

/** A cell's paragraphs in the base and in the agent's line, each of the agent's with the anchor it names. */
export interface CellParts {
  readonly view: BaseView;
  readonly ids: readonly AnchorId[];
  readonly base: readonly Part[];
  readonly now: readonly Part[];
  readonly nowIds: readonly (AnchorId | null)[];
  readonly at: LineAt;
}

/** The objects of one kind a cell shows, the base's (b) beside the agent's (n), by anchor, else in order. */
export function pairedObjects(
  p: CellParts,
  is: (token: string) => boolean,
): { readonly b: number; readonly n: number; readonly anchor: AnchorId }[] {
  const at = (parts: readonly Part[]): number[] =>
    parts.flatMap((x, k) => (is(tokenOf(x)) ? [k] : []));
  const [had, has] = [at(p.base), at(p.now)];
  if (had.length !== has.length) return [];
  return has.flatMap((n, k) => {
    const named = p.ids.indexOf(p.nowIds[n] as AnchorId);
    const b = named < 0 ? (had[k] ?? -1) : named;
    const anchor = p.ids[b];
    return anchor === undefined ? [] : [{ b, n, anchor }];
  });
}

/** A cell's paragraphs with each text box whose words changed as the base has it, its change told and written. */
export function cellBoxes<P extends CellParts>(
  p: P,
  key: number,
  out: Collect,
  refused: Refusal[],
): P {
  const now = [...p.now];
  for (const { b, n, anchor } of pairedObjects(p, (token) => quotesIn(token) !== null)) {
    const read = boxRead(p.view.base.blocks.get(anchor)?.block, tokenOf(p.base[b]), tokenOf(p.now[n]));
    if (read === null) continue;
    now[n] = p.base[b] ?? [];
    if ("refused" in read) refused.push(read.refused);
    else out.change(key, { c: "format", anchor, at: p.at, ops: [boxOp(anchor, read.words)] });
  }
  return { ...p, now };
}
