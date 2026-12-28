// A line typed with a number among paragraphs the document numbers by hand, "3. Plums" under the plain line "2. Pears":
// the number that goes on from the nearest one of its form above it, or, over the first of them, the one before it. It
// is numbered by hand as they are, its number its words, and a new one is like that line, its number parted from the
// words as there, by a space or a tab; read as a list's item it stood beside them with another indent, in a list of
// one. Any other typed number starts or joins a list (lists.ts), as does one under a list's own numbered item.
import type { InlineToken } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { tagOf } from "./block.ts";
import { LIKE } from "./faces.ts";
import type { BlockLine } from "./line.ts";
import {
  followsOn,
  headingTagged,
  kindOfLabel,
  sameForm,
  shownLabel,
  tagKind,
  withoutTypedLabel,
} from "./lists.ts";
import { isOwn, type Entry, type Seq } from "./seq.ts";

/** A plain line's typed number, whether a tab follows it, and its words. */
interface Numbered {
  readonly label: string;
  readonly tab: boolean;
  readonly rest: readonly InlineToken[];
}
/** The line of the document that numbers by hand, which a line read so is like. */
interface Hand extends Numbered {
  readonly like: AnchorId;
  readonly likeTab: boolean;
}

const TAB: InlineToken = { t: "tab" };

function numberOn(line: Entry["line"] | undefined): Numbered | null {
  if (line?.kind !== "block" || line.marker !== null || line.label !== null) return null;
  const typed = withoutTypedLabel(line.text);
  if (typed === null || typed.kind !== "number") return null;
  const [first, second] = line.text;
  const tab = first?.t === "text" && first.text === typed.label && second?.t === "tab";
  return { label: typed.label, tab, rest: typed.text };
}

/** A line that becomes a numbered item for the number typed on it (lists.ts), unless it is numbered by hand. */
function asks(e: Entry): Numbered | null {
  if (e.refused || e.line.kind !== "block" || headingTagged(e.line)) return null;
  if (e.base !== null && (e.base.line.kind !== "block" || e.base.line.marker !== null)) return null;
  return tagKind(tagOf(e.line.meta)) === null ? numberOn(e.line) : null;
}

/** Whether a numbered item of a list, the document's or typed as one, stands on the line. */
const numberedItem = (e: Entry): boolean =>
  e.line.kind === "block" &&
  e.line.marker?.m === "item" &&
  (kindOfLabel(shownLabel(e)) === "number" || withoutTypedLabel(e.line.text)?.kind === "number");

/**
 * The nearest line from entry `k` on, by `step`, with a number in `label`'s form: one numbered by hand, "list" for one
 * of a list, or null for none.
 */
function near(
  seq: Seq,
  hands: ReadonlyMap<number, Hand>,
  k: number,
  step: 1 | -1,
  label: string,
): Hand | "list" | null {
  for (let j = k + step; ; j += step) {
    const e = seq.entries[j];
    if (e === undefined) return null;
    const hand = hands.get(j);
    if (hand !== undefined && sameForm(label, hand.label)) return hand;
    if (numberedItem(e)) return "list";
    const typed = hand === undefined ? asks(e) : null;
    if (typed !== null && sameForm(label, typed.label)) return "list";
  }
}

/** The line as saved: its number its words, parted from the rest as on the line it is like. */
function asWords(line: BlockLine, own: Numbered, hand: Hand, fresh: boolean): BlockLine {
  const tab = own.tab || (fresh && hand.likeTab);
  const number = { t: "text", text: tab ? own.label : `${own.label} `, marks: [], signs: true } as const;
  const named = tagOf(line.meta) !== null || line.meta.some((m) => LIKE.test(m));
  return {
    ...line,
    meta: fresh && !named ? [...line.meta, `like {${hand.like}}`] : line.meta,
    text: [number, ...(tab ? [TAB] : []), ...own.rest],
  };
}

/** The lines the document numbers by hand, by entry. */
function handsOf(seq: Seq): Map<number, Hand> {
  return new Map(
    seq.entries.flatMap((e, k) => {
      const [was, now] = [numberOn(e.base?.line), e.refused ? null : numberOn(e.line)];
      if (was === null || now === null || e.base === null) return [];
      return [[k, { ...now, like: e.base.anchor, likeTab: was.tab }] as const];
    }),
  );
}

/** Each line of the body numbered by hand so; its words as saved go into `lines`, by "file:line". */
export function readHandNumbered(seq: Seq, lines: Map<string, readonly InlineToken[]>): void {
  if (seq.group !== "body" || !seq.entries.some((e) => !isOwn(e) && asks(e) !== null)) return;
  const hands = handsOf(seq);
  if (hands.size === 0) return;
  const own = new Map(
    seq.entries.flatMap((e, k) => {
      const typed = hands.has(k) ? null : asks(e);
      return typed === null ? [] : [[k, typed] as const];
    }),
  );
  const read = (k: number, typed: Numbered, hand: Hand): void => {
    const e = seq.entries[k] as Entry;
    e.line = asWords(e.line as BlockLine, typed, hand, e.base === null);
    hands.set(k, { ...typed, like: hand.like, likeTab: hand.likeTab });
    lines.set(`${e.line.at.file}:${e.line.at.line}`, (e.line as BlockLine).text);
  };
  for (const [k, typed] of own) {
    const above = near(seq, hands, k, -1, typed.label);
    if (above !== null && above !== "list" && followsOn(above.label, typed.label)) read(k, typed, above);
  }
  for (const [k, typed] of [...own].reverse()) {
    if (hands.has(k) || near(seq, hands, k, -1, typed.label) !== null) continue;
    const below = near(seq, hands, k, 1, typed.label);
    if (below !== null && below !== "list" && followsOn(typed.label, below.label)) read(k, typed, below);
  }
}
