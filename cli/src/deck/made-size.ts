// A size set on words of several, as the save made it: the line read back shows the smallest and the largest, and the
// receipt's line of the change says both, with how to give all the words one size instead.
import type { Change } from "./change.ts";
import type { DeckBase, Layout } from "./folder.ts";
import type { Sent } from "./send.ts";
import { sizeFact, TEXT_SIZE } from "./text-size.ts";

/** The size fact on the line that heads an anchor's piece, in a slide file of `texts`. */
function sizeOn(texts: Iterable<string>, anchor: string): string | undefined {
  const head = new RegExp(`^ *\\{${anchor}\\} .*$`, "mu");
  for (const text of texts) {
    const line = head.exec(text)?.[0];
    if (line !== undefined) return sizeFact((line.split(": ")[0] ?? "").split(" · "));
  }
  return undefined;
}

interface Several {
  readonly anchor: string;
  /** The size asked for, and the smallest and the largest the piece's line shows now. */
  readonly size: number;
  readonly now: string;
}

/** What a size set on a standing piece's words came to, where they still have several; null for any other change. */
function severalIn(c: Change, slides: readonly string[]): Several | null {
  const [target] = Array.isArray(c.op.targets) ? (c.op.targets as readonly { anchor?: unknown }[]) : [];
  if (c.op.upTo !== "in proportion" || typeof target?.anchor !== "string") return null;
  const { anchor } = target;
  const now = sizeOn(slides, anchor);
  const { size } = c.op.set as { readonly size: number };
  return now === undefined || TEXT_SIZE.test(now) ? null : { anchor, size, now };
}

/**
 * The written changes, each size set on words of several saying the sizes they had and have; one that most of the words
 * have already changed nothing, and is refused with what gives them all that size.
 */
export function withMadeSizes(sent: Sent, base: DeckBase, layout: Layout): Sent {
  const slides = [...layout.files.values()].map((f) => f.text);
  const said = (c: Change): Change => {
    const s = severalIn(c, slides);
    if (s === null) return c;
    const was = sizeOn(Object.values(base.files), s.anchor);
    const sizes = `${was === undefined ? "text set to" : `${was} →`} ${s.now.slice("text ".length)}`;
    const one = `\`text ${s.size}–${s.size} pt\` gives all its words one size`;
    return { ...c, what: `{${s.anchor}} ${sizes}, its sizes kept in proportion (${one})` };
  };
  const stays = (c: Change): Sent["refused"] => {
    const s = severalIn(c, slides);
    if (s === null) return [];
    const ways = `write \`text ${s.size}–${s.size} pt\` to give them all that size, or a smallest and a largest size`;
    return [{ change: c, why: `it stays ${s.now}, as most of its words are ${s.size} pt already: ${ways}` }];
  };
  return {
    ...sent,
    written: sent.written.map(said),
    unchanged: sent.unchanged.filter((c) => severalIn(c, slides) === null),
    refused: [...sent.refused, ...sent.unchanged.flatMap(stays)],
  };
}
