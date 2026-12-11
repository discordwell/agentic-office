// The faults a reply must answer: each ⚑ overflow, words over or under another piece (the engine's overlap, a drawing's
// ink, a piece in front, a line more), words or ink past a slide's edge and a placeholder's text set under its body's
// size, by a key that stays while the fault does, with its size in inches where it has one.
// ao open keeps the file's own; each save's receipt ends with those new since then that the file still has, on every
// slide, and each it had that is now worse. Every slide is listed, since an earlier save may have left a fault on a
// slide this one did not change.
import { existsSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { readJson, writeAtomic, type Paths } from "@agentic-office/host/state";
import type { DeckBase } from "./folder.ts";
import { overlapsIn, reachOf, type Overlap } from "./overlaps.ts";
import { lineMoreIn } from "./unsure.ts";

interface Found extends Overlap {
  /** How far it runs over or past, or the move that clears it; null when its words name none. */
  readonly size: number | null;
}

const PIECE = /^ *(\{([a-z0-9]+)\} .*?) · x [\d.-]+ y /u;
const OVERFLOW = /^ *⚑ (?:overflows by (\d+\.\d\d) in|may overflow(?: by (\d+\.\d\d) in)?)/u;
const PAST = /(\d+\.\d\d) in past the (?:left|top|right|bottom) edge/gu;

/** A piece line's words or ink drawn past an edge (drawn.ts): of a picture with its ink named, the ink's alone. */
function pastOf(
  line: string,
): { readonly kind: string; readonly text: string; readonly by: number }[] {
  // A piece's own words follow its facts after ": ", which no fact holds.
  const facts = (line.split(": ")[0] ?? "").split(" · ");
  return facts.flatMap((f) => {
    if (!f.startsWith("words drawn at ") && !f.startsWith("drawn ")) return [];
    const ink = f.split("; its ink at ")[1];
    const by = [...(ink ?? f).matchAll(PAST)].map((m) => Number(m[1]));
    if (by.length === 0) return [];
    return [{ kind: f.startsWith("words") ? "words" : "ink", text: f, by: Math.max(...by) }];
  });
}

/** A look ⚑ of a placeholder's body text, "⚑ 18 pt; class body.1 is 24 pt": its own look, then its class's. */
const BODY =
  /^ *⚑ (.*?); class body\.\d+(?:@.*?)? is (.*?)(?: \(delete this line to put it back\))?$/u;
const SIZE = /(?:^| )(\d+(?:\.\d+)?) pt(?: |$)/u;

/** The size a look ⚑ sets a placeholder's body text at, under its class's; null when it sets none or no smaller. */
function underBody(line: string): { readonly set: number; readonly body: number } | null {
  const m = BODY.exec(line);
  const [set, body] = [m?.[1], m?.[2]].map((s) => Number(SIZE.exec(s ?? "")?.[1] ?? Number.NaN));
  return set !== undefined && body !== undefined && set < body ? { set, body } : null;
}

/**
 * A slide file's ⚑ overflows, its pieces' words or ink past an edge, and a placeholder whose body text is set under
 * its class's size, once a piece: fewer words keep it, as they keep words in their box (a table's text has a class of
 * its own, not a body's).
 */
function ownOf(text: string): Found[] {
  const out: Found[] = [];
  let piece: { readonly head: string; readonly anchor: string } | null = null;
  for (const [i, l] of text.split("\n").entries()) {
    const m = PIECE.exec(l);
    if (m !== null) {
      piece = { head: m[1] ?? "", anchor: m[2] ?? "" };
      for (const f of pastOf(l))
        out.push({
          piece: piece.head,
          key: `${piece.anchor}>${f.kind} past an edge`,
          text: f.text,
          line: i + 1,
          size: f.by,
        });
      continue;
    }
    const small = underBody(l);
    const key = `${piece?.anchor ?? ""}>text under its body size`;
    if (small !== null && piece !== null && !out.some((f) => f.key === key))
      out.push({
        piece: piece.head,
        key,
        text: `text ${small.set} pt, under the ${small.body} pt of its placeholder's body: fewer words keep that size`,
        line: i + 1,
        size: null,
      });
    const o = OVERFLOW.exec(l);
    if (o === null || piece === null) continue;
    const sure = o[1] !== undefined;
    out.push({
      piece: piece.head,
      key: `${piece.anchor}>${sure ? "overflows" : "may overflow"}`,
      text: l.trim(),
      line: i + 1,
      size: Number(o[1] ?? o[2] ?? 0),
    });
  }
  return out;
}

/** Every fault a slide file shows. */
const faultsIn = (text: string): Found[] => [
  ...ownOf(text),
  ...[...overlapsIn(text), ...lineMoreIn(text)].map((f) => ({ ...f, size: reachOf(f.text) })),
];

/** Each fault of a laid-out deck, by key, with its size. */
const sizesOf = (b: DeckBase): Map<string, number | null> =>
  new Map(
    b.slides.flatMap((s) => faultsIn(b.files[s.file] ?? "").map((f) => [f.key, f.size] as const)),
  );

const OpenedSchema = z.strictObject({
  schema: z.literal(1),
  faults: z.array(z.tuple([z.string(), z.nullable(z.number())])),
});
const openedPath = (p: Paths): string => join(p.state, "deck-opened.json");

/** The faults of the deck as ao open laid it out, kept until the folder is closed: the first open's stay. */
export function keepOpened(p: Paths, b: DeckBase): void {
  if (existsSync(openedPath(p))) return;
  writeAtomic(openedPath(p), `${JSON.stringify({ schema: 1, faults: [...sizesOf(b)] })}\n`);
}

/** The mark of a fault the file had at open: how much worse it is now, or null when it is not. */
function worse(was: number | null, now: number | null): string | null {
  if (was === null || now === null || now - was < 0.01) return null;
  return ` (${(now - was).toFixed(2)} in worse than at ao open)`;
}

/**
 * A save's last lines: each fault of the deck now laid out that is new since ao open or worse, on every slide; when
 * none is, one line that says so. `before`: the base the save started from, which stands for the open in a folder
 * whose state holds no open's faults.
 */
export function stillOpen(p: Paths, before: DeckBase, now: DeckBase): string[] {
  keepOpened(p, before);
  const had = new Map(readJson(openedPath(p), OpenedSchema)?.faults ?? []);
  const lines = now.slides.flatMap((s) =>
    faultsIn(now.files[s.file] ?? "").flatMap((f) => {
      const was = had.get(f.key);
      const mark = was === undefined ? "" : worse(was, f.size);
      return mark === null ? [] : [`- ${s.file} line ${f.line} ${f.piece}: ${f.text}${mark}`];
    }),
  );
  return lines.length === 0
    ? ["No fault new since ao open is left in the file."]
    : [
        "Faults new since ao open that the file still has, on any slide (a reply that calls the work done answers each one):",
        ...lines,
      ];
}
