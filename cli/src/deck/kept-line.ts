// A piece line a save did not write, put back onto the new layout. The save may have changed the piece itself (a
// table frame refit to its rows, a placeholder a layout change moved, a column's width a written fact set), so the
// line kept is the fresh one with the agent's own edits on it: each box number, editable fact and the words take the
// agent's where the agent changed them from the line the folder showed and the save did not, else the fresh line's.
// The facts the folder only shows come from the fresh line, and so does a table's h, which a save refuses only where
// its rows' text needs more. The only difference left is what the agent wrote that a save can write.
import { CENTRE } from "@agentic-office/service/ao/deck";

interface Parts {
  /** The indent, anchor and label: everything before the box. */
  readonly lead: string;
  readonly box: readonly [string, string, string, string];
  readonly facts: readonly string[];
  /** The `: words` after the facts as written, or "" when the line holds none. */
  readonly words: string;
}

const PLACE = `(-?\\d+(?:\\.\\d+)?|${CENTRE})`;
const LINE = new RegExp(
  `^(\\s*\\{[a-z0-9]+\\} .*?) · x ${PLACE} y ${PLACE} w (\\d+(?:\\.\\d+)?) h (\\d+(?:\\.\\d+)?)(.*)$`,
  "u",
);

function partsOf(line: string): Parts | null {
  const m = LINE.exec(line);
  if (m === null) return null;
  const tail = m[6] ?? "";
  const colon = tail.indexOf(": ");
  const end = colon >= 0 ? colon : tail.endsWith(":") ? tail.length - 1 : tail.length;
  return {
    lead: m[1] ?? "",
    box: [m[2] ?? "", m[3] ?? "", m[4] ?? "", m[5] ?? ""] as const,
    facts: tail
      .slice(0, end)
      .split(" · ")
      .filter((f) => f !== ""),
    words: tail.slice(end),
  };
}

/** The facts a line may change (diff-piece.ts reads each), by what each sets; any other fact the folder only shows. */
const EDITABLE: readonly (readonly [string, RegExp])[] = [
  ["size", /^text \d/u],
  ["widths", /^widths /u],
  ["cell fills", /^cell fills /u],
  ["cell text", /^cell text /u],
  ["words", /^words [^\s,]+(?:, [^\s,]+)* on /u],
  ["fill", /^fill \S+$/u],
  ["header", /\bno header row marked\b/u],
];
export const NEAR: RegExp = /^words (?:drawn|over|under) /u;
export const kindOf = (fact: string): string | null =>
  NEAR.test(fact) ? null : (EDITABLE.find(([, re]) => re.test(fact))?.[0] ?? null);
const factOf = (p: Parts, kind: string): string | undefined =>
  p.facts.find((f) => kindOf(f) === kind);

/** A table's line, whose h is its rows' height after the save, the fresh line's, whatever h was refused. */
const TABLE = /(?:\} | · )table \d+ × \d+$/u;

/** The agent's where the agent changed it and the save did not; else the fresh one. */
const pick = <T>(base: T, mine: T, fresh: T): T => (mine !== base && fresh === base ? mine : fresh);

function factsOf(base: Parts, mine: Parts, fresh: Parts): string[] {
  const picked = new Map(
    EDITABLE.map(([kind]) => [
      kind,
      pick(factOf(base, kind), factOf(mine, kind), factOf(fresh, kind)),
    ]),
  );
  const out = fresh.facts.flatMap((f) => {
    const kind = kindOf(f);
    return kind === null ? [f] : (picked.get(kind) ?? []);
  });
  // A fact the agent added that the fresh line has no kind of goes after the fact before it on the agent's line.
  for (const [i, f] of mine.facts.entries()) {
    const kind = kindOf(f);
    if (kind === null || picked.get(kind) !== f || out.includes(f)) continue;
    const prior = mine.facts[i - 1];
    const at =
      prior === undefined ? -1 : out.findIndex((x) => x === prior || kindOf(x) === kindOf(prior));
    out.splice(at < 0 ? out.length : at + 1, 0, f);
  }
  return out;
}

/**
 * The line a new piece's add wrote, as the base of the agent's line of it: its box and words as the agent wrote them,
 * and each fact the agent wrote as the fresh line holds it, so only a fact the save did not write differs from it.
 */
const madeBase = (m: Parts, f: Parts): Parts => ({
  ...m,
  facts: m.facts.flatMap((x) => {
    const kind = kindOf(x);
    const now = kind === null ? undefined : factOf(f, kind);
    return now === undefined ? [] : [now];
  }),
});

/**
 * The agent's piece line `mine`, not written, laid onto `fresh`, the new layout's line of the same piece, against
 * `base`, the line the folder showed before the save, or, for a piece the save made (no such line), the line its add
 * wrote; `mine` as it is when one of them is no piece line with a box.
 */
export function keptPieceLine(base: string | undefined, mine: string, fresh: string): string {
  const [m, f] = [partsOf(mine), partsOf(fresh)];
  const b = base === undefined ? (m === null || f === null ? null : madeBase(m, f)) : partsOf(base);
  if (b === null || m === null || f === null) return mine;
  const box = (i: 0 | 1 | 2 | 3): string =>
    i === 3 && TABLE.test(f.lead) ? f.box[3] : pick(b.box[i], m.box[i], f.box[i]);
  const facts = factsOf(b, m, f).map((x) => ` · ${x}`);
  const words = pick(b.words, m.words, f.words);
  return `${pick(b.lead, m.lead, f.lead)} · x ${box(0)} y ${box(1)} w ${box(2)} h ${box(3)}${facts.join("")}${words}`;
}
