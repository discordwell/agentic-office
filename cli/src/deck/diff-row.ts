// New lines among a group's members: a group holds no paragraphs, so each run of lines with no anchor after a member
// adds that many pieces to the row the member ends, through the engine's row add (deck.place `row`): each new piece a
// copy of the row's last a step on, the row keeping its span, and what is drawn against it in the group rescaled with
// it. The row is the members of the member's size along its line. A line with a box of its own is a copy of the member
// above it at that box, nothing else moved (deck.place `copy`).
import { pieceHeadOf, type InchBox, type PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, sameInch, type Change, type Problem } from "./change.ts";

interface RowCtx {
  readonly file: string;
  readonly slide: string;
  /** Each piece's name in the file, by anchor. */
  readonly names: ReadonlyMap<string, string>;
}

/** The base's members of `m`'s size on its line, in order along it; empty when it has no neighbour so. */
function rowOf(members: readonly PieceNode[], m: PieceNode): PieceNode[] {
  const b = m.box;
  if (b === null) return [];
  const sized = members.filter(
    (x) => x.anchor !== null && x.box !== null && sameInch(x.box.w, b.w) && sameInch(x.box.h, b.h),
  );
  const across = sized.filter((x) => sameInch(x.box?.y ?? 0, b.y));
  const down = sized.filter((x) => sameInch(x.box?.x ?? 0, b.x));
  const row = across.length >= down.length ? across : down;
  const key = across.length >= down.length ? "x" : "y";
  return row.length < 2 ? [] : [...row].sort((p, r) => (p.box?.[key] ?? 0) - (r.box?.[key] ?? 0));
}

/**
 * A new line's words: after its `: ` when it is written as a piece line, none for a piece line with a box and no
 * words (a copy of a rule or a marker), else the whole line.
 */
export function wordsOf(text: string): string {
  const head = pieceHeadOf(text);
  return head.text ?? (head.box === null ? text : "");
}

/**
 * A new line's own box: one no member's line holds as the folder now shows it. A copy of a member's line whole joins
 * its row; a line moved with the rest of the save's boxes is judged on the boxes the save writes.
 */
function ownBox(text: string, members: readonly PieceNode[]): InchBox | null {
  const b = pieceHeadOf(text).box;
  if (b === null) return null;
  const copied = members.some(
    (m) =>
      m.box !== null &&
      sameInch(m.box.x, b.x) &&
      sameInch(m.box.y, b.y) &&
      sameInch(m.box.w, b.w) &&
      sameInch(m.box.h, b.h),
  );
  return copied ? null : b;
}

const kindOf = (label: string): string => label.replace(/ ".*"$/u, "").trim();

/** Inside the box, to the hundredth of an inch the folder prints. */
const within = (b: InchBox, g: InchBox): boolean =>
  b.x >= g.x - 0.005 &&
  b.y >= g.y - 0.005 &&
  b.x + b.w <= g.x + g.w + 0.005 &&
  b.y + b.h <= g.y + g.h + 0.005;

/**
 * A new line with its own box among a group's members: a copy of the member above it at that box, holding the line's
 * words, with nothing else moved (deck.place `copy`).
 */
function boxedCopy(
  c: RowCtx,
  group: PieceNode,
  above: PieceNode | undefined,
  x: { readonly text: string; readonly line: number },
  box: InchBox,
  problems: Problem[],
): Change[] {
  const a = group.anchor ?? "";
  const at = { file: c.file, line: x.line };
  const head = pieceHeadOf(x.text);
  const from = above?.anchor ?? null;
  if (above === undefined || from === null || kindOf(head.label) !== kindOf(above.label)) {
    problems.push({
      at,
      why: `a new member at its own box is a copy of the member line above it${from === null ? "" : `, {${from}} ${kindOf(above?.label ?? "")}`}: write it under a member of its kind`,
    });
    return [];
  }
  const g = group.box;
  if (g !== null && !within(box, g)) {
    problems.push({
      at,
      why: `a new member stays inside {${a}}'s box, x ${g.x.toFixed(2)} y ${g.y.toFixed(2)} w ${g.w.toFixed(2)} h ${g.h.toFixed(2)}: to put a piece at this box, write its line at the slide's top level`,
    });
    return [];
  }
  const words = head.text ?? "";
  const where = `x ${box.x.toFixed(2)} y ${box.y.toFixed(2)} w ${box.w.toFixed(2)} h ${box.h.toFixed(2)}`;
  return [
    change(
      at,
      `{${a}} takes a copy of {${from}} at ${where}${words === "" ? "" : `: ${q(words)}`}; nothing else moved`,
      "deck.place",
      {
        targets: [{ anchor: from, expect: c.names.get(from) ?? "" }],
        member: true,
        copy: { x: box.x, y: box.y, w: box.w, h: box.h, ...(words === "" ? {} : { text: words }) },
      },
      [a, from],
      c.slide,
    ),
  ];
}

export function rowAdds(c: RowCtx, base: PieceNode, now: PieceNode, problems: Problem[]): Change[] {
  const a = base.anchor ?? "";
  const runs = new Map<string, { readonly line: number; readonly texts: string[] }>();
  const copies: Change[] = [];
  for (const x of now.paras.filter((p) => p.anchor !== null))
    problems.push({
      at: { file: c.file, line: x.line },
      why: `{${x.anchor ?? ""}} is no member of this group: leave the member's own anchor, or write a new line with none`,
    });
  for (const x of now.paras.filter((p) => p.anchor === null)) {
    const above = now.members.filter((m) => m.anchor !== null && m.line < x.line).at(-1);
    const own = ownBox(x.text, now.members);
    if (own !== null) {
      copies.push(...boxedCopy(c, now, above, x, own, problems));
      continue;
    }
    const was = base.members.find((m) => m.anchor === above?.anchor);
    const row = was === undefined ? [] : rowOf(base.members, was);
    // The row takes the piece at its end, so only a line after its last member asks for that.
    if (row.length === 0 || row.at(-1) !== was) {
      problems.push({
        at: { file: c.file, line: x.line },
        why: `a group's new line with no box of its own adds a piece to a row of its members of one size at equal steps, after the last of them; {${above?.anchor ?? a}} ends no such row: give the line its box`,
      });
      continue;
    }
    const key = row.map((m) => m.anchor ?? "").join(",");
    const run = runs.get(key) ?? { line: x.line, texts: [] };
    run.texts.push(wordsOf(x.text));
    runs.set(key, run);
  }
  const adds = [...runs].map(([key, run]) => {
    const row = key.split(",");
    const words = run.texts.every((t) => t === "") ? "" : `: ${q(run.texts.join(" / "))}`;
    return change(
      { file: c.file, line: run.line },
      `{${a}}'s row of ${row.length} pieces takes ${run.texts.length === 1 ? "a piece" : `${run.texts.length} pieces`}${words}; the row keeps its span`,
      "deck.place",
      {
        targets: row.map((m) => ({ anchor: m, expect: c.names.get(m) ?? "" })),
        member: true,
        row: { add: run.texts },
      },
      [a, ...row],
      c.slide,
    );
  });
  return [...adds, ...copies];
}
