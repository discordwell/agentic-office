// What the lines of a piece a save copied whole (whole-copy.ts) ask besides the copy: their words, facts, boxes, lines
// and rows that are not the copied piece's, laid onto the copy's own lines in the folder, each with the copy's anchors,
// for the save's next pass, which writes them as it writes any piece's lines. What the lines leave as the piece copied
// has it asks nothing (copy-asks.ts). A box that is the copied piece's on a line inside a group whose own line moved
// is the copy's there.
import { allPieces, parseSlide, type InchBox, type Known, type PieceNode } from "@agentic-office/service/ao/deck";
import { copyAsks } from "./copy-asks.ts";
import { pieceOnto } from "./copies.ts";
import type { CopyLines } from "./copy-lines.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";
import { anchoredAs, blockOf, boxOn } from "./like-lines.ts";
import { boxText } from "./refits.ts";
import type { Sent } from "./send.ts";

const anchorOf = (line: string): string => /^\s*\{([a-z0-9]+)\}/u.exec(line)?.[1] ?? "";
const NUM = "-?\\d+(?:\\.\\d+)?";
const BOX = new RegExp(`x (?:${NUM}|\\w+) y (?:${NUM}|\\w+) w ${NUM} h ${NUM}`, "u");

const near = (a: InchBox, b: InchBox): boolean =>
  (["x", "y", "w", "h"] as const).every((k) => Math.abs(a[k] - b[k]) < 0.021);
const withBox = (line: string, b: InchBox): string => line.replace(BOX, boxText(b));

/** The copied piece's lines and the copy's as typed, both by the copied piece's anchors. */
interface Blocks {
  readonly own: readonly string[];
  readonly mine: readonly string[];
}

/** The blocks with every box that is where the copy has it written as the copy's. */
function boxed(
  own: readonly string[],
  mine: readonly string[],
  boxes: ReadonlyMap<string, InchBox>,
): Blocks {
  const was = new Map(own.map((l) => [anchorOf(l), boxOn(l)] as const));
  const put = (l: string, all: boolean): string => {
    const [b, o, now] = [boxOn(l), was.get(anchorOf(l)) ?? null, boxes.get(anchorOf(l))];
    if (b === null || now === undefined) return l;
    return all || near(b, now) || (o !== null && near(b, o)) ? withBox(l, now) : l;
  };
  return { own: own.map((l) => put(l, true)), mine: mine.map((l) => put(l, false)) };
}

const firstAnchor = (line: string): string => /\{([a-z0-9]+)\}/u.exec(line)?.[1] ?? "";

/** The blocks with each line the copy's lines leave as the copied piece's own as the folder now shows it there. */
function leftAlone(
  by: Blocks,
  shown: readonly string[],
  to: ReadonlyMap<string, string>,
): Blocks {
  const now = new Map(shown.map((l) => [firstAnchor(l), l] as const));
  const [own, mine] = [new Set(by.own), new Set(by.mine)];
  const put = (l: string): string =>
    firstAnchor(l) !== "" && own.has(l) && mine.has(l) ? (now.get(to.get(firstAnchor(l)) ?? "") ?? l) : l;
  return { own: by.own.map(put), mine: by.mine.map(put) };
}

interface Found {
  readonly piece: PieceNode;
  readonly lines: readonly string[];
}

function found(text: string, known: Known, base: DeckBase, anchor: string): Found | undefined {
  const piece = allPieces(parseSlide(text, known, base.layouts).pieces).find((p) => p.anchor === anchor);
  return piece === undefined ? undefined : { piece, lines: text.split("\n").slice(piece.line - 1, piece.last) };
}

/** `files`: the folder's files the save keeps lines of, with what its other copies ask; any other is the layout's. */
export function wholeLines(
  agent: ReadonlyMap<string, string>,
  base: DeckBase,
  layout: Layout,
  sent: Sent,
  files: ReadonlyMap<string, string>,
): CopyLines {
  const texts = new Map<string, string>();
  const again = new Set<string>();
  for (const c of sent.written) {
    const a = c.whole === undefined ? undefined : sent.pieces.get(c.makes ?? "")?.anchor;
    const home = base.slides.find((s) => (base.files[s.file] ?? "").includes(`{${c.whole ?? ""}} `));
    const file = layout.base.slides.find((s) => s.anchor === c.slide)?.file ?? "";
    const fresh = layout.files.get(file)?.text;
    if (a === undefined || home === undefined || fresh === undefined) continue;
    const from = found(base.files[home.file] ?? "", knownOf(base), base, c.whole ?? "");
    const copy = found(fresh, knownOf(layout.base), layout.base, a);
    const to = new Map([[c.whole ?? "", a]]);
    if (from === undefined || copy === undefined || !pieceOnto(from.piece, copy.piece, to)) continue;
    const typed = (agent.get(c.at.file) ?? "").split("\n").filter((_, i) => c.at.lines?.includes(i + 1) === true);
    const own = blockOf(from.lines);
    const boxes = new Map(
      allPieces([copy.piece]).flatMap((p) => {
        const was = [...to].find(([, n]) => n === p.anchor)?.[0];
        return p.box === null || was === undefined ? [] : [[was, p.box] as const];
      }),
    );
    const by = leftAlone(boxed(own, anchoredAs(blockOf(typed), own), boxes), copy.lines, to);
    const now = copy.lines.join("\n");
    const asks = copyAsks(by.mine.join("\n"), { original: by.own.join("\n"), now, to });
    if (asks === now) continue;
    const text = texts.get(file) ?? files.get(file) ?? fresh;
    texts.set(file, text.replace(now, () => asks));
    again.add(file);
  }
  return { texts, again };
}
