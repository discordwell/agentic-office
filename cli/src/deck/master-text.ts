// master.md: what the slide masters draw under the slides, written from the facts (master-facts.ts) and read back. The
// lines above the first `##` are of every master, those under a `## master "label"` of that one. A piece's line there
// has a slide file's form, and a new picture's too; every other line is ao's own.
import {
  oneLine,
  parseSlide,
  type InchBox,
  type Known,
  type PieceNode,
  type SlideSize,
} from "@agentic-office/service/ao/deck";
import { q } from "./change.ts";
import type { MasterBlock, MasterFacts, OwnPiece } from "./master-facts.ts";
import { metFlag, metNote } from "./master-met.ts";
import { pictureText } from "./master-pictures.ts";
import { wordsText } from "./master-words.ts";
import { boxSaid, slidesSaid } from "./say-inches.ts";

export { MASTER_MD } from "./master-words.ts";

const KIND: Readonly<Partial<Record<OwnPiece["kind"], string>>> = { text: "text box" };

/** `picture "Picture 5"`, as a line and a receipt name a master's piece. */
export const pieceSaid = (p: Pick<OwnPiece, "kind" | "name">): string =>
  `${KIND[p.kind] ?? p.kind} ${q(oneLine(p.name))}`;

function pieceLines(p: OwnPiece): string[] {
  const head = [`{${p.anchor}} ${pieceSaid(p)}`, ...(p.box === null ? [] : [boxSaid(p.box)])];
  const words = p.words === null ? "" : `: ${oneLine(p.words)}`;
  const alt = p.kind === "picture" || p.alt !== "" ? [`  alt: ${oneLine(p.alt)}`] : [];
  const [flag, note] = [metFlag(p), metNote(p)];
  return [
    `${head.join(" · ")}${words}`,
    ...alt,
    ...(flag === null ? [] : [`  ⚑ ${flag}`]),
    ...(note === null ? [] : [`  - ${note}`]),
  ];
}

const names = (xs: readonly string[]): string => xs.map((x) => q(x)).join(", ");

/** Why some of a master's slides draw none of its pieces, a line a reason. */
function hiddenLines(b: MasterBlock): string[] {
  const layouts = b.hidden.filter((h) => h.layout !== null);
  const own = b.hidden.find((h) => h.layout === null);
  const said = layouts.map(
    (h) => `${q(h.layout ?? "")} (${h.slides.length === 0 ? "no slide" : slidesSaid(h.slides)})`,
  );
  return [
    ...(said.length === 0
      ? []
      : [`- layouts that hide the master's pieces: ${said.join(", ")}`]),
    ...(own === undefined ? [] : [`- hidden by the slide itself: ${slidesSaid(own.slides)}`]),
  ];
}

function blockLines(b: MasterBlock, several: boolean): string[] {
  const layouts = several ? ` · layout${b.layouts.length === 1 ? "" : "s"} ${names(b.layouts)}` : "";
  return [
    "",
    `## master ${q(b.label)}${layouts} · ${b.slides.length === 0 ? "no slide yet" : slidesSaid(b.slides)}`,
    ...b.pieces.flatMap(pieceLines),
    ...hiddenLines(b),
    ...(b.places.length === 0
      ? []
      : [`- its places: ${b.places.map((p) => `${p.name} ${boxSaid(p.box)}`).join(" · ")}`]),
  ];
}

/** Where the example of a new picture's line stands: the free place, else at the top right of a slide of the size. */
const example = (f: MasterFacts, { w }: SlideSize): InchBox =>
  f.free?.box ?? { x: w - 1.8, y: 0.15, w: 1.2, h: 0.5 };
const WIDE: SlideSize = { w: 13.33, h: 7.5 };

/** `size`: the slides', null where the deck's header gives none. */
export function masterText(f: MasterFacts, size: SlideSize | null): string {
  return `${[
    "# What the slide masters draw under the slides",
    `A picture line above the first \`##\` goes on every slide, those added later too; one under a \`##\`, on that master's slides: \`${newPicture(example(f, size ?? WIDE))}\`${f.free?.ofPlaces === true ? " (clear on every slide there)" : ""}, its file beside the deck, with its \`alt:\` under it. A save writes a new picture, a piece's box, its words and its \`alt:\`, and a piece whose line you delete goes; the rest is read only.`,
    ...(f.shared.length === 0 ? [] : ["", ...f.shared.flatMap(pieceLines)]),
    ...f.used.flatMap((b) => blockLines(b, f.used.length + f.idle.length > 1)),
    ...(f.idle.length === 0 ? [] : ["", `Masters no slide uses: ${names(f.idle)}`]),
    ...wordsText(f.words),
    ...pictureText(f.pictures),
  ].join("\n")}\n`;
}

/** A new picture's line at the box, as the file's example and a refusal write it. */
export const newPicture = (b: InchBox, file = "logo.png"): string =>
  `picture · ${boxSaid(b)}: ${file}`;

/** The example of a new picture's line that a laid-out master.md gives; one at the top left where the text has none. */
export const exampleIn = (text: string): string =>
  /`(picture · x [^`]+)`/u.exec(text)?.[1] ?? newPicture({ x: 1, y: 0.2, w: 1.2, h: 0.5 });

/** One master's lines, or those of every master above the first `##`. */
export interface MasterSection {
  /** Null above the first `##`. */
  readonly label: string | null;
  /** Its `##` line's number; 0 above the first. */
  readonly line: number;
  readonly pieces: readonly PieceNode[];
}

export interface MasterDoc {
  readonly sections: readonly MasterSection[];
  /** Whether the file's own first line stands: a file written anew has none. */
  readonly headed: boolean;
  /** Lines of no piece, each with its number: ao's own, or one no form reads. */
  readonly others: readonly { readonly line: number; readonly text: string }[];
  readonly strays: readonly { readonly line: number; readonly why: string }[];
}

const HEAD = /^##\s*(?:master\b\s*)?(?:"(.*?)"(?:\s*·.*)?|(.*?)(?:\s*·.*)?)\s*$/u;
/** The master a `##` line names; null for any other line. */
export function headLabel(l: string): string | null {
  const h = HEAD.exec(l);
  return h === null ? null : (h[1] ?? h[2] ?? "");
}
/** A line at the left edge that starts a piece, or a new one. */
const PIECE = /^(?:\{[a-z0-9]+\}|(?:picture|text box|table|chart|pieces)\b(?=.* · |:|$))/u;

export const isPieceLine = (l: string): boolean => PIECE.test(l);

/** master.md's lines by section: `known`, the anchors and the slide size a piece's line is read by. */
export function masterDoc(text: string, known: Known): MasterDoc {
  const lines = text.split("\n").map((l) => l.replace(/\r$/u, ""));
  const sections: { label: string | null; line: number; kept: string[] }[] = [
    { label: null, line: 0, kept: [] },
  ];
  const others: { line: number; text: string }[] = [];
  let inPiece = false;
  lines.forEach((l, i) => {
    const blank = new Array<string>(i).fill("");
    const h = headLabel(l);
    if (h !== null) sections.push({ label: h, line: i + 1, kept: blank });
    const under = inPiece && (/^\s+\S/u.test(l) || /^alt(?: title)?:/u.test(l));
    const piece = h === null && (isPieceLine(l) || under);
    if (h !== null || l.trim() !== "") inPiece = piece;
    // A line of ao's under a piece, `  - `, says what the piece meets and is no line of its own.
    const ours = under && /^\s+(?:- |⚑)/u.test(l);
    if (!piece && l.trim() !== "" && h === null) others.push({ line: i + 1, text: l });
    sections.at(-1)?.kept.push(piece && !ours ? l : "");
  });
  const docs = sections.map((s) => ({ s, doc: parseSlide(s.kept.join("\n"), known) }));
  return {
    sections: docs.map(({ s, doc }) => ({ label: s.label, line: s.line, pieces: doc.pieces })),
    headed: /^# /mu.test(text),
    others,
    strays: docs.flatMap(({ doc }) => doc.strays),
  };
}
