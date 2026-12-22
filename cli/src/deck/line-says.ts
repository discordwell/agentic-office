// What a slide's file says of the slide that a save does not set from there: a piece's label (its placeholder, shape or
// counts), the slide's number, an unknown word on the head line, and a ⚑ line typed by hand. Each written otherwise
// than the folder showed it is refused with the line that does what it asks. A label a new layout places, and counts
// the lines under a table now have, are as asked.
import { HIDES_MASTER, type HeadNode, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { q, type Problem } from "./change.ts";
import { imageAsked, type ImageCtx } from "./new-image.ts";

const partsOf = (label: string): string[] => label.split(" · ");

/** The layout a slide has once the save is made, whether the save gives it that, and each layout's placeholders. */
export interface LayoutNow {
  readonly layout: string;
  readonly relaid: boolean;
  readonly layouts: Readonly<Record<string, readonly string[]>>;
}

export function layoutNow(layouts: LayoutNow["layouts"], base: SlideDoc, now: SlideDoc): LayoutNow {
  const layout = now.head?.layout ?? base.head?.layout ?? "";
  return { layout, relaid: layout !== base.head?.layout, layouts };
}

/** Why a piece's label written otherwise asks nothing a save writes there; null where it is as the save leaves it. */
function labelWhy(base: PieceNode, now: PieceNode, to: LayoutNow): string | null {
  const [a, was] = [base.anchor ?? "", partsOf(base.label)];
  const [is] = partsOf(now.label).filter((x) => !was.includes(x));
  // A chart's own words are read on its line (chart-head.ts).
  if (is === undefined || is === "" || /^chart, /u.test(is)) return null;
  const counts = /^table (\d+) [×x] (\d+)$/u.exec(is);
  if (base.rows.length > 0 && counts !== null) {
    const [rows, columns] = [now.rows.length, now.rows[0]?.cells.length ?? 0];
    if (Number(counts[1]) === rows && Number(counts[2]) === columns) return null;
    return `{${a}}'s ${q(is)} counts its rows and columns, which its lines are: for another row write a \`| … | … |\` line where it goes, for another column a cell in every row, or delete them`;
  }
  const own = was.find((x) => /^(?:picture|group) "/u.test(x));
  if (own !== undefined && /^(?:picture|group)\b/u.test(is))
    return own.startsWith("picture")
      ? `{${a}} is ${own}, a name in the file that no viewer sees: for what a screen reader says write its \`alt:\` line, and for another image in its place end this line with \`: photo.png\`, a file beside the deck, or give it another picture's name`
      : `{${a}} is ${own}, a name in the file that no viewer sees, and a save does not change it: write it back`;
  const [places, first] = [to.layouts[to.layout], was[0] ?? ""];
  // A layout theme.md does not list is named on the first line.
  if (to.relaid && (places === undefined || places.includes(is))) return null;
  const it = Object.values(to.layouts).some((l) => l.includes(first))
    ? `{${a}} is the slide's ${first}`
    : `{${a}} is ${/^[aeiou]/u.test(first) ? "an" : "a"} ${first}`;
  const others = Object.keys(to.layouts).filter((l) => to.layouts[l]?.includes(is) === true);
  if (places?.includes(is) === true)
    return `${it}, and a save does not turn it into the slide's ${is}: write its words on the slide's \`${is}\` line, a new \`${is}: words\` where it has none, and delete this line`;
  if (to.relaid || others.length > 0)
    return `${it}, and the layout "${to.layout}" has no ${q(is)} placeholder, but ${places?.join(", ") ?? "none"}: write one of them${others.length === 0 ? "" : `, or give the slide's first line a layout that has it: ${others.map((l) => `"${l}"`).join(", ")}`}`;
  return `${it}, and a save does not make it ${q(is)}: write ${q(first)} back, or delete this line and write a new piece's in its place`;
}

export function labelWhys(c: ImageCtx & { readonly file: string }, base: PieceNode, now: PieceNode, to: LayoutNow): Problem[] {
  const why = imageAsked(c, base, now) === null ? labelWhy(base, now, to) : null;
  return why === null ? [] : [{ at: { file: c.file, line: now.line }, why }];
}

/** The file name that puts a slide at place `n` of the deck, for one that stands at `from`. */
export const nameAt = (n: number, from: number): string => `slides/${String(n > from ? n : n - 1).padStart(2, "0")}a.md`;

export interface HeadCtx {
  readonly file: string;
  /** The slide's place in the deck as this save leaves it, from 1. */
  readonly place: number;
  /** Its file has another name than the folder gave it, which moves it. */
  readonly renamed: boolean;
  readonly hiding: Hiding;
}

/** The layout a slide has once the save is made, and every layout that draws none of its master's pieces. */
export interface Hiding {
  readonly layout: string | null;
  readonly all: readonly string[];
}

/** The layouts theme.md says hide their master's pieces. */
export const hidingIn = (themeMd: string): string[] =>
  themeMd.split("\n").flatMap((l) => (l.endsWith(` · ${HIDES_MASTER}`) ? [...l.matchAll(/^- "(.*?)": /gu)].map((m) => m[1] ?? "") : []));

/** Why a slide does not hide its master's pieces by those words on its first line. */
function hidesWhy({ all }: Hiding): string {
  const [one] = all;
  if (one === undefined) return `${q(HIDES_MASTER)} is its layout's to say, and none of this deck's hides them: leave the words out`;
  const these = all.length === 1 ? `the layout ${q(one)} hides them, so name it` : `the layouts ${all.map(q).join(", ")} hide them, so name one of those`;
  return `${q(HIDES_MASTER)} is its layout's to say: ${these} on the slide's first line, or leave the words out`;
}

/** The parts of a slide's first line that no save sets from there, a new slide's too. */
export const unknownParts = (file: string, parts: readonly string[], hiding: Hiding): Problem[] =>
  parts.filter((x) => x !== HIDES_MASTER || hiding.layout === null || !hiding.all.includes(hiding.layout)).map((x) => ({
    at: { file, line: 1 },
    why: /^transition\b/u.test(x)
      ? `${q(x)} is shown only: a save keeps a slide's transition as the file has it`
      : x === HIDES_MASTER ? hidesWhy(hiding) : `${q(x)} is nothing a slide's first line sets: it takes \`layout "…"\`, \`section "…"\`, \`background …\` and \`hidden\`, and the slide's other words go on the lines under it`,
  }));

/** What a slide's head line says that no save sets from there: its number, and a part no form reads. */
export function headWhys(c: HeadCtx, base: HeadNode, now: HeadNode): Problem[] {
  const at = { file: c.file, line: 1 };
  const out: Problem[] = [];
  const [was, is] = [base.number, now.number];
  if (was !== null && is !== null && was !== is && is !== c.place && !c.renamed)
    out.push({
      at,
      why: `"slide ${is}" is the slide's place, which its file's name gives: to put it there rename this file \`${nameAt(is, was)}\``,
    });
  return [...out, ...unknownParts(c.file, now.others.filter((o) => !base.others.includes(o)), c.hiding)];
}

const PUT_BACK_END = / \(delete this line to put it back\)$/u;
/**
 * A ⚑ line's words without the offer to put its piece back, which a copied slide's lines may lack, and without the
 * anchors of the pieces it names, which a copy's has others of and a file typed again without anchors none.
 */
export const flagWords = (text: string): string => text.trim().replace(PUT_BACK_END, "").replace(/\{[a-z0-9]+\} ?/gu, "");

/** Every ⚑ line the folder showed, by its words: a line moved or copied brings one that says nothing new. */
export const flagsShown = (texts: Iterable<string>): Set<string> =>
  new Set([...texts].flatMap((t) => t.split("\n").filter((l) => l.trimStart().startsWith("⚑")).map(flagWords)));

/** Why a ⚑ line's typed words are not read: they are ao's. */
export const FLAG_WHY =
  "a ⚑ line is ao's own word of what a viewer sees, and one written by hand is not read: fix what it names on the piece's line, or leave the line and say in the reply why it stays";

/** The slide's own ⚑ lines, under its first line, typed otherwise than the folder showed any. */
export const headFlags = (file: string, now: SlideDoc, shown: ReadonlySet<string>): Problem[] =>
  now.flags.filter((f) => !shown.has(flagWords(f.text))).map((f) => ({ at: { file, line: f.line }, why: FLAG_WHY }));
