// A new slide's file: its head names a layout, each top-level line a placeholder of it, and the notes follow. It
// maps to one deck.slides add with its fill; pieces, and blocks that are not a placeholder's, follow once the add
// gives the slide its anchor.
import { newKind, plainOf, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { change, q, type Change, type Problem } from "./change.ts";
import { blockLines, newBlocks, shapesOp } from "./blocks.ts";
import type { DeckBase } from "./folder.ts";
import { chartFill, chartUnsent, LATER_ALT } from "./new-chart.ts";
import { misplaced } from "./misplaced.ts";

/** What stands for a new slide's anchor in a follow-up op until its add has run. */
export const newToken = (file: string): string => `@new:${file}`;

export interface NewSlide {
  /** The deck.slides add op, with `after` set by the order. */
  readonly add: Change | null;
  /** The ops that need the slide added first. */
  readonly follow: readonly Change[];
  /** Its title, as a later op's expect names the slide: "untitled" when it has none. */
  readonly title: string;
}

type FillValue = string | (string | { text: string; level: number })[] | Record<string, unknown>;

/** A placeholder's fill, or a pieces block that follows the add. */
export function fillOf(
  p: PieceNode,
  file: string,
  problems: Problem[],
): { readonly fill: FillValue } | { readonly pieces: PieceNode } | null {
  const text = p.text ?? "";
  const at = { file, line: p.line, lines: blockLines([p]) };
  if (/^pieces\b/u.test(text)) return { pieces: { ...p, kind: "pieces", label: text, facts: [] } };
  if (/^chart\b/u.test(text)) {
    const f = chartFill(text, p.chart);
    if ("why" in f) {
      problems.push({ at, why: f.why });
      return null;
    }
    chartUnsent(file, p.chart, problems);
    if (p.alt !== null && p.alt.text !== "")
      problems.push({ at: { file, line: p.alt.line }, why: LATER_ALT });
    return { fill: f.fill };
  }
  if (p.rows.length > 0)
    return {
      fill: {
        table: p.rows.map((r) => r.cells.map((c) => c.text)),
        ...(p.alt === null || p.alt.text === "" ? {} : { alt: plainOf(p.alt.text) }),
      },
    };
  if (p.paras.length > 0) {
    const lead = text === "" ? [] : [text];
    return {
      fill: [
        ...lead,
        ...p.paras.map((x) => (x.level > 1 ? { text: x.text, level: x.level } : x.text)),
      ],
    };
  }
  return { fill: text };
}

/**
 * A line copied from another slide, read as new: a placeholder's line as that placeholder's, a text box's as a new
 * text box; null for a piece a new slide cannot take a copy of. A line whose anchor the deck does not have is read as
 * the new piece its words name (`table`, `chart`, `picture`, `pieces`), and one with no anchor as written.
 */
function asNew(p: PieceNode, places: readonly string[], foreign: boolean): PieceNode | null {
  if (p.anchor === null) return p;
  const name = p.label.split(" · ")[0] ?? "";
  if (places.includes(name))
    return { ...p, anchor: null, kind: "placeholder", label: name, box: null };
  if (name === "text box" && p.box !== null)
    return { ...p, anchor: null, kind: "text box", label: name };
  const kind = foreign ? newKind(name) : null;
  return kind === null || kind === "placeholder" ? null : { ...p, anchor: null, kind };
}

type Layouts = Readonly<Record<string, readonly string[]>>;
/** The base's layouts: each one's placeholders a line names, and those a new slide takes with it. */
type Placing = Pick<DeckBase, "layouts" | "footers">;

/**
 * Why a placeholder's line is not the new slide's: its layout has no such placeholder. What a slide of the layout
 * holds, and the layouts that have the placeholder.
 */
function noPlace(name: string, layout: string, layouts: Layouts): string {
  const places = layouts[layout] ?? [];
  const holds = places.length === 0 ? "" : `its ${places.join(", ")} and `;
  const others = Object.keys(layouts).filter((l) => layouts[l]?.includes(name) === true);
  const or =
    others.length === 0
      ? ""
      : `, or give the head a layout that has it: ${others.map((l) => `"${l}"`).join(", ")}`;
  return `the layout "${layout}" has no ${q(name)} placeholder: a slide of it holds ${holds}the new pieces you add. Write the words as a new \`text box\`, \`table\`, \`chart\` or \`picture\` line with no anchor${or}`;
}

/** Whether `name` is a placeholder of a layout of the deck. */
const isPlace = (name: string, layouts: Layouts): boolean =>
  Object.values(layouts).some((places) => places.includes(name));

/** Why a piece line of a new slide is not read as new. */
function notNew(p: PieceNode, foreign: boolean, layout: string, base: Placing): string {
  const { layouts } = base;
  const name = p.label.split(" · ")[0] ?? "";
  const anchor = `{${p.anchor ?? ""}}`;
  if (COMES.has(name)) return comesWhy(name, layout, layouts, base.footers);
  if (isPlace(name, layouts))
    return `${anchor} is ${foreign ? "no anchor of this deck" : "a piece of another slide"}, and ${noPlace(name, layout, layouts)}`;
  return foreign
    ? `${anchor} is no anchor of this deck, and ${q(name)} is no piece a new slide takes: write it as a placeholder's line, \`title: words\`, or a new \`table\`, \`chart\`, \`picture\` or \`text box\` line, with no anchor`
    : `${anchor} is a piece of another slide: a new slide takes its placeholders' words and new pieces, not a copy of a picture, group, table or chart`;
}

/** A line whose anchor the deck does not have, read as new: its anchor, and whether its box gave way to its layout's. */
interface Unanchored {
  readonly anchor: string;
  readonly placed: boolean;
}

/** The add's words for the lines whose anchors the deck does not have, read as new pieces without them; "" for none. */
function foreignSaid(lines: readonly Unanchored[]): string {
  if (lines.length === 0) return "";
  const list = lines.map((x) => `{${x.anchor}}`);
  const named =
    list.length === 1 ? list[0] : `${list.slice(0, -1).join(", ")} and ${list.at(-1) ?? ""}`;
  const [is, read, them] =
    list.length === 1
      ? ["is no anchor", "its line is", "it"]
      : ["are no anchors", "their lines are", "them"];
  const placed = lines.some((x) => x.placed) ? ", a placeholder in its layout's place" : "";
  return `; ${named} ${is} of this deck: ${read} read as new pieces without ${them}${placed}`;
}

/** The placeholders every new slide gets as its layout has them, which no line fills. */
export const COMES: ReadonlySet<string> = new Set(["slide number", "date", "footer"]);

/**
 * Why a new slide's line of its number, date or footer is not written: it comes with the slide where the layout
 * places one; else the layout has no such placeholder, and the layouts that place one are named.
 */
export function comesWhy(
  name: string,
  layout: string,
  layouts: Layouts,
  footers: Layouts,
): string {
  if (footers[layout]?.includes(name) === true)
    return "the slide's number, date and footer come with the slide, as its layout places them (the footer's words are deck.md's `footer:`): leave this line out, and once the slide is saved its own line moves one";
  const others = Object.keys(footers).filter((l) => footers[l]?.includes(name) === true);
  const or =
    others.length === 0
      ? ""
      : `, or give the head a layout that places one: ${others.map((l) => `"${l}"`).join(", ")}`;
  return `${q(name)} is no placeholder of the layout "${layout}", whose placeholders are ${(layouts[layout] ?? []).join(", ")}: leave this line out${or}`;
}

/** A new slide's lines: its placeholders' fill, the pieces blocks that go with its content, its other new pieces. */
interface Lines {
  readonly fill: Record<string, FillValue>;
  readonly pieces: PieceNode[];
  readonly others: PieceNode[];
  readonly unanchored: Unanchored[];
}

function linesOf(
  file: string,
  doc: SlideDoc,
  layout: string,
  base: Placing,
  problems: Problem[],
): Lines {
  const { layouts } = base;
  const places = layouts[layout] ?? [];
  const out: Lines = { fill: {}, pieces: [], others: [], unanchored: [] };
  const foreign = new Set(doc.foreign);
  for (const s of doc.strays) problems.push({ at: { file, line: s.line }, why: s.why });
  // Pieces blocks right after the content's are one op with it, as a run of them is on a slide that exists.
  let run = false;
  for (const piece of doc.pieces) {
    const theirs = piece.anchor !== null && foreign.has(piece.anchor);
    const p = asNew(piece, places, theirs);
    if (p === null) {
      problems.push({
        at: { file, line: piece.line, lines: blockLines([piece]) },
        why: notNew(piece, theirs, layout, base),
      });
      continue;
    }
    if (theirs)
      out.unanchored.push({
        anchor: piece.anchor ?? "",
        placed: p.kind === "placeholder" && piece.box !== null,
      });
    if (p.kind !== "placeholder") {
      if (run && p.kind === "pieces") out.pieces.push(p);
      else out.others.push(p);
      run = run && p.kind === "pieces";
      continue;
    }
    run = false;
    if (!places.includes(p.label)) {
      problems.push({
        at: { file, line: p.line, lines: blockLines([p]) },
        why: COMES.has(p.label)
          ? comesWhy(p.label, layout, layouts, base.footers)
          : noPlace(p.label, layout, layouts),
      });
      continue;
    }
    const f = fillOf(p, file, problems);
    if (f !== null && "pieces" in f) {
      out.pieces.push(f.pieces);
      run = true;
    } else if (f !== null) out.fill[p.label] = f.fill;
  }
  return out;
}

export function newSlide(
  file: string,
  written: SlideDoc,
  base: Placing,
  problems: Problem[],
): NewSlide {
  const doc = misplaced(file, null, written, problems);
  const { layouts } = base;
  const layout = doc.head?.layout ?? null;
  const at = { file, line: 1 };
  if (layout === null) {
    problems.push({
      at,
      why: 'a new slide\'s file starts with its layout: `# slide · layout "Title and Content"` (theme.md lists them)',
    });
    return { add: null, follow: [], title: "untitled" };
  }
  const places = layouts[layout];
  if (places === undefined) {
    problems.push({ at, why: `no layout is named "${layout}": theme.md lists the layouts` });
    return { add: null, follow: [], title: "untitled" };
  }
  const token = newToken(file);
  const { fill, pieces, others, unanchored } = linesOf(file, doc, layout, base, problems);
  const notes = (doc.notes?.paras ?? []).map((x) => x.text).join("\n");
  const title = typeof fill.title === "string" ? fill.title : null;
  // Its section is set with the deck's others once every slide is in place (sections.ts).
  const named = title === null ? "" : `: ${q(title)}`;
  const add = change(
    at,
    `slide added from layout "${layout}"${named}${foreignSaid(unanchored)}`,
    "deck.slides",
    { add: layout, fill, ...(notes === "" ? {} : { notes }) },
    [],
    token,
  );
  const ctx = { file, slide: token, after: file };
  const shapes = pieces.length === 0 ? null : shapesOp(ctx, pieces, problems);
  // An add takes no `hidden`: a head that says it hides the slide once it is added.
  const hide =
    doc.head?.hidden === true
      ? [
          change(
            at,
            "the new slide hidden",
            "deck.slides",
            { hide: token, expect: title ?? "untitled" },
            [token],
            token,
            file,
          ),
        ]
      : [];
  return {
    add,
    follow: [...(shapes === null ? [] : [shapes]), ...newBlocks(ctx, others, problems), ...hide],
    title: title ?? "untitled",
  };
}
