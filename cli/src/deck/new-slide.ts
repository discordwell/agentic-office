// A new slide's file: its head names a layout, each top-level line a placeholder of it, and the notes follow. It maps to
// one deck.slides add with its fill; pieces, shapes and blocks that are no placeholder's follow once it has its anchor.
import { plainOf, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { change, q, type Change, type Problem } from "./change.ts";
import { blockLines, newBlocks, shapesOps } from "./blocks.ts";
import { COMES, comesAsked, footMade, shownWith, type Placing, type Shown } from "./comes.ts";
import { BULLET, bulletAsked, typedBullet } from "./diff-paras.ts";
import { kindOf } from "./facts.ts";
import { copiesWhole, copyRoute } from "./kinds.ts";
import { chartFill, chartLook, chartUnsent } from "./new-chart.ts";
import { unknownParts } from "./line-says.ts";
import { misplaced } from "./misplaced.ts";
import { behindAt, pieceKey, placeFacts, withFacts, type Grounded } from "./new-piece.ts";
import { kindNamed, namesShape } from "./new-shape.ts";
import { tableColours, tableFacts } from "./new-table.ts";
import { formLine, wordsAlone } from "./placeholder-form.ts";
import { inLineOrder } from "./stacking.ts";
import { anchorsUnder } from "./waits.ts";

/** What stands for a new slide's anchor in a follow-up op until its add has run. */
export const newToken = (file: string): string => `@new:${file}`;

export interface NewSlide {
  /** The deck.slides add op, with `after` set by the order. */
  readonly add: Change | null;
  /** The ops that need the slide added first. */
  readonly follow: readonly Change[];
  /** Its title, as a later op's expect names the slide: "untitled" when it has none. */
  readonly title: string;
  /** The number, date and footer it shows, in the words its lines give them. */
  readonly shows: Shown | null;
}

export type FillPara = string | { text: string; level?: number; bullet?: string };
type FillValue = string | FillPara[] | Record<string, unknown>;

/** A new slide's line as its placeholder's fill: its words, its level past the first, no bullet or its list's number. */
const fillPara = (x: PieceNode["paras"][number]): FillPara => {
  const more = { ...(x.level > 1 ? { level: x.level } : {}), ...bulletAsked(x) };
  return Object.keys(more).length === 0 ? x.text : { text: x.text, ...more };
};

/** Words after a placeholder's name as its fill: a bullet typed before them is the paragraph's. */
const fillLine = (text: string): FillPara => {
  const { bullet, words } = typedBullet(text);
  return bullet ? { text: words, bullet: BULLET } : text;
};

/** A placeholder's fill, or a pieces block or a drawing that follows the add. */
export function fillOf(
  p: PieceNode,
  file: string,
  problems: Problem[],
): { readonly fill: FillValue } | { readonly pieces: PieceNode } | { readonly block: PieceNode } | null {
  const text = p.text ?? "";
  const at = { file, line: p.line, lines: blockLines([p]) };
  const alt = p.alt === null || p.alt.text === "" ? {} : { alt: plainOf(p.alt.text) };
  const [why, form] = [wordsAlone(p), formLine(p)];
  if (why !== null) {
    problems.push({ at, why });
    return null;
  }
  if (/^pieces\b/u.test(text)) return { pieces: { ...p, kind: "pieces", label: text, text: null, facts: [] } };
  if (form?.kind === "drawing") return { block: form };
  if (/^chart\b/u.test(text)) {
    const f = chartFill({ ...p, label: text, text: null });
    if ("why" in f) {
      problems.push({ at, why: f.why });
      return null;
    }
    chartUnsent(file, p, problems);
    return { fill: { ...f.fill, ...alt } };
  }
  if (p.rows.length > 0) {
    const facts = tableFacts(at, form ?? p, problems);
    if (facts === null) return null;
    return { fill: { table: p.rows.map((r) => r.cells.map((c) => c.text)), ...facts, ...alt } };
  }
  if (p.paras.length > 0) {
    return { fill: [...(text === "" ? [] : [fillLine(text)]), ...p.paras.map(fillPara)] };
  }
  const line = p.label === "title" ? text : fillLine(text);
  return { fill: typeof line === "string" ? line : [line] };
}

/** Whether a line copied from another slide brings the fact: one a save writes, but the colours it had there. */
const isTaken = (f: string): boolean => !["words", "fill", null].includes(kindOf(f));

/**
 * A line copied from another slide, read as new: a placeholder's line as that placeholder's, a text box's as a new
 * text box; null for a piece a new slide cannot take a copy of. A line whose anchor the deck does not have is read as
 * the new piece its words name (`table`, `chart`, `picture`, `pieces`), and one with no anchor as written.
 */
function asNew(p: PieceNode, places: readonly string[], foreign: boolean): PieceNode | null {
  if (p.anchor === null) return p;
  const name = p.label.split(" · ")[0] ?? "";
  if (places.includes(name))
    return { ...p, anchor: null, kind: "placeholder", label: name, box: null, facts: p.facts.filter(isTaken) };
  if (name === "text box" && p.box !== null)
    return { ...p, anchor: null, kind: "text box", label: name };
  const kind = foreign ? kindNamed(name) : null;
  return kind === null || kind === "placeholder" ? null : { ...p, anchor: null, kind };
}

type Layouts = Readonly<Record<string, readonly string[]>>;

/**
 * Why a placeholder's line is not the new slide's: its layout has no such placeholder. What a slide of the layout
 * holds, and the layouts that have the placeholder.
 */
function noPlace(name: string, layout: string, layouts: Layouts, held: readonly string[] = []): string {
  const places = layouts[layout] ?? [];
  const holds = places.length === 0 ? "" : `its ${places.join(", ")} and `;
  const others = Object.keys(layouts).filter((l) => layouts[l]?.includes(name) === true);
  const or =
    others.length === 0
      ? ""
      : `, or give the head a layout that has it: ${others.map((l) => `"${l}"`).join(", ")}`;
  const none = `the layout "${layout}" has no ${q(name)} placeholder`;
  // A shape the deck draws and no layout places: the copy of a slide that holds one gives the deck's own.
  if (others.length === 0 && held.length > 0)
    return `${none}, and a save adds no ${name} by a new line: ${copyRoute(name, held)}. For words in a box of their own, write a new \`text box\` line with no anchor`;
  return `${none}: a slide of it holds ${holds}the new pieces you add. Write the words as a new \`text box\`, \`table\`, \`chart\` or \`picture\` line with no anchor${or}`;
}

/** Whether `name` is a placeholder of a layout of the deck. */
const isPlace = (name: string, layouts: Layouts): boolean =>
  Object.values(layouts).some((places) => places.includes(name));

/** Why a piece line of a new slide is not read as new. */
function notNew(p: PieceNode, foreign: boolean, layout: string, base: Placing): string {
  const { layouts } = base;
  const name = p.label.split(" · ")[0] ?? "";
  const anchor = `{${p.anchor ?? ""}}`;
  if (isPlace(name, layouts))
    return `${anchor} is ${foreign ? "no anchor of this deck" : "a piece of another slide"}, and ${noPlace(name, layout, layouts)}`;
  // Its own lines gone from there, or it would be copied (whole-copy.ts).
  if (!foreign && copiesWhole(p, new Set(Object.values(layouts).flat())))
    return `${anchor} is a piece of another slide, and a save moves none: its own lines are back there, so save again as it stands, and these lines, with their anchors or without, are written as a copy of it here`;
  return foreign
    ? `${anchor} is no anchor of this deck, and ${q(name)} is no piece a new slide takes: write it as a placeholder's line, \`title: words\`, or a new \`table\`, \`chart\`, \`picture\` or \`text box\` line, with no anchor`
    : `${anchor} is a piece of another slide: a new slide takes its placeholders' words and new pieces, not a copy of a chart or of another slide's placeholder`;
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

/** The add's words for the number, date and footer lines that ask what the slide gets with its layout; "" for none. */
function comesSaid(lines: readonly string[]): string {
  const names = [...new Set(lines)];
  if (names.length === 0) return "";
  const one = names.length === 1;
  const list = one ? names[0] : `${names.slice(0, -1).join(", ")} and ${names.at(-1) ?? ""}`;
  return `; its ${list} ${one ? "comes" : "come"} with the layout, ${one ? "its line" : "their lines"} now the slide's own`;
}

/** The add's words for the date and footer whose words its lines give; "" for none. */
const wordsSaid = (fill: Readonly<Record<string, FillValue>>): string =>
  ["date", "footer"]
    .flatMap((n) => (typeof fill[n] === "string" ? [`; its ${n} ${q(fill[n])}`] : []))
    .join("");

/**
 * A new slide's lines: its placeholders' fill, the pieces blocks that go with its content, its other new pieces, and
 * the number, date and footer it gets that its lines ask.
 */
interface Lines {
  readonly fill: Record<string, FillValue>;
  /** The lines whose words the add writes, by placeholder: their text size is set once the slide is there. */
  readonly worded: PieceNode[];
  /** The lines whose chart the add makes in a placeholder: its look is set once the slide is there. */
  readonly charted: PieceNode[];
  /** What gives the cells of the placeholders' tables their colours once the slide is there. */
  readonly coloured: Filled[];
  readonly pieces: PieceNode[];
  readonly others: PieceNode[];
  readonly unanchored: Unanchored[];
  readonly comes: string[];
  /** The lines of a number, date or footer that no neighbour or master gives the slide: made on it once it is added. */
  readonly foot: PieceNode[];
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
  const out: Lines = { fill: {}, worded: [], charted: [], coloured: [], pieces: [], others: [], unanchored: [], comes: [], foot: [] };
  const foreign = new Set(doc.foreign);
  for (const s of doc.strays)
    problems.push({
      at: { file, line: s.line, ...(s.piece === undefined ? {} : { lines: blockLines([s.piece]) }) },
      why: s.why,
      ...(s.piece === undefined ? {} : { holds: anchorsUnder([s.piece]) }),
    });
  // Pieces blocks right after the content's are one op with it, as a run of them is on a slide that exists.
  let run = false;
  for (const piece of doc.pieces) {
    const name = piece.label.split(" · ")[0] ?? "";
    if (COMES.has(name)) {
      const asks = comesAsked(name, layout, base, piece.text ?? "");
      if (asks === "comes") out.comes.push(name);
      else if (asks === "own") out.foot.push(piece);
      else if ("words" in asks) out.fill[name] = plainOf(asks.words);
      else problems.push({ at: { file, line: piece.line, lines: blockLines([piece]) }, why: asks.why });
      continue;
    }
    const theirs = piece.anchor !== null && foreign.has(piece.anchor);
    const p = asNew(piece, places, theirs);
    if (p === null) {
      // A piece of another slide stays there: that slide's deletion waits for this line (diff-deck.ts).
      problems.push({
        at: { file, line: piece.line, lines: blockLines([piece]) },
        why: notNew(piece, theirs, layout, base),
        ...(theirs ? {} : { holds: anchorsUnder([piece]) }),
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
    if (namesShape(p, layouts)) {
      out.others.push({ ...p, kind: "shape" });
      continue;
    }
    if (!places.includes(p.label)) {
      problems.push({
        at: { file, line: p.line, lines: blockLines([p]) },
        why: noPlace(p.label, layout, layouts, base.held?.get(p.label)),
      });
      continue;
    }
    const f = fillOf(p, file, problems);
    if (f !== null && "pieces" in f) {
      out.pieces.push(f.pieces);
      run = true;
    } else if (f !== null && "block" in f) {
      out.others.push(f.block);
    } else if (f !== null) {
      const cells = p.rows.length > 0 ? coloursOf(file, p, problems) : NOTHING;
      if (cells === null) continue;
      out.coloured.push(cells);
      out.fill[p.label] = f.fill;
      if (typeof f.fill === "string" || Array.isArray(f.fill)) out.worded.push(p);
      else if ("chart" in f.fill) out.charted.push(p);
    }
  }
  return out;
}

/**
 * What a placeholder's line gives it beside its words, set once the add has written them. A fact not written leaves the
 * line's words written, so it is named with no line of the file to keep.
 */
function factsOf(
  at: { readonly file: string; readonly slide: string },
  base: Grounded,
  p: PieceNode,
  fill: FillValue | undefined,
  problems: Problem[],
): Filled {
  const key = pieceKey(at.file, p.line);
  const own: Problem[] = [];
  const changes = placeFacts({ ...at, line: p.line, key }, p, behindAt(base, p.label), fill === "", own);
  problems.push(...own.map((x) => ({ at: { file: at.file, line: null }, why: `the ${p.label} placeholder's ${x.why}` })));
  return { fills: changes.length === 0 ? [] : [{ name: p.label, key }], changes };
}

/** A placeholder's line whose facts are set once the slide's add has filled it, and their ops. */
interface Filled {
  readonly fills: NonNullable<Change["fills"]>;
  readonly changes: readonly Change[];
}

const NOTHING: Filled = { fills: [], changes: [] };

/** The colours a placeholder's table line gives its cells; null where one is none, named. */
function coloursOf(file: string, p: PieceNode, problems: Problem[]): Filled | null {
  const key = pieceKey(file, p.line);
  const at = { file, line: p.line, lines: blockLines([p]) };
  const place = { file, line: p.line, slide: newToken(file), key };
  const changes = tableColours(place, at, formLine(p) ?? p, problems, p.label);
  if (changes === null) return null;
  return changes.length === 0 ? NOTHING : { fills: [{ name: p.label, key }], changes };
}

/** The look of a placeholder's chart: its text sizes, its series' colours, its value axis and its legend. */
function lookOf(file: string, slide: string, p: PieceNode, problems: Problem[]): Filled {
  const key = pieceKey(file, p.line);
  const at = { file, line: p.line, slide, key };
  const changes = p.chart === null ? [] : chartLook(at, p.text ?? p.paras[0]?.text ?? "", p.chart, problems);
  return { fills: changes.length === 0 ? [] : [{ name: p.label, key }], changes };
}

/** `where`: after which slide the add puts it, as the receipt says it (diff-deck.ts). */
export function newSlide(
  file: string,
  written: SlideDoc,
  base: Placing,
  problems: Problem[],
  where = "",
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
    return { add: null, follow: [], title: "untitled", shows: base.gets };
  }
  const places = layouts[layout];
  if (places === undefined) {
    problems.push({ at, why: `no layout is named "${layout}": theme.md lists the layouts` });
    return { add: null, follow: [], title: "untitled", shows: base.gets };
  }
  const token = newToken(file);
  problems.push(...unknownParts(file, doc.head?.others ?? []).map((x) => ({ ...x, at: { file, line: null } })));
  const { fill, worded, charted, coloured, pieces, others, unanchored, comes, foot } = linesOf(file, doc, layout, base, problems);
  const notes = (doc.notes?.paras ?? []).map((x) => x.text).join("\n");
  const title = typeof fill.title === "string" ? fill.title : null;
  // Its section is set with the deck's others once every slide is in place (sections.ts).
  const named = title === null ? "" : `: ${q(title)}`;
  const filled = [
    ...worded.map((p) => factsOf({ file, slide: token }, base, p, fill[p.label], problems)),
    ...charted.map((p) => lookOf(file, token, p, problems)),
    ...coloured,
  ];
  const fills = filled.flatMap((x) => x.fills);
  const added = change(
    at,
    `slide added from layout "${layout}"${named}${where}${foreignSaid(unanchored)}${comesSaid(comes)}${wordsSaid(fill)}`,
    "deck.slides",
    { add: layout, fill, ...(notes === "" ? {} : { notes }) },
    [],
    token,
  );
  const add = fills.length === 0 ? added : { ...added, fills };
  // A line's made-up anchor is its piece's name for the arrows beside it.
  const lines = doc.pieces.map((p) => (doc.foreign.includes(p.anchor ?? "") ? { ...p, anchor: null, called: p.anchor ?? "" } : p));
  const ctx = { file, slide: token, after: file, behind: base.behind, pieces: lines, ...(base.looks === undefined ? {} : { looks: base.looks }) };
  const shapes = shapesOps(ctx, pieces, problems);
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
    follow: [
      ...foot.flatMap((p) => withFacts(footMade({ file, slide: token, title, footer: base.footer }, p, file), p, behindAt(base, p.label), problems)),
      ...filled.flatMap((x) => x.changes),
      ...shapes,
      ...newBlocks(ctx, others, problems),
      ...inLineOrder(ctx, lines),
      ...hide,
    ],
    title: title ?? "untitled",
    shows: shownWith(base.gets, fill),
  };
}
