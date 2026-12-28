// A new caption (NewBlock.caption): its label, a SEQ field that counts it, and its words. It is made as the nearest of
// the file's captions with its label is, else as the nearest of another: that one's paragraph, the sign between number
// and words, the chapter's number before its own, and the look of each. Where the file has none it is Word's own, in the
// Caption style. Its number is one more than that of the caption before it; those after it, and the references to them,
// count on from it as from any other (captions.ts, refs.ts).
import type { MarkSpan, NewCaption } from "@agentic-office/types";
import { newRun, wAt, type W } from "../revisions/write/xml.ts";
import { withFormat } from "../revisions/write/format.ts";
import type { Definition } from "../styles/define.ts";
import { builtinStyle, builtinXml } from "../styles/builtins.ts";
import { effectiveProps, marksOf, type RunProps } from "../styles/index.ts";
import { allPieces, child, children, fieldName, type Named, type Piece, type WPara } from "../wml/index.ts";
import { elementRange, escapeText } from "../xml/index.ts";
import { captionsIn, type Caption } from "./caption-copy.ts";
import { copyOf } from "./field-copy.ts";
import { withBuiltin } from "./first-use.ts";
import type { NewLines } from "./insert.ts";
import { formatFor, runsOf } from "./marked.ts";
import { placeOfList, type ListSpot } from "./new-contents.ts";
import { looksOf, shown } from "./ref-written.ts";
import { sourceAt } from "./section.ts";
import { found, locateTarget, type Context, type Found, type Target } from "./targets.ts";

/** The look of new words: the run of the file whose they take, -1 for none, and what words in it are. */
interface Look {
  readonly run: number;
  readonly props: RunProps;
}
/** How a caption is put together, in its order. */
interface Shape {
  readonly like: WPara | null;
  readonly label: Look & { readonly space: string };
  /** The chapter's number and the sign behind it, as markup and as they show. */
  readonly chapter: { readonly xml: string; readonly text: string };
  readonly number: Look & { readonly switches: string };
  readonly sign: Look & { readonly text: string };
  readonly words: Look;
}
type Words = Extract<Piece, { k: "text" | "tab" }>;
const isWords = (p: Piece): p is Words => (p.k === "text" || p.k === "tab") && p.revs.length === 0 && p.format === null;
const textIn = (p: Words): string => (p.k === "tab" ? "⇥" : p.text);

/** What stands between a caption's number and its words: a sign or two and the room round them. */
const SIGN = /^[ \u00a0⇥\u2002\u2003]*[.:;,)\]|\-\u2013\u2014]{0,2}[ \u00a0⇥\u2002\u2003]*/u;
const WORDS_SIGN = ": ";

/** The shape of a caption of the file; null for one that holds a pending change or more than words round its number. */
function shapeOf(n: Named, { p, f, at }: Caption): Shape | null {
  if (at < 0 || f.revs.length > 0 || p.mark !== null || p.sect >= 0 || p.para.pageBreak === true || copyOf(n, f) === null) return null;
  const before = p.pieces.slice(0, at).filter((x) => x.k !== "mark");
  const styled = before.findIndex((x) => x.k === "field" && fieldName(x.instr) === "STYLEREF");
  const [head, tail] = styled < 0 ? [before, []] : [before.slice(0, styled), before.slice(styled + 1)];
  const chapter = styled < 0 ? null : before[styled];
  const [first] = head;
  if (first === undefined || !isWords(first) || !head.every(isWords) || !tail.every(isWords)) return null;
  const space = /^\s*[^\s\d⇥][^\d⇥]*?([ \u00a0])$/u.exec(head.map(textIn).join(""))?.[1];
  if (space === undefined) return null;
  const look = ({ run, props }: Words): Look => ({ run, props });
  const w = wAt(n.t, p.at);
  const copied = chapter?.k === "field" ? copyOf(n, chapter) : "";
  if (copied === null) return null;
  const rest = p.pieces.slice(at + 1).filter((x) => x.k !== "mark");
  const after = rest.slice(0, rest.findIndex((x) => !isWords(x)) < 0 ? rest.length : rest.findIndex((x) => !isWords(x))) as Words[];
  const text = after.map(textIn).join("");
  const sign = SIGN.exec(text)?.[0] ?? "";
  /** The piece that holds the character at `k` of what follows the number. */
  const holding = (k: number): Words | undefined => {
    let to = 0;
    return after.find((x) => (to += textIn(x).length) > k);
  };
  const number = f.result.find(isWords) ?? first;
  const worded = sign !== "" && sign.length < text.length;
  return {
    like: p,
    label: { ...look(first), space },
    chapter: {
      xml: chapter === null || chapter === undefined ? "" : `${copied}${tail.filter(isWords).map((x) => newRun(w, looksOf(n, x.run), textIn(x))).join("")}`,
      text: chapter?.k === "field" ? `⟦field STYLEREF: "${shown(chapter.result)}"⟧${tail.filter(isWords).map(textIn).join("")}` : "",
    },
    number: { ...look(number), switches: f.instr.replace(/^\s*SEQ\s+(?:"[^"]*"|[^\s"\\]+)/iu, "").replace(/\\[rchRCH]\s*\d*(?=\s|$)/gu, "").trim() },
    sign: { ...look(holding(0) ?? first), text: worded ? sign : WORDS_SIGN },
    words: look(holding(worded ? sign.length : 0) ?? first),
  };
}

const nearest = (all: readonly Caption[], at: number): Caption[] => [...all].sort((a, b) => Math.abs(a.p.at - at) - Math.abs(b.p.at - at));

/** The block of the body beside element `at`, before or after it; -1 for none. */
function beside(n: Named, at: number, step: 1 | -1): number {
  const kids = children(n, n.t.parent[at] ?? -1).filter((c) => ["w:p", "w:tbl", "w:sdt"].includes(n.name[c] ?? ""));
  return kids[kids.indexOf(at) + step] ?? -1;
}
const isTable = (n: Named, at: number): boolean => at >= 0 && n.name[at] === "w:tbl";
/** Whether a caption stands over a table or under one. */
const ofTable = (n: Named, p: WPara): boolean => isTable(n, beside(n, p.at, 1)) || isTable(n, beside(n, p.at, -1));

/** Whether what the new caption goes over is drawn: a table, or a paragraph that shows a picture and no words. */
function overDrawn(n: Named, t: Target, at: number): boolean {
  if (isTable(n, at)) return true;
  const s = t.block.source;
  if (s.k !== "p" && s.k !== "object") return false;
  const all = [...allPieces([s.para])].filter((x) => x.k !== "mark");
  return all.some((x) => x.k === "object") && all.every((x) => x.k === "object" || (x.k === "text" && x.text.trim() === ""));
}

/** The label of a new caption: the one asked, else by the file's captions of such things. */
function labelAt(c: Context, n: Named, all: readonly Caption[], { where, index, at }: ListSpot, t: Target, asked: string | undefined): string {
  if (asked !== undefined) return asked;
  // A picture that an operation before it puts at the same place stands over it.
  const own = c.batch?.[index];
  const put = own?.op !== "insert_blocks" ? undefined : c.batch?.slice(0, index).findLast((x) => x.op === "insert_blocks" && x.anchor === own.anchor && x.where === own.where);
  const under = put?.op === "insert_blocks" && put.blocks.at(-1)?.picture !== undefined;
  const drawn = under || overDrawn(n, t, at);
  const other = beside(n, at, where === "after" ? 1 : -1);
  const table = (!under && isTable(n, at)) || (!drawn && isTable(n, other));
  const alike = nearest(all, at).find((x) => x.label !== "" && ofTable(n, x.p) === table);
  return alike?.label ?? (table ? "Table" : "Figure");
}

const placeIn = (n: Named, { where, at }: Pick<ListSpot, "where" | "at">): number =>
  where === "after" ? elementRange(n.t, at).to : (n.t.start[at] ?? 0);

/** The number a new caption of `series` shows at `spot`: one more than the one before it, new ones of its batch with it. */
function numberAt(c: Context, n: Named, all: readonly Caption[], series: string, spot: ListSpot): string {
  const from = placeIn(n, spot);
  const before = all.filter((x) => x.series.toLowerCase() === series.toLowerCase() && (n.t.start[x.p.at] ?? 0) < from);
  const last = shown(before.at(-1)?.f.result ?? []).trim();
  const beside = (c.batch ?? []).slice(0, spot.index).flatMap((op, index) => {
    const news = op.op === "insert_blocks" ? op.blocks.filter((b) => b.caption !== undefined) : [];
    const t = news.length === 0 || op.op !== "insert_blocks" ? null : locateTarget(c, op.anchor);
    if (t?.ok !== true || op.op !== "insert_blocks") return [];
    const at = { where: op.where, index, at: sourceAt(t.value.block) };
    return placeIn(n, at) > from ? [] : news.filter((b) => seriesFor(all, labelAt(c, n, all, at, t.value, b.caption?.label)) === series);
  });
  return `${(/^\d+$/u.test(last) ? Number(last) : before.length) + beside.length + 1}`;
}

const labelled = (x: Caption, label: string): boolean => [x.label.toLowerCase(), x.series.toLowerCase()].includes(label.toLowerCase());
/** The series that captions of this label count: the file's, else one of its name. */
const seriesFor = (all: readonly Caption[], label: string): string => all.find((x) => labelled(x, label))?.series ?? label.replaceAll(" ", "_");

/** The w:rPr of new words in this look. */
const lookXml = (n: Named, { run }: Look): string => (run < 0 ? "" : looksOf(n, run));

/** A field of plain runs in one look, its result `text`. */
function fieldXml(w: W, rPr: string, code: string, text: string): string {
  const run = (inner: string): string => `<${w.el("r")}>${rPr}${inner}</${w.el("r")}>`;
  const mark = (type: string): string => run(`<${w.el("fldChar")}${w.attrs({ fldCharType: type })}/>`);
  const instr = `<${w.el("instrText")} xml:space="preserve">${escapeText(code)}</${w.el("instrText")}>`;
  return `${mark("begin")}${run(instr)}${mark("separate")}${newRun(w, rPr, text)}${mark("end")}`;
}

/** Words with the marks given them, in this look, whose own marks stay on all of them. */
export function wordsXml(n: Named, w: W, text: string, marks: readonly MarkSpan[] | undefined, look: Look): string {
  const rPr = look.run < 0 ? -1 : child(n, look.run, "w:rPr");
  const base = (rPr < 0 ? [] : children(n, rPr)).map((c) => {
    const { from, to } = elementRange(n.t, c);
    return { name: n.name[c] ?? "", xml: n.t.source.slice(from, to) };
  });
  const pieces = text === "" ? [] : (runsOf(text, 0, marks, marksOf(look.props)) ?? [{ text, marks: null }]);
  return pieces
    .map((x) => {
      const inner = withFormat(w, base, x.marks === null ? {} : formatFor(x.marks, look.props));
      return newRun(w, inner === "" ? "" : `<${w.el("rPr")}>${inner}</${w.el("rPr")}>`, x.text);
    })
    .join("");
}

/** The file's Caption style, or Word's. */
function captionStyle(c: Context, defines: Definition[]): { readonly id: string | null; readonly props: RunProps } {
  const { sheet } = c.wdoc;
  const own = [...sheet.byId].find(([, s]) => s.name?.toLowerCase() === "caption")?.[0];
  const built = own === undefined ? builtinStyle(sheet, "Caption", "paragraph") : null;
  if (built !== null) defines.push({ k: "style", id: built.id, xml: builtinXml(sheet, built) });
  const id = own ?? built?.id ?? null;
  return { id, props: effectiveProps(built === null ? sheet : withBuiltin(sheet, built), id, null, {}) };
}

/** The new caption `asked`, whose words are `text`. */
export function newCaption(
  c: Context,
  t: Target,
  asked: NewCaption,
  { text, marks }: { readonly text: string; readonly marks?: readonly MarkSpan[] },
  spot: ListSpot,
): Found<NewLines> {
  const place = placeOfList(c, t, spot);
  if (!place.ok) return place;
  const n = place.value;
  const w = wAt(n.t, spot.at);
  const all = captionsIn(c.wdoc.stories.find((s) => s.scope === "body"));
  const label = labelAt(c, n, all, spot, t, asked.label);
  const own = nearest(all.filter((x) => labelled(x, label)), spot.at);
  const [like] = own;
  const series = seriesFor(all, label);
  const shape = [...own, ...nearest(all.filter((x) => !labelled(x, label)), spot.at)].reduce<Shape | null>((s, x) => s ?? shapeOf(n, x), null);
  const number = numberAt(c, n, all, series, spot);
  const word = like?.label === undefined || like.label === "" ? label : like.label;

  const defines: Definition[] = [];
  const style = shape === null ? captionStyle(c, defines) : null;
  const plain: Look = { run: -1, props: style?.props ?? {} };
  const space = shape?.label.space ?? " ";
  const switches = shape?.number.switches ?? "\\* ARABIC";
  const sign = shape?.sign ?? { ...plain, text: WORDS_SIGN };
  const markup = [
    newRun(w, lookXml(n, shape?.label ?? plain), `${word}${space}`),
    shape?.chapter.xml ?? "",
    fieldXml(w, lookXml(n, shape?.number ?? plain), ` SEQ ${series}${switches === "" ? "" : ` ${switches}`} `, number),
    text === "" ? "" : newRun(w, lookXml(n, sign), sign.text),
    wordsXml(n, w, text, marks, shape?.words ?? plain),
  ].join("");
  const shows = `${word}${space}${shape?.chapter.text ?? ""}⟦field SEQ: "${number}"⟧${text === "" ? "" : sign.text}${text}`;
  // Word keeps a caption over a table or a picture on its page.
  const keeps = style !== null && spot.where === "before" && overDrawn(n, t, spot.at) ? `<${w.el("keepNext")}/>` : "";
  const block =
    style === null
      ? { like: shape?.like ?? null }
      : { like: null, style: style.id, look: { pPr: keeps, run: [], words: [] } };
  return found({ blocks: [{ ...block, likeAnchor: null, text: shows, markup }], marks: [], defines });
}
