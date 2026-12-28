// A new caption (NewBlock.caption): its label, a SEQ field that counts it, and its words. It is made as the nearest of
// the file's captions with its label is, else as the nearest of another: that one's paragraph, the sign between number
// and words, the chapter's number before its own, and the look of each, all as they read with their pending changes
// accepted. Where the file has none it is Word's own, in the Caption style. Its number is one more than that of the
// caption before it; those after it, and the references to them, count on from it as from any other (captions.ts,
// refs.ts). A label left out is by what it stands beside (caption-label.ts).
import type { MarkSpan, NewCaption } from "@agentic-office/types";
import { removes } from "../revisions/read/shape.ts";
import { withFormat } from "../revisions/write/format.ts";
import { newRun, wAt, type W } from "../revisions/write/xml.ts";
import type { Definition } from "../styles/define.ts";
import { builtinNamed, builtinXml } from "../styles/builtins.ts";
import { effectiveProps, marksOf, type RunProps } from "../styles/index.ts";
import { child, children, fieldName, type Named, type Piece, type Story, type WPara } from "../wml/index.ts";
import { elementRange, escapeText } from "../xml/index.ts";
import { captionsIn, nearestTo, type Caption } from "./caption-copy.ts";
import { drawnAt, labelFor, ofAt } from "./caption-label.ts";
import { typedCaptions } from "./caption-typed.ts";
import { freeId } from "./contents.ts";
import { withBuiltin } from "./first-use.ts";
import type { NewLines } from "./insert.ts";
import { formatFor, runsOf } from "./marked.ts";
import { placeOfList, type ListSpot } from "./new-contents.ts";
import { shown } from "./ref-written.ts";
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
const isWords = (p: Piece): p is Words => p.k === "text" || p.k === "tab";
const textIn = (p: Words): string => (p.k === "tab" ? "⇥" : p.text);
/** What pieces show once their pending changes are accepted, less the marks of comments. */
const standing = (pieces: readonly Piece[]): Piece[] => pieces.filter((x) => x.k !== "mark" && !("revs" in x && removes(x.revs)));

/** What stands between a caption's number and its words: a sign or two and the room round them. */
const SIGN = /^[ \u00a0⇥\u2002\u2003]*[.:;,)\]|\-\u2013\u2014]{0,2}[ \u00a0⇥\u2002\u2003]*/u;
const WORDS_SIGN = ": ";

/** The shape of a caption of the file; null for one that holds more than words round its number. */
function shapeOf(n: Named, { p, f, at }: Caption): Shape | null {
  if (at < 0 || f.end < 0 || (p.mark !== null && removes([p.mark])) || p.sect >= 0 || p.para.pageBreak === true) return null;
  const before = standing(p.pieces.slice(0, at));
  const styled = before.findIndex((x) => x.k === "field" && fieldName(x.instr) === "STYLEREF");
  const [head, tail] = styled < 0 ? [before, []] : [before.slice(0, styled), before.slice(styled + 1)];
  const chapter = styled < 0 ? null : before[styled];
  const [first] = head;
  if (first === undefined || !isWords(first) || !head.every(isWords) || !tail.every(isWords)) return null;
  const space = /^\s*[^\s\d⇥][^\d⇥]*?([ \u00a0])$/u.exec(head.map(textIn).join(""))?.[1];
  if (space === undefined) return null;
  const look = ({ run, props }: Words): Look => ({ run, props });
  const w = wAt(n.t, p.at);
  const rest = standing(p.pieces.slice(at + 1));
  const after = rest.slice(0, rest.findIndex((x) => !isWords(x)) < 0 ? rest.length : rest.findIndex((x) => !isWords(x))) as Words[];
  const text = after.map(textIn).join("");
  const sign = SIGN.exec(text)?.[0] ?? "";
  /** The piece that holds the character at `k` of what follows the number. */
  const holding = (k: number): Words | undefined => {
    let to = 0;
    return after.find((x) => (to += textIn(x).length) > k);
  };
  /** How a field shows its result. */
  const result = (x: Caption["f"]): Look => look(standing(x.result).find(isWords) ?? first);
  const worded = sign !== "" && sign.length < text.length;
  return {
    like: p,
    label: { ...look(first), space },
    chapter:
      chapter?.k !== "field"
        ? { xml: "", text: "" }
        : {
            xml: `${fieldXml(w, lookXml(n, w, result(chapter)), chapter.instr, shown(chapter.result))}${tail.map((x) => newRun(w, lookXml(n, w, x), textIn(x))).join("")}`,
            text: `⟦field STYLEREF: "${shown(chapter.result)}"⟧${tail.map(textIn).join("")}`,
          },
    number: { ...result(f), switches: f.instr.replace(/^\s*SEQ\s+(?:"[^"]*"|[^\s"\\]+)/iu, "").replace(/\\[rchRCH]\s*\d*(?=\s|$)/gu, "").trim() },
    sign: { ...look(holding(0) ?? first), text: worded ? sign : WORDS_SIGN },
    words: look(holding(worded ? sign.length : 0) ?? first),
  };
}

/** The label of a new caption: the one asked, else by what it goes beside. */
function labelAt(c: Context, n: Named, story: Story, all: readonly Caption[], spot: ListSpot, asked: string | undefined): string {
  if (asked !== undefined) return asked;
  // A picture that an operation before it puts at the same place stands over it.
  const own = c.batch?.[spot.index];
  const put = own?.op !== "insert_blocks" ? undefined : c.batch?.slice(0, spot.index).findLast((x) => x.op === "insert_blocks" && x.anchor === own.anchor && x.where === own.where);
  const under = put?.op === "insert_blocks" && put.blocks.at(-1)?.picture !== undefined;
  // Those typed by hand, and those that this batch puts in with a label asked.
  const others = [
    ...typedCaptions(story, c.wdoc.sheet).map((x) => x.label),
    ...(c.batch ?? []).flatMap((x) => (x.op === "insert_blocks" ? x.blocks.flatMap((b) => b.caption?.label ?? []) : [])),
  ];
  return labelFor(story, nearestTo(story, all, placeIn(n, spot)), others, under ? "picture" : ofAt(story, spot.at, spot.where));
}

/** The token that a place comes before. */
const placeIn = (n: Named, { where, at }: Pick<ListSpot, "where" | "at">): number => (where === "after" ? (n.t.pair[at] ?? at) + 1 : at);

/** The number a new caption of `series` shows at `spot`: one more than the one before it, new ones of its batch with it. */
function numberAt(c: Context, n: Named, story: Story, all: readonly Caption[], series: string, spot: ListSpot): string {
  const from = placeIn(n, spot);
  const before = all.filter((x) => x.series.toLowerCase() === series.toLowerCase() && x.p.at < from);
  const last = shown(before.at(-1)?.f.result ?? []).trim();
  const beside = (c.batch ?? []).slice(0, spot.index).flatMap((op, index) => {
    const news = op.op === "insert_blocks" ? op.blocks.filter((b) => b.caption !== undefined) : [];
    const t = news.length === 0 || op.op !== "insert_blocks" ? null : locateTarget(c, op.anchor);
    if (t?.ok !== true || op.op !== "insert_blocks") return [];
    const at = { where: op.where, index, at: sourceAt(t.value.block) };
    return placeIn(n, at) > from ? [] : news.filter((b) => seriesFor(all, labelAt(c, n, story, all, at, b.caption?.label)) === series);
  });
  return `${(/^\d+$/u.test(last) ? Number(last) : before.length) + beside.length + 1}`;
}

const labelled = (x: Caption, label: string): boolean => [x.label.toLowerCase(), x.series.toLowerCase()].includes(label.toLowerCase());
/** The series that captions of this label count: the file's, else one of its name. */
const seriesFor = (all: readonly Caption[], label: string): string => all.find((x) => labelled(x, label))?.series ?? label.replaceAll(" ", "_");

/** The properties that a run has with a pending change of them accepted. */
function propsOf(n: Named, { run }: Pick<Look, "run">): { readonly name: string; readonly xml: string }[] {
  const rPr = run < 0 ? -1 : child(n, run, "w:rPr");
  return (rPr < 0 ? [] : children(n, rPr)).flatMap((c) => {
    const { from, to } = elementRange(n.t, c);
    return n.name[c] === "w:rPrChange" ? [] : [{ name: n.name[c] ?? "", xml: n.t.source.slice(from, to) }];
  });
}
const rPrOf = (w: W, inner: string): string => (inner === "" ? "" : `<${w.el("rPr")}>${inner}</${w.el("rPr")}>`);
/** The w:rPr of new words in this look. */
const lookXml = (n: Named, w: W, look: Pick<Look, "run">): string => rPrOf(w, propsOf(n, look).map((x) => x.xml).join(""));

/** A field of plain runs in one look, its result `text`. */
function fieldXml(w: W, rPr: string, code: string, text: string): string {
  const run = (inner: string): string => `<${w.el("r")}>${rPr}${inner}</${w.el("r")}>`;
  const mark = (type: string): string => run(`<${w.el("fldChar")}${w.attrs({ fldCharType: type })}/>`);
  const instr = `<${w.el("instrText")} xml:space="preserve">${escapeText(code)}</${w.el("instrText")}>`;
  return `${mark("begin")}${run(instr)}${mark("separate")}${newRun(w, rPr, text)}${mark("end")}`;
}

/** Words with the marks given them, in this look, whose own marks stay on all of them. */
export function wordsXml(n: Named, w: W, text: string, marks: readonly MarkSpan[] | undefined, look: Look): string {
  const base = propsOf(n, look);
  const pieces = text === "" ? [] : (runsOf(text, 0, marks, marksOf(look.props)) ?? [{ text, marks: null }]);
  return pieces.map((x) => newRun(w, rPrOf(w, withFormat(w, base, x.marks === null ? {} : formatFor(x.marks, look.props))), x.text)).join("");
}

/** The file's Caption style, or Word's. */
function captionStyle(c: Context, defines: Definition[]): { readonly id: string | null; readonly props: RunProps } {
  const { sheet } = c.wdoc;
  const own = [...sheet.byId].find(([, s]) => s.name?.toLowerCase() === "caption")?.[0];
  const word = own === undefined ? builtinNamed("Caption", "paragraph") : null;
  const built = word === null ? null : { ...word, id: freeId(sheet, word.id) };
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
  const story = c.wdoc.stories.find((s) => s.named === n) as Story;
  const all = captionsIn(story);
  const label = labelAt(c, n, story, all, spot, asked.label);
  const near = nearestTo(story, all, placeIn(n, spot));
  const own = near.filter((x) => labelled(x, label));
  const [like] = own;
  const series = seriesFor(all, label);
  const shape = [...own, ...near.filter((x) => !labelled(x, label))].reduce<Shape | null>((s, x) => s ?? shapeOf(n, x), null);
  const number = numberAt(c, n, story, all, series, spot);
  const word = like?.label === undefined || like.label === "" ? label : like.label;

  const defines: Definition[] = [];
  const style = shape === null ? captionStyle(c, defines) : null;
  const plain: Look = { run: -1, props: style?.props ?? {} };
  const space = shape?.label.space ?? " ";
  const switches = shape?.number.switches ?? "\\* ARABIC";
  const sign = shape?.sign ?? { ...plain, text: WORDS_SIGN };
  const markup = [
    newRun(w, lookXml(n, w, shape?.label ?? plain), `${word}${space}`),
    shape?.chapter.xml ?? "",
    fieldXml(w, lookXml(n, w, shape?.number ?? plain), ` SEQ ${series}${switches === "" ? "" : ` ${switches}`} `, number),
    text === "" ? "" : newRun(w, lookXml(n, w, sign), sign.text),
    wordsXml(n, w, text, marks, shape?.words ?? plain),
  ].join("");
  const shows = `${word}${space}${shape?.chapter.text ?? ""}⟦field SEQ: "${number}"⟧${text === "" ? "" : sign.text}${text}`;
  // Word keeps a caption over a table or a picture on its page.
  const keeps = style !== null && spot.where === "before" && drawnAt(story, spot.at) ? `<${w.el("keepNext")}/>` : "";
  const block =
    style === null
      ? { like: shape?.like ?? null }
      : { like: null, style: style.id, look: { pPr: keeps, run: [], words: [] } };
  return found({ blocks: [{ ...block, likeAnchor: null, text: shows, markup }], marks: [], defines });
}
