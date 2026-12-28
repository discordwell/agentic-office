// A new paragraph that holds a picture alone (NewBlock.picture): the size it is drawn at, and the look of its paragraph.
// It is no wider than the text's room where it goes, nor higher than the page's text, as Word puts one in. It stands as
// the file's nearest picture alone in its paragraph does; where the file has none, as the body's text beside it, but
// with no first-line indent, no number, and no line of a fixed height, which would cut it off.
import { altLabel } from "@agentic-office/contracts/marks";
import type { FileId, NewPicture, PartName } from "@agentic-office/types";
import { printColours, printWords } from "../pdf/pictures/index.ts";
import { pictureFile, type PictureFile } from "../pictures/file.ts";
import { atomToken } from "../projection/coverage.ts";
import { propsOf } from "../revisions/write/blocks.ts";
import { wAt } from "../revisions/write/xml.ts";
import { styleParaProps } from "../styles/index.ts";
import {
  allPieces,
  attr,
  cellWidth,
  child,
  gridWidths,
  type Named,
  type WBlock,
  type WDoc,
  type WPara,
} from "../wml/index.ts";
import type { NewParagraph } from "./insert.ts";
import { textAt } from "./table-page.ts";
import { found, refuse, type Context, type Found, type Target } from "./targets.ts";
import { usualLook } from "./usual.ts";

/** A picture's file with its bytes. */
export interface Image extends PictureFile {
  readonly bytes: Uint8Array;
}
/** A picture to write: its files, its size in points and what its drawing is called. */
export interface PlacedPicture {
  readonly image: Image;
  readonly svg: Uint8Array | null;
  readonly alt: string;
  readonly width: number;
  readonly height: number;
  /** The drawing's id, unlike every other's of the file, and its name. */
  readonly id: number;
  readonly name: string;
}

/** Word's cell margins, left and right together, in twentieths of a point, where a table sets none. */
const CELL_SIDES = 216;
/** The largest id Word takes for a drawing. */
const MOST = 2_147_483_647;

/** The image `file` names, or why it is none. */
export function imageOf(c: Context, file: FileId): Found<Image> {
  const bytes = c.images?.get(file);
  const refused = (why: "not_found" | "format" | "too_large" | "svg"): Found<Image> =>
    refuse({ code: "image_unreadable", image: file, why, files: [...(c.images?.keys() ?? [])] });
  if (bytes === undefined) return refused("not_found");
  const read = pictureFile(bytes);
  if ("why" in read) return refused(read.why === "kind" || read.why === "cut" ? "format" : read.why);
  return found({ ...read, bytes });
}

/** The highest id a drawing of the file has. */
function highestId(wdoc: WDoc): number {
  let top = 0;
  for (const { named: n } of wdoc.stories)
    for (let i = 0; i < n.t.count; i++)
      if (n.name[i] === "wp:docPr") {
        const id = Number(attr(n, i, "", "id") ?? 0);
        if (Number.isInteger(id) && id < MOST - 10_000) top = Math.max(top, id);
      }
  return top;
}

const picturesOf = (blocks: readonly { readonly picture?: NewPicture }[]): number =>
  blocks.filter((b) => b.picture !== undefined).length;

/** The width and height of the text's room at `spot`, in points. */
export function roomAt(c: Context, t: Target, spot: Pick<PictureSpot, "where" | "index" | "at">, n: Named): { width: number; height: number } {
  const text = textAt(c, t, spot.where, spot.index);
  let tc = spot.at;
  while (tc >= 0 && n.name[tc] !== "w:tc") tc = n.t.parent[tc] ?? -1;
  if (tc < 0) return { width: text.width / 20, height: text.height / 20 };
  const own = cellWidth(n, tc);
  const tbl = n.t.parent[n.t.parent[tc] ?? -1] ?? -1;
  const least = Math.min(...gridWidths(n, tbl).filter((w) => w > 0), text.width);
  const width = own?.unit === "dxa" && own.value > 0 ? own.value : least;
  return { width: Math.max(width - CELL_SIDES, CELL_SIDES) / 20, height: text.height / 20 };
}

/** The size of a picture `asked` points wide, or its own, in the room it has: one side follows the other. */
function sizeIn(
  room: { readonly width: number; readonly height: number },
  own: { readonly width: number; readonly height: number },
  asked: number | undefined,
): { readonly width: number; readonly height: number } {
  const tall = own.height / own.width;
  const width = Math.min(asked ?? own.width, room.width, room.height / tall);
  return { width, height: width * tall };
}

const holdsPictureAlone = (p: WPara): boolean => {
  const shown = [...allPieces([p])].filter((x) => x.k !== "mark" && !(x.k === "text" && x.text.trim() === ""));
  const [one] = shown;
  return shown.length === 1 && one?.k === "object" && one.construct === "drawing.inline" && one.alt !== null;
};

/** The paragraphs of a story outside its tables, or those of its cells. */
function* paragraphs(blocks: readonly WBlock[], cells: boolean, cell = false): Generator<WPara> {
  for (const b of blocks) {
    if (b.k === "sdt") yield* paragraphs(b.blocks, cells, cell);
    else if (b.k === "tbl") for (const r of b.rows) for (const c of r.cells) yield* paragraphs(c.blocks, cells, true);
    else if (cells === cell) yield b;
  }
}

const nearest = (of: readonly WPara[], at: number): WPara | undefined =>
  of.reduce<WPara | undefined>((best, p) => (best === undefined || Math.abs(p.at - at) < Math.abs(best.at - at) ? p : best), undefined);

const listed = (p: WPara): boolean => p.numPr !== null && p.numPr.numId !== 0;

/** The nearest of the file's pictures alone in their paragraphs whose paragraphs look alike, two at the least. */
function likePicture(n: Named, of: readonly WPara[], at: number): WPara | undefined {
  const alike = Map.groupBy(of.filter(holdsPictureAlone), (p) => propsOf(n, p.at));
  const most = [...alike.values()].filter((g) => g.length > 1).sort((a, b) => b.length - a.length)[0];
  return nearest((most ?? []).filter((p) => p.para.pageBreak !== true && p.para.lineRule !== "exact"), at);
}

/** The paragraph's look: that of the file's other pictures' paragraphs, or a text paragraph's with what fits a picture. */
function lookAt(c: Context, part: PartName, n: Named, spot: PictureSpot): Pick<NewParagraph, "like" | "style" | "look"> {
  const { at, inCell } = spot;
  const story = c.wdoc.stories.find((s) => s.part === part);
  const all = [...paragraphs(story?.blocks ?? [], inCell)].filter((p) => !listed(p) && p.sect < 0);
  const picture = likePicture(n, all, at);
  if (picture !== undefined) return { like: picture };
  const sheet = c.wdoc.sheet;
  const text = (p: WPara): boolean =>
    p.outlineLvl === null && [...allPieces([p])].some((x) => x.k === "text" && x.text.trim() !== "");
  const plain = (id: string | null): boolean => id === null || id === sheet.defaultParagraph || /body|text/iu.test(id);
  const near = nearest(all.filter((p) => plain(p.styleId) && text(p)), at);
  const own = near?.styleId ?? sheet.defaultParagraph;
  const usual = usualLook(c.wdoc, part, own, inCell, { at, after: spot.where === "after", kind: "plain" });
  const props = styleParaProps(sheet, own);
  const w = wAt(n.t, at);
  const [spacing, ind] = [w.el("spacing"), w.el("ind")].map((el) => new RegExp(`<${el}\\b[^>]*/>`, "gu")) as [RegExp, RegExp];
  const had = usual.pPr.match(spacing)?.[0];
  const exact = had === undefined ? props.lineRule === "exact" : /lineRule=["']exact/u.test(had);
  const auto = w.attrs({ line: "240", lineRule: "auto" });
  const kept = (had ?? `<${w.el("spacing")}/>`).replace(/ [\w.-]+:line(?:Rule)?=(?:"[^"]*"|'[^']*')/gu, "");
  const room = exact ? `${kept.slice(0, -2)}${auto}/>` : (had ?? "");
  const first = (props.first ?? 0) === 0 ? "" : `<${w.el("ind")}${w.attrs({ firstLine: "0" })}/>`;
  // Where the text round it runs from right to left, so does its line, which then starts at the right.
  const bidi = near?.para.bidi === true && props.bidi !== true ? `<${w.el("bidi")}/>` : "";
  const pPr = `${bidi}${room}${first}${usual.pPr.replace(spacing, "").replace(ind, "")}`;
  return { like: null, style: own === sheet.defaultParagraph ? null : own, look: { ...usual, pPr } };
}

/** Where a new picture goes: beside element `at`, as block `k` of the batch's op `index`. */
export interface PictureSpot {
  readonly where: "before" | "after";
  readonly index: number;
  readonly k: number;
  readonly at: number;
  readonly inCell: boolean;
}

/** A picture's label with the print colours its file has, as the reader has them (wml/stories.ts). */
export function pictureLabel(name: string, image: Pick<Image, "bytes">): string {
  const inks = printColours(image.bytes);
  return inks === null ? name : `${name}, ${printWords(inks)}`;
}

/** The new paragraph that holds the picture `asked`. */
export function newPicture(
  c: Context,
  t: Target,
  asked: NewPicture,
  spot: PictureSpot,
): Found<NewParagraph> {
  const image = imageOf(c, asked.image);
  if (!image.ok) return image;
  const svg = asked.svg === undefined ? null : c.images?.get(asked.svg);
  if (svg === undefined) return refuse({ code: "image_unreadable", image: asked.svg ?? asked.image, why: "not_found", files: [] });
  const part = t.story.story.part;
  const n = c.wdoc.stories.find((s) => s.part === part)?.named;
  if (n === undefined) return refuse({ code: "core_fault", guard: "post_write_check", id: `no story in ${part}` });
  const size = sizeIn(roomAt(c, t, spot, n), image.value, asked.width);
  const before = (c.batch ?? []).slice(0, spot.index).reduce((sum, op) => sum + (op.op === "insert_blocks" ? picturesOf(op.blocks) : 0), 0);
  const own = c.batch?.[spot.index];
  const id = highestId(c.wdoc) + 1 + before + (own?.op === "insert_blocks" ? picturesOf(own.blocks.slice(0, spot.k)) : 0);
  const alt = asked.alt.trim();
  const name = `Picture ${id}`;
  return found({
    text: atomToken(`${pictureLabel(`picture "${name}"`, image.value)}, ${altLabel(alt)}`),
    likeAnchor: null,
    ...lookAt(c, part, n, spot),
    picture: { image: image.value, svg, alt, ...size, id, name },
  });
}
