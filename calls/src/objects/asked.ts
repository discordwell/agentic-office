// The typed edits of a call read: each with what of the file it names found, or why it cannot be made. A caller may be in
// no typed language, so every value is looked at here and nowhere after.
import { pictureFile, type NoPicture } from "@agentic-office/service/core";
import { withoutAlt } from "@agentic-office/contracts/marks";
import type { Numbered } from "../change.ts";
import { betweenRows, endsTable, goneToo, type Written } from "../edits.ts";
import type { Laid, Layout } from "../layout.ts";
import type { Refusal } from "../types.ts";
import { listAsked, type AskedList } from "./asked-lists.ts";
import { pagesAsked, type AskedPages } from "./asked-pages.ts";
import { stylesAsked, type AskedStyles } from "./asked-styles.ts";
import { chartAsked, drawnTwice, type AskedChart } from "./chart-asked.ts";
import { noteAsked, type AskedNote } from "./foot.ts";
import { picturesOn, type PictureAt } from "./pictures.ts";
import { refreshAsked, type AskedRefresh } from "./refresh.ts";
import { no, only, record, UNHELD, type Given, type Read } from "./unread.ts";

/** The bytes an operation names: the picture itself, and the SVG it stands in for. */
export interface Bytes {
  readonly image: Uint8Array;
  readonly svg: Uint8Array | null;
}
export type Asked =
  | {
      readonly k: "new_picture";
      readonly edit: number;
      readonly after: Laid;
      readonly bytes: Bytes;
      readonly alt: string;
      readonly width: number | undefined;
    }
  | {
      readonly k: "picture";
      readonly edit: number;
      readonly of: PictureAt;
      readonly bytes: Bytes | null;
      readonly alt: string | undefined;
      readonly width: number | undefined;
      readonly height: number | undefined;
    }
  | AskedChart
  | AskedList
  | AskedNote
  | AskedRefresh
  | AskedPages
  | AskedStyles;

/** `made`: the names of the styles that the call makes, in small letters. */
type Reader = (edit: number, e: Given, layout: Layout, made: ReadonlySet<string>) => Read<Asked>;
/** What reads an edit, by the key that names what it is of. */
const READERS: readonly (readonly [string, Reader])[] = [
  ["picture", (edit, e, layout) => pictureAsked(edit, e, layout)],
  ["chart", chartAsked],
  ["style", stylesAsked],
  ["newStyle", stylesAsked],
  ["head", pagesAsked],
  ["page", pagesAsked],
  ["section", pagesAsked],
  ["contents", listAsked],
  ["caption", listAsked],
  ["footnote", noteAsked],
  ["endnote", noteAsked],
  ["refresh", refreshAsked],
];
const readerOf = (edit: unknown): Reader | undefined => READERS.find(([k]) => record(edit)?.[k] !== undefined)?.[1];
/** Whether an edit is one of these: it is told by the key that names what it is of. */
export const isObject = (edit: unknown): boolean => readerOf(edit) !== undefined;

const FORMS =
  "An edit of a picture is { after, picture: { file, alt, width? } } for a new one, or { picture, width?, height?, file?, alt? } with the id that `read` gives it.";

/** Word's largest page, in points. */
const MOST = 1584;

const KINDS = "Word takes a PNG, a JPEG, a GIF or a TIFF, or an SVG with a PNG of it as `png`";
function whyNot(n: NoPicture, what: string): string {
  if (n.why === "too_large") return `${what} is larger than 25 MB: make it smaller first.`;
  if (n.why === "cut") return `${what} is cut short or damaged: its bytes end before the picture does.`;
  return `${what} is ${n.kind ?? "no picture ao knows"}. ${KINDS}.`;
}

/** `file`, and `png` beside an SVG. */
function bytesOf(e: Given): Read<Bytes> {
  const { file, png } = e;
  if (!(file instanceof Uint8Array)) return no("picture_unread", "`file` is the picture's bytes, a Uint8Array.");
  if (png !== undefined && !(png instanceof Uint8Array)) return no("picture_unread", "`png` is a PNG's bytes, a Uint8Array.");
  const read = pictureFile(file);
  const vector = "why" in read && read.why === "svg";
  if (!vector) {
    if ("why" in read) return no("picture_unread", whyNot(read, "`file`"));
    if (png !== undefined) return no("picture_unread", "`png` goes beside an SVG alone, and `file` is none.");
    return { ok: true, value: { image: file, svg: null } };
  }
  if (png === undefined)
    return no("picture_unread", "An SVG needs the same picture as a PNG beside it, `png`, for programs that draw no SVG.");
  const drawn = pictureFile(png);
  if ("why" in drawn || drawn.ext !== "png") return no("picture_unread", "`png` is no PNG that can be read.");
  return { ok: true, value: { image: png, svg: file } };
}

function points(e: Given, key: string): Read<number | undefined> {
  const v = e[key];
  if (v === undefined) return { ok: true, value: undefined };
  if (typeof v === "number" && v >= 1 && v <= MOST) return { ok: true, value: v };
  return no("size_unread", `\`${key}\` is a number of points from 1 to ${MOST}.`);
}

function altIn(e: Given, needed: boolean): Read<string | undefined> {
  const { alt } = e;
  if (alt === undefined && !needed) return { ok: true, value: undefined };
  if (typeof alt !== "string") return no("alt_missing", "`alt` is the picture's words for a reader who cannot see it, or \"\" for one that only adorns.");
  if (UNHELD.test(alt)) return no("text_unread", "`alt` holds a character that no Word file can.");
  return { ok: true, value: alt };
}

function newPicture(edit: number, e: Given, picture: Given, { lines }: Layout): Read<Asked> {
  if (!only(e, ["after", "picture"]) || typeof e["after"] !== "string" || !only(picture, ["file", "png", "alt", "width"])) return no("edit_unread", FORMS);
  const after = lines.find((l) => l.line === e["after"]);
  if (after === undefined) return no("line_unknown", `The file has no line ${e["after"]}.`);
  if (after.kind === "row" && !endsTable(lines, after)) return no("between_rows", betweenRows(after));
  const [bytes, alt, width] = [bytesOf(picture), altIn(picture, true), points(picture, "width")];
  if (!bytes.ok) return bytes;
  if (!alt.ok) return alt;
  if (!width.ok) return width;
  return { ok: true, value: { k: "new_picture", edit, after, bytes: bytes.value, alt: alt.value ?? "", width: width.value } };
}

function changedPicture(edit: number, e: Given, id: string, layout: Layout): Read<Asked> {
  if (!only(e, ["picture", "width", "height", "file", "png", "alt"]) || Object.keys(e).length < 2) return no("edit_unread", FORMS);
  const of = [...picturesOn(layout).values()].flat().find((p) => p.picture.id === id);
  if (of === undefined) return no("picture_unknown", `The file has no picture ${id}.`);
  const files = e["file"] !== undefined || e["png"] !== undefined;
  if (files && of.picture.kind !== "picture")
    return no("no_picture", `${id} is a ${of.picture.kind}, which holds no picture's file: another size and alt text can be written, and no other file.`);
  const [alt, width, height] = [altIn(e, false), points(e, "width"), points(e, "height")];
  const bytes = files ? bytesOf(e) : { ok: true as const, value: null };
  if (!bytes.ok) return bytes;
  if (!alt.ok) return alt;
  if (!width.ok) return width;
  if (!height.ok) return height;
  return { ok: true, value: { k: "picture", edit, of, bytes: bytes.value, alt: alt.value, width: width.value, height: height.value } };
}

function pictureAsked(edit: number, e: Given, layout: Layout): Read<Asked> {
  const { picture } = e;
  const fresh = record(picture);
  return typeof picture === "string" ? changedPicture(edit, e, picture, layout) : fresh !== null ? newPicture(edit, e, fresh, layout) : no("edit_unread", FORMS);
}

const TOKENS = /⟦picture\b[^⟦⟧]*⟧/gu;
/** The pictures a text shows, in its order, whatever it says of their alt text. */
const shown = (text: string): string => (withoutAlt(text).match(TOKENS) ?? []).join();

/** Why a picture cannot be changed beside what the edits of text make of its line; null where they leave it its place. */
function lineChanged(edit: number, line: Laid, texts: Numbered, { removed: gone, moved, decided }: Written): Refusal | null {
  const later = "Change the picture in a call after this one, on the file given back.";
  if (moved.has(line)) return { edit, code: "line_moved", said: `Another edit moves the line ${line.line}. ${later}` };
  if (gone.has(line)) return goneToo(edit, line);
  if (decided.some((d) => d.line === line)) return { edit, code: "line_changed", said: `Another edit decides a tracked change of the line ${line.line}. ${later}` };
  const words = texts.map(([, e]) => record(e)).find((e) => e?.["line"] === line.line)?.["text"];
  if (typeof words !== "string" || shown(words) === shown(line.text)) return null;
  return { edit, code: "line_changed", said: `Another edit gives the line ${line.line} other pictures, or its own in another order. ${later}` };
}

/** `texts`, `written`: the call's edits of text, and what they make. The edits read, in their order; two that ask one thing of one picture are not both made. */
export function objectsAsked(
  layout: Layout,
  edits: Numbered,
  texts: Numbered,
  written: Written,
): { readonly asked: readonly Asked[]; readonly refused: readonly Refusal[] } {
  const [asked, refused]: [Asked[], Refusal[]] = [[], []];
  const made = new Set(edits.flatMap(([, given]) => [record(given)?.["newStyle"]].flatMap((x) => (typeof x === "string" ? [x.trim().toLowerCase()] : []))));
  for (const [edit, given] of edits) {
    const r = (readerOf(given) ?? pagesAsked)(edit, record(given) ?? {}, layout, made);
    if (!r.ok) {
      refused.push({ edit, code: r.code, said: r.said });
      continue;
    }
    const { value } = r;
    const beside =
      value.k === "picture" || value.k === "chart"
        ? lineChanged(edit, value.of.line, texts, written)
        : value.k === "section" && written.removed.has(value.before)
          ? { ...goneToo(edit, value.before), said: `Another edit takes the line ${value.before.line} out: name the line that the section starts with then.` }
          : null;
    if (beside !== null) refused.push(beside);
    else if (value.k === "page" && asked.some((x) => x.k === "page" && x.section === value.section))
      refused.push({ edit, code: "page_named_twice", said: `Another edit changes the page of section ${value.section} already: ask all of one page in one edit.` });
    else if (value.k === "new_style" && asked.some((x) => x.k === "new_style" && x.style.toLowerCase() === value.style.toLowerCase()))
      refused.push({ edit, code: "style_exists", said: `Another edit makes the style ${value.style} already.` });
    else if (value.k === "style" && asked.some((x) => x.k === "style" && x.lines.some((l) => value.lines.includes(l))))
      refused.push({ edit, code: "line_named_twice", said: "Another edit gives one of these lines a style already: name each line in one of them." });
    else if ((value.k === "picture" || value.k === "chart") && asked.some((x) => x.k === value.k && x.of.picture.id === value.of.picture.id))
      refused.push({ edit, code: `${value.k}_named_twice`, said: `Another edit changes the ${value.k} ${value.of.picture.id} already: ask all of one ${value.k} in one edit.` });
    else if (value.k === "chart" && asked.some((x) => x.k === "chart" && drawnTwice(x, value)))
      refused.push({ edit, code: "chart_named_twice", said: `The chart ${value.of.picture.id} is drawn from the same figures as another that an edit changes, and shows what that does: ask all of them in one edit.` });
    else if (value.k === "refresh" && asked.some((x) => x.k === "refresh")) refused.push({ edit, code: "contents_named_twice", said: "Another edit brings the lists up to date already: give all the pages in one edit." });
    else asked.push(value);
  }
  return { asked, refused };
}
