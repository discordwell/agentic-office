// What each heading unit of a PDF is in its Word file. The title is the largest heading, on the first page with a line
// or two at most over it, as a letterhead's; the subtitle a line under it set as no heading of the text is. A
// heading's level is its tag's where the file is tagged (H1 to H6, deeper than 3 as 3), else its bookmark's depth, else
// its face's place among the headings' faces. A line set in bold or italics that heads nothing is text: a sign-off, a
// line over the title, one the tags call a paragraph where they name headings.
import type { OutlineItem } from "@agentic-office/contracts";
import type { PdfModel, TextSpan } from "../../core/pdf/read/index.ts";
import type { Unit } from "./read.ts";
import { mainFace } from "./text.ts";
import type { Face, HeadingLevel } from "./types.ts";

/** What a heading unit is: the title, the line under it that heads nothing, or a heading of a level. */
export type Rank = HeadingLevel | "title" | "subtitle";

export interface Headed {
  /** The units, those that head nothing as text. */
  readonly units: readonly Unit[];
  readonly levels: ReadonlyMap<Unit, Rank>;
}

/** Type this much larger than body text keeps its size only as a heading; a file's one heading so much larger is its title. */
const LARGE = 1.2;
const ALONE = 1.5;

const norm = (s: string): string => s.toLowerCase().replace(/\s+/gu, " ").trim();
const capped = (n: number): HeadingLevel => (n <= 1 ? 1 : n === 2 ? 2 : 3);
const faceKey = (f: Face | null): string => (f === null ? "" : `${f.size}|${f.bold}`);

/** Each bookmark's title by its depth from 1. */
function bookmarkDepths(items: readonly OutlineItem[], depth = 1, out = new Map<string, number>()) {
  for (const i of items) {
    if (!out.has(norm(i.title))) out.set(norm(i.title), depth);
    bookmarkDepths(i.children, depth + 1, out);
  }
  return out;
}

/** The levels the file itself gives, by tag or bookmark. */
function givenLevels(heads: readonly Unit[], model: PdfModel): Map<Unit, Rank> {
  const depths = bookmarkDepths(model.outline);
  const out = new Map<Unit, Rank>();
  for (const u of heads) {
    const tag = /^H([1-6])$/u.exec(u.tag ?? "")?.[1];
    const depth = depths.get(norm(u.lines.map((l) => l.text).join(" ")));
    if (u.tag === "Title") out.set(u, "title");
    else if (tag !== undefined) out.set(u, capped(Number(tag)));
    else if (depth !== undefined) out.set(u, capped(depth));
  }
  return out;
}

/** A few short lines, as a date and a name are: no text a heading could stand over. */
const few = (units: readonly Unit[]): boolean =>
  units.every((u) => (u.k === "text" || u.k === "heading") && u.lines.length <= 2) && units.flatMap((u) => u.lines).length <= 4;

/** The headings of a file as they are set: their faces, and the size of its body text. */
interface Heads {
  readonly units: readonly Unit[];
  readonly heads: readonly Unit[];
  readonly faceOf: (u: Unit) => Face | null;
  readonly body: number;
}

const sizeIn = ({ faceOf }: Heads, u: Unit | undefined): number => (u === undefined ? 0 : (faceOf(u)?.size ?? 0));

/** The title no tag names: larger than every other heading, on the first page, a few lines at most over it. */
function titleIn(s: Heads, given: ReadonlyMap<Unit, Rank>): Unit | null {
  const [top, next] = [...s.heads].sort((a, b) => sizeIn(s, b) - sizeIn(s, a));
  if (top === undefined || top.page !== 1 || given.has(top) || sizeIn(s, next) >= sizeIn(s, top)) return null;
  const at = s.units.indexOf(top);
  // One heading alone under other lines is a title only by its size.
  const least = s.heads.length > 1 ? LARGE : ALONE;
  return at === 0 || (few(s.units.slice(0, at)) && sizeIn(s, top) >= least * s.body) ? top : null;
}

/**
 * The line under the title that heads nothing: a larger heading comes next, or after a line or two; or one set
 * otherwise, bold where it is not or upright where it slants, and no other heading is set as it is.
 */
function subtitleIn(s: Heads, title: Unit, given: ReadonlyMap<Unit, Rank>): Unit | null {
  const at = s.units.indexOf(title) + 1;
  const under = s.units[at];
  if (under?.k !== "heading" || given.has(under)) return null;
  const to = s.units.findIndex((u, k) => k > at && u.k === "heading");
  const next = s.units[to];
  if (next === undefined || !few(s.units.slice(at + 1, to))) return null;
  const [own, theirs] = [s.faceOf(under), s.faceOf(next)];
  const alone = s.heads.every((u) => u === under || faceKey(s.faceOf(u)) !== faceKey(own));
  const smaller = sizeIn(s, under) < sizeIn(s, next) && (to === at + 1 || alone);
  return smaller || (alone && (own?.bold !== theirs?.bold || own?.italic !== theirs?.italic)) ? under : null;
}

/** Whether a line that no tag or bookmark makes a heading heads nothing, and is no larger than bold or italics show. */
function headsNothing(s: Heads, u: Unit, title: Unit | null, tagged: boolean, model: PdfModel): boolean {
  if (sizeIn(s, u) >= LARGE * s.body) return false;
  const at = s.units.indexOf(u);
  if ((tagged && u.tag !== null) || (title !== null && at < s.units.indexOf(title))) return true;
  const next = s.units[at + 1];
  const face = s.faceOf(u);
  if (next === undefined) return s.units.length > 1 && model.pages[u.page - 1]?.images.length === 0;
  return next.k === "heading" && face?.italic === true && !face.bold;
}

/**
 * Each other heading's level by its face, largest first: a face a levelled heading has keeps that level, and each other
 * one goes one level under the face before it, so a heading set larger than a tagged one is never placed below it.
 */
function byFace(s: Heads, left: readonly Unit[], given: ReadonlyMap<Unit, Rank>): Map<Unit, Rank> {
  const known = new Map<string, HeadingLevel>();
  const key = (u: Unit): string => faceKey(s.faceOf(u));
  for (const [u, l] of given) if (typeof l === "number" && !known.has(key(u))) known.set(key(u), l);
  const faces = [...new Set([...known.keys(), ...left.map(key)])].sort(
    (a, b) => Number(b.split("|")[0]) - Number(a.split("|")[0]) || (b > a ? 1 : -1),
  );
  const levels = new Map<string, HeadingLevel>();
  let at = 0;
  for (const k of faces) {
    at = known.get(k) ?? at + 1;
    levels.set(k, capped(at));
  }
  return new Map(left.map((u) => [u, levels.get(key(u)) ?? 1]));
}

/** The units with what each heading of them is. `face`: how the Word file sets a span; `body`: body text's size. */
export function headed(units: readonly Unit[], model: PdfModel, face: (s: TextSpan) => Face, body: number): Headed {
  const heads = units.filter((u) => u.k === "heading");
  const faces = new Map(heads.map((u) => [u, mainFace(u.lines, face)]));
  const s: Heads = { units, heads, faceOf: (u) => faces.get(u) ?? null, body };
  const levels = givenLevels(heads, model);
  const tagged = heads.some((u) => /^H[1-6]$/u.test(u.tag ?? ""));
  const title = units.find((u) => levels.get(u) === "title") ?? titleIn(s, levels);
  const subtitle = title === null ? null : subtitleIn(s, title, levels);
  if (title !== null) levels.set(title, "title");
  if (subtitle !== null) levels.set(subtitle, "subtitle");
  const left = heads.filter((u) => !levels.has(u));
  const none = new Set<Unit>(left.filter((u) => headsNothing(s, u, title, tagged, model)));
  for (const [u, l] of byFace(s, left.filter((u) => !none.has(u)), levels)) levels.set(u, l);
  return { units: units.map((u) => (none.has(u) ? { ...u, k: "text" } : u)), levels };
}
