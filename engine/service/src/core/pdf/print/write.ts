// New lines drawn on a page, in a content stream of their own after the page's: the page's own streams between a "q"
// and what restores every graphics state they leave saved, so the new letters stand where the paper says, whatever
// the page's content does to its space. No stream of the page is written again.
import { zlibSync } from "fflate";
import type { ObjRef } from "@agentic-office/types";
import { num, stringOf } from "../fill/appearance.ts";
import type { DrawFont } from "../fill/fonts.ts";
import {
  arrayOf,
  dictOf,
  nameOf,
  pdfArray,
  pdfDict,
  pdfName,
  pdfRef,
  pdfStream,
  sameValue,
  withKey,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { at, resolve, type PageModel } from "../read/index.ts";
import { textMatrix } from "../stamp/page.ts";
import { balanceOf } from "../stamp/walk.ts";
import { nameWritten } from "../words/rewrite.ts";
import type { PlacedRow } from "./place.ts";
import type { LineMark } from "./tags.ts";

/** Rows of one line, in one size and colour. */
export interface DrawnLine {
  readonly rows: readonly PlacedRow[];
  readonly size: number;
  readonly colour: string;
  /** What ties its letters to their element in a tagged file; null in a file with no tags. */
  readonly mark: LineMark | null;
}

/** ao's own streams that leave the page's space as it was at its start: its new words', and its stamps'. */
const [WORDS, STAMPS] = ["AOWords", "AOStamp"];

const colourOf = (hex: string): string =>
  `${[1, 3, 5].map((k) => num(Number.parseInt(hex.slice(k, k + 2), 16) / 255)).join(" ")} rg`;

/** A run's letters shown, a blank its font has none of as a move, and one made wider with its own after it. */
function shown(font: DrawFont, letters: PlacedRow["runs"][number]["letters"]): string {
  const parts: string[] = [];
  let codes: number[] = [];
  const flush = (): void => {
    if (codes.length > 0) parts.push(stringOf(font, codes));
    codes = [];
  };
  for (const l of letters) {
    const move = l.code >= 0 ? (l.more ?? 0) : l.w;
    if (l.code >= 0) codes.push(l.code);
    if (move === 0) continue;
    flush();
    parts.push(num(-1000 * move));
  }
  flush();
  return parts.length === 1 && letters.every((l) => l.code >= 0 && l.more === undefined) ? `${parts[0] ?? ""} Tj` : `[${parts.join(" ")}] TJ`;
}

function rowText(page: PageModel, r: PlacedRow, l: Omit<DrawnLine, "mark">, named: (f: DrawFont) => string): string {
  const shows = r.runs.map((run) => `${nameWritten(named(run.font))} ${num(l.size)} Tf ${shown(run.font, run.letters)}`);
  return `BT ${colourOf(l.colour)} ${textMatrix(page, r.x, r.base)} Tm ${shows.join(" ")} ET`;
}

function freeName(taken: ReadonlyMap<string, PdfValue>): string {
  let k = 1;
  while (taken.has(`AOFace${k}`)) k++;
  return `AOFace${k}`;
}

/** The page's content streams as /Contents lists them; one this change wrote is no object of the file yet. */
function contentsOf(doc: ObjectDoc, value: PdfValue): PdfValue[] {
  const c = dictOf(value)?.get("Contents") ?? null;
  const list = arrayOf(resolve(doc, c));
  return list !== null ? [...list] : c?.t === "ref" ? [c] : [];
}

/**
 * The page's dictionary with the lines drawn after all it has. `resources`: the ones it draws with, its own or those
 * it has from the page tree; `data`: a content stream's bytes, one written in this change among them.
 */
export function pageWith(
  doc: ObjectDoc,
  page: PageModel,
  value: PdfValue,
  resources: PdfValue | null,
  lines: readonly DrawnLine[],
  o: {
    readonly next: (value: PdfValue) => ObjRef;
    readonly streamOf: (v: PdfValue) => { readonly dict: ReadonlyMap<string, PdfValue>; readonly data: Uint8Array };
  },
): PdfValue {
  const fonts = new Map(dictOf(at(doc, resources, "Font")) ?? []);
  const named = (f: DrawFont): string => {
    const had = [...fonts].find(([, v]) => sameValue(v, f.entry))?.[0];
    if (had !== undefined) return had;
    const name = freeName(fonts);
    fonts.set(name, f.entry);
    return name;
  };
  const text = lines.flatMap(({ mark, ...l }) => {
    const rows = l.rows.map((r) => rowText(page, r, l, named));
    return mark === null ? rows : [`/${mark.type} <</MCID ${mark.mcid}>> BDC`, ...rows, "EMC"];
  });
  const had = contentsOf(doc, value).map((v) => ({ v, ...o.streamOf(v) }));
  const last = had.at(-1);
  const closed = last !== undefined && [WORDS, STAMPS].some((k) => nameOf(last.dict.get(k)) === "Close");
  const open = had.length === 0 || closed ? [] : balanceOf(had.map((s) => s.data)).open;
  const isolated = had.length > 0 && !closed;
  const closing = isolated ? [...[...open].reverse().map((x) => (x === "q" ? "Q" : "EMC")), "Q"] : [];
  const stream = pdfStream(
    [[WORDS, pdfName("Close")], ["Filter", pdfName("FlateDecode")]],
    zlibSync(latin1Bytes([...closing, "q", ...text, "Q", ""].join("\n"))),
  );
  const list = [
    ...(isolated ? [pdfRef(o.next(pdfStream([[WORDS, pdfName("Open")]], latin1Bytes("q\n"))))] : []),
    ...had.map((s) => s.v),
    pdfRef(o.next(stream)),
  ];
  const now = withKey(value, "Contents", pdfArray(list));
  const rest = [...(dictOf(resolve(doc, resources)) ?? [])].filter(([k]) => k !== "Font");
  return withKey(now, "Resources", pdfDict([...rest, ["Font", pdfDict(fonts)]]));
}
