// Words of a cell with a look of their own, as one bold word of a note or the raised 3 of "10³" typed as a 3: openpyxl
// reads a cell's text without them unless it is told to keep them, and the file it saves has the whole text in one look.
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, type Finding } from "@agentic-office/service/ao/check";
import { packagePart } from "@agentic-office/service/core/opc";
import type { CellModel, FontFacts, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { decodeAttribute } from "@agentic-office/service/core/xml";
import { formatA1 } from "@agentic-office/types";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Words named with the look they had, and sheets with their cells; of the others the place alone, or how many. */
const NAMED = 2;
/** Looks that say something: what is struck out does not hold, and 10³ is not 103. */
const SAYS: ReadonlySet<string> = new Set(["struck out", "raised", "lowered"]);

interface Run {
  readonly text: string;
  readonly looks: ReadonlySet<string>;
}
const isOn = (rPr: string, name: string): boolean => new RegExp(`<(?:\\w+:)?${name}(?:\\s+val="(?:1|true|single|double|singleAccounting|doubleAccounting)")?\\s*/>`, "u").test(rPr);
/** The looks of a run a reader sees at once; black and white are no colour, as programs write them out for the plain text. */
function looksIn(rPr: string): ReadonlySet<string> {
  const color = /<(?:\w+:)?color\b([^>]*)>/u.exec(rPr)?.[1] ?? "";
  const isColour = /\srgb="(?!(?:FF|00)?(?:000000|FFFFFF)")/iu.test(color) || /\stheme="(?![01]")/u.test(color);
  const raised = /<(?:\w+:)?vertAlign\s+val="(superscript|subscript)"/u.exec(rPr)?.[1];
  return new Set([
    ...(isOn(rPr, "b") ? ["bold"] : []),
    ...(isOn(rPr, "i") ? ["italic"] : []),
    ...(isOn(rPr, "u") ? ["underlined"] : []),
    ...(isOn(rPr, "strike") ? ["struck out"] : []),
    ...(raised === undefined ? [] : [raised === "superscript" ? "raised" : "lowered"]),
    ...(isColour ? ["in a colour"] : []),
  ]);
}
const looksOf = (f: FontFacts | undefined): ReadonlySet<string> =>
  new Set(f === undefined ? [] : [...(f.bold ? ["bold"] : []), ...(f.italic ? ["italic"] : []), ...(f.underline === null || f.underline === "none" ? [] : ["underlined"]), ...(f.strike ? ["struck out"] : [])]);

const RUN = /<(?:\w+:)?r>([\s\S]*?)<\/(?:\w+:)?r>/gu;
const itemsKnown = new WeakMap<OpenDocument, readonly string[]>();
/** The shared strings of a workbook as they stand in it. */
function itemsOf(doc: OpenDocument, model: WorkbookModel): readonly string[] {
  const known = itemsKnown.get(doc);
  if (known !== undefined) return known;
  const xml = model.strings.part === null ? "" : (packagePart(doc, model.strings.part)?.xml?.text ?? "");
  const items = [...xml.matchAll(/<(?:\w+:)?si(?:\s[^>]*)?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?si>)/gu)].map((m) => m[1] ?? "");
  itemsKnown.set(doc, items);
  return items;
}
/** The runs of a cell's text; one with no look of its own has the cell's. */
function runsOf(doc: OpenDocument, model: WorkbookModel, sheet: SheetModel, cell: CellModel): Run[] {
  const c = sheet.part === null ? "" : (packagePart(doc, sheet.part)?.xml?.text ?? "").slice(sheet.cells.srcOf(cell).start, sheet.cells.srcOf(cell).end);
  const index = /<(?:\w+:)?v>(\d+)</u.exec(c)?.[1];
  const own = looksOf(model.styles.classOf(cell.xf)?.font);
  return [...(index === undefined ? c : (itemsOf(doc, model)[Number(index)] ?? "")).matchAll(RUN)].map(([, run = ""]) => {
    const rPr = /<(?:\w+:)?rPr\b[\s\S]*?<\/(?:\w+:)?rPr>/u.exec(run)?.[0];
    return { text: decodeAttribute([...run.matchAll(/<(?:\w+:)?t(?:\s[^>]*)?>([^<]*)</gu)].map((m) => m[1] ?? "").join("")), looks: rPr === undefined ? own : looksIn(rPr) };
  });
}

interface Lost {
  readonly sheet: string;
  readonly cell: CellModel;
  /** `"twice" in A6 was bold`. */
  readonly said: string;
  readonly says: boolean;
}
const words = (c: CellModel): string => (c.input.kind === "text" ? c.input.s : "");
const cellsIn = (model: WorkbookModel): (readonly [SheetModel, CellModel])[] => model.sheets.flatMap((s) => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).map((c) => [s, c] as const)));

/** The first words of a text that look otherwise than the whole of it does now. */
function lostOf(runs: readonly Run[], now: ReadonlySet<string>): Pick<Lost, "said" | "says"> | null {
  const other = runs.filter((r) => /[^\s]/u.test(r.text) && (r.looks.size !== now.size || [...r.looks].some((l) => !now.has(l))));
  const first = other.find((r) => [...r.looks].some((l) => SAYS.has(l))) ?? other[0];
  if (first === undefined) return null;
  const [had, not] = [[...first.looks].filter((l) => !now.has(l)), [...now].filter((l) => !first.looks.has(l))];
  return { said: `"${cut(first.text)}" @ was ${had.length > 0 ? listed(had) : `not ${listed(not)}`}`, says: had.some((l) => SAYS.has(l)) };
}

/** One finding for the workbook, as one program saved it. */
export function wordLooks({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  const olds = cellsIn(was.model).filter(([, c]) => c.rich && words(c) !== "");
  if (olds.length === 0) return [];
  const wanted = new Set(olds.map(([, c]) => words(c)));
  const placeOf = (s: SheetModel, c: CellModel): string => JSON.stringify([s.name, c.at.row, c.at.col, words(c)]);
  // Words that stood there before, a text of one look or one that is told of itself, are not those of a text that went.
  const stood = new Set(cellsIn(was.model).flatMap(([s, c]) => (wanted.has(words(c)) ? [placeOf(s, c)] : [])));
  const stand = Map.groupBy(cellsIn(now.model).filter(([, c]) => wanted.has(words(c))), ([, c]) => words(c));
  // A program that drops such looks drops them in every cell: where one still has its own, the others' were taken off.
  if ([...stand.values()].some((at) => at.some(([, d]) => d.rich))) return [];
  const seen = new Set<string>();
  const lost = olds.flatMap(([s, c]): Lost[] => {
    const text = words(c);
    const at = stand.get(text) ?? [];
    const here = at.find(([t, d]) => t.name === s.name && d.at.row === c.at.row && d.at.col === c.at.col) ?? (seen.has(text) ? undefined : at.find(([t, d]) => !stood.has(placeOf(t, d))));
    if (here === undefined) return [];
    seen.add(text);
    const is = lostOf(runsOf(was.doc, was.model, s, c), looksOf(now.model.styles.classOf(here[1].xf)?.font));
    return is === null ? [] : [{ sheet: here[0].name, cell: here[1], ...is }];
  });
  const [first] = lost;
  if (first === undefined) return [];
  const { row, col } = first.cell.at;
  const named = lost.toSorted((a, b) => Number(b.says) - Number(a.says)).slice(0, NAMED);
  const sheets = [...Map.groupBy(lost, (l) => l.sheet)];
  const place = (l: Lost): string => (lost.length === 1 ? "" : ` in ${formatA1({ top: l.cell.at.row, bottom: l.cell.at.row, left: l.cell.at.col, right: l.cell.at.col }, null)}`);
  return [
    {
      key: `word looks ${first.sheet} ${row} ${col}`,
      at: [...sheets.slice(0, NAMED).map(([sheet, on]) => cellsOn(sheet, on.map((l) => l.cell.at))), ...(sheets.length > NAMED ? [`${sheets.length - NAMED} more sheets`] : [])].join("; "),
      seen: `words of the text had a look of their own, and all of it has one look now: ${named.map((l) => l.said.replace(" @", place(l))).join(", ")}${lost.length > named.length ? ", and so on" : ""}`,
      fix: `Give them back as they were (openpyxl keeps them where it opens the file with load_workbook(path, rich_text=True))`,
      rank: lost.some((l) => l.says) ? 1 : 2,
    },
  ];
}
