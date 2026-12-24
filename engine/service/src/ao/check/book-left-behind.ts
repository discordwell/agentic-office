// Names a change took out of every cell of a workbook and left in its stores: a pivot table's own copy of its rows, the
// copy of another workbook's cells kept beside a link, the list of the file's strings, and a drop-down's typed-out list
// of a column's names. Excel shows none of the first three, and anybody who gets the file can read them. Certain, since
// a cell of the old file showed the name and no cell of the new one does. Said of people and of a sheet that went as a
// whole (book-private.ts): nobody minds that a product that left the list is still in a store. Figures, dates and words
// with figures in them are looked for only where their sheet went: a value that another took the place of is there until
// Excel refreshes it.
import type { OpenDocument } from "@agentic-office/contracts";
import { formatA1, type PartName } from "@agentic-office/types";
import { packageParts, partXml } from "../../core/index.ts";
import { attrAt } from "../../core/refs/sheet-xml.ts";
import { descendantsNamed } from "../../core/refs/parts/xml.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { textContent } from "../../core/xml/index.ts";
import { privateWords } from "./book-private.ts";
import { textOf, type BookRead } from "./book-things.ts";
import { datedBehind } from "./properties-dated.ts";
import { propertiesRenamed } from "./properties-renamed.ts";
import { versionBehind } from "./properties-version.ts";
import { cut, some, type Finding } from "./things.ts";

const NAME = /\p{L}{3}/u;
/** Shorter than this a word tells nothing. */
const SHORT = 3;
const isName = (t: string): boolean => NAME.test(t) && !/\d/u.test(t);

const wordsOf = (c: CellModel): string => textOf(c).trim();

/** Whether a pivot table draws the cell. */
function drawnBy(model: WorkbookModel): (s: SheetModel, c: { readonly row: number; readonly col: number }) => boolean {
  const areas = Map.groupBy(model.kept.filter((k) => k.kind === "pivot_table").flatMap((k) => k.occupies), (a) => a.sheet);
  return (s, { row, col }) => (areas.get(s.key) ?? []).some(({ range: r }) => row >= r.top && row <= r.bottom && col >= r.left && col <= r.right);
}

/** The words in the workbook's cells, less those a pivot table draws. */
function wordsIn(model: WorkbookModel): Set<string> {
  const out = new Set<string>();
  const drawn = drawnBy(model);
  for (const s of model.sheets) for (const r of s.cells.rowNumbers()) for (const c of s.cells.row(r)) if (wordsOf(c) !== "" && !drawn(s, c.at)) out.add(wordsOf(c));
  return out;
}

interface Gone {
  /** Which of these the old cells held and the new ones hold nowhere, not in a longer text either. */
  readonly of: (held: Iterable<string>) => string[];
  /** How many names the new cells hold that the old ones did not. */
  readonly fresh: number;
  /** Whether a word stood on a sheet that went as a whole. */
  readonly withSheet: (t: string) => boolean;
}

function goneFrom(was: WorkbookModel, now: WorkbookModel): Gone {
  const [had, has] = [wordsIn(was), wordsIn(now)];
  const [all, { people, sheets }] = [[...has].join("\n").toLowerCase(), privateWords(was, now)];
  const minded = (t: string): boolean => (isName(t) && people.has(t)) || (t.length >= SHORT && sheets.has(t));
  return {
    withSheet: (t) => sheets.has(t),
    of: (held) => [...new Set([...held].map((t) => t.trim()))].filter((t) => minded(t) && had.has(t) && !has.has(t) && !all.includes(t.toLowerCase())),
    fresh: [...has].filter((t) => isName(t) && !had.has(t)).length,
  };
}

const partsNamed = (doc: OpenDocument, name: RegExp): PartName[] => packageParts(doc).flatMap((p) => (name.test(p.name) ? [p.name] : []));

/** The value of each `local` element of the part: its attribute `v`, or with `text` what it holds. */
function valuesIn(doc: OpenDocument, part: PartName, local: string, text = false): string[] {
  const xml = partXml(doc, part);
  if (xml?.ok !== true) return [];
  const { tokens: t } = xml.xml;
  return descendantsNamed(t, local).map((el) => (text ? textContent(t, el) : (attrAt(t, el, "v")?.value ?? "")));
}

const quoted = (names: readonly string[]): string => some(names.map((n) => `"${cut(n, 40)}"`));
const tuple = (names: readonly string[]): string => `(${names.map((n) => JSON.stringify(n)).join(", ")}${names.length === 1 ? "," : ""})`;
const them = (names: readonly string[]): string => (names.length === 1 ? "it" : "them");

function pivotLeft(now: BookRead, gone: Gone): Finding[] {
  const names = gone.of(partsNamed(now.doc, /\/pivotCache\/pivotCache(?:Definition|Records)[^/]*\.xml$/iu).flatMap((p) => valuesIn(now.doc, p, "s")));
  if (names.length === 0) return [];
  const [pivots, drawn] = [now.model.kept.filter((k) => k.kind === "pivot_table"), drawnBy(now.model)];
  const sheets = now.model.sheets.filter((s) => pivots.some((k) => k.sheet === s.key));
  const shows = sheets.some((s) => s.cells.rowNumbers().some((r) => s.cells.row(r).some((c) => names.includes(wordsOf(c)) && drawn(s, c.at))));
  const at = pivots.length === 1 && sheets[0] !== undefined ? `the pivot table on sheet "${sheets[0].name}"` : "the pivot tables";
  const it = pivots.length === 1 ? "it still" : "they still";
  return [
    {
      key: "left behind pivot",
      at,
      seen: `${it} ${pivots.length === 1 ? (shows ? "shows and stores" : "stores") : shows ? "show and store" : "store"} ${quoted(names)}, which no other cell holds any more: anybody who gets the file can read ${them(names)}`,
      fix: `Take ${them(names)} out of the pivot's own copy of the rows, which a refresh in Excel does only once somebody opens the file (openpyxl: \`names = ${tuple(names)}\`, \`ps = [p for s in wb for p in s._pivots]\`, \`for k, i in enumerate([i for p in ps for h in [f.sharedItems for f in p.cache.cacheFields] + list(p.cache.records.r) for i in h._fields if getattr(i, "v", None) in names]): i.v = f"({k + 1})"\`, \`for p in ps: p.cache.refreshOnLoad = True\`${shows ? `, \`for c in [c for s in wb if s._pivots for r in s.iter_rows() for c in r if c.value in names]: c.value = None\`` : ""}, then save)`,
      rank: 2,
    },
  ];
}

function linksLeft(now: BookRead, gone: Gone): Finding[] {
  // A link's place in openpyxl's list is its number in the formulas, [1], and in the part's name as Office writes it.
  const parts = partsNamed(now.doc, /\/externalLinks\/externalLink\d+\.xml$/iu).toSorted((a, b) => a.localeCompare(b, "en", { numeric: true }));
  const left = parts.flatMap((p, k) => {
    const names = gone.of(valuesIn(now.doc, p, "v", true));
    return names.length === 0 ? [] : [{ k, names }];
  });
  const names = [...new Set(left.flatMap((l) => l.names))];
  const calls = left.map(({ k }) => `\`wb._external_links[${k}].externalBook.sheetDataSet = None\``).join(", ");
  return names.length === 0
    ? []
    : [
        {
          key: "left behind link",
          at: "the file",
          seen: `${quoted(names)} ${names.length === 1 ? "is" : "are"} in no cell now, and still in the copy of another workbook's cells that the file keeps beside its link: Excel does not show ${them(names)}, but anybody who gets the file can read ${them(names)}`,
          fix: `Take that copy out, which Excel makes anew when the link is updated (openpyxl: ${calls}, then save)`,
          rank: 2,
        },
      ];
}

/** Numbers in their order, those one after another by their ends: "4, 7 to 12". */
function runsOf(numbers: readonly number[]): string {
  const runs: [number, number][] = [];
  for (const n of numbers) {
    const last = runs.at(-1);
    if (last !== undefined && last[1] === n - 1) last[1] = n;
    else runs.push([n, n]);
  }
  return runs.map(([a, b]) => (a === b ? `${a}` : `${a} to ${b}`)).join(", ");
}

function stringsLeft(now: BookRead, gone: Gone): Finding[] {
  const [part] = partsNamed(now.doc, /\/sharedStrings\.xml$/iu);
  const held = part === undefined ? [] : valuesIn(now.doc, part, "si", true);
  const names = gone.of(held);
  // Another label took the place of each: a month's, in a workbook carried forward.
  if (names.length <= gone.fresh && !names.some(gone.withSheet)) return [];
  const places = held.flatMap((t, k) => (names.includes(t.trim()) ? [k] : []));
  return [
    {
      key: "left behind strings",
      at: "the file",
      seen: `${quoted(names)} ${names.length === 1 ? "is" : "are"} in no cell now, and still in its list of strings, ${part?.slice(1) ?? ""}: Excel does not show ${them(names)}, but anybody who gets the file can read ${them(names)}`,
      fix: `Empty ${places.length === 1 ? "the <si>" : "each <si>"} that holds ${them(names)}, number ${runsOf(places)} counted from 0, and leave the element itself, as the cells find their words by that number`,
      rank: 2,
    },
  ];
}

/** The columns of the old workbook that hold each of these words once, and no other word below their first cell. */
function columnOf(model: WorkbookModel, words: readonly string[]): boolean {
  const list = new Set(words);
  return model.sheets.some((s) => {
    const cols = Map.groupBy(s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter((c) => list.has(wordsOf(c)))), (c) => c.at.col);
    return [...cols.values()].some((cells) => cells.length === list.size && new Set(cells.map(wordsOf)).size === list.size);
  });
}

function listsLeft(was: BookRead, now: BookRead, gone: Gone): Finding[] {
  return now.model.sheets.flatMap((s) =>
    s.validations.flatMap((v): Finding[] => {
      const list = (v.listValues ?? []).map((t) => t.trim());
      const names = gone.of(list);
      const rest = list.filter((t) => !names.includes(t));
      // A list of what may be chosen holds words that stand in no cell. One that was a column's names, each once, followed it.
      if (names.length === 0 || rest.length < 2 || !columnOf(was.model, list) || !columnOf(now.model, rest)) return [];
      const at = v.at.map((a) => formatA1(a, null)).join(" ");
      return [
        {
          key: `left behind list ${s.name} ${at}`,
          at: `sheet "${s.name}", ${at}`,
          seen: `its drop-down still offers ${quoted(names)}, which no cell holds any more, nor the column of names it repeats`,
          fix: `Take ${them(names)} out of the typed list (openpyxl: \`next(d for d in wb[${JSON.stringify(s.name)}].data_validations.dataValidation if str(d.sqref) == "${at}").formula1 = '"${rest.join(",")}"'\`, then save)`,
          rank: 2,
        },
      ];
    }),
  );
}

export function leftInBook(was: BookRead, now: BookRead): Finding[] {
  const gone = goneFrom(was.model, now.model);
  return [...pivotLeft(now, gone), ...linksLeft(now, gone), ...stringsLeft(now, gone), ...listsLeft(was, now, gone), ...[propertiesRenamed, versionBehind, datedBehind].flatMap((find) => find(now.doc, [...wordsIn(was.model)], [...wordsIn(now.model)], "book"))];
}
