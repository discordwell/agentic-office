// add_sheet with `like`: a new sheet that is a copy of another. The first sheet's own parts are written again under
// names of their own with every reference to the first sheet naming the copy, by the holders a rename asks, so a
// formula, a rule, a drop-down list, a link, a chart's series and a print area read the copy's cells; a reference to
// any other sheet stays. `empty`: the copy's figures are emptied (figures.ts). The first sheet, and what reads it, stay.
import type { RefusalReason, SheetEffect, StructureFact } from "@agentic-office/contracts";
import { columnLetters, formatA1, type CellAt, type OpId, type PartName, type SheetKey } from "@agentic-office/types";
import { packagePart, registryEdits, replaceParts, type PartEdit } from "../../opc/index.ts";
import { HOLDERS } from "../../refs/holders.ts";
import { partSource } from "../../refs/parts/xml.ts";
import type { SheetRename } from "../../refs/index.ts";
import { tokensOf } from "../../refs/sheet-xml.ts";
import { fault } from "../../refs/step.ts";
import { addSheetEdits, StringTable, writeCells } from "../../sheet-write/index.ts";
import { readWorkbook, type SheetModel } from "../../sml/index.ts";
import { spliceXml, type XmlSplice } from "../../xml/index.ts";
import type { SheetDraft } from "../types.ts";
import { copiedNames } from "./copy-names.ts";
import { partsOfCopy, uncopied, type CopiedPart } from "./copy-parts.ts";
import { formulasIn, ownText, refsOf, tableNames, topTableId, withOwnIds } from "./copy-text.ts";
import { figuresOf, type Figures } from "./figures.ts";
import { followsPlace } from "./placed.ts";

export interface CopyAsked {
  readonly name: string;
  readonly after: SheetKey | null;
  readonly like: { readonly sheet: SheetKey; readonly empty: boolean };
}
export interface CopyMade {
  readonly edits: readonly PartEdit[];
  readonly key: SheetKey;
  /** The cells the recalculation starts from: those emptied, and the formulas whose value is not the first sheet's. */
  readonly seeds: readonly CellAt[];
  readonly fact: Omit<StructureFact, "op">;
  /** What the guard holds the saved copy to: each cell as the copy has it, its panes, printing and notes. */
  readonly declared: {
    readonly cells: readonly Omit<SheetEffect["cells"][number], "op">[];
    readonly layout: NonNullable<SheetEffect["layout"]>[number];
    readonly notes: NonNullable<SheetEffect["notes"]>;
  };
}

const SHARED_TEXT = /<(?:[\w.-]+:)?c\b[^>]*?\st\s*=\s*["']s["']/gu;

/** The workbook as the copy's edits leave it, and each part's last edit. */
class Laid {
  doc: SheetDraft["doc"];
  readonly edits = new Map<PartName, PartEdit>();

  constructor(doc: SheetDraft["doc"]) {
    this.doc = doc;
  }

  lay(edits: readonly PartEdit[], what: string): RefusalReason | null {
    const r = replaceParts(this.doc, edits);
    if (!r.ok) return fault(`${what}: ${r.refusal.reason}: ${r.refusal.detail}`);
    this.doc = r.doc;
    for (const e of edits) this.edits.set(e.part, e);
    return null;
  }

  read(key: SheetKey): { readonly model: SheetDraft["model"]; readonly copy: SheetModel } | RefusalReason {
    const m = readWorkbook(this.doc);
    if (!m.ok) return fault(`copy reread: ${m.refusal.reason}: ${m.refusal.detail}`);
    const copy = m.model.sheets.find((s) => s.key === key);
    return copy === undefined ? fault("copy_sheet: the copy is not read") : { model: m.model, copy };
  }
}

/** Every part's text with each reference to the sheet naming `to` in its place, as a rename writes it. */
function naming(book: SheetDraft, c: SheetRename): SheetDraft["doc"] | RefusalReason {
  const byPart = new Map<PartName, XmlSplice[]>();
  for (const h of HOLDERS) {
    if (!h.ops.includes("rename")) continue;
    const r = h.rewrite(book, c);
    if ("refused" in r) return r.refused;
    for (const p of r.splices) byPart.set(p.part, (byPart.get(p.part) ?? []).concat(p.splices));
  }
  const edits = [...byPart].map(([part, splices]) => ({
    part,
    text: spliceXml(partSource(book.doc, part), splices),
  }));
  const done = replaceParts(book.doc, edits);
  return done.ok ? done.doc : fault(`copy_refs: ${done.refusal.reason}: ${done.refusal.detail}`);
}

/** The copied parts' texts, each the copy's own. */
function textsOf(book: SheetDraft, named: SheetDraft["doc"], sheet: SheetModel, parts: readonly CopiedPart[], to: string) {
  const tables = tableNames(book.model, sheet);
  let id = topTableId(book.doc, book.model);
  const texts = new Map(
    parts.map((p) => [
      p.to,
      packagePart(named, p.from)?.xml == null
        ? partSource(named, p.from)
        : ownText(tokensOf(named, p.from), tables, () => ++id),
    ]),
  );
  return { tables, texts: withOwnIds(texts, to) };
}


/** Cells as the ranges they fill down their columns, columns alike side by side as one: "C2:D9 and F4". */
export function rangesOf(cells: readonly CellAt[]): string[] {
  const runs: { left: number; right: number; top: number; bottom: number }[] = [];
  for (const [, col] of Map.groupBy(cells, (at) => at.col))
    for (const at of col.toSorted((a, b) => a.row - b.row)) {
      const last = runs.at(-1);
      if (last?.left === at.col && last.bottom === at.row - 1) last.bottom = at.row;
      else runs.push({ left: at.col, right: at.col, top: at.row, bottom: at.row });
    }
  const out: typeof runs = [];
  for (const r of runs.toSorted((a, b) => a.top - b.top || a.left - b.left)) {
    const beside = out.find((o) => o.top === r.top && o.bottom === r.bottom && o.right === r.left - 1);
    if (beside === undefined) out.push({ ...r });
    else beside.right = r.right;
  }
  return out.map((r) => formatA1(r, null));
}

const LISTED = 6;
const listed = (xs: readonly string[]): string =>
  xs.length > LISTED
    ? `${xs.slice(0, LISTED).join(", ")} and ${xs.length - LISTED} more`
    : xs.join(", ").replace(/, ([^,]*)$/u, " and $1");
const counted = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;

/** The copy's formulas that read another sheet, which they still do: "B2 =March!F20". */
function readsOthers(copy: SheetModel): string[] {
  const out: string[] = [];
  for (const row of copy.cells.rowNumbers())
    for (const c of copy.cells.row(row)) {
      const f = c.formula?.stored;
      if (f == null || !refsOf(f).some((k) => k.prefix !== null && k.prefix.first?.toLowerCase() !== copy.name.toLowerCase()))
        continue;
      out.push(`${columnLetters(c.at.col)}${c.at.row} =${f}`);
    }
  return out;
}

/** What a copy with the figures empty lost and kept, in a line's words. */
function emptiedOf(f: Figures): string[] {
  const kept =
    f.settings.length === 0
      ? ""
      : `, and so ${f.settings.length === 1 ? "does" : "do"} ${listed(rangesOf(f.settings))}, which formulas read in ${f.settings.length === 1 ? "its fixed cell" : "their fixed cells"}`;
  return [
    f.figures.length === 0
      ? `no typed number to empty${kept === "" ? "" : `: ${kept.slice(5)}`}`
      : `${counted(f.figures.length, "typed number")} emptied, ${listed(rangesOf(f.figures))}; its texts, dates, formulas and looks stay, a number in a header or first in its row too${kept}`,
  ];
}

function factsOf(
  copy: SheetModel,
  from: SheetModel,
  own: readonly string[],
  tables: ReadonlyMap<string, string>,
  figures: Figures | null,
): string[] {
  const others = readsOthers(copy);
  const more = others.length - LISTED;
  return [
    ...(figures === null ? [] : emptiedOf(figures)),
    ...(copy.charts.length === 0
      ? []
      : [`${counted(copy.charts.length, "chart")} copied, reading ${copy.name}'s cells where ${from.name}'s reads ${from.name}'s`]),
    ...from.tables.map((t) => `table ${t.name} is ${tables.get(t.name.toLowerCase()) ?? t.name} there`),
    ...(own.length === 0
      ? []
      : [`${listed(own)} there ${own.length === 1 ? "is a name" : "are names"} for ${copy.name}'s own cells`]),
    ...(others.length === 0
      ? []
      : [
          `${counted(others.length, "formula")} ${others.length === 1 ? "reads" : "read"} another sheet, as ${from.name}'s ${others.length === 1 ? "does" : "do"}: ${more > 0 ? `${others.slice(0, LISTED).join(", ")} and ${more} more` : listed(others)}`,
        ]),
  ];
}

/** The copy planned on the draft: its parts, what names them, and what it holds; or why the sheet has no copy. */
export function copiedSheet(book: SheetDraft, op: CopyAsked): CopyMade | RefusalReason {
  const sheet = book.model.sheets.find((s) => s.key === op.like.sheet);
  if (sheet === undefined)
    return { code: "sheet_not_found", sheet: String(op.like.sheet), candidates: book.model.sheets.map((s) => s.name) };
  if (sheet.part === null || sheet.kind !== "worksheet")
    return { code: "read_only_sheet", sheet: sheet.name, kind: sheet.kind === "worksheet" ? "macrosheet" : sheet.kind };
  const holds = uncopied(book.doc, sheet.part);
  if (holds !== null)
    return {
      code: "invalid_input",
      issues: [
        {
          path: "like",
          problem: `${sheet.name} holds ${holds}, which ao makes no copy of`,
          expected: `a sheet of its own, \`${op.name}\`, with the cells it needs written in its file`,
          didYouMean: null,
        },
      ],
    };
  const c: SheetRename = { kind: "rename", op: 0 as OpId, index: 0, sheet: sheet.key, from: sheet.name, to: op.name };
  const named = naming(book, c);
  if ("code" in named) return named;

  const laid = new Laid(book.doc);
  const added = addSheetEdits(book.doc, book.model, op.name, op.after);
  const placed = laid.lay(added.edits, "copy_sheet");
  if (placed !== null) return placed;
  const plan = partsOfCopy(book.doc, sheet.part, added.part);
  const { tables, texts } = textsOf(book, named, sheet, plan.parts, op.name);
  const strings = new StringTable(book.doc, book.model);
  strings.held([...(texts.get(added.part) ?? "").matchAll(SHARED_TEXT)].length);
  const filled = laid.lay(
    [
      ...[...texts].map(([part, body]) => ({ part, text: body })),
      ...registryEdits(laid.doc, plan.registry).edits,
    ],
    "copy_parts",
  );
  if (filled !== null) return filled;
  const formulas = plan.parts.flatMap((p) =>
    packagePart(laid.doc, p.to)?.xml == null ? [] : formulasIn(tokensOf(laid.doc, p.to)).map((f) => f.text),
  );
  const now = tokensOf(laid.doc, book.model.part);
  const names = copiedNames(
    { was: tokensOf(book.doc, book.model.part), named: tokensOf(named, book.model.part), now },
    book.model.sheets.indexOf(sheet),
    op.after === null ? 0 : book.model.sheets.findIndex((s) => s.key === op.after) + 1,
    formulas,
  );
  const sst = strings.edit();
  const settled = laid.lay(
    [
      { part: book.model.part, text: spliceXml(now.source, names.splices) },
      ...(sst === null ? [] : [sst]),
    ],
    "copy_names",
  );
  if (settled !== null) return settled;
  return finished(laid, { op, sheet, key: added.key, tables, own: names.own });
}

/** The copy read again, its figures emptied where asked, with every part that is new or changed. */
function finished(
  laid: Laid,
  made: {
    readonly op: CopyAsked;
    readonly sheet: SheetModel;
    readonly key: SheetKey;
    readonly tables: ReadonlyMap<string, string>;
    readonly own: readonly string[];
  },
): CopyMade | RefusalReason {
  const { op, sheet } = made;
  const read = laid.read(made.key);
  if ("code" in read) return read;
  let copy = read.copy;
  const figures = op.like.empty ? figuresOf(copy, read.model) : null;
  if (figures !== null && figures.figures.length > 0) {
    const cells = figures.figures.map((at) => ({ at, content: { kind: "empty" as const } }));
    const strings = new StringTable(laid.doc, read.model);
    const refused = laid.lay(writeCells(laid.doc, read.model, cells, strings), "copy_figures");
    if (refused !== null) return refused;
    const next = laid.read(made.key);
    if ("code" in next) return next;
    copy = next.copy;
  }
  const cells = copy.cells.rowNumbers().flatMap((r) => [...copy.cells.row(r)]);
  return {
    edits: [...laid.edits.values()],
    key: made.key,
    seeds: [
      ...(figures?.figures ?? []),
      ...cells.flatMap((c) => (c.formula !== null && (c.cached === null || followsPlace(c)) ? [c.at] : [])),
    ],
    declared: {
      cells: cells.map(({ at, input, xf }) => ({ at, input, xf })),
      layout: { sheet: copy.key, widths: [], frozen: copy.frozen, print: copy.print },
      notes: copy.notes.map(({ at, text }) => ({ sheet: copy.key, row: at.row, col: at.col, text })),
    },
    fact: {
      what: `${op.name}, a copy of ${sheet.name}`,
      moved: "no cell moved",
      copied: true,
      rewritten: { formulas: 0, names: 0, ranges: 0, tables: 0, keptParts: 0 },
      rewrites: [],
      widened: [],
      removed: [],
      facts: factsOf(copy, sheet, made.own, made.tables, figures),
    },
  };
}
