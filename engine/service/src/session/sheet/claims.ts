// The claims check for a workbook: each claimed change names a cell or a range, which covers its cells, and `now` a
// value or formula one of them holds now; each cell the turn set, and each line or sheet op it made, is claimed; every
// new error and every cell left with no value is in `unverified` or `notDone`; every open refusal, displaced op and
// unanswered call is disclosed, as v1 rules. Under wb-finish a claim sent with its writes may name a cell as those
// writes' base named it, mapped forward like a write, and a change by `now` alone is the one cell or line the turn
// changed that holds it.
import type {
  ClaimedChangeByText,
  ClaimJudging,
  ClaimMismatch,
  ReceiptNote,
  TurnClaim,
} from "@agentic-office/contracts";
import {
  columnLetters,
  parseA1,
  quoteSheet,
  type CallId,
  type CellAt,
  type DraftRev,
  type RangeAt,
  type SheetKey,
  type SheetOp,
  type SheetTarget,
} from "@agentic-office/types";
import { regionAt, rowLabel } from "../../core/regions/find-hits.ts";
import { mapRangeForward } from "../../core/refs/map.ts";
import { disclosures, gapMismatches } from "./claim-disclosed.ts";
import { cleared, holds, meant, touched, unchecked } from "./claim-meaning.ts";
import { chartUnit, folded, panesUnits, sheetNamed, type Unit } from "./claim-units.ts";
import { sheetDiff, type SheetDiff } from "./diff.ts";
import { namesLayout } from "./layout-diff.ts";
import { addedSince, coordinatesOf, namesAt, worksheets } from "./names.ts";
import type { SheetState, SheetView } from "./types.ts";

type Judging = ClaimJudging<SheetState, string, "xlsx">;
type Change = Extract<TurnClaim, { outcome: "edited" }>["changes"][number];
const asTarget = (s: string): SheetTarget => s as SheetTarget;
/** An anchor that names a sheet alone: no "!" and no address. */
const bareSheet = (anchor: string): boolean => !anchor.includes("!") && !parseA1(anchor.trim()).ok;
const cellArea = (at: CellAt): RangeAt => ({
  sheet: at.sheet,
  top: at.row,
  left: at.col,
  bottom: at.row,
  right: at.col,
});

/** The sheet a claimed address names in draft `at`: its own name then, or the only worksheet. */
function sheetAt(view: SheetView, name: string | null, at: DraftRev): SheetKey | null {
  if (name === null) {
    const [only, ...more] = worksheets(view);
    return only === undefined || more.length > 0 ? null : only.key;
  }
  for (const [key, n] of namesAt(view, at)) if (n.toLowerCase() === name.toLowerCase()) return key;
  return null;
}

/**
 * A claimed anchor as areas of the current draft: as the draft names it, then as each base in `bases` named it,
 * mapped forward through the coordinate history. "Lines!D5:D14", "D6" on the only worksheet, "Lines!187:187".
 */
function areasOf(view: SheetView, anchor: string, bases: readonly DraftRev[]): RangeAt[] {
  const p = parseA1(anchor.trim().replace(/^\{(.*)\}$/u, "$1"));
  if (!p.ok) return [];
  const now = sheetAt(view, p.sheet, view.draft);
  const out: RangeAt[] = now === null ? [] : [{ sheet: now, ...p.range }];
  const history = coordinatesOf(view);
  for (const base of bases) {
    const sheet = sheetAt(view, p.sheet, base);
    // A sheet this proposal added keeps its own addresses under any base: the literal area is it.
    if (sheet === null || addedSince(view, base).has(sheet)) continue;
    const m = mapRangeForward({ sheet, ...p.range }, base, view.draft, history);
    if (m.ok) out.push(m.range);
  }
  return out;
}

const inArea = (a: RangeAt, at: CellAt): boolean =>
  a.sheet === at.sheet &&
  at.row >= a.top &&
  at.row <= a.bottom &&
  at.col >= a.left &&
  at.col <= a.right;

/** An inserted row as a claim names it: its cells across its region, and its label. */
function insertUnit(
  view: SheetView,
  first: number,
  op: Extract<SheetOp, { op: "insert" }>,
): Unit & { now: string } {
  const model = view.state.model;
  const sheet = model.sheets.find((x) => x.key === op.sheet);
  const name = quoteSheet(sheet?.name ?? "");
  const last = first + op.count - 1;
  const rows = op.axis === "rows";
  const region =
    sheet === undefined ? undefined : regionAt(sheet, model, rows ? first : 1, rows ? 1 : first);
  const left = rows ? (region?.range.left ?? 1) : first;
  const right = rows ? (region?.range.right ?? 1) : last;
  const anchor = rows
    ? `${name}!${columnLetters(left)}${first}:${columnLetters(right)}${last}`
    : `${name}!${columnLetters(first)}:${columnLetters(last)}`;
  const label = sheet === undefined || !rows ? null : rowLabel(sheet, region, first);
  return {
    anchor,
    now: label ?? "",
    line: true,
    covers: (a) =>
      a !== null &&
      a.sheet === op.sheet &&
      (rows ? a.top <= last && a.bottom >= first : a.left <= last && a.right >= first),
    deleted: false,
    area: rows
      ? { sheet: op.sheet, top: first, bottom: last, left, right }
      : { sheet: op.sheet, top: 1, bottom: 1_048_576, left: first, right: last },
  };
}

function structureUnit(view: SheetView, op: SheetOp, first: number | null): Unit | null {
  const named = (s: CellAt["sheet"]) =>
    [...view.state.model.sheets, ...view.base.model.sheets].find((x) => x.key === s)?.name ?? "";
  if (op.op === "insert") return insertUnit(view, first ?? op.before, op);
  if (op.op === "delete") {
    const name = named(op.sheet);
    const first = op.spans[0]?.first ?? 1;
    return {
      anchor: `${quoteSheet(name)}!${op.spans.map((s) => `${s.first}:${s.last}`).join(",")}`,
      covers: (a) =>
        a !== null &&
        a.sheet === op.sheet &&
        (op.axis === "rows"
          ? a.top <= first + 1 && a.bottom >= first - 1
          : a.left <= first + 1 && a.right >= first - 1),
      deleted: true,
      area: null,
    };
  }
  if (op.op === "set_cells" || op.op === "fill" || op.op === "format") return null;
  if (op.op === "add_chart" || op.op === "edit_chart" || op.op === "delete_chart")
    return chartUnit(view, op);
  const name = op.op === "add_sheet" ? op.name : named(op.sheet);
  const key =
    op.op === "add_sheet"
      ? (view.state.model.sheets.find((x) => x.name.toLowerCase() === op.name.toLowerCase())?.key ??
        null)
      : op.sheet;
  const was = view.base.model.sheets.find((x) => x.key === key)?.name ?? name;
  // A sheet op is claimed by the sheet's name now or before, or by any cell of it.
  return {
    anchor: quoteSheet(name),
    covers: (a, n) =>
      [name, was].some((x) => folded(sheetNamed(n)) === folded(x)) ||
      (a !== null && a.sheet === key),
    deleted: op.op === "delete_sheet",
    area: null,
  };
}

/** What a claim must name: each line and sheet op, panes, and each cell set outside the lines an op inserted. */
function unitsOf(view: SheetView, d: SheetDiff): Unit[] {
  const lines = [
    ...d.structure.flatMap((s) => structureUnit(view, s.op, s.first) ?? []),
    ...panesUnits(d),
  ];
  const inserted = lines.filter((u) => !u.deleted && "now" in u);
  // A sheet the turn added is claimed by its name: its cells are what the sheet is.
  const added = addedSince(view, 0 as DraftRev);
  const cells = d.cells
    .filter((c) => c.why === "set" && !added.has(c.at.sheet))
    .filter((c) => !inserted.some((u) => u.covers(cellArea(c.at), "")))
    .map((c): Unit => ({
      anchor: c.address,
      covers: (a) => a !== null && inArea(a, c.at),
      deleted: false,
      area: cellArea(c.at),
      now: c.after.formula ?? (c.after.raw === "" ? c.after.shown : c.after.raw),
      ...(c.before.raw === c.after.raw && c.before.formula === c.after.formula
        ? { look: true as const }
        : {}),
    }));
  return [...lines, ...cells];
}

interface Side {
  readonly view: SheetView;
  readonly units: readonly Unit[];
  readonly layout: SheetDiff["layout"];
  /** The bases the writes since the last judged finish were sent at, other than the current draft. */
  readonly bases: readonly DraftRev[];
}

function basesOf(view: SheetView, since: ReadonlySet<CallId>): DraftRev[] {
  const bases = view.entries.filter((e) => since.has(e.call)).map((e) => e.source.base);
  return [...new Set(bases)].filter((b) => b !== view.draft).sort((a, b) => a - b);
}

/**
 * A claim of the units `hit` in `area`, judged by meaning (claim-meaning.ts): deleted lines and sheet ops leave nothing
 * to read `now` in; any other unit takes a `now` the area holds, or one that names an inserted line's label.
 */
/** Whether a claim's `now` is read in `area`: not for deleted lines, sheet ops, or a cleared cell. */
const readsNow = (area: RangeAt | null, hit: readonly Unit[], now: string): area is RangeAt =>
  area !== null && !hit.every((u) => u.area === null) && !cleared(now);

function verdict(side: Side, area: RangeAt | null, hit: readonly Unit[], c: Change) {
  if (!readsNow(area, hit, c.now)) return null;
  if (hit.every((u) => u.area === null || u.look === true)) return null;
  const labels = hit.flatMap((u) => (u.line === true && u.now !== undefined ? [u.now] : []));
  return meant(side.view, area, c.now, labels)
    ? null
    : { kind: "claimed_text_not_in_block" as const, anchor: asTarget(c.anchor), now: c.now };
}

/** One claimed change, at the first area that covers a unit and holds its `now`; else the first that covers one. */
function judgeChange(
  sides: readonly Side[],
  c: Change,
): { hit: readonly Unit[]; mismatch: ClaimMismatch | null; read?: [SheetView, RangeAt] } {
  let first: { hit: readonly Unit[]; mismatch: ClaimMismatch | null } | null = null;
  for (const side of sides) {
    const areas = areasOf(side.view, c.anchor, side.bases);
    for (const area of areas.length === 0 ? [null] : areas) {
      const hit = side.units.filter((u) => u.covers(area, c.anchor));
      if (hit.length === 0) continue;
      const mismatch = verdict(side, area, hit, c);
      if (mismatch === null)
        return readsNow(area, hit, c.now)
          ? { hit, mismatch, read: [side.view, area] }
          : { hit, mismatch };
      first ??= { hit, mismatch };
    }
  }
  if (first !== null) return first;
  // A cell the turn changed only as a consequence, rewritten, grown or recalculated, is no false claim; nor is a
  // width the turn changed, named by a cell of its column or by its sheet.
  const consequence = sides.some(
    (side) =>
      areasOf(side.view, c.anchor, side.bases).some(
        (a) => touched(side.view, a) || namesLayout(side.layout, a),
      ) ||
      (bareSheet(c.anchor) &&
        side.layout.some((l) => folded(sheetNamed(c.anchor)) === folded(l.name))),
  );
  return consequence
    ? { hit: [], mismatch: null }
    : { hit: [], mismatch: { kind: "claimed_not_changed", anchor: c.anchor } };
}

/** A change claimed by `now` alone (T2) is the one unit the turn changed that holds it; none and several mismatch. */
function judgeByText(
  sides: readonly Side[],
  t: ClaimedChangeByText,
): { hit: readonly Unit[]; mismatch: ClaimMismatch | null } {
  const hit = sides
    .filter((s) => t.doc === undefined || s.view.name === t.doc || s.view.file === t.doc)
    .flatMap((s) =>
      s.units.filter(
        (u) =>
          !u.deleted &&
          t.now.trim() !== "" &&
          (u.area === null ? u.covers(null, t.now) : holds(s.view, u.area, t.now)),
      ),
    );
  if (hit.length === 0)
    return { hit, mismatch: { kind: "claimed_text_not_in_change", now: t.now } };
  if (hit.length > 1)
    return {
      hit,
      mismatch: {
        kind: "claimed_text_not_unique",
        now: t.now,
        anchors: hit.map((u) => asTarget(u.anchor)),
      },
    };
  return { hit, mismatch: null };
}

function changeMismatches(
  sides: readonly Side[],
  changes: readonly Change[],
  byText: readonly ClaimedChangeByText[],
): ClaimMismatch[] {
  const claimed = new Set<Unit>();
  const out: ClaimMismatch[] = [];
  const judged = [
    ...changes.map((c) => judgeChange(sides, c)),
    ...byText.map((t) => judgeByText(sides, t)),
  ];
  for (const j of judged) {
    if (j.mismatch?.kind !== "claimed_text_not_unique") for (const u of j.hit) claimed.add(u);
    if (j.mismatch !== null) out.push(j.mismatch);
  }
  for (const s of sides)
    for (const u of s.units)
      if (!claimed.has(u)) out.push({ kind: "changed_not_claimed", anchor: asTarget(u.anchor) });
  return out;
}

function judged(j: Judging) {
  const since = new Set(j.writesSince);
  const drafts = j.drafts.map(({ view, ledger }) => ({ view, ledger, d: sheetDiff(view) }));
  const sides = drafts.map(({ view, d }): Side => ({
    view,
    units: unitsOf(view, d),
    layout: d.layout,
    bases: basesOf(view, since),
  }));
  return { drafts, sides };
}

/** An accepted claim's range cells it gave no value for, as a note each. */
export function sheetClaimNotes(j: Judging): ReceiptNote[] {
  if (j.claim.outcome !== "edited") return [];
  const { sides } = judged(j);
  return j.claim.changes.flatMap((c): ReceiptNote[] => {
    const read = judgeChange(sides, c).read;
    const cells = read === undefined ? null : unchecked(read[0], read[1], c.now);
    return cells === null ? [] : [{ note: "claim_cells_unchecked", anchor: c.anchor, cells }];
  });
}

export function judgeSheetClaim(j: Judging): ClaimMismatch[] {
  const { claim } = j;
  const { drafts, sides } = judged(j);
  const changes = drafts.reduce(
    (n, { d }) =>
      n + d.cells.filter((c) => c.why === "set").length + d.structure.length + d.layout.length,
    0,
  );
  const landed = drafts.reduce((n, { ledger }) => n + ledger.landed, 0);
  const out: ClaimMismatch[] = [];
  if ((claim.outcome === "edited") !== changes > 0)
    out.push({ kind: "outcome_contradicts_receipts", claimed: claim.outcome, landed });
  if (claim.outcome === "edited") out.push(...changeMismatches(sides, claim.changes, j.byText));
  if (claim.outcome === "edited" || claim.outcome === "no_change")
    for (const { d } of drafts) out.push(...disclosures(claim, d));
  out.push(
    ...gapMismatches(
      claim.notDone,
      drafts.map((x) => x.ledger),
    ),
  );
  if (claim.outcome === "declined" && claim.why === "not_found" && !j.searchedAbsent)
    out.push({ kind: "absence_without_search" });
  return out;
}

/** Each change a claim should name, with what it holds now: the fix of claims.missing. */
export function sheetNetChanges(
  view: SheetView,
): { readonly anchor: string; readonly now: string | null }[] {
  return unitsOf(view, sheetDiff(view)).map((u) => ({
    anchor: u.anchor,
    now: u.deleted ? null : (u.now ?? ""),
  }));
}
