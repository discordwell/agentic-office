// xl/workbook.xml (ECMA-376 Part 1): the sheets in tab order, the defined names as written, calcPr and
// workbookPr. Names are resolved in names.ts once every sheet's key is known.
import type { SheetKey } from "@agentic-office/types";
import { elementRange, namespaceOf, tagName, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { CalcSettings, Src } from "./model.ts";
import { STRICT_SML } from "./strict.ts";
import { attr, bool, int, isEl, kid, kids, relId } from "./xml.ts";

export interface SheetEntry {
  readonly name: string;
  readonly key: SheetKey;
  readonly rid: string | null;
  readonly state: "visible" | "hidden" | "veryHidden";
}
export interface NameEntry {
  readonly name: string;
  /** The index in <sheets> that localSheetId counts, or null for a workbook name. */
  readonly local: number | null;
  readonly formula: string;
  readonly hidden: boolean;
  readonly src: Src;
}
export interface WorkbookPart {
  readonly sheets: readonly SheetEntry[];
  readonly names: readonly NameEntry[];
  readonly opens: SheetKey | null;
  readonly calc: CalcSettings;
  readonly date1904: boolean;
  /** The root's namespace is Strict's. */
  readonly strictRoot: boolean;
}
export type WorkbookPartRead =
  | { readonly ok: true; readonly book: WorkbookPart }
  | {
      readonly ok: false;
      readonly reason: "xml_malformed" | "unsupported_main_part";
      readonly detail: string;
    };

const STATES = new Set(["visible", "hidden", "veryHidden"]);
const MODES = new Set(["auto", "manual", "autoNoTable"]);

/** Numbers for the sheets of a file by their names, in place of its own. */
export type SheetKeys = ReadonlyMap<string, SheetKey>;

function sheetsOf(t: XmlTokens, root: number, keys: SheetKeys | null): SheetEntry[] | string {
  const list = kid(t, root, "sheets");
  if (list === undefined) return "the workbook part has no <sheets>";
  const out: SheetEntry[] = [];
  for (const s of kids(t, list, "sheet")) {
    const name = attr(t, s, "name");
    const id = int(attr(t, s, "sheetId"));
    if (name === undefined || id === null || id < 1) return "a <sheet> without name or sheetId";
    const state = attr(t, s, "state") ?? "visible";
    out.push({
      name,
      key: keys?.get(name) ?? (id as SheetKey),
      rid: relId(t, s) ?? null,
      state: STATES.has(state) ? (state as SheetEntry["state"]) : "visible",
    });
  }
  return out;
}

/** The sheet the first view's activeTab counts to, from 0; the first one shown where it counts to none that is. */
function opensOf(t: XmlTokens, root: number, sheets: readonly SheetEntry[]): SheetKey | null {
  const views = kid(t, root, "bookViews");
  const view = views === undefined ? undefined : kid(t, views, "workbookView");
  const active = view === undefined ? undefined : sheets[int(attr(t, view, "activeTab")) ?? 0];
  const shown = (s: SheetEntry | undefined): boolean => s?.state === "visible";
  return (shown(active) ? active : sheets.find(shown))?.key ?? null;
}

function namesOf(t: XmlTokens, root: number): NameEntry[] {
  const list = kid(t, root, "definedNames");
  if (list === undefined) return [];
  return kids(t, list, "definedName").flatMap((d): NameEntry[] => {
    const name = attr(t, d, "name");
    if (name === undefined) return [];
    const r = elementRange(t, d);
    return [
      {
        name,
        local: int(attr(t, d, "localSheetId")),
        formula: textContent(t, d),
        hidden: bool(attr(t, d, "hidden"), false),
        src: { start: r.from, end: r.to },
      },
    ];
  });
}

function calcOf(t: XmlTokens, root: number): CalcSettings {
  const c = kid(t, root, "calcPr");
  const get = (name: string): string | undefined =>
    c === undefined ? undefined : attr(t, c, name);
  const mode = get("calcMode") ?? "auto";
  return {
    calcId: int(get("calcId")),
    fullCalcOnLoad: bool(get("fullCalcOnLoad"), false),
    mode: MODES.has(mode) ? (mode as CalcSettings["mode"]) : "auto",
    iterate: bool(get("iterate"), false),
    fullPrecision: bool(get("fullPrecision"), true),
  };
}

export function readWorkbookPart(t: XmlTokens, keys: SheetKeys | null = null): WorkbookPartRead {
  const root = t.root;
  // sample-beta.xlsx in POI is Office 2007's beta form, namespace.../office/excel/2006/2, with <sstItem> for <si>.
  if (!isEl(t, root, "workbook"))
    return {
      ok: false,
      reason: "unsupported_main_part",
      detail: `the workbook part's root is <${tagName(t, root)}> in ${namespaceOf(t, root) || "no namespace"}, not SpreadsheetML`,
    };
  const sheets = sheetsOf(t, root, keys);
  if (typeof sheets === "string") return { ok: false, reason: "xml_malformed", detail: sheets };
  const pr = kid(t, root, "workbookPr");
  return {
    ok: true,
    book: {
      sheets,
      opens: opensOf(t, root, sheets),
      names: namesOf(t, root),
      calc: calcOf(t, root),
      date1904: pr === undefined ? false : bool(attr(t, pr, "date1904"), false),
      strictRoot: namespaceOf(t, root) === STRICT_SML,
    },
  };
}
