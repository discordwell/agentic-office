// The values IronCalc computed, read from the package its own toXlsx writes: the WebAssembly build has no call that
// returns a cell's value unformatted, and its export writes each number as Rust prints an f64, which reads back to the
// same double. Formula cells and the members of each array range are read; nothing else is.
import type { EngineValue, ErrorValue } from "@agentic-office/contracts";
import { columnLetters, type Area } from "@agentic-office/types";
import { strFromU8, unzipSync } from "fflate";

export interface Read {
  readonly values: Map<string, EngineValue>;
  /** A cell to what the engine could not do there: its own error text, such as #N/IMPL. */
  readonly unsupported: Map<string, string>;
  readonly circular: string[];
  /** The cells each array formula's answer lies over, by its first cell. */
  readonly spills: Map<string, Area>;
}

const EXCEL_ERRORS: ReadonlySet<string> = new Set<ErrorValue>([
  "#NULL!",
  "#DIV/0!",
  "#VALUE!",
  "#REF!",
  "#NAME?",
  "#NUM!",
  "#N/A",
  "#SPILL!",
  "#CALC!",
  "#GETTING_DATA",
]);
const ENTITY: Readonly<Record<string, string>> = {
  lt: "<",
  gt: ">",
  amp: "&",
  apos: "'",
  quot: '"',
};
const CELL = /<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/gu;
const ARRAY = /<c r="([A-Z]+)(\d+)"[^>]*><f t="array" ref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"/gu;
const V = /<v(?: [^>]*)?>([\s\S]*?)<\/v>/u;
const T = / t="(\w+)"/u;

function column(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + ch.charCodeAt(0) - 64;
  return n;
}

function text(raw: string): string {
  const xml = raw.replace(/&(#x[0-9A-Fa-f]+|#\d+|lt|gt|amp|apos|quot);/gu, (_, ref: string) =>
    ref.startsWith("#x")
      ? String.fromCodePoint(Number.parseInt(ref.slice(2), 16))
      : ref.startsWith("#")
        ? String.fromCodePoint(Number.parseInt(ref.slice(1), 10))
        : (ENTITY[ref] ?? ""),
  );
  return xml.replace(/_x([0-9A-Fa-f]{4})_/gu, (_, hex: string) =>
    String.fromCharCode(Number.parseInt(hex, 16)),
  );
}

function areas(xml: string): Area[] {
  const out: Area[] = [];
  for (const m of xml.matchAll(ARRAY)) {
    const top = Number(m[4]);
    const left = column(m[3] ?? "");
    out.push({
      top,
      left,
      bottom: m[6] === undefined ? top : Number(m[6]),
      right: m[5] === undefined ? left : column(m[5]),
    });
  }
  return out;
}

function inside(areas: readonly Area[], row: number, col: number): boolean {
  return areas.some((a) => row >= a.top && row <= a.bottom && col >= a.left && col <= a.right);
}

const ONE_CELL = new RegExp(CELL.source, "uy");
/** The cells that hold a formula, among however many that hold none. */
function* formulasIn(xml: string): Generator<RegExpExecArray> {
  let end = 0;
  for (let i = xml.indexOf("<f"); i >= 0; i = xml.indexOf("<f", Math.max(end, i + 1))) {
    const from = xml.lastIndexOf("<c ", i);
    if (from < end) continue;
    ONE_CELL.lastIndex = from;
    const m = ONE_CELL.exec(xml);
    if (m === null) continue;
    end = ONE_CELL.lastIndex;
    yield m;
  }
}

function readSheet(xml: string, key: number, into: Read): void {
  const arrays = areas(xml);
  for (const a of arrays) into.spills.set(`${key}!${columnLetters(a.left)}${a.top}`, a);
  for (const m of arrays.length === 0 ? formulasIn(xml) : xml.matchAll(CELL)) {
    const body = m[4] ?? "";
    const row = Number(m[2]);
    if (!body.includes("<f") && !inside(arrays, row, column(m[1] ?? ""))) continue;
    const at = `${key}!${m[1] ?? ""}${row}`;
    const raw = V.exec(body)?.[1];
    const t = T.exec(m[3] ?? "")?.[1] ?? "n";
    if (raw === undefined) into.values.set(at, { kind: "blank" });
    else if (t === "str") into.values.set(at, { kind: "text", s: text(raw) });
    else if (t === "b") into.values.set(at, { kind: "bool", b: raw === "1" });
    else if (t === "e") {
      if (EXCEL_ERRORS.has(raw)) into.values.set(at, { kind: "error", e: raw as ErrorValue });
      else if (raw === "#CIRC!") into.circular.push(at);
      else into.unsupported.set(at, raw);
    } else {
      const n = Number(raw);
      if (raw === "" || Number.isNaN(n)) into.values.set(at, { kind: "blank" });
      else if (Number.isFinite(n)) into.values.set(at, { kind: "number", n });
      else into.unsupported.set(at, raw);
    }
  }
}

/** The values of the package toXlsx wrote, its sheets in the tab order the calculation package gave them. */
export function readExported(xlsx: Uint8Array, keys: readonly number[]): Read {
  const parts = unzipSync(xlsx, { filter: (f) => f.name.startsWith("xl/worksheets/sheet") });
  const into: Read = { values: new Map(), unsupported: new Map(), circular: [], spills: new Map() };
  keys.forEach((key, i) => {
    const part = parts[`xl/worksheets/sheet${i + 1}.xml`];
    if (part !== undefined) readSheet(strFromU8(part), key, into);
  });
  return into;
}
