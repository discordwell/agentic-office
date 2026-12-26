// Cells in a serif that nobody chose. A script that sets a cell bold or coloured with a font of no name leaves the
// typeface open; LibreOffice, which many scripts pass a workbook through for its values, saves Cambria there, of no
// family, and shows a serif where the font still has no name: a workbook in Calibri has some cells in another face. A
// Cambria that somebody chose names its family.
import type { Finding } from "@agentic-office/service/ao/check";
import { partXml } from "@agentic-office/service/core/opc";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import type { XfIndex } from "@agentic-office/types";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

const FACE = "Cambria";
const PUT = /<name\s[^>]*val="Cambria"[^>]*>[\s\S]*<family\s[^>]*val="0"|<family\s[^>]*val="0"[^>]*>[\s\S]*<name\s[^>]*val="Cambria"/u;

/** How a font came to be one that nobody chose: LibreOffice named it, or nobody has. */
type Face = "put" | "open";
interface FontPut {
  readonly face: Face;
  /** Whether it says its size. */
  readonly sized: boolean;
}
const fontPut = (font: string): FontPut | null => {
  const face = PUT.test(font) ? "put" : /<name\s/u.test(font) ? null : "open";
  return face === null ? null : { face, sized: /<sz\s/u.test(font) };
};

type Read = BookLook["now"];

/** The cell formats, by their index, whose typeface nobody chose. */
export function formatsPut({ doc }: Read): ReadonlyMap<number, FontPut> {
  const x = partXml(doc, "/xl/styles.xml");
  // Some programs write each element with a prefix, <x:font>.
  const text = x?.ok === true ? x.xml.text.replace(/(<\/?)\w+:/gu, "$1") : "";
  const part = (name: string): string => new RegExp(`<${name}[\\s>][\\s\\S]*?</${name}>`, "u").exec(text)?.[0] ?? "";
  const fonts = (part("fonts").match(/<font\s*\/>|<font[\s>][\s\S]*?<\/font>/gu) ?? []).map(fontPut);
  if (fonts.every((f) => f === null)) return new Map();
  const formats = part("cellXfs").match(/<xf\s[^>]*>/gu) ?? [];
  return new Map(formats.flatMap((xf, i) => {
    const font = fonts[Number(/\sfontId="(\d+)"/u.exec(xf)?.[1] ?? -1)];
    return font == null ? [] : [[i, font] as const];
  }));
}

const filled = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter((c) => c.input.kind !== "empty" || c.formula !== null));

/** One sheet's cells in it, and the typeface most of its other cells have; `had`: the one most of its cells had before the change, where another. */
interface Stray {
  readonly sheet: SheetModel;
  readonly cells: readonly CellModel[];
  readonly beside: string;
  readonly had: string | null;
  /** The size most of its other cells have, where some of these have none; null where each has one. */
  readonly size: number | null;
}

const mostOf = (faces: ReadonlyMap<string, number>): string => [...faces].filter(([name]) => name !== "").toSorted((a, b) => b[1] - a[1])[0]?.[0] ?? "";
const sizeOf = ({ model }: Read, xf: XfIndex): number => model.styles.classOf(xf)?.font.size ?? 0;
/** The size of most of these cells, of a new sheet with none of its own that of a cell nobody formatted. */
const sizeMost = (read: Read, cells: readonly CellModel[]): number =>
  [...Map.groupBy(cells, (c) => sizeOf(read, c.xf))].toSorted((a, b) => b[1].length - a[1].length)[0]?.[0] ?? sizeOf(read, 0 as XfIndex);

/** The typeface most cells of a sheet had before the change, "" for none. */
function hadOn(was: Read | null, sheet: SheetModel): string {
  const old = was?.model.sheets.find((s) => s.name === sheet.name);
  const faces = new Map<string, number>();
  for (const c of old === undefined ? [] : filled(old)) {
    const name = was?.model.styles.classOf(c.xf)?.font.name ?? "";
    faces.set(name, (faces.get(name) ?? 0) + 1);
  }
  return mostOf(faces);
}

/** The cells in it on each sheet a person sees, and the typeface most cells of the workbook have, and most of each sheet. */
function putIn(read: Read, was: Read | null): { readonly on: readonly Stray[]; readonly most: string; readonly sheets: ReadonlySet<string>; readonly face: Face } {
  const put = formatsPut(read);
  if (put.size === 0) return { on: [], most: "", sheets: new Set(), face: "put" };
  const all = new Map<string, number>();
  const sheets = new Set<string>();
  const on = read.model.sheets.flatMap((sheet): Stray[] => {
    const [cells, own] = [filled(sheet), new Map<string, number>()];
    for (const c of cells) {
      const name = read.model.styles.classOf(c.xf)?.font.name ?? "";
      all.set(name, (all.get(name) ?? 0) + 1);
      if (!put.has(c.xf)) own.set(name, (own.get(name) ?? 0) + 1);
    }
    if (own.size > 0) sheets.add(mostOf(own));
    const those = cells.filter((c) => put.has(c.xf));
    if (those.length === 0 || sheet.state !== "visible") return [];
    // New cells beside the old ones can be more than they are, in the typeface a script gives.
    const [beside, had] = [mostOf(own), hadOn(was, sheet)];
    const size = those.every((c) => put.get(c.xf)?.sized === true) ? null : sizeMost(read, cells.filter((c) => !put.has(c.xf)));
    return [{ sheet, cells: those, beside, had: had !== beside && own.has(had) ? had : null, size }];
  });
  return { on, face: on.some(({ cells }) => cells.some((c) => put.get(c.xf)?.face === "put")) ? "put" : "open", most: mostOf(all), sheets };
}

/**
 * The cells a change left in that serif, among cells of another typeface; one line a workbook, with the typeface that
 * the cells beside them have, and of the other sheets those where it is the same.
 */
export function strayFaces({ was, now }: BookLook): Finding[] {
  const { on, most, sheets, face } = putIn(now, was);
  const [first] = on;
  if (first === undefined || most === FACE || most === "" || (was !== null && putIn(was, null).on.length > 0)) return [];
  const own = ({ beside, had }: Stray): string => had ?? (beside === "" ? most : beside);
  const wants = own(first);
  const rest = on.slice(1).filter((s) => own(s) === wants);
  const others = rest.reduce((n, { cells }) => n + cells.length, 0);
  const more = others === 0 ? "" : ` and ${others} cells on ${rest.length === 1 ? `sheet "${rest[0]?.sheet.name ?? ""}"` : `${rest.length} more sheets`}`;
  // A long new sheet outweighs the others: the workbook is in a typeface only where each of its sheets is.
  const whole = first.beside === "" || (wants === most && [...sheets].every((name) => name === wants || name === ""));
  const where = first.had === null ? `where ${whole ? "the workbook" : "the rest of the sheet"} is in ${wants}` : `where the sheet was in ${wants} before the change`;
  const { size } = first;
  const [have, show, them] = first.cells.length + others === 1 ? ["has", "shows", "it"] : ["have", "show", "them"];
  const [too, set] = size === null || size === 0 ? ["", ""] : [`, and size ${size} where a font has none,`, ` f.sz = f.sz or ${size};`];
  return [{
    key: face === "put" ? "stray faces" : "faces in a preview",
    at: `${cellsOn(first.sheet.name, first.cells.map((c) => c.at))}${more}`,
    seen: face === "put" ? `${show} in ${FACE}, a serif, ${where}: LibreOffice saves it so where a script set a font and named no typeface` : `${have} a font with no typeface named, and LibreOffice shows ${them} in a serif ${where}`,
    fix: `Set ${wants} on ${them}${too} and leave the rest of each font as it is (openpyxl: f = copy(cell.font); f.name = "${wants}";${set} cell.font = f), and name it in each font you set`,
    rank: face === "put" ? 2 : 3,
  }];
}
