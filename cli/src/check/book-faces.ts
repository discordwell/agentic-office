// Cells in a serif that nobody chose. A script that sets a cell bold or coloured with a font of no name leaves the
// typeface open; LibreOffice, which many scripts pass a workbook through for its values, saves Cambria there, of no
// family, and shows a serif where the font still has no name: a workbook in Calibri has some cells in another face. A
// Cambria that somebody chose names its family.
import type { Finding } from "@agentic-office/service/ao/check";
import { partXml } from "@agentic-office/service/core/opc";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

const FACE = "Cambria";
const PUT = /<name\s[^>]*val="Cambria"[^>]*>[\s\S]*<family\s[^>]*val="0"|<family\s[^>]*val="0"[^>]*>[\s\S]*<name\s[^>]*val="Cambria"/u;

/** How a font came to be one that nobody chose: LibreOffice named it, or nobody has. */
type Face = "put" | "open";
const faceOf = (font: string): Face | null => (PUT.test(font) ? "put" : /<name\s/u.test(font) ? null : "open");

type Read = BookLook["now"];

/** The cell formats, by their index, whose typeface nobody chose. */
function formatsPut({ doc }: Read): ReadonlyMap<number, Face> {
  const x = partXml(doc, "/xl/styles.xml");
  // Some programs write each element with a prefix, <x:font>.
  const text = x?.ok === true ? x.xml.text.replace(/(<\/?)\w+:/gu, "$1") : "";
  const part = (name: string): string => new RegExp(`<${name}[\\s>][\\s\\S]*?</${name}>`, "u").exec(text)?.[0] ?? "";
  const fonts = (part("fonts").match(/<font\s*\/>|<font[\s>][\s\S]*?<\/font>/gu) ?? []).map(faceOf);
  if (fonts.every((f) => f === null)) return new Map();
  const formats = part("cellXfs").match(/<xf\s[^>]*>/gu) ?? [];
  return new Map(formats.flatMap((xf, i) => {
    const face = fonts[Number(/\sfontId="(\d+)"/u.exec(xf)?.[1] ?? -1)];
    return face == null ? [] : [[i, face] as const];
  }));
}

const filled = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter((c) => c.input.kind !== "empty" || c.formula !== null));

/** One sheet's cells in it, and the typeface most of its other cells have. */
interface Stray {
  readonly sheet: SheetModel;
  readonly cells: readonly CellModel[];
  readonly beside: string;
}

const mostOf = (faces: ReadonlyMap<string, number>): string => [...faces].filter(([name]) => name !== "").toSorted((a, b) => b[1] - a[1])[0]?.[0] ?? "";

/** The cells in it on each sheet a person sees, and the typeface most cells of the workbook have, and most of each sheet. */
function putIn(read: Read): { readonly on: readonly Stray[]; readonly most: string; readonly sheets: ReadonlySet<string>; readonly face: Face } {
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
    return those.length === 0 || sheet.state !== "visible" ? [] : [{ sheet, cells: those, beside: mostOf(own) }];
  });
  return { on, face: on.some(({ cells }) => cells.some((c) => put.get(c.xf) === "put")) ? "put" : "open", most: mostOf(all), sheets };
}

/**
 * The cells a change left in that serif, among cells of another typeface; one line a workbook, with the typeface that
 * the cells beside them have, and of the other sheets those where it is the same.
 */
export function strayFaces({ was, now }: BookLook): Finding[] {
  const { on, most, sheets, face } = putIn(now);
  const [first] = on;
  if (first === undefined || most === FACE || most === "" || (was !== null && putIn(was).on.length > 0)) return [];
  const own = ({ beside }: Stray): string => (beside === "" ? most : beside);
  const wants = own(first);
  const rest = on.slice(1).filter((s) => own(s) === wants);
  const others = rest.reduce((n, { cells }) => n + cells.length, 0);
  const more = others === 0 ? "" : ` and ${others} cells on ${rest.length === 1 ? `sheet "${rest[0]?.sheet.name ?? ""}"` : `${rest.length} more sheets`}`;
  // A long new sheet outweighs the others: the workbook is in a typeface only where each of its sheets is.
  const whole = first.beside === "" || (wants === most && [...sheets].every((name) => name === wants || name === ""));
  const where = `where ${whole ? "the workbook" : "the rest of the sheet"} is in ${wants}`;
  return [{
    key: face === "put" ? "stray faces" : "faces in a preview",
    at: `${cellsOn(first.sheet.name, first.cells.map((c) => c.at))}${more}`,
    seen: face === "put" ? `show in ${FACE}, a serif, ${where}: LibreOffice saves it so where a script set a font and named no typeface` : `have a font with no typeface named, and LibreOffice shows them in a serif ${where}`,
    fix: `Set ${wants} on them and leave the rest of each font as it is (openpyxl: f = copy(cell.font); f.name = "${wants}"; cell.font = f), and name it in each font you set`,
    rank: face === "put" ? 2 : 3,
  }];
}
