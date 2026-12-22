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
  const text = x?.ok === true ? x.xml.text : "";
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

/** The cells in it on each sheet a person sees, and the typeface most cells of the workbook have. */
function putIn(read: Read): { readonly on: (readonly [SheetModel, CellModel[]])[]; readonly most: string; readonly face: Face } {
  const put = formatsPut(read);
  if (put.size === 0) return { on: [], most: "", face: "put" };
  const faces = new Map<string, number>();
  const on = read.model.sheets.flatMap((s) => {
    const cells = filled(s);
    for (const c of cells) {
      const name = read.model.styles.classOf(c.xf)?.font.name ?? "";
      faces.set(name, (faces.get(name) ?? 0) + 1);
    }
    const those = cells.filter((c) => put.has(c.xf));
    return those.length === 0 || s.state !== "visible" ? [] : [[s, those] as const];
  });
  const all = on.flatMap(([, cells]) => cells.map((c) => put.get(c.xf)));
  return { on, face: all.includes("put") ? "put" : "open", most: [...faces].filter(([name]) => name !== "").toSorted((a, b) => b[1] - a[1])[0]?.[0] ?? "" };
}

/** The cells a change left in that serif, among cells of another typeface; one line a workbook. */
export function strayFaces({ was, now }: BookLook): Finding[] {
  const { on, most, face } = putIn(now);
  const [first, ...rest] = on;
  if (first === undefined || most === FACE || most === "" || (was !== null && putIn(was).on.length > 0)) return [];
  const others = rest.reduce((n, [, cells]) => n + cells.length, 0);
  const more = others === 0 ? "" : ` and ${others} cells on ${rest.length === 1 ? `sheet "${rest[0]?.[0].name ?? ""}"` : `${rest.length} more sheets`}`;
  return [{
    key: "stray faces",
    at: `${cellsOn(first[0].name, first[1].map((c) => c.at))}${more}`,
    seen: face === "put" ? `show in ${FACE}, a serif, where the workbook is in ${most}: LibreOffice saves it so where a script set a font and named no typeface` : `have a font with no typeface named, and LibreOffice shows them in a serif where the workbook is in ${most}`,
    fix: `Set ${most} on them, and name it in each font you set (openpyxl: Font(name="${most}", bold=True))`,
    rank: 2,
  }];
}
