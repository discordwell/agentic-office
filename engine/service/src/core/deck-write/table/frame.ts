// A new table's p:graphicFrame (ECMA-376 Part 1), as PowerPoint writes an inserted table: one frame with noGrp, the
// content placeholder's p:ph when it takes one's place, a p:xfrm whose height is the sum of its rows, the style and
// band flags in a:tblPr, the grid, then the rows of cells.
import type { Emu } from "@agentic-office/types";
import { escapeAttribute } from "../../xml/escape.ts";

export const TABLE_URI = "http://schemas.openxmlformats.org/drawingml/2006/table";

export interface FrameSpec {
  readonly id: number;
  readonly name: string;
  /** The placeholder it takes the place of: its idx, and its type where it is not obj. */
  readonly placeholder: { readonly idx: number; readonly type: string | null } | null;
  readonly x: Emu;
  readonly y: Emu;
  readonly cols: readonly Emu[];
  readonly rows: readonly { readonly h: Emu; readonly cells: readonly string[] }[];
  readonly styleId: string;
  /** The a:tblPr attributes, each with its leading space. */
  readonly flags: string;
  /** Its alt text, p:cNvPr's descr; null: none. */
  readonly alt: string | null;
}

/** `p` and `a` are the slide's prefixes with their colons, "p:" and "a:". */
export function frameXml(p: string, a: string, f: FrameSpec): string {
  const w = f.cols.reduce((s, c) => s + c, 0);
  const h = f.rows.reduce((s, r) => s + r.h, 0);
  const descr = f.alt === null || f.alt === "" ? "" : ` descr="${escapeAttribute(f.alt, '"')}"`;
  const ph =
    f.placeholder === null
      ? ""
      : `<${p}ph${f.placeholder.type === null ? "" : ` type="${f.placeholder.type}"`} idx="${f.placeholder.idx}"/>`;
  return (
    `<${p}graphicFrame><${p}nvGraphicFramePr>` +
    `<${p}cNvPr id="${f.id}" name="${escapeAttribute(f.name, '"')}"${descr}/>` +
    `<${p}cNvGraphicFramePr><${a}graphicFrameLocks noGrp="1"/></${p}cNvGraphicFramePr><${p}nvPr>${ph}</${p}nvPr></${p}nvGraphicFramePr>` +
    `<${p}xfrm><${a}off x="${f.x}" y="${f.y}"/><${a}ext cx="${w}" cy="${h}"/></${p}xfrm>` +
    `<${a}graphic><${a}graphicData uri="${TABLE_URI}"><${a}tbl>` +
    `<${a}tblPr${f.flags}><${a}tableStyleId>${f.styleId}</${a}tableStyleId></${a}tblPr>` +
    `<${a}tblGrid>${f.cols.map((c) => `<${a}gridCol w="${c}"/>`).join("")}</${a}tblGrid>` +
    f.rows.map((r) => `<${a}tr h="${r.h}">${r.cells.join("")}</${a}tr>`).join("") +
    `</${a}tbl></${a}graphicData></${a}graphic></${p}graphicFrame>`
  );
}
