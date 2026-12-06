// A table cell's own fill, as PowerPoint's shading writes it: a solid fill in the cell's a:tcPr, before its
// a:headers and a:extLst, a theme colour as a scheme colour; none as a:noFill. A cell with no a:tcPr gains one after
// its text.
import type { RefusalReason } from "@agentic-office/contracts";
import type { OpId } from "@agentic-office/types";
import { FILLS, readEl, withKid, writeEl } from "../../deck-write/el.ts";
import type { Unit } from "../../deck-write/units.ts";
import { A, kid } from "../../pml/xml.ts";
import { elementRange, tagName } from "../../xml/access.ts";
import { paintXml, type Paint } from "./sets.ts";
import type { LookWork } from "./work.ts";

const TCPR_KIDS = ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D"]
  .concat(FILLS)
  .concat(["headers", "extLst"]);

type Cell = Extract<Unit, { kind: "cell" }>;

/** Writes the cell's fill for op `id`; a second fill of the same cell in the batch is batch_overlap. */
export function writeCellFill(
  w: LookWork,
  u: Cell,
  fill: Paint | "none",
  index: number,
  id: OpId,
): RefusalReason | null {
  const [r, c] = u.body.cell ?? [-1, -1];
  const tc = u.piece.table?.rows[r]?.cells[c]?.src.token;
  if (tc === undefined)
    return { code: "core_fault", guard: "post_write_check", id: `the cell of {${u.anchor}}` };
  const part = u.slide.part;
  const clash = w.d.claim(`fill:${part}:${tc}`, index, u.anchor);
  if (clash !== null) return clash;
  const t = w.d.plan.tokens(part);
  const q = tagName(t, tc);
  const pfx = q.includes(":") ? `${q.split(":")[0] ?? ""}:` : "";
  const xml = fill === "none" ? `<${pfx}noFill/>` : paintXml(pfx, fill);
  const pr = kid(t, tc, "tcPr", A);
  if (pr === undefined) {
    const ext = kid(t, tc, "extLst", A);
    const at = ext === undefined ? (t.start[t.pair[tc] ?? tc] ?? 0) : elementRange(t, ext).from;
    w.splice(part, { from: at, to: at, text: `<${pfx}tcPr>${xml}</${pfx}tcPr>` });
  } else {
    const local = fill === "none" ? "noFill" : "solidFill";
    const el = withKid(readEl(t, pr), FILLS, A, { local, xml }, TCPR_KIDS);
    w.splice(part, { ...elementRange(t, pr), text: writeEl(el) });
  }
  w.d.declare({ op: id, anchor: u.anchor, kind: "cell", text: null, box: null });
  return null;
}
