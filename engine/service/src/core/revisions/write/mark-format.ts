// A paragraph mark's own run properties set as a formatting revision (ECMA-376 Part 1, 17.3.1.29 and 17.13.5.30): they
// give an empty paragraph its height, and words typed into it their look.
import type { TurnStamp } from "@agentic-office/types";
import { child, type Named } from "../../wml/index.ts";
import { intoMark } from "./blocks.ts";
import { nextRunProps, withFormat, type RunFormat } from "./format.ts";
import type { RevisionIds } from "./ids.ts";
import { ownInserted, savedProperties, untrackedProperties, type PropertyWrite } from "./props.ts";
import { wAt } from "./xml.ts";

/**
 * Paragraph `p`'s mark with `f` applied, its earlier properties recorded in a w:rPrChange, or untracked on the
 * author's own new paragraph. `direct`: as savedProperties writes a direct save.
 */
export function markFormat(
  n: Named,
  p: number,
  f: RunFormat,
  ids: RevisionIds,
  stamp: TurnStamp,
  direct: boolean,
): PropertyWrite {
  const w = wAt(n.t, p);
  const pPr = child(n, p, "w:pPr");
  const rPr = pPr < 0 ? -1 : child(n, pPr, "w:rPr");
  if (rPr >= 0) {
    const next = nextRunProps(n, pPr, f);
    return ownInserted(n, p, stamp)
      ? { ok: true, splice: untrackedProperties(n, rPr, next) }
      : savedProperties(direct, n, pPr, "w:rPr", next, ids, stamp);
  }
  const change = `<${w.el("rPrChange")}${w.revision(ids.next(), stamp)}><${w.el("rPr")}/></${w.el("rPrChange")}>`;
  return { ok: true, splice: intoMark(n, p, `${withFormat(w, [], f)}${change}`) };
}
