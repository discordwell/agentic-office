// Where a table goes, a new one (table-insert.ts) or one of the file's own moved (table-move.ts): the element it stands
// beside, and the empty paragraphs it needs there.
import type { InsertBlocks, NewBlock } from "@agentic-office/types";
import { styleNumbering } from "../styles/index.ts";
import { heldBreak, type HeldBreak } from "./held-break.ts";
import { placeBefore, type Place } from "./place.ts";
import { newTablePlace, type TableGap } from "./table-look.ts";
import { found, refuse, type Context, type Found, type Target } from "./targets.ts";

export interface TableSpot {
  readonly element: number;
  readonly place: Place;
  readonly gap: TableGap;
  /** The section break its place's paragraph holds, which goes to a paragraph after the table (held-break.ts). */
  readonly holds?: HeldBreak;
  /** The empty paragraphs the insert asked for beside it (NewBlock.apart), as well as `gap`'s. */
  readonly apart?: NonNullable<NewBlock["apart"]>;
  /** The paragraph it stands beside has a number or a bullet, which an empty one its gap splits off is not to take. */
  readonly numbered?: true;
}

/**
 * The element a table at `t` goes beside, and the paragraph it needs: beside a paragraph (newTablePlace), a text box's
 * or a picture's too, or beside a table, which it would touch, with an empty paragraph between unless the batch puts
 * one there.
 */
export function tableSpot(
  c: Context,
  t: Target,
  op: InsertBlocks,
  index: number,
): Found<TableSpot> {
  const s = t.block.source;
  const { where } = op;
  const apart = op.blocks[0]?.apart;
  const beside = s.k === "object" || (s.k === "p" && t.block.body.k === "text");
  if (s.k !== "tbl" && !beside)
    return refuse({
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].anchor`,
          problem: `{${t.anchor}} is a ${t.block.kind}`,
          expected: "a paragraph anchor",
          didYouMean: null,
        },
      ],
    });
  const place = where === "after" ? found<Place>({ after: t.anchor, into: null }) : placeBefore(t);
  if (!place.ok) return place;
  const holds = heldBreak(c, t, op, index);
  const rest = {
    place: place.value,
    ...(holds === undefined ? {} : { holds }),
    ...(apart === undefined ? {} : { apart }),
  };
  if (s.k === "tbl")
    return found({ element: s.table.at, gap: where === "after" ? "lead" : "trail", ...rest });
  const gap = newTablePlace(c, t, s.para.at, where);
  if (!gap.ok) return gap;
  const list = s.para.numPr?.numId ?? styleNumbering(c.wdoc.sheet, s.para.styleId)?.numId ?? 0;
  return found({ element: s.para.at, gap: gap.value, ...rest, ...(list === 0 ? {} : { numbered: true }) });
}
