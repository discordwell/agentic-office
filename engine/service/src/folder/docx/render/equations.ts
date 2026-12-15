// A line's equations as the parts of their linear forms (core/wml/math.ts), in the order the line shows them, so a
// save tells a changed figure from a changed structure (diff/text.ts). null: an equation the form cannot show.
import type { EquationPart } from "@agentic-office/contracts/marks";
import { equationsIn } from "../../../core/constructs/equation.ts";
import { mathParts } from "../../../core/wml/math.ts";
import type { Named, WPara } from "../../../core/wml/index.ts";

export function equationShapes(n: Named, para: WPara): (readonly EquationPart[] | null)[] {
  return equationsIn(para.pieces).map(
    (p) =>
      mathParts(n, p.el)?.map(({ sign, text, arg, depth, bare }) => ({
        sign,
        text,
        arg,
        depth,
        ...(bare === undefined ? {} : { bare }),
      })) ?? null,
  );
}
