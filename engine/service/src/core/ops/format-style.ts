// set_style resolved against the draft the batch applies to: a paragraph style the document defines, a built-in one it
// lacks, which is added, or the Normal it leaves out. A paragraph that has the style already is no_change.
import type { RefusalReason } from "@agentic-office/contracts";
import type { SetStyle } from "@agentic-office/types";
import {
  findStyle,
  normalLeftOut,
  paragraphStyleId,
  paragraphStyleName,
} from "../styles/index.ts";
import { builtinShown, builtinStyle, builtinXml } from "../styles/builtins.ts";
import { child, children, type Named, type WPara } from "../wml/index.ts";
import { headLook, restyleTo, sheetWith, styleLines } from "./first-look.ts";
import { firstUse, withBuiltin } from "./first-use.ts";
import { formatPlan, type FormatPlan } from "./format-plan.ts";
import { refuse, type Context, type Found, type Target } from "./targets.ts";

/** Refused as a block that has what was asked already. */
export const already = (index: number): RefusalReason => ({
  code: "no_change",
  index,
  why: "already_formatted",
});

export function blockText(t: Target): string {
  return t.block.body.k === "text" ? t.block.body.text : "";
}

/** Direct paragraph properties that clear removes: all but w:pStyle, w:numPr, the mark's w:rPr and w:sectPr. */
function clearable(n: Named, p: WPara): boolean {
  const pPr = child(n, p.at, "w:pPr");
  const keep = new Set(["w:pStyle", "w:numPr", "w:rPr", "w:sectPr", "w:pPrChange"]);
  return pPr >= 0 && children(n, pPr).some((c) => !keep.has(n.name[c] ?? ""));
}

/**
 * Normal asked of a file that leaves it out, as one with no styles part does: a paragraph that names no style has it
 * already, and any other takes the Normal the save defines, the file's own defaults. null where the file has a default
 * style, or another style is asked.
 */
function leftOut(
  c: Context,
  op: SetStyle,
  index: number,
  t: Target,
  n: Named,
  p: WPara,
): Found<FormatPlan> | null {
  const id = paragraphStyleId(c.wdoc.sheet, null);
  const xml = normalLeftOut(c.wdoc.sheet, id);
  if (xml === null || op.style.toLowerCase() !== id.toLowerCase()) return null;
  if (p.styleId === null) return refuse(already(index));
  return {
    ok: true,
    value: formatPlan(op, index, t, n, p, {
      paragraph: { style: id, ...(op.clear === true ? { clear: true } : {}) },
      declared: { what: "style", text: blockText(t), style: id },
      notes: [{ note: "definition_added", what: "style", name: id }],
      defines: [{ k: "style", id, xml }],
    }),
  };
}

export function resolveStyle(
  c: Context,
  op: SetStyle,
  index: number,
  t: Target,
  n: Named,
  p: WPara,
): Found<FormatPlan> {
  const sheet = c.wdoc.sheet;
  const found = findStyle(sheet, op.style, "paragraph");
  if (!found.ok) {
    const left = leftOut(c, op, index, t, n, p);
    if (left !== null) return left;
    const built = builtinStyle(sheet, op.style, "paragraph");
    if (built === null)
      return refuse({
        code: "style_not_found",
        style: op.style,
        type: "paragraph",
        latent: found.latent,
        candidates: found.candidates,
      });
    // A built-in style the document lacks is added untracked, as Word adds it, and applied tracked.
    const shown = builtinShown(sheet, built);
    const lines = styleLines(c, built.id, { anchor: t.anchor, p, n });
    const hand = headLook(c, built.id, lines);
    const first = firstUse(
      c.wdoc,
      built.id,
      shown,
      lines,
      withBuiltin(sheet, built, hand),
      hand?.apart === true,
    );
    return {
      ok: true,
      value: formatPlan(op, index, t, n, p, {
        paragraph: { style: built.id, ...(op.clear === true ? { clear: true } : {}) },
        declared: { what: "style", text: blockText(t), style: shown },
        notes: [
          { note: "definition_added", what: "style", name: shown },
          ...(first === null ? [] : [first]),
        ],
        defines: [{ k: "style", id: built.id, xml: builtinXml(sheet, built, hand) }],
      }),
    };
  }
  const id = found.style.id;
  const clear = op.clear === true && clearable(n, p);
  if ((p.styleId ?? sheet.defaultParagraph) === id && !clear) return refuse(already(index));
  const shown = paragraphStyleName(sheet, id);
  const lines = styleLines(c, id, { anchor: t.anchor, p, n });
  const hand = c.stylesAsDefined === true ? null : headLook(c, id, lines);
  const restyle = hand === null ? null : restyleTo(sheet, id, hand);
  const after = restyle === null ? sheet : sheetWith(sheet, id, restyle.run);
  const first = firstUse(c.wdoc, id, shown, lines, after, hand?.apart === true);
  return {
    ok: true,
    value: formatPlan(op, index, t, n, p, {
      paragraph: { style: id, ...(op.clear === true ? { clear: true } : {}) },
      declared: { what: "style", text: blockText(t), style: shown },
      ...(first === null ? {} : { notes: [first] }),
      ...(restyle === null ? {} : { defines: [restyle.define] }),
    }),
  };
}
