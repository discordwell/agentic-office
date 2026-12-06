// The chart series holder: every reference text of every chart, whatever its namespace (c:f, c15:f, cx:f), through
// the formula shifter and rule 6, a sheet rename or a sheet delete. A chart's references always name their sheet, so
// none is read on a host. The cached points (c:numCache, c:strCache) are left for Excel to refresh. A reference a
// delete would turn into #REF! is a broken reference; text the tokenizer cannot read that names the changed sheet
// refuses the op. A chart reached only through a deleted sheet goes with it.
import { shownFormula } from "../../formula/index.ts";
import { shiftStored, siteOf, type FormulaShift } from "../formulas.ts";
import { formulaUnparsed, threeD } from "../refusals.ts";
import { textOf, textSplice, tokensOf } from "../sheet-xml.ts";
import {
  EditsBuilder,
  type AnyChange,
  type HolderBook,
  type HolderResult,
  type ReferenceHolder,
} from "../types.ts";
import { changedName, namesSheet, tableSheets, tabFormula } from "./sheet-change.ts";
import { descendantsNamed } from "./xml.ts";

/** The chart's title, for the receipt and the refusal. */
function titleOf(book: HolderBook, part: string): string {
  const k = book.model.kept.find((x) => x.part === part);
  return k?.description ?? part;
}

function rewrite(book: HolderBook, c: AnyChange): HolderResult {
  const out = new EditsBuilder();
  const site = siteOf(book.model, null);
  const tables = tableSheets(book.model);
  const name = changedName(book.model, c);
  for (const k of book.model.kept) {
    if (k.kind !== "chart" || k.shifts !== "yes") continue;
    if ("kind" in c && c.kind === "delete_sheet" && k.sheet === c.sheet) continue;
    const t = tokensOf(book.doc, k.part);
    for (const f of descendantsNamed(t, "f")) {
      const body = textOf(t, f);
      if (body === null || body.text.trim() === "") continue;
      const r: FormulaShift =
        "kind" in c ? tabFormula(body.text, site, c, tables) : shiftStored(body.text, site, c);
      const at = `chart series ${body.text} of ${titleOf(book, k.part)}`;
      if (!r.ok) {
        if (r.why === "three_d_reference") return { refused: threeD(c, [at]) };
        if (namesSheet(body.text, name)) return { refused: formulaUnparsed(c, [at]) };
        continue;
      }
      for (const ref of r.broken)
        out.broken.push({ at, formula: `=${shownFormula(body.text)}`, reads: ref, label: null });
      if (!r.changed) continue;
      out.splice(k.part, textSplice(body, r.text));
      out.rewrites.push({ at: k.part, holder: "chart_series", now: r.text, where: null });
      if (r.grown) out.widened.push({ at: `chart ${k.part}`, from: body.text, to: r.text });
    }
  }
  return out.done();
}

export const chartSeriesHolder: ReferenceHolder = {
  kind: "chart_series",
  ops: ["shift", "rename", "delete_sheet"],
  rewrite,
};
