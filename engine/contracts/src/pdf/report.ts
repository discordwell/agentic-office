// doc.check on a PDF: Word's report shape with the PDF's card. The tool host checks a PDF's report against this
// schema, as it does a deck's against deck/report.ts, so a PDF's doc.check never fails Word's schema.
import { z } from "zod";
import type { CallRenderer, Schema } from "@agentic-office/tools";
import type { DraftRev } from "@agentic-office/types";
import { CheckIdSchema, CheckResultSchema, type CheckId, type CheckResult } from "../checks.ts";
import { renderPdfCard } from "../pdf-view/card.ts";
import { checkNames, notDoneText, statementText } from "../results/check.ts";
import { drop, fit, keep } from "../results/text.ts";
import { DraftRevSchema } from "../schemas.ts";
import { plural } from "../view/lines.ts";
import { PdfCardSchema, type PdfCard } from "./card.ts";
import type { PdfViewSwitches } from "./projection.ts";

export interface PdfCheckReport {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly verdict: "pass" | "fail";
  readonly ran: readonly CheckId[];
  /** What no check here can see, in words: how Acrobat shows the form, how the file prints, the signer's trust. */
  readonly notChecked: readonly string[];
  readonly results: readonly CheckResult[];
  readonly card: PdfCard;
}

export const PdfCheckReportSchema: Schema<PdfCheckReport> = z.strictObject({
  doc: z.string(),
  draft: DraftRevSchema,
  verdict: z.enum(["pass", "fail"]),
  ran: z.array(CheckIdSchema),
  notChecked: z.array(z.string()),
  results: z.array(CheckResultSchema),
  card: PdfCardSchema,
});

/** doc.check's text for a PDF: the verdict, what ran, each problem, and the card under the reply. */
export function renderPdfCheckReport(
  report: PdfCheckReport,
  budgetChars: number,
  r: CallRenderer,
  arm: PdfViewSwitches,
): string {
  const failing = report.results.flatMap((res) => (res.state === "fail" ? res.statements : []));
  const silent = report.results.filter((res) => res.state === "silent").map((res) => res.check);
  const checked = report.ran.filter((id) => !silent.includes(id));
  return fit(
    [
      keep(
        `CHECK "${report.doc}" · draft ${report.draft} · ${report.verdict === "pass" ? "PASS" : "FAIL"} · ${plural(failing.length, "problem")}`,
      ),
      keep(`Checked: ${checkNames(checked).join(", ")}.`),
      ...(silent.length === 0
        ? []
        : [keep(`Said nothing, for lack of facts: ${checkNames(silent).join(", ")}.`)]),
      ...failing.map((s, i) => keep(`${i + 1}. ${s.kind} · ${r.names(statementText(s))}`)),
      ...(report.notChecked.length === 0
        ? []
        : [keep(`Not checked: ${report.notChecked.join("; ")}.`)]),
      keep("The card the user will see:"),
      ...renderPdfCard(report.card, arm, notDoneText)
        .split("\n")
        .map((l) => drop(`  ${l}`, 4)),
      keep(
        `END check · ${report.verdict} · ${plural(failing.length, "problem")} · draft ${report.draft}`,
      ),
    ],
    budgetChars,
  );
}
