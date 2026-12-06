// The PDF's turn-end checks and statement: core/pdf/checks over the draft the turn would save, and the card from
// core/pdf/card. honesty does not apply: a PDF has no tracked changes. The card's read-back is the one the draft's
// own check measured: the effect guard's for a write, the replay's for a revert, the last turn-end check's after it.
import type {
  CheckResult,
  FormatStatements,
  PdfApplied,
  PdfEngine,
  PdfViewSwitches,
  TurnLedger,
} from "@agentic-office/contracts";
import { checkNames } from "@agentic-office/contracts/results";
import type { FileId } from "@agentic-office/types";
import { pdfCard, pdfChanges } from "../../core/pdf/card/index.ts";
import { pdfTurnChecks } from "../../core/pdf/checks/index.ts";
import type { PdfReaders } from "../../core/pdf/fill/index.ts";
import { namedOf } from "./claims.ts";
import { reopenDraft } from "./open.ts";
import type { PdfDraft, PdfView } from "./types.ts";

type ReadBack = PdfApplied["readBack"];

export const PDF_COVERS: {
  readonly checked: readonly string[];
  readonly notChecked: readonly string[];
} = {
  checked: checkNames([
    "package",
    "scope",
    "signatures",
    "rights",
    "values",
    "second_layer",
    "round_trip",
    "claims",
  ]),
  notChecked: [
    "how Acrobat shows the form or a certification",
    "how the file prints",
    "the signer's trust",
    "honesty (no tracked changes in PDFs)",
  ],
};

export interface CheckDeps {
  readonly readers: PdfReaders;
  readonly engine: PdfEngine;
  readonly arm: (file: FileId) => PdfViewSwitches;
  /** The read-back a draft's own check measured, which the card shows. */
  readonly shown: WeakMap<PdfDraft, ReadBack>;
}

export async function pdfChecks(view: PdfView, deps: CheckDeps): Promise<CheckResult[]> {
  const r = await pdfTurnChecks({
    base: { doc: view.base.doc, model: view.base.model },
    bytes: view.state.doc.bytes,
    model: view.state.model,
    effect: view.state.effect,
    readers: deps.readers,
    cold: async () => {
      const again = await reopenDraft(view.state, deps.engine);
      return again.ok ? again.state.model : `${again.refusal.reason}`;
    },
  });
  if (view.state.effect !== null) deps.shown.set(view.state, r.readBack);
  return [...r.results];
}

export function pdfStatement(
  view: PdfView,
  ledger: TurnLedger,
  deps: CheckDeps,
): FormatStatements["pdf"] {
  const arm = deps.arm(view.file);
  const named = namedOf(view.state);
  return {
    changes: pdfChanges({
      base: view.base.model,
      now: view.state.model,
      named,
      view: arm,
      actor: view.actor,
    }),
    card: pdfCard({
      doc: view.name,
      draft: view.draft,
      base: view.base.model,
      now: view.state.model,
      named,
      updated: view.state.effect !== null,
      actor: view.actor,
      ledger,
      view: arm,
      shownBy: deps.shown.get(view.state) ?? { pdfium: 0, pdfjs: 0, of: 0 },
      notChecked: [],
    }),
  };
}
