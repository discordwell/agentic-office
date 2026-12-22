// A workbook as an operation's edits leave it one after another, and each part's last edit.
import type { RefusalReason } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { replaceParts, type PartEdit } from "../opc/index.ts";
import { fault } from "../refs/step.ts";
import { readWorkbook } from "../sml/index.ts";
import type { SheetDraft } from "./types.ts";

export class Laid {
  doc: SheetDraft["doc"];
  readonly edits: Map<PartName, PartEdit> = new Map();

  constructor(doc: SheetDraft["doc"]) {
    this.doc = doc;
  }

  lay(edits: readonly PartEdit[], what: string): RefusalReason | null {
    const r = replaceParts(this.doc, edits);
    if (!r.ok) return fault(`${what}: ${r.refusal.reason}: ${r.refusal.detail}`);
    this.doc = r.doc;
    for (const e of edits) this.edits.set(e.part, e);
    return null;
  }

  read(what: string): SheetDraft["model"] | RefusalReason {
    const m = readWorkbook(this.doc);
    return m.ok ? m.model : fault(`${what}: ${m.refusal.reason}: ${m.refusal.detail}`);
  }
}
