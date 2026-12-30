// A batch of sheet operations for core/sheet-ops/tabs' tests, run as the kernel runs a write: applied to the book,
// the draft saved and opened again, and the effect guard on what came back.
import type { RefusalReason } from "@agentic-office/contracts";
import type { SheetKey } from "@agentic-office/types";
import { partXml } from "../../opc/index.ts";
import { verifySheetEffect } from "../../sheet-write/index.ts";
import { context, reopen, type Book } from "../ops.fixture.ts";
import type { SheetOpsContext } from "../types.ts";
import { composeBatch, type Composed } from "../../../session/sheet/phases.ts";
import type { TabEditOp } from "./index.ts";

export const rename = (sheet: number, to: string): TabEditOp => ({
  op: "rename_sheet",
  sheet: sheet as SheetKey,
  to,
});
export const move = (sheet: number, after: number | null): TabEditOp => ({
  op: "move_sheet",
  sheet: sheet as SheetKey,
  after: after === null ? null : (after as SheetKey),
});
export const remove = (sheet: number, expectUsed: string): TabEditOp => ({
  op: "delete_sheet",
  sheet: sheet as SheetKey,
  expectUsed,
});

export type Tabbed = Book & { readonly outcome: Extract<Composed, { ok: true }> };

/** The applied batch's reopened draft, whose effect guard found nothing. */
export async function tabbed(
  b: Book,
  ops: readonly TabEditOp[],
  over: Partial<SheetOpsContext> = {},
): Promise<Tabbed> {
  const outcome = await composeBatch(b, ops, context(over));
  if (!outcome.ok) throw new Error(`refused: ${JSON.stringify(outcome.reason)}`);
  const back = reopen(outcome.next.doc);
  const diffs = verifySheetEffect(b, back, outcome.effect, outcome.engine);
  if (diffs.length > 0) throw new Error(`effect guard: ${JSON.stringify(diffs)}`);
  return { ...back, outcome };
}

export async function tabRefusal<C extends RefusalReason["code"]>(
  b: Book,
  ops: readonly TabEditOp[],
  code: C,
): Promise<Extract<RefusalReason, { code: C }>> {
  const o = await composeBatch(b, ops, context());
  if (o.ok || o.reason.code !== code)
    throw new Error(`expected ${code}, got ${o.ok ? "applied" : JSON.stringify(o.reason)}`);
  return o.reason as Extract<RefusalReason, { code: C }>;
}

/** An XML part's text, or null when the package no longer holds it. */
export function xmlOf(b: Book, part: string): string | null {
  const r = partXml(b.doc, part);
  return r === undefined || !r.ok ? null : r.xml.text;
}
