// A page list as a person writes it, the key that tells a call sent twice, and the corrected call a refusal carries
// where one correction alone fits.
import { expect, test } from "vitest";
import { parsePages, type AnchorId, type DraftRev, type OpId, type ProposalId, type SigKey } from "@agentic-office/types";
import type { RefusalReason } from "../refusal.ts";
import { retryFor } from "../results/retry.ts";
import { derivePdfIdempotencyKey, type PdfBatch } from "./batch.ts";

const A = "a6w1gk" as AnchorId;
const B = "b7b2nq" as AnchorId;

test("a page list is read as people write it, and one that cannot be is refused with the list that was meant", () => {
  for (const [text, pages] of [["3", "3"], ["1,4,7-9", "1,4,7-9"], ["p3", "3"], ["pages 3 to 5", "3-5"]] as const) expect(parsePages(text, 18)).toMatchObject({ ok: true, normalized: pages });
  for (const [text, why, didYouMean] of [
    ["", "empty", undefined],
    ["third", "syntax", null],
    ["0", "syntax", undefined],
    ["5-3", "reversed", "3-5"],
    ["17-20", "beyond_document", "17-18"],
  ] as const)
    expect(parsePages(text, 18)).toMatchObject({ ok: false, why, ...(didYouMean === undefined ? {} : { didYouMean }) });
});

test("a call sent twice has one key whatever its note, and another edit has another", () => {
  const key = (expected: string | null, note?: string): string => {
    const batch: PdfBatch = { base: 0 as DraftRev, ops: [{ op: "fill", field: A, value: { t: "text", text: "1450" }, expect: expected }], ...(note === undefined ? {} : { note }) };
    return derivePdfIdempotencyKey("proposal-1" as ProposalId, batch);
  };
  expect([key(null, "x") === key(null), key("$600.00") === key(null)]).toEqual([true, false]);
});

const call = (value: string, field = B, more: Readonly<Record<string, unknown>> = {}) => ({ base: 1, fields: [{ field, value, ...more }] });
const sent = call("1450", B, { expect: "$1,240.00" });
const mismatch = (holders: number): RefusalReason => ({ code: "field_value_mismatch", target: B, label: "7b. Benefits", expect: "$1,240.00", now: "$600.00", holders: Array.from({ length: holders }, () => ({ anchor: A, label: "7a. Wages" })) });
const missing = (given: string): RefusalReason => ({ code: "field_not_found", given, closest: [{ anchor: B, label: "7b. Benefits", name: "Benefits" }] });
const choice = (text: string): RefusalReason => ({ code: "value_not_a_choice", field: A, label: null, sent: text, choices: [{ export: "LI", shown: "Low income" }, { export: "SR", shown: "Senior" }] });
const reading = { tool: "pdf.fill" as const, input: call("03-Apr-2027") };
const format = (n: number): RefusalReason => ({ code: "value_format", field: A, label: null, format: "dd-mmm-yyyy", sent: "03/04/2027", readings: Array.from({ length: n }, () => reading), example: "01-Dec-2026" });
const stale = (textNow: string): RefusalReason => ({ code: "stale_target", anchor: B, base: 0 as DraftRev, current: 2 as DraftRev, textNow, by: { kind: "your_op", op: 3 as OpId } });

test("a refused fill carries the corrected call where one correction fits, and none where two do or none", () => {
  for (const [reason, input, corrected] of [
    [mismatch(1), sent, call("1450", A, { expect: "$1,240.00" })],
    [mismatch(0), sent, null],
    [mismatch(2), sent, null],
    [missing("b7b2nr"), call("600", "b7b2nr" as AnchorId), call("600")],
    [missing("zzzzzz"), call("600", "zzzzzz" as AnchorId), null],
    [choice("Low incme"), call("Low incme", A), call("Low income", A)],
    [choice("Retired"), call("Retired", A), null],
    [format(1), sent, reading.input],
    [format(2), sent, null],
    [stale("$1,240.00"), sent, { ...sent, base: 2 }],
    [stale("$600.00"), sent, null],
    [{ code: "signature_forbids", family: "fill", by: "38" as SigKey, kind: "certification", signer: null, rule: "docmdp_1", allows: [] }, sent, null],
  ] as const)
    expect([reason.code, retryFor(reason, "pdf.fill", input)?.input ?? null]).toEqual([reason.code, corrected]);
});
