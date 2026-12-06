// The PDF contracts' own rules: page lists as a person writes them, the arm table's one difference, the batch key, the
// corrected calls of a refusal and a claim's value a field does not hold, each through the public entry a caller uses.
import { describe, expect, it } from "vitest";
import { z } from "zod";
import { callRenderer } from "@agentic-office/tools";
import {
  parsePages,
  type AnchorId,
  type DraftRev,
  type OpId,
  type ProposalId,
  type SigKey,
} from "@agentic-office/types";
import type { FinishResult } from "../claim.ts";
import { renderFinishResult } from "../results/finish.ts";
import { retryFor } from "../results/retry.ts";
import type { RefusalReason } from "../refusal.ts";
import { PdfArmTableSchema } from "./arms.ts";
import { derivePdfIdempotencyKey, type PdfBatch } from "./batch.ts";

const A = "a6w1gk" as AnchorId;
const B = "b7b2nq" as AnchorId;

describe("parsePages", () => {
  it.each([
    ["3", "3"],
    ["3-5", "3-5"],
    ["1,4,7-9", "1,4,7-9"],
    ["p3", "3"],
    ["page 3", "3"],
    ["pages 3 to 5", "3-5"],
  ])("%s reads as %s", (text, normalized) => {
    const r = parsePages(text, 18);
    expect(r.ok && r.normalized).toBe(normalized);
  });

  it("refuses with the reason and the repair, never a guess", () => {
    expect(parsePages("", 18)).toMatchObject({ ok: false, why: "empty" });
    expect(parsePages("third", 18)).toMatchObject({ ok: false, why: "syntax", didYouMean: null });
    expect(parsePages("5-3", 18)).toMatchObject({ ok: false, why: "reversed", didYouMean: "3-5" });
    expect(parsePages("17-20", 18)).toMatchObject({
      ok: false,
      why: "beyond_document",
      didYouMean: "17-18",
    });
    expect(parsePages("0", 18)).toMatchObject({ ok: false, why: "syntax" });
  });
});

describe("the [domain.pdf] table", () => {
  it("takes pdf-fb's value for every missing key", () => {
    expect(z.parse(PdfArmTableSchema, {})).toEqual({
      view: "fb",
      images: "on_request",
      targets: "anchor",
      finishWithWrites: false,
      batchSentence: false,
    });
  });

  it("refuses an unknown key and a table that differs from pdf-fb in two things", () => {
    expect(z.safeParse(PdfArmTableSchema, { classes: "off" }).success).toBe(false);
    expect(z.safeParse(PdfArmTableSchema, { view: "plain", batchSentence: true }).success).toBe(
      false,
    );
    expect(z.safeParse(PdfArmTableSchema, { view: "plain" }).success).toBe(true);
  });
});

describe("derivePdfIdempotencyKey", () => {
  const fill = (expect: string | null, note?: string): PdfBatch => ({
    base: 0 as DraftRev,
    ops: [{ op: "fill", field: A, value: { t: "text", text: "1450" }, expect }],
    ...(note === undefined ? {} : { note }),
  });
  it("is the same for the same ops whatever the note, and differs when an op does", () => {
    const p = "proposal-1" as ProposalId;
    expect(derivePdfIdempotencyKey(p, fill(null, "x"))).toBe(
      derivePdfIdempotencyKey(p, fill(null)),
    );
    expect(derivePdfIdempotencyKey(p, fill("$600.00"))).not.toBe(
      derivePdfIdempotencyKey(p, fill(null)),
    );
  });
});

describe("retryFor on a PDF refusal", () => {
  const sent = { base: 1, fields: [{ field: B, expect: "$1,240.00", value: "1450" }] };
  const retry = (reason: RefusalReason, input: Readonly<Record<string, unknown>> = sent) =>
    retryFor(reason, "pdf.fill", input);

  it("field_value_mismatch with exactly one holder is the same call at that field", () => {
    const reason = (holders: number): RefusalReason => ({
      code: "field_value_mismatch",
      target: B,
      label: "7b. Benefits",
      expect: "$1,240.00",
      now: "$600.00",
      holders: Array.from({ length: holders }, () => ({ anchor: A, label: "7a. Wages" })),
    });
    expect(retry(reason(1))).toEqual({
      tool: "pdf.fill",
      input: { base: 1, fields: [{ field: A, expect: "$1,240.00", value: "1450" }] },
    });
    expect(retry(reason(0))).toBeNull();
    expect(retry(reason(2))).toBeNull();
  });

  it("field_not_found with one candidate one edit away is the same call on it", () => {
    const reason: RefusalReason = {
      code: "field_not_found",
      given: "b7b2nr",
      closest: [{ anchor: B, label: "7b. Benefits", name: "form1[0].P1[0].Benefits[0]" }],
    };
    const input = { base: 1, fields: [{ field: "b7b2nr", value: "600" }] };
    expect(retry(reason, input)?.input).toEqual({ base: 1, fields: [{ field: B, value: "600" }] });
    expect(
      retry({ ...reason, given: "zzzzzz" }, { ...input, fields: [{ field: "zzzzzz" }] }),
    ).toBeNull();
  });

  it("value_not_a_choice takes the one choice the sent text folds near, and no other", () => {
    const reason = (sent: string): RefusalReason => ({
      code: "value_not_a_choice",
      field: A,
      label: "8. Reason for waiver",
      sent,
      choices: [
        { export: "LI", shown: "Low income" },
        { export: "SR", shown: "Senior" },
      ],
    });
    const input = (value: string) => ({ base: 1, fields: [{ field: A, value }] });
    expect(retry(reason("Low incme"), input("Low incme"))?.input).toEqual(input("Low income"));
    expect(retry(reason("Retired"), input("Retired"))).toBeNull();
  });

  it("value_format with one reading is that reading; with two it is a choice and no call", () => {
    const reading = {
      tool: "pdf.fill" as const,
      input: { base: 1, fields: [{ field: A, value: "x" }] },
    };
    const reason = (n: number): RefusalReason => ({
      code: "value_format",
      field: A,
      label: null,
      format: "dd-mmm-yyyy",
      sent: "03/04/2027",
      readings: Array.from({ length: n }, () => reading),
      example: "01-Dec-2026",
    });
    expect(retry(reason(1))).toEqual(reading);
    expect(retry(reason(2))).toBeNull();
  });

  it("stale_target on a fill whose expect still matches is the same call on the current draft", () => {
    const reason = (textNow: string): RefusalReason => ({
      code: "stale_target",
      anchor: B,
      base: 0 as DraftRev,
      current: 2 as DraftRev,
      textNow,
      by: { kind: "your_op", op: 3 as OpId },
    });
    expect(retry(reason("$1,240.00"))?.input).toEqual({ ...sent, base: 2 });
    expect(retry(reason("$600.00"))).toBeNull();
  });

  it("a page_shifted, a quote_ambiguous and a signature_forbids carry no call", () => {
    const reasons: RefusalReason[] = [
      { code: "page_shifted", page: 3, base: 0 as DraftRev, current: 1 as DraftRev, readings: [] },
      { code: "quote_ambiguous", quote: "fee", matches: [] },
      {
        code: "signature_forbids",
        family: "fill",
        by: "38" as SigKey,
        kind: "certification",
        signer: null,
        rule: "docmdp_1",
        allows: [],
      },
    ];
    for (const r of reasons) expect(retry(r)).toBeNull();
  });
});

describe("a claim of a value a PDF field does not hold", () => {
  it("is told the value the field holds, never to copy a block's words", () => {
    const f: FinishResult = {
      accepted: false,
      mismatches: [{ kind: "claimed_text_not_in_block", anchor: A, now: "$1,450.00" }],
      held: [{ anchor: A, text: "$1,240.00", field: true }],
      failing: [],
      attemptsLeft: 1,
    };
    const text = renderFinishResult(f, 100_000, callRenderer("mcp", []), { pdf: true });
    expect(text.split("\n").filter((l) => l.includes("claims.mismatch"))).toEqual([
      `1. claims.mismatch · {${A}} holds "$1,240.00", not "$1,450.00"`,
    ]);
  });
});
