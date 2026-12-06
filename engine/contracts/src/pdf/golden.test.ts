// The anchors are the goldens' own, read from the form's fb read in the testing package's fixtures.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { callRenderer } from "@agentic-office/tools";
import type { AnchorId, CallId, DraftRev, SigKey } from "@agentic-office/types";
import type { TurnLedger } from "../ledger.ts";
import type { Refused } from "../receipt.ts";
import type { RefusalReason } from "../refusal.ts";
import { renderRefusal } from "../results/write.ts";
import { retryFor } from "../results/retry.ts";
import { pdfSurfaceFor } from "./arms.ts";

const FIXTURES = join(import.meta.dirname, "../../../testing/src/fixtures");
const golden = (path: string): string => readFileSync(join(FIXTURES, path), "utf8");
/** The anchor the form's fb read prints on the field whose label is `label`. */
const fieldAnchor = (label: string): AnchorId => {
  const line = golden("stormwater-waiver/read-fb.txt")
    .split("\n")
    .find((l) => l.includes(`} "${label}" · `));
  const a = /\{([0-9a-z]{6})\}/u.exec(line ?? "")?.[1];
  if (a === undefined) throw new Error(`no field "${label}" in read-fb.txt`);
  return a as AnchorId;
};
const MCP = callRenderer(
  "mcp",
  pdfSurfaceFor(
    "pdf",
    { view: "fb", images: "on_request" },
    { targets: "anchor", finishWithWrites: false, batchSentence: false },
  ).manifests,
);
const ledger = (
  landed: number,
  call: string,
  anchor: AnchorId,
  reason: RefusalReason,
): TurnLedger => ({
  draft: 0 as DraftRev,
  landed,
  reverted: 0,
  displaced: [],
  openRefusals: [{ call: call as CallId, tool: "pdf.fill", code: reason.code, anchor, asked: "" }],
  unknownCalls: [],
});
function rendered(
  reason: RefusalReason,
  draft: number,
  turn: TurnLedger,
  sent: Readonly<Record<string, unknown>>,
): string {
  const call = retryFor(reason, "pdf.fill", sent);
  const base = {
    outcome: "refused",
    written: false,
    call: "x" as CallId,
    draft: draft as DraftRev,
    reason,
    changedSinceBase: [],
    turn,
  } as const;
  const refused: Refused =
    call === null
      ? { ...base, next: "ask_user", sendInstead: null }
      : { ...base, next: "send_corrected_call", sendInstead: call };
  return `${renderRefusal(refused, "pdf.fill", 16_000, MCP)}\n`;
}

describe("the PDF refusal goldens, through the one refusal renderer", () => {
  it("the mismatch: the corrected call at the one field that holds expect", () => {
    const benefits = fieldAnchor("7b. Benefits");
    const reason: RefusalReason = {
      code: "field_value_mismatch",
      target: benefits,
      label: "7b. Benefits",
      expect: "$1,240.00",
      now: "$600.00",
      holders: [{ anchor: fieldAnchor("7a. Wages"), label: "7a. Wages" }],
    };
    const sent = { base: 1, fields: [{ field: benefits, expect: "$1,240.00", value: "1450" }] };
    expect(rendered(reason, 1, ledger(10, "3", benefits, reason), sent)).toBe(
      golden("stormwater-waiver/mismatch.txt"),
    );
  });

  it("a fill of the notice the records office certified at DocMDP 1", () => {
    const text = golden("certified-notice/ask-8.txt");
    const recipient = /pdf\.fill on \{([0-9a-z]{6})\}/u.exec(text)?.[1] as AnchorId;
    const reason: RefusalReason = {
      code: "signature_forbids",
      family: "fill",
      by: "38" as SigKey,
      kind: "certification",
      signer: "Marlow County Records Office (test)",
      rule: "docmdp_1",
      allows: [],
    };
    const sent = { base: 0, fields: [{ field: recipient, value: "Dana Whitfield" }] };
    expect(rendered(reason, 0, ledger(0, "2", recipient, reason), sent)).toBe(text);
  });

  it("the font refusal: a name Helv cannot draw", () => {
    const owner = fieldAnchor("1. Property owner name");
    const reason: RefusalReason = {
      code: "font_lacks_characters",
      target: owner,
      label: "1. Property owner name",
      font: "Helv",
      chars: ["ễ", "ị"],
      sent: "Nguyễn Thị Hà",
    };
    const sent = { base: 0, fields: [{ field: owner, value: "Nguyễn Thị Hà" }] };
    expect(rendered(reason, 0, ledger(0, "2", owner, reason), sent)).toBe(
      golden("stormwater-waiver/font.txt"),
    );
  });
});
