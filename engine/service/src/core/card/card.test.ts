// The card's not-tracked list: in tracked mode a link or a content control the turn wrote has no revision form,
// so it is written directly, and the card lists it as not tracked and says so.
import { describe, expect, it } from "vitest";
import type { ApplyOutcome, DocState } from "@agentic-office/contracts";
import { renderCard } from "@agentic-office/contracts/results";
import type { DocOp, DraftRev } from "@agentic-office/types";
import { anchorIn, applyIn, OPEN_POLICY } from "../comments/stories.fixture.ts";
import { openTemplate } from "../constructs/template.fixture.ts";
import { buildChangeCard } from "./index.ts";

function ok(out: ApplyOutcome): Extract<ApplyOutcome, { ok: true }> {
  if (!out.ok) throw new Error(`refused: ${JSON.stringify(out.reason)}`);
  return out;
}

const LEDGER = {
  draft: 1 as DraftRev,
  landed: 1,
  reverted: 0,
  displaced: [],
  openRefusals: [],
  unknownCalls: [],
};
const link = (s: DocState): DocOp => ({
  op: "set_link",
  anchor: anchorIn(s, "body", "Clinics shall report"),
  expect: "Class A",
  target: { url: "https://example.gov/a" },
});

describe("the card's not-tracked list", () => {
  const base = openTemplate({ styles: true });

  it("a link written in tracked mode is listed on the card as not tracked", () => {
    const out = ok(applyIn(base, [link(base)], "tracked", OPEN_POLICY));
    const card = buildChangeCard(base, out.next, "template.docx", LEDGER, 0, "tracked");
    expect(card.notTracked).toEqual([
      { anchor: anchorIn(base, "body", "Clinics shall report"), what: "link" },
    ]);
    expect(renderCard(card)).toContain("Not tracked: 1 link, written directly");
  });

  it("a link written in direct mode is not listed: nothing that turn is tracked", () => {
    const out = ok(applyIn(base, [link(base)], "direct", OPEN_POLICY));
    const card = buildChangeCard(base, out.next, "template.docx", LEDGER, 0, "direct");
    expect(card.notTracked).toEqual([]);
    expect(renderCard(card)).not.toContain("Not tracked");
  });
});
