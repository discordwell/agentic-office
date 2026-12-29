// The card's not-tracked list: in tracked mode a link or a content control the turn wrote has no revision form,
// so it is written directly, and the card lists it as not tracked and says so.
import { expect, it } from "vitest";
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

it("a link written in tracked mode is listed on the card as not tracked, and one written in direct mode is not", () => {
  const base = openTemplate({ styles: true });
  const card = (mode: "tracked" | "direct") => buildChangeCard(base, ok(applyIn(base, [link(base)], mode, OPEN_POLICY)).next, "template.docx", LEDGER, 0, mode);
  expect(card("tracked").notTracked).toEqual([{ anchor: anchorIn(base, "body", "Clinics shall report"), what: "link" }]);
  expect(renderCard(card("tracked"))).toContain("Not tracked: 1 link, written directly");
  expect(card("direct").notTracked).toEqual([]);
  expect(renderCard(card("direct"))).not.toContain("Not tracked");
});
