// What a reply tells of a total that its rows no longer make: one that gives both figures and says that the total stands
// tells the line of ao check already.
import { expect, it } from "vitest";
import { isTold } from "@agentic-office/service/ao/check";

const total = { key: "untrue sum t1 r5 £640", apart: ["£640", "£665"] as const };

it.each([
  "**Total:** with the Gig at £185 the rows add up to £665. The table's total and clause 9 both still say £640; both would need changing.",
  "The rows come to £665 now. I left the total of £640 as it was, since nobody asked for it to be changed.",
])("takes a reply that gives both figures for told: %s", (reply) => {
  expect(isTold(total, reply)).toBe(true);
});

it.each([
  "The Gig is at £185 now, and the total still says £640.",
  "The Gig is at £185 now, and the total went from £640 to £665.",
  "The total still said £640, so I changed it to £665.",
  "The Gig stays at £665.\nThe total of £640 is unchanged.",
])("does not take one for told that leaves a figure out or says that it was changed: %s", (reply) => {
  expect(isTold(total, reply)).toBe(false);
});

it("takes a reply for told that says a table still shares out the old figure", () => {
  const shares = { key: "untrue shared out t1 r2 2", apart: ["£1.2m", "£1.25m"] as const };
  expect(isTold(shares, "**What it goes to.** Page 3 still adds up to £1.2m. The grant is £1.25m now, so £50,000 has no use yet.")).toBe(true);
  expect(isTold(shares, "The grant is £1.25m on pages 1 and 2 now.")).toBe(false);
});
