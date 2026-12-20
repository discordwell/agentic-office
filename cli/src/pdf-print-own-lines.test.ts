// A printed note in the margin beside the first line of a clause that wraps runs down beside the clause's own second
// line: that line is its row too, so the receipt raises no ⚑ for it; a note that reaches the next clause gets one.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** Two numbered clauses, the second wrapping to a line of its own, and a heading below them. */
const DEED = letterPage([
  "0 g BT /F1 10 Tf 64 700 Td ((1)) Tj ET",
  "0 g BT /F1 10 Tf 100 700 Td (the drover of the upper farm on the hill road, who walks the whole flock down to the autumn fair; and) Tj ET",
  "0 g BT /F1 10 Tf 64 680 Td ((2)) Tj ET",
  "0 g BT /F1 10 Tf 100 680 Td (the keeper of the lower farm by the ford, who holds all of the grazing rights on the far side of the) Tj ET",
  "0 g BT /F1 10 Tf 100 668 Td (river from spring to the first frost.) Tj ET",
  "0 g BT /F1 11 Tf 64 652 Td (The terms) Tj ET",
]);

const said = async (note: string): Promise<string> => {
  const file = written("Drover.pdf", DEED);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [`printed in red on page 1 "the keeper of the lower farm": ${note}`]);
  const r = await runAo(["save", file], {});
  return r.text.split("\n").find((l) => l.startsWith("notes.md")) ?? r.text;
};

it("raises no ⚑ for a note that runs down beside its own clause's next line only", async () => {
  const line = await said("Strike out clause (2).");
  expect(line).not.toContain("⚑");
});

it("raises the ⚑ for a note that reaches past its clause", async () => {
  const line = await said(
    "Strike out clause (2) in full and initial it.",
  );
  expect(line).toContain("⚑ it runs past its row");
});
