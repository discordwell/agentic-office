// ao check ends by its call's limit whatever the file: what it found by then is said, and which parts it did not come to.
import { afterEach, expect, it } from "vitest";
import { checkApart } from "./check/apart.ts";
import { limitOf } from "./limit.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const FOUND = { key: "gone", at: 'sheet "Kilns"', seen: "the chart is gone", fix: "", rank: 1 };
/** A program that writes these parts as a check does, and then never ends. */
const stuck = (...parts: readonly object[]): string[] => [
  process.execPath,
  "-e",
  `const fs = require("node:fs"); for (const p of ${JSON.stringify(parts)}) fs.writeSync(3, JSON.stringify(p) + "\\n"); for (;;);`,
  "--",
];

it("says what a check found by its limit and which parts it did not come to, and stops it", async () => {
  const file = written("Kilns.xlsx", new Uint8Array());
  const start = performance.now();
  const said = await checkApart(["check", file], { file, against: "/tmp/was/Kilns.xlsx" }, process.env, limitOf({ AO_LIMIT_S: "2" }), stuck({ part: 0, found: [FOUND] }, { part: 1, found: [] }, { part: 2, found: [] }));
  expect(performance.now() - start).toBeLessThan(2500);
  expect(said).toEqual({
    exit: 1,
    text: [
      "Kilns.xlsx against Kilns.xlsx, the worst first:",
      '- sheet "Kilns": the chart is gone.',
      "Some of this may be somebody else's change: leave that as it is.",
      "Not checked within ao's 2 s: the values its formulas hold; words and figures the change left as they were. Look at those yourself, or give the check longer: AO_LIMIT_S=10 before the command.",
    ].join("\n"),
  });
});

it("does not call a file right whose check found nothing by its limit", async () => {
  const file = written("Kilns.docx", new Uint8Array());
  const said = await checkApart(["check", file], { file, against: null }, process.env, limitOf({ AO_LIMIT_S: "1" }), stuck());
  expect(said.exit).toBe(1);
  expect(said.text.split("\n")[0]).toBe("Kilns.docx: nothing to mend found in what was checked.");
});
