// A drawn rule far narrower than a line of text, as the bar a mail program prints beside a quoted line, is no box to
// write an answer in, however thick it is drawn, nor is a rule under a heading: fields.md lists no place for it.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

it("lists no place for an answer at a quote bar beside a quoted line", async () => {
  const file = written(
    "Oarshed.pdf",
    letterPage([
      "0 g BT /F1 11 Tf 72 700 Td (thanks, the oars arrive on the first of the month.) Tj ET",
      "0 g BT /F1 10 Tf 72 650 Td (on the second of the month, the bursar wrote:) Tj ET",
      "0.8 0.8 0.8 RG 1.5 w 75 620 m 75 638 l S",
      "0 g BT /F1 10 Tf 82 626 Td (can you book the boathouse for the races?) Tj ET",
    ]),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const fields = readFileSync(join(`${file}.ao`, "fields.md"), "utf8");
  expect(fields.split("\n").filter((l) => l.startsWith("{"))).toEqual([]);
});

it.each([3, 6, 12])("lists no place at a rule %d points thick under a heading", async (width) => {
  const file = written(
    "Oarshed.pdf",
    letterPage([
      "0 g BT /F1 14 Tf 72 700 Td (Bosun's store) Tj ET",
      `0 0 0 RG ${width} w 540 690 m 72 690 l S`,
      "0 g BT /F1 10 Tf 72 650 Td (Nine coils of rope and a spare anchor, counted on Monday.) Tj ET",
    ]),
  );
  const opened = await runAo(["open", file], {});
  expect(opened.exit).toBe(0);
  const fields = readFileSync(join(`${file}.ao`, "fields.md"), "utf8");
  expect(fields.split("\n").filter((l) => l.startsWith("{"))).toEqual([]);
});

it("lists the place of a box whose four sides are thick rules drawn one by one", async () => {
  const file = written(
    "Oarshed.pdf",
    letterPage([
      "0 g BT /F1 10 Tf 72 620 Td (Bosun's name) Tj ET",
      "0 0 0 RG 3 w 160 610 m 340 610 l S 340 610 m 340 640 l S 340 640 m 160 640 l S 160 640 m 160 610 l S",
    ]),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const fields = readFileSync(join(`${file}.ao`, "fields.md"), "utf8");
  expect(fields.split("\n").filter((l) => /^\{[^}]+\} Bosun's name \[printed box\]:/u.test(l))).toHaveLength(1);
});
