// A drawn rule far narrower than a line of text, as the bar a mail program prints beside a quoted line, is no box to
// write an answer in: fields.md lists no place for it.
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
