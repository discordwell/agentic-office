// A figure a save writes finer than the one it replaced is named in the receipt with what to do about it: check it
// against what was asked. The person may have given that figure, so the receipt never says to round it.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The receipt's block on finer figures: its heading and the lines under it. */
const finerBlock = (receipt: string): string[] => {
  const lines = receipt.split("\n");
  const at = lines.findIndex((l) => l.startsWith("Figures this save wrote finer"));
  if (at < 0) return [];
  const end = lines.findIndex((l, i) => i > at && !l.startsWith("- "));
  return lines.slice(at, end < 0 ? undefined : end);
};

it("names a figure written finer than its neighbours, to check against the request and not to round", async () => {
  const file = written("Pier budget.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      '# slide · layout "Title and Content"',
      "title: Pier repairs",
      "content:",
      "  Decking costs £2.5m this year",
      "  Railings cost £1.2m",
      "",
    ].join("\n"),
  );
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  edit(file, 2, /• Decking costs £2\.5m this year$/u, (l) => l.replace("£2.5m", "£2.55m"));
  const saved = await ao("save", file);
  const [heading = "", ...items] = finerBlock(saved.text);
  expect({
    exit: saved.exit,
    named: items.some((l) => l.includes('"£2.55m" replaces "£2.5m"')),
    finer: /finer than/u.test(heading),
    check: /check/u.test(heading) && /request/u.test(heading),
    round: /\bround/iu.test([heading, ...items].join("\n")),
  }).toEqual({ exit: 0, named: true, finer: true, check: true, round: false });
});
