// ao close on a file with no folder removes the drawings a look left beside it, for every kind of file, and says so;
// with none there is nothing to close.
import { existsSync, mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("removes the drawings a look left beside a file with no folder", async () => {
  const told = [];
  for (const kind of ["pptx", "docx", "xlsx", "pdf"]) {
    const file = written(`Coot tallies.${kind}`, new Uint8Array());
    const pages = `${file}.pages`;
    mkdirSync(pages);
    writeFileSync(join(pages, "page-01.png"), "");
    const first = await runAo(["close", file], { PATH: "" });
    const again = await runAo(["close", file], { PATH: "" });
    told.push({ first: first.text, again: again.text, left: existsSync(pages) });
  }
  expect(told).toEqual(
    ["pptx", "docx", "xlsx", "pdf"].map((kind) => ({
      first: expect.stringMatching(
        new RegExp(`^Closed: .*Coot tallies\\.${kind}\\.pages/ is removed\\.$`, "u"),
      ),
      again: `Nothing to close: Coot tallies.${kind} has no folder.`,
      left: false,
    })),
  );
});
