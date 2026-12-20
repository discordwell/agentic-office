// A deck save that does not close says its folder stays beside the file until ao close, before the line on the faults
// left, so a run that ends on a save is told what it leaves; a save that closes does not.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("says the folder stays beside the file until ao close, unless the save closes it", async () => {
  const file = written("Coot nests.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const slide = (title: string): void =>
    writeFileSync(
      join(`${file}.ao`, "slides", "02.md"),
      `# slide · layout "Title Only"\ntitle: ${title}\n`,
    );
  slide("Coot nests");
  const kept = (await ao("save", file)).text.split("\n");
  await ao("close", file, "--discard");
  await ao("open", file);
  slide("Coot nests counted");
  const closed = (await ao("save", file, "--close")).text;
  const stays = "Coot nests.pptx.ao/ stays beside Coot nests.pptx until ao close.";
  expect({
    said: kept.at(-2),
    last: kept.at(-1),
    closed: closed.includes("until ao close"),
  }).toEqual({ said: stays, last: expect.stringMatching(/^No fault/u), closed: false });
});
