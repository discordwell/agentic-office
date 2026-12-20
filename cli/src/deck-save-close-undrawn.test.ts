// A save that closes the folder draws no slide, as its pages go with the folder, and says so with the command that
// draws them; a save that writes nothing and closes says nothing of drawings.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const UNDRAWN = "The slides this save changed are not drawn, as it closes the folder: ao look";

it("says a closing save's slides are not drawn and how to draw them", async () => {
  const file = written("Grebe counts.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "Title Only"\ntitle: Grebe counts\n`);
  const closed = await ao("save", file, "--close");
  expect(closed.exit).toBe(0);
  expect(closed.text).toContain(`${UNDRAWN} "${file}" draws them.`);
  await ao("open", file);
  const idle = await ao("save", file, "--close");
  expect(idle.text).not.toContain(UNDRAWN);
});
