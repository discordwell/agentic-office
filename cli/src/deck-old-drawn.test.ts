// Words with a year that a deck's master draws on every slide, in a deck made in the look of another: still the other's
// at the close, they are named once, with their line of master.md; changed there, or a year the slides say, nothing is.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { freeFile, oldDeck } from "./testing/like-deck.ts";

afterAll(removeCopies);

const STAMP = "Season 2024";

/** A deck of one slide in the old deck's look, `then` done to its folder, saved: what its close hands over. */
async function closed(name: string, title: string, then: (folder: string) => void = () => {}): Promise<{ readonly exit: number; readonly text: string }> {
  const file = freeFile(`${name}.pptx`);
  expect(await ao("new", file, "--like", written(`${name} from.pptx`, oldDeck()))).toMatchObject({ exit: 0 });
  const layout = /^- "([^"]+)": title, content/mu.exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ?? "";
  writeFileSync(join(`${file}.ao`, "slides", "01.md"), `# slide · layout "${layout}"\ntitle: ${title}\ncontent:\n  • Lamps lit from the quay\n`);
  then(`${file}.ao`);
  const saved = await ao("save", file);
  expect(saved, saved.text).toMatchObject({ exit: 0 });
  return ao("close", file);
}

describe("words of the old deck its master draws on the slides of a new one", () => {
  it("are named once at the close, with their line", async () => {
    const { text } = await closed("Lamps", "Lamp keepers wanted");
    const md = /master\.md line (\d+)/u.exec(text)?.[1];
    expect(md).toBeDefined();
    expect(text).toContain(`the words "${STAMP}", which the master or the layouts draw on the slides: still of the deck this one was made from. Write this deck's own on master.md line ${md ?? ""}, or delete the line.`);
  });

  it("ask nothing once they are this deck's, or where its slides say that year", async () => {
    const changed = await closed("Quays", "Lamp keepers wanted", (folder) => {
      const md = join(folder, "master.md");
      writeFileSync(md, readFileSync(md, "utf8").replace(STAMP, "Season 2026"));
    });
    expect(changed).toMatchObject({ exit: 0 });
    expect(changed.text).not.toContain("still of the deck");
    const said = await closed("Buoys", "Lamp keepers wanted for 2024");
    expect(said.text).not.toContain("still of the deck");
  });
});
