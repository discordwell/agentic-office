// How a deck's fault is said when it is handed over (deck/left-faults.ts): the piece by its slide, name and own words,
// what a viewer sees, and the coordinates to write in place of the ones its line has. A picture's description is none
// of its words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";

afterEach(removeCopies);

/** What a close names on a new deck's slide 2: `pieces` under a title, then `later` in front of them, by a second save. */
async function handed(pieces: readonly string[], later = ""): Promise<string[]> {
  const file = written("Backers.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(dirname(file), "crest.png"), bandPng(300, 300, 0, 300));
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const only = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/02.md"),
    [`# slide · layout "${only}"`, "title: Backers of the spring count", ...pieces, ""].join("\n"),
  );
  await ao("save", file);
  if (later !== "") {
    edit(file, 2, /^notes /u, (l) => `${later}\n${l}`);
    await ao("save", file);
  }
  const said = (await ao("close", file)).text.split("\n");
  return said.filter((l) => l.startsWith("- ")).map((l) => l.replace(/02-[a-z0-9]+\.md/u, "02.md"));
}

it("names a picture over a title by the picture's name, with the place to write for it", async () => {
  expect(await handed(["picture · x 1.00 y 0.90 w 2.00 h 2.00: crest.png", "  alt: Harl Trust crest"])).toEqual([
    '- slide 2, picture "Picture 3": it hides words of the title "Backers of the spring count", 2.00 × 0.11 in of it. In slides/02.md line 5 write `y 1.01` for `y 0.90`.',
  ]);
});

it("leaves words laid on a picture to the receipt, which are a caption more often than a fault", async () => {
  const caption = await handed(
    ["picture · x 1.00 y 2.50 w 4.00 h 3.00: crest.png", "  alt: Harl Trust crest"],
    "text box · x 1.20 y 4.90 w 2.00 h 0.40: Harl Trust",
  );
  expect(caption).toEqual([]);
});

it("says where words run over what the layout draws, and the place that clears it", async () => {
  expect(await handed(["text box · x 1.00 y 0.05 w 2.00 h 0.30: Harl Trust"])).toEqual([
    '- slide 2, text box "Harl Trust": its words run over the layout\'s shape, at x 1.10 y 0.27. In slides/02.md line 5 write `x 1.10` for `x 1.00`.',
  ]);
});
