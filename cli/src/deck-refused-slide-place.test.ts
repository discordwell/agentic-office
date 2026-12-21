// A new slide's file whose head line a save refuses stays in the folder, and the same save may number the other slide
// files again (a slide before it deleted). The refused file is then named again with them, so it still comes right
// after the slide it followed; once its head is fixed, the slide is added there, and the receipt says after which.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const slideFiles = (file: string): string[] => readdirSync(join(`${file}.ao`, "slides")).sort();

/** deck.md's slide list: each slide's file and title, in the deck's order. */
const listed = (file: string): [string, string][] =>
  [
    ...readFileSync(join(`${file}.ao`, "deck.md"), "utf8").matchAll(
      /^slides\/(\S+) · [^·]+ · (.+?)(?: · \d+ ⚑)?$/gmu,
    ),
  ].map((m) => [m[1] ?? "", m[2] ?? ""]);

it("keeps a refused new slide's file after the slide it followed when the files are numbered again", async () => {
  const file = written("Rungs and treads.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  ["Footings", "Treads", "Braces", "Hinges"].forEach((t, i) =>
    writeFileSync(
      join(`${file}.ao`, `slides/01${"abcd"[i]}.md`),
      `# slide · layout "${layout}"\ntitle: ${t}\ncontent:\n  Each of the ${t.toLowerCase()} is checked\n`,
    ),
  );
  expect((await ao("save", file)).exit).toBe(0);
  // A new slide meant to follow the treads, its head naming a layout the deck does not have; and the footings deleted.
  const treads = slidePath(file, 3).split("/").at(-1) ?? "";
  const mine = `${treads.slice(0, 2)}b-rungs.md`;
  writeFileSync(
    join(`${file}.ao`, "slides", mine),
    `# slide 3 · layout "Rungs and rails"\ntitle: Rungs\ncontent:\n  Rungs are set a foot apart\n`,
  );
  rmSync(slidePath(file, 2));
  const refused = await ao("save", file);
  expect(refused.text).toMatch(/line 1: not written: no layout is named "Rungs and rails"/u);
  const names = slideFiles(file);
  const at = names.findIndex((n) =>
    readFileSync(join(`${file}.ao`, "slides", n), "utf8").includes("Rungs are set"),
  );
  const before = listed(file).find(([n]) => n === names[at - 1])?.[1];
  expect({ before, named: refused.text.includes(`slides/${names[at]} line 1`) }).toEqual({
    before: "Treads",
    named: true,
  });
  const path = join(`${file}.ao`, "slides", names[at] ?? "");
  writeFileSync(path, readFileSync(path, "utf8").replace('"Rungs and rails"', `"${layout}"`));
  const added = await ao("save", file);
  expect(listed(file).map(([, t]) => t).slice(1)).toEqual(["Treads", "Rungs", "Braces", "Hinges"]);
  expect(added.text).toMatch(/slide added from layout "[^"]+": "Rungs", after \{[a-z0-9]{6}\} "Treads"/u);
});
