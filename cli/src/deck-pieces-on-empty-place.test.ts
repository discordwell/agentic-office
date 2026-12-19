// A block of pieces written on a slide whose content placeholder is empty takes that placeholder's place: the empty
// placeholder held nothing, so the receipt does not name it among what the save took out of the file for the reply
// to answer.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("does not name an empty content placeholder whose place a new block of pieces takes as taken out", async () => {
  const file = written("Ketch.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const content = /^- "([^"]+)": title, content · [^·]* · one idea/mu.exec(theme)?.[1] ?? "";
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), [`# slide · layout "${content}"`, "title: nest tally", ""].join("\n"));
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const block = ["pieces · row", "  - stat: 41", "    heading: nests", "  - stat: 12", "    heading: chicks"];
  writeFileSync(path, readFileSync(path, "utf8").replace(/^notes \{/mu, `${block.join("\n")}\nnotes {`));
  const saved = await ao("save", file);
  const after = readFileSync(slidePath(file, 2), "utf8");
  expect({
    exit: saved.exit,
    composed: /: 2 pieces composed on the slide$/mu.test(saved.text),
    named: saved.text.split("\n").filter((l) => /placeholder$/u.test(l) || l.startsWith("Words and places")),
    content: / content · /u.test(after),
  }).toEqual({ exit: 0, composed: true, named: [], content: false });
});
