// A section moved whole by renaming its slides' files to sort between two other sections, as the guide says a slide
// is moved, moves there: its slides in their order, still its own section, and every other section as it was. The save
// after it has nothing to write.
import { readdirSync, readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("moves a section whose slides' files are renamed together to sort between two other sections", async () => {
  const file = written("Sedgemoor.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const dir = join(`${file}.ao`, "slides");
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  for (const f of readdirSync(dir)) rmSync(join(dir, f));
  const slides = [
    ["fens", "fens one", "reed beds"],
    ["fens", "fens two", "open water"],
    ["heath", "heath one", "gorse"],
    ["heath", "heath two", "heather"],
    ["carr", "carr one", "willow"],
    ["carr", "carr two", "sallow"],
  ];
  slides.forEach(([section, title, point], i) =>
    writeFileSync(
      join(dir, `0${i + 1}.md`),
      [`# slide · layout "${layout}" · section "${section ?? ""}"`, `title: ${title ?? ""}`, "content:", `  • ${point ?? ""}`, ""].join("\n"),
    ),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const order = (): string =>
    (/The slides in order[^\n]*\n([\s\S]*)$/u.exec(readFileSync(join(`${file}.ao`, "deck.md"), "utf8"))?.[1] ?? "")
      .split("\n")
      .flatMap((l) => {
        const section = /^## section "([^"]+)"/u.exec(l)?.[1];
        const title = / · ([a-z]+ (?:one|two))\b/u.exec(l)?.[1];
        return section !== undefined ? [`[${section}]`] : title !== undefined ? [title] : [];
      })
      .join(", ");
  expect(order()).toBe("[fens], fens one, fens two, [heath], heath one, heath two, [carr], carr one, carr two");
  // The last section's two files renamed to sort after slide 2, before the second section.
  for (const [from, to] of [["05-", "02a-"], ["06-", "02b-"]] as const) {
    const f = readdirSync(dir).find((x) => x.startsWith(from)) ?? "";
    renameSync(join(dir, f), join(dir, `${to}${f.slice(from.length)}`));
  }
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/Not written/u);
  expect(s.text).toMatch(/^- slides\/02b-\S+ line 1: slide \{[a-z0-9]+\} moved after \{[a-z0-9]+\}$/mu);
  expect(order()).toBe("[fens], fens one, fens two, [carr], carr one, carr two, [heath], heath one, heath two");
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
