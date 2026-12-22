// A slide whose layout has a title placeholder that the slide does not hold has no title in the outline, in a list of
// the slides or for a screen reader: its file says so in one ⚑ line under its head line, with what to write. A slide
// that holds its title, even an empty one, and a slide of a layout with no title (Blank) carry no such line. The line
// is read as nothing by a save.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const FLAG = /^ {2}⚑ this slide has no title, .*write `title: words`$/u;
const SLIDES: Readonly<Record<string, string>> = {
  "01a.md": '# slide · layout "Title and Content"\ntitle: Ferry fares\ncontent:\n  • Adults\n',
  "01b.md": '# slide · layout "Title and Content"\ntitle: Fuel costs\ncontent:\n  • Diesel\n',
  "01c.md": '# slide · layout "Blank"\ntext box · x 1.00 y 1.00 w 6.00 h 1.00: Quay map\n',
};

/** Each slide's ⚑ no-title lines, and the line after its head. */
function flagsOf(file: string, count: number): { flags: number; second: boolean }[] {
  return Array.from({ length: count }, (_, i) => {
    const lines = readFileSync(slidePath(file, i + 1), "utf8").split("\n");
    return { flags: lines.filter((l) => FLAG.test(l)).length, second: FLAG.test(lines[1] ?? "") };
  });
}

describe("a slide with no title", () => {
  it("is named under its head line only where its layout has a title that the slide does not hold", async () => {
    const file = written("Quay.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    for (const [name, text] of Object.entries(SLIDES))
      writeFileSync(join(`${file}.ao`, "slides", name), text);
    if ((await ao("save", file)).exit !== 0) throw new Error("the slides were not added");
    const before = flagsOf(file, 4);
    // The third slide's title deleted, its line and its words under it: the slide no longer holds its layout's title.
    const path = slidePath(file, 3);
    const lines = readFileSync(path, "utf8").split("\n");
    const at = lines.findIndex((l) => /^\{[a-z0-9]+\} title · /u.test(l));
    const end = lines.findIndex((l, i) => i > at && !l.startsWith(" "));
    writeFileSync(path, [...lines.slice(0, at), ...lines.slice(end)].join("\n"));
    const cut = await ao("save", file);
    const after = flagsOf(file, 4);
    const listed = readFileSync(join(`${file}.ao`, "deck.md"), "utf8");
    edit(file, 3, /^ {2}\{[a-z0-9]+\} • Diesel$/u, (l) => l.replace("Diesel", "Diesel and oil"));
    const edited = await ao("save", file);
    const again = await ao("save", file);
    expect({
      before,
      cut: cut.exit,
      said: /line 2: ⚑ this slide has no title, /u.test(cut.text),
      after,
      counted: /^slides\/03-[a-z0-9]+\.md · Title and Content · \(no title\) · \d+ ⚑$/mu.test(listed),
      edited: [edited.exit, /1 change written/u.test(edited.text)],
      again: /^Nothing to save/u.test(again.text),
    }).toEqual({
      before: [0, 0, 0, 0].map(() => ({ flags: 0, second: false })),
      cut: 0,
      said: true,
      after: [
        { flags: 0, second: false },
        { flags: 0, second: false },
        { flags: 1, second: true },
        { flags: 0, second: false },
      ],
      counted: true,
      edited: [0, true],
      again: true,
    });
  });
});
