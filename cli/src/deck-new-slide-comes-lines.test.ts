// A new slide's footer and slide number lines that ask what the slide gets with its layout are no fault: the save
// makes the slide, its own lines take theirs, and the receipt says so in the add's line. A footer line that asks other
// words than deck.md's `footer:` is refused, naming where those words are set; it stays in the folder, so ao close
// names the file and the next save says the same.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const FOOTER = "Heronry tally · dusk";
const BOX = "text box · x 0.92 y 2.10 w 11.50 h 2.00 · text 24 pt";

/** A starter deck whose deck.md sets the footer, with a slide that shows it. */
async function deck(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const md = join(`${file}.ao`, "deck.md");
  writeFileSync(md, readFileSync(md, "utf8").replace(/^footer: .*$/mu, `footer: ${FOOTER}`));
  writeFileSync(
    join(`${file}.ao`, "slides", "02-egrets.md"),
    `# slide · layout "Title Only"\ntitle: Roosting egrets\n${BOX}: Egret colony grew again.\n`,
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

const notWritten = (text: string): string[] => text.split("\n").filter((l) => l.includes(": not written: "));

/** The not-written lines of a receipt, each without its file and line number. */
const whys = (text: string): string[] => notWritten(text).map((l) => l.replace(/^- \S+ line \d+: not written: /u, ""));

it("makes the slide with its own footer and slide number, which the lines asked for", async () => {
  const file = await deck("Heronry.pptx");
  writeFileSync(
    join(`${file}.ao`, "slides", "03-chicks.md"),
    [
      '# slide · layout "Title Only"',
      "title: Fledged chicks",
      `${BOX}: Most nests fledged two.`,
      `footer · x 0.60 y 6.88 w 8.00 h 0.35: ${FOOTER}`,
      "slide number · x 11.53 y 6.88 w 1.20 h 0.35: ⟦slide number⟧",
      "",
    ].join("\n"),
  );
  const saved = await ao("save", file);
  expect(notWritten(saved.text)).toEqual([]);
  expect(saved.text).toMatch(
    /^- slides\/03-chicks\.md line 1: slide added from layout "Title Only": "Fledged chicks"; its footer and slide number come with the layout, their lines now the slide's own$/mu,
  );
  const lines = readFileSync(slidePath(file, 3), "utf8").split("\n");
  expect(lines.filter((l) => / · /u.test(l) && /^(?:\{[a-z0-9]+\} )?(?:footer|slide number) · /u.test(l))).toEqual([
    expect.stringMatching(new RegExp(`^\\{[a-z0-9]+\\} footer · .*: ${FOOTER}$`, "u")),
    expect.stringMatching(/^\{[a-z0-9]+\} slide number · .*: ⟦slide number⟧$/u),
  ]);
  expect((await ao("close", file)).text).toMatch(/^Closed: /u);
});

it("refuses a new slide's footer line of other words the same way at the next save, and ao close names it", async () => {
  const file = await deck("Heronry two.pptx");
  writeFileSync(
    join(`${file}.ao`, "slides", "03-chicks.md"),
    [
      '# slide · layout "Title Only"',
      "title: Fledged chicks",
      `${BOX}: Most nests fledged two.`,
      "footer · x 0.60 y 6.88 w 8.00 h 0.35: Heronry tally · dawn",
      "",
    ].join("\n"),
  );
  const why = `the footer's words are deck.md's \`footer:\` line, now "${FOOTER}": change them there, and delete this line`;
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/: slide added from layout "Title Only": "Fledged chicks"$/mu);
  expect(notWritten(saved.text)).toEqual([`- slides/03-chicks.md line 4: not written: ${why}`]);
  const closed = await ao("close", file);
  expect(closed.text).toMatch(/^Not closed: .* holds edits no save took: slides\/03-[a-z0-9]+\.md\. /u);
  expect(whys((await ao("save", file)).text)).toEqual([why]);
});
