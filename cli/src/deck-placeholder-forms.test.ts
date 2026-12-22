// A table, chart or pieces written under an empty content placeholder's name on a slide that stands (`content: table`
// over its rows) is built in that placeholder, as on a new slide, and the receipt names it; never the form's name
// written as a bullet with the lines under it gone. With the placeholder's line deleted in the same save, the line is
// refused and the placeholder's line comes back, and the next save builds it. A form not built is refused and kept.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const FORMS = {
  table: ["content: table", "  | Scow | Hauls |", "  | Pinnace | 41 |", "  | Coble | 30 |"],
  chart: [
    "content: chart column",
    "  title: Hauls by scow",
    "  categories: Pinnace · Coble",
    '  series "Hauls": 41 · 30',
  ],
  pieces: [
    "content: pieces · row",
    "  - heading: Pinnace",
    "    text: 41 hauls",
    "  - heading: Coble",
    "    text: 30 hauls",
  ],
} as const;

/** What the slide's file shows of each form once built in its content placeholder. */
const BUILT = {
  table: /^\{[a-z0-9]+\} content · table 3 × 2 · /mu,
  chart: /^\{[a-z0-9]+\} content · chart, clustered column, "Hauls by scow", 1 series × 2 categories/mu,
  pieces: /^\{[a-z0-9]+\} group "Pieces" · [^\n]*\n(?: {2}[^\n]*\n)* {4}\{[a-z0-9]+\} \*\*Pinnace\*\*$/mu,
} as const;

/** A new deck whose slide 2, on the layout of a title and a content, holds its title and its empty content. */
async function deck(): Promise<string> {
  const file = written("Scow hauls.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "${layout}"\ntitle: Scow hauls\n`);
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Slide 2's file with `more` written before its slide number's line; `drop`: its content placeholder's lines gone. */
function write(file: string, more: readonly string[], drop: boolean): void {
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  const left = drop ? text.replace(/^\{[a-z0-9]+\} content · [^\n]*\n(?: {2}[^\n]*\n)*/mu, "") : text;
  writeFileSync(path, left.replace(/^(?=\{[a-z0-9]+\} slide number · )/mu, `${more.join("\n")}\n`));
}

const FORM_NAMES = ["table", "chart", "pieces"] as const;

it.each(FORM_NAMES)("builds `content: %s` in the slide's empty content placeholder and names it", async (form) => {
  const file = await deck();
  const anchor = /^\{([a-z0-9]+)\} content · /mu.exec(readFileSync(slidePath(file, 2), "utf8"))?.[1] ?? "";
  write(file, FORMS[form], false);
  const saved = await ao("save", file);
  const text = readFileSync(slidePath(file, 2), "utf8");
  expect(text).not.toMatch(/• (?:table|chart column|pieces · row)$/mu);
  expect(text).toMatch(BUILT[form]);
  expect(saved.text).toContain(`in the content placeholder {${anchor}}`);
  expect(saved.exit).toBe(0);
});

it.each(FORM_NAMES)("builds `content: %s` on the save after one that deleted the placeholder's line", async (form) => {
  const file = await deck();
  write(file, FORMS[form], true);
  const refused = await ao("save", file);
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain(FORMS[form].join("\n"));
  const again = await ao("save", file);
  const text = readFileSync(slidePath(file, 2), "utf8");
  expect(text).not.toMatch(/• (?:table|chart column|pieces · row)$/mu);
  expect(text).toMatch(BUILT[form]);
  expect(again.exit).toBe(0);
  expect(refused.text).toMatch(/not written: this line builds its \w+ in the slide's empty content placeholder/u);
});

it.each(FORM_NAMES)("builds `content: %s` typed over the placeholder's own line there, beside a new text box", async (form) => {
  const file = await deck();
  const anchor = /^\{([a-z0-9]+)\} content · /mu.exec(readFileSync(slidePath(file, 2), "utf8"))?.[1] ?? "";
  write(file, [...FORMS[form], "text box · x 0.60 y 6.20 w 6.00 h 0.50: Weighed at the slip"], true);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(s.text).toContain(`in the content placeholder {${anchor}}`);
  expect(s.text).not.toMatch(/ot written|deleted/u);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(BUILT[form]);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("refuses a chart with no series there, keeps its lines, and writes no words of them on the next save", async () => {
  const file = await deck();
  const lines = ["content: chart column", "  title: Hauls by scow", "  categories: Pinnace · Coble"];
  write(file, lines, false);
  const saves = [await ao("save", file)];
  saves.push(await ao("save", file));
  for (const s of saves)
    expect(s.text).toContain('a new chart needs a `categories:` line and at least one `series "Name":` line');
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain(lines.join("\n"));
  expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(/• chart column$/mu);
});

it("refuses rows under a content line's words, naming the table line, and keeps them", async () => {
  const file = await deck();
  const lines = ["content: Scow hauls this week", "  | Scow | Hauls |", "  | Pinnace | 41 |"];
  write(file, lines, false);
  const s = await ao("save", file);
  expect(s.text).toContain("write `content: table` over the rows");
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain(lines.join("\n"));
  expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(/• Scow hauls this week$/mu);
});
