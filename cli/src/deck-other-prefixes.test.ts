// A deck whose writer gave the namespaces prefixes of its own (ns0 and ns1, none for the root's, one declared on each
// element, or Office's own for other namespaces): every kind of edit saves on it as on the same deck under Office's
// prefixes, and leaves the same parts to a program that reads namespaces. A part that no longer reads, or an element
// that names nothing, would tell the two apart.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { deckOf } from "./testing/foot.ts";
import { framedSquarePng } from "./testing/png.ts";
import { partsOf, renamePrefixes, type Naming } from "./testing/prefixes.ts";

afterEach(removeCopies);

const SLIDES = [
  [
    '# slide · layout "Title and Content"',
    "title: Kiln loads",
    "content: table",
    "  | Kiln | Loads |",
    "  | North | 12 |",
    "  | South | 9 |",
    "notes:",
    "  Read the totals out",
  ],
  [
    '# slide · layout "Title and Content"',
    "title: Loads by week",
    "content: chart column",
    "  title: Loads",
    "  categories: May · June",
    '  series "North": 3 · 5',
    "  alt: Loads of the north kiln in May and June",
  ],
  [
    '# slide · layout "Title Only"',
    "title: From clay to shelf",
    "pieces · row · x 1.00 y 2.00 w 6.60 h 1.00",
    "  - heading: Dry",
    "  - heading: Fire",
    "text box · x 1.00 y 4.00 w 6.00 h 0.90",
    "  Shelves are wiped on Monday",
    "  Trays go back on Friday",
  ],
];

type Edit = (file: string) => void;
const page = (n: number, edit: (text: string) => string): Edit => (file) => {
  const path = slidePath(file, n);
  const text = readFileSync(path, "utf8");
  const to = edit(text);
  if (to === text) throw new Error(`nothing to edit on slide ${n}:\n${text}`);
  writeFileSync(path, to);
};
const beside = (name: string, edit: (text: string) => string): Edit => (file) => {
  const path = join(`${file}.ao`, name);
  const text = readFileSync(path, "utf8");
  const to = edit(text);
  if (to === text) throw new Error(`nothing to edit in ${name}:\n${text}`);
  writeFileSync(path, to);
};
const under = (...lines: string[]) => (text: string): string => `${text.trimEnd()}\n${lines.join("\n")}\n`;
const picture: Edit = (file) => {
  writeFileSync(join(dirname(file), "mark.png"), framedSquarePng(40, 4, 35));
};
const anchorOf = (text: string, line: RegExp): string => line.exec(text)?.[1] ?? "none";

const SAVES: Readonly<Record<string, readonly Edit[]>> = {
  "words, rows, a chart's numbers and notes changed": [
    page(2, (t) => t.replace("Kiln loads", "Kiln loads in spring").replace(/^( {2}\|.*South.*)$/mu, "$1\n  | East | 4 |")),
    page(2, (t) => t.replace("Read the totals out", "Read the totals out **twice**")),
    page(3, (t) => t.replace("3 · 5", "3 · 8")),
    page(4, (t) => t.replace(/^( *(?:\{\w+\} )?Trays go back on Friday)$/mu, "$1\n  Lids stay by the [door](https://example.org/lids)")),
  ],
  "an arrow, a text box, a shape, a picture, a table and a chart added": [
    picture,
    page(4, (t) => {
      const [dry, fire] = [anchorOf(t, /^\s*\{(\w+)\}.*Dry\W*$/mu), anchorOf(t, /^\s*\{(\w+)\}.*Fire\W*$/mu)];
      return under(
        `arrow from {${dry}} to {${fire}}`,
        "text box · x 8.40 y 2.00 w 4.00 h 0.50: Doors open at nine",
        "pieces · row · x 8.40 y 2.80 w 2.00 h 0.90",
        "  - heading: Glaze",
        "picture · x 10.60 y 2.80 w 0.80 h 0.80: mark.png",
        "  alt: The kiln's mark",
        "table · x 8.40 y 4.00 w 4.00 h 1.20",
        "  | Day | Loads |",
        "  | Friday | 4 |",
      )(t);
    }),
    page(1, under("notes:", "  Greet the guests")),
    page(3, (t) => (t.includes("\nnotes") ? `${t.trimEnd()}\n  Count twice\n` : under("notes:", "  Count twice")(t))),
    (file) => {
      const [first, second] = [SLIDES[1] ?? [], ["title: Loads by month", "notes:", "  Say who counted"]];
      writeFileSync(join(`${file}.ao`, "slides", "05.md"), [first[0], second[0], ...first.slice(2), ...second.slice(1), ""].join("\n"));
    },
  ],
  "a slide copied and one taken out": [
    (file) => {
      const text = readFileSync(slidePath(file, 3), "utf8");
      writeFileSync(join(`${file}.ao`, "slides", "04z.md"), text.replace("Loads by week", "Loads by week, again"));
    },
    page(2, (t) => t.replace(/^.*South.*\n/mu, "")),
  ],
  "a logo, a footer, slide numbers and a theme colour": [
    picture,
    beside("master.md", (t) => t.replace(/^## /mu, "picture · x 12.00 y 0.10 w 0.60 h 0.30: mark.png\n  alt: Kiln logo\n\n## ")),
    beside("deck.md", (t) => t.replace(/^footer:.*$/mu, "footer: Kiln club").replace(/^slide numbers:.*$/mu, "slide numbers: on")),
    beside("theme.md", (t) => t.replace(/^(.*accent2 )[0-9A-F]{6}/mu, "$1207A5C")),
  ],
};

/** The deck's parts in Office's prefixes after the edits and one save, times left out. */
async function saved(file: string, edits: readonly Edit[]): Promise<Record<string, string>> {
  await ao("open", file);
  for (const edit of edits) edit(file);
  const r = await ao("save", file);
  expect(r.exit, r.text).toBe(0);
  const parts = Object.entries(partsOf(file, "presentation", "office"));
  return Object.fromEntries(parts.map(([name, text]) => [name, text.replace(/\d{4}-\d\d-\d\dT[\d:.]+Z/gu, "time")]));
}

const NAMINGS = ["numbered on the root", "on each element", "with no prefix for the root's", "by each other's prefixes"] satisfies Naming[];

describe("a deck in other prefixes", () => {
  it.each(Object.entries(SAVES))("holds the same parts with %s", { timeout: 240_000 }, async (_, edits) => {
    const made = new Uint8Array(readFileSync(await deckOf("Kilns.pptx", SLIDES.map((s) => `${s.join("\n")}\n`))));
    const office = await saved(written("Kilns.pptx", made), edits);
    for (const naming of NAMINGS) {
      const file = written("Kilns.pptx", made);
      renamePrefixes(file, naming, "presentation");
      expect(await saved(file, edits), naming).toEqual(office);
    }
  });
});

it("keeps the bytes of each part no edit writes", async () => {
  const file = copied(join(import.meta.dirname, "testing", "python-pptx-notes.pptx"), "Tablets.pptx");
  renamePrefixes(file, "numbered on the root", "presentation");
  const before = partsOf(file, "presentation", "written");
  await saved(file, [page(2, (t) => t.replace("What changes", "What changes in March"))]);
  const after = partsOf(file, "presentation", "written");
  const changed = Object.keys(after).filter((k) => after[k] !== before[k]);
  expect(changed.filter((k) => !k.startsWith("/docProps/"))).toEqual(["/ppt/slides/slide2.xml"]);
  expect(after["/ppt/slides/slide1.xml"]).toContain("<ns0:sld ");
  expect(readdirSync(`${file}.ao/slides`)).toHaveLength(4);
});
