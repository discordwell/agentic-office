// A chart's categories and values parted by commas, bars, tabs, semicolons or spaces are the lists they read as, on a
// new chart and on one that stands: no list becomes one number or one name. What reads two ways is read by how many
// categories the chart has, and where nothing tells, nothing of it is written and both readings are named.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (categories: string, values: string, ...more: string[]): string =>
  [
    '# slide · layout "Title and Content"',
    "title: Oars sold",
    "content: chart column",
    `  categories: ${categories}`,
    `  series "Oars": ${values}`,
    ...more,
    "  alt: Oars sold",
  ].join("\n");

/** The chart's categories and first series' values as its part holds them, null for a point with none. */
function held(file: string): { names: string[]; values: (number | null)[] } {
  const xml = chartXmlOf(file);
  const points = (tag: string): (string | null)[] => {
    const one = new RegExp(`<c:${tag}>(.*?)</c:${tag}>`, "su").exec(xml)?.[1] ?? "";
    const out = Array<string | null>(Number(/<c:ptCount val="(\d+)"/u.exec(one)?.[1] ?? 0)).fill(null);
    for (const m of one.matchAll(/<c:pt idx="(\d+)"[^>]*><c:v>([^<]*)/gu)) out[Number(m[1])] = m[2] ?? "";
    return out;
  };
  return {
    names: points("cat").map((x) => x ?? ""),
    values: points("val").map((x) => (x === null ? null : Number(x))),
  };
}

/** A chart of three values on slide 2, its categories and values typed over, then a save. */
async function typedOver(categories: string, values: string, was = ["Hornbeam · Hazel · Medlar", "11 · 12 · 13"]) {
  const { file } = await newDeck(slide(was[0] ?? "", was[1] ?? ""));
  if (categories !== was[0]) edit(file, 2, /^ {2}categories: /u, () => `  categories: ${categories}`);
  edit(file, 2, /^ {2}series /u, () => `  series "Oars": ${values}`);
  return { file, save: await ao("save", file) };
}

const MONTHS = ["May", "June", "July"];
const TYPED: readonly (readonly [how: string, categories: string, values: string, names: string[], held: (number | null)[]])[] = [
  ["commas", "May, June, July", "40, 55, 62", MONTHS, [40, 55, 62]],
  ["commas with no space", "May,June,July", "40,55,62", MONTHS, [40, 55, 62]],
  ["commas in the values alone", "May · June · July", "40, 55, 62", MONTHS, [40, 55, 62]],
  ["commas in the names alone", "May, June, July", "40 · 55 · 62", MONTHS, [40, 55, 62]],
  ["commas between three digits", "May, June, July", "140, 155, 162", MONTHS, [140, 155, 162]],
  ["bars, thousands kept", "May | June | July", "1,200 | 1,350 | 980", MONTHS, [1200, 1350, 980]],
  ["semicolons", "Leith, dock; Goole, quay", "1,200; 1,350", ["Leith, dock", "Goole, quay"], [1200, 1350]],
  ["tabs", "May\tJune\tJuly", "40\t55\t62", MONTHS, [40, 55, 62]],
  ["spaces between the values", "May · June · July", "40 55 62", MONTHS, [40, 55, 62]],
  ["commas between thousands", "May, June", "1,200, 1,350", ["May", "June"], [1200, 1350]],
  ["the same commas, four categories", "a · b · c · d", "1,200, 1,350", ["a", "b", "c", "d"], [1, 200, 1, 350]],
  ["a value left out", "May, June, July", "40, , 62", MONTHS, [40, null, 62]],
  ["signs", "May, June, July", "-4, (1,250), −6", MONTHS, [-4, -1250, -6]],
  ["one name with a comma", "Leith, dock", "1200", ["Leith, dock"], [1200]],
  ["a list in brackets", '["May", "June", "July"]', "[40, 55, 62]", MONTHS, [40, 55, 62]],
];

describe("a chart's lists typed with", () => {
  it.each(TYPED)("%s are a new chart's", async (_, categories, values, names, numbers) => {
    const { file, saved } = await newDeck(slide(categories, values));
    expect(saved).not.toContain("ot written");
    expect(held(file)).toEqual({ names, values: numbers });
  });

  it.each(TYPED)("%s are a standing chart's", async (_, categories, values, names, numbers) => {
    const { file, save } = await typedOver(categories, values);
    expect(save.exit, save.text).toBe(0);
    expect(held(file)).toEqual({ names, values: numbers });
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

const NOT: readonly (readonly [how: string, values: string, said: string[]])[] = [
  ["a list of another length than its two readings", "1,200, 1,350", ["2 (1,200 · 1,350)", "4 (1 · 200 · 1 · 350)", "3 categories"]],
  ["decimal commas", "40,5 · 55,2 · 62,1", ['"40,5" is not a number', "write 40.5"]],
  ["a comma among dots", "40 · 55, 62 · 70", ['"55, 62" is not a number']],
  ["a group of two digits", "12,34 · 5 · 6", ['"12,34" is not a number']],
  ["a unit beside each", "40 kg · 55 kg · 62 kg", ['"40 kg" is not a number', 'number format: #,##0" kg"']],
];

describe("a chart's values that are", () => {
  it.each(NOT)("%s are not written, and are named with what to write", async (_, values, said) => {
    const now = await typedOver("Hornbeam · Hazel · Medlar", values);
    expect(now.save.exit).toBe(1);
    expect(held(now.file)).toEqual({ names: ["Hornbeam", "Hazel", "Medlar"], values: [11, 12, 13] });
    const { saved } = await newDeck(slide("Hornbeam · Hazel · Medlar", values));
    for (const x of said) {
      expect(now.save.text).toContain(x);
      expect(saved).toContain(x);
    }
  });

  it("one number or two, by the chart's one category or its name's two parts, are asked about", async () => {
    const { file, save } = await typedOver("Goole, quay", "120,180", ["Goole, quay", "1200"]);
    expect(save.exit).toBe(1);
    expect(save.text).toContain("1 (120,180) or 2 (120 · 180) values");
    expect(held(file).values).toEqual([1200]);
  });

  it("percentages in a list are hundredths on a new chart", async () => {
    const { file } = await newDeck(slide("May, June, July", "40%, 5.5%, 62%"));
    expect(held(file)).toEqual({ names: MONTHS, values: [0.4, 0.055, 0.62] });
  });

  it("percentages with a bare number among them are not written on a new chart", async () => {
    const { saved } = await newDeck(slide("May, June, July", "40%, 55, 0"));
    expect(saved).toContain('"55" has no % and "40%" has one');
    expect((await newDeck(slide("May, June, July", "40%, 0, 5%"))).saved).not.toContain("ot written");
  });

  it("one number too are said to be read as a list, on a new chart", async () => {
    const { file, saved } = await newDeck(slide("Before, After", "120,180"));
    expect(held(file)).toEqual({ names: ["Before", "After"], values: [120, 180] });
    expect(saved).toContain('"120,180" is read as 2 (120 · 180) values');
  });
});

describe("a chart of one category whose name holds a comma", () => {
  it("keeps it and its thousands when another line changes", async () => {
    const { file } = await newDeck(slide("Goole, quay", "1200", '  series "Rowlocks": 900'));
    expect(readFileSync(slidePath(file, 2), "utf8")).toContain('series "Oars": 1,200');
    edit(file, 2, /^ {2}series "Rowlocks"/u, (l) => l.replace("900", "950"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(held(file)).toEqual({ names: ["Goole, quay"], values: [1200] });
  });
});

it("reads a value axis's end with a comma for its decimal as no number", async () => {
  const { file } = await newDeck(slide("Hornbeam · Hazel · Medlar", "11 · 12 · 13", "  value axis: 0 to auto"));
  edit(file, 2, /^ {2}value axis: /u, () => "  value axis: 0 to 12,5");
  const save = await ao("save", file);
  expect(save.exit).toBe(1);
  expect(chartXmlOf(file)).not.toContain('<c:max val="125"/>');
});
