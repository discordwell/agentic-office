// New pieces one deck call adds, each in a box of its own over a slide's one empty content placeholder, are all
// written, and the placeholder goes once, as each of them would clear it alone: charts, pictures, tables, shapes, and
// a table and a chart together. Two adds that each fill that placeholder by its name still conflict.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { pathsOf, readHost } from "@agentic-office/host/state";
import { openDeckTurn, type DeckTool } from "./deck/engine.ts";
import { aoPorts } from "./ports.ts";
import { ao, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

/** A new deck whose second slide has the layout of a title and content, its title written and its content empty. */
async function titledSlide(): Promise<string> {
  const file = written("Terraces.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    `# slide · layout "${layout}"\ntitle: Grain by terrace\n`,
  );
  const s = await ao("save", file);
  if (s.exit !== 0) throw new Error(s.text);
  return file;
}

/** One call of `tool` on the deck's last slide, given that slide's anchor: "applied", or the refusal's code. */
async function oneCall(
  file: string,
  tool: DeckTool,
  input: (slide: string) => object,
): Promise<string> {
  const p = pathsOf(file);
  const host = readHost(p);
  if (host === null) throw new Error("the deck is not open");
  const ports = aoPorts({ PATH: "" }, [dirname(file)]);
  const t = openDeckTurn(p, host, ports);
  try {
    const read = await t.s.read({}, t.call(), t.render);
    if ("outcome" in read || !("projection" in read)) throw new Error("the deck was not read");
    const { header, slides } = read.projection;
    const out = await t.write(tool, { base: header.draft, ...input(slides.at(-1)?.anchor ?? "") });
    return out.outcome === "applied" ? "applied" : out.reason.code;
  } finally {
    await t.close();
    await ports.close();
  }
}

const column = (slide: string, title: string, x: number, values: readonly number[]) => ({
  add: "column",
  slide,
  x,
  y: 2,
  w: 4,
  h: 4,
  title,
  categories: ["Ledge", "Scarp", "Knoll"],
  series: [{ name: "Bushels", values }],
});

it("writes three charts one call adds side by side over the slide's empty content placeholder", async () => {
  const file = await titledSlide();
  const outcome = await oneCall(file, "deck.chart", (slide) => ({
    ops: [
      column(slide, "Fonio", 0.5, [12, 18, 9]),
      column(slide, "Teff", 4.6, [7, 11, 15]),
      column(slide, "Sorghum", 8.7, [5, 6, 13]),
    ],
  }));
  const now = await reread(file, 2);
  const charts = [...now.matchAll(/^\{[a-z0-9]+\} chart, clustered column, "(\w+)", .* · (x .*)$/gmu)];
  expect({
    outcome,
    charts: charts.map((m) => `${m[1]} ${m[2]}`),
    empty: /empty placeholder/u.test(now),
  }).toEqual({
    outcome: "applied",
    charts: [
      "Fonio x 0.50 y 2.00 w 4.00 h 4.00",
      "Teff x 4.60 y 2.00 w 4.00 h 4.00",
      "Sorghum x 8.70 y 2.00 w 4.00 h 4.00",
    ],
    empty: false,
  });
});

const at = (x: number) => ({ x, y: 2, w: 5.8, h: 3 });
const rows = (crop: string) => [
  ["Terrace", "Bushels"],
  [crop, "14"],
];

it.each([
  [
    "pictures",
    "deck.picture",
    (slide: string) => ({
      add: [0.5, 4.6, 8.7].map((x) => ({
        slide,
        image: "mark.png",
        alt: "A dark square on white",
        at: { x, y: 2, w: 4, h: 4 },
      })),
    }),
    ["picture x 0.50 y 2.00 w 4.00", "picture x 4.60 y 2.00 w 4.00", "picture x 8.70 y 2.00 w 4.00"],
  ],
  [
    "tables",
    "deck.table",
    (slide: string) => ({
      ops: [
        { add: slide, rows: rows("Fonio"), at: at(0.6) },
        { add: slide, rows: rows("Teff"), at: at(6.9) },
      ],
    }),
    ["table x 0.60 y 2.00 w 5.80", "table x 6.90 y 2.00 w 5.80"],
  ],
  [
    "shapes",
    "deck.shapes",
    (slide: string) => ({
      ops: [
        { add: slide, at: at(0.6), shapes: [{ shape: "rectangle", text: "Fonio" }] },
        { add: slide, at: at(6.9), shapes: [{ shape: "rectangle", text: "Teff" }] },
      ],
    }),
    ["rectangle x 0.60 y 2.00 w 5.80", "rectangle x 6.90 y 2.00 w 5.80"],
  ],
  [
    "a table and a chart",
    "deck.shapes",
    (slide: string) => ({
      ops: [
        { add: slide, at: at(0.6), parts: [{ table: rows("Sorghum") }] },
        {
          add: slide,
          at: at(6.9),
          parts: [
            {
              chart: {
                chart: "column",
                title: "Sorghum",
                categories: ["Ledge", "Knoll"],
                series: [{ name: "Bushels", values: [14, 9] }],
              },
            },
          ],
        },
      ],
    }),
    ["table x 0.60 y 2.00 w 5.80", "chart x 6.90 y 2.00 w 5.80"],
  ],
] as const)(
  "writes %s one call adds in boxes of their own over the slide's empty content placeholder",
  async (_what, tool, input, pieces) => {
    const file = await titledSlide();
    writeFileSync(join(dirname(file), "mark.png"), framedSquarePng(40, 10, 29));
    const outcome = await oneCall(file, tool, input);
    const now = await reread(file, 2);
    const placed = [...now.matchAll(/^\{[a-z0-9]+\} (\w+)\b.* · (x \S+ y \S+ w \S+) h /gmu)]
      .map((m) => `${m[1]} ${m[2]}`)
      .filter((l) => !/^(?:title|slide) /u.test(l));
    expect({ outcome, placed, empty: /empty placeholder/u.test(now) }).toEqual({
      outcome: "applied",
      placed: pieces,
      empty: false,
    });
  },
);

it("still refuses two charts that each fill the slide's empty content placeholder by its name", async () => {
  const file = await titledSlide();
  const fills = (slide: string, title: string) => ({
    add: "column",
    slide,
    into: "content",
    title,
    categories: ["Ledge", "Scarp"],
    series: [{ name: "Bushels", values: [1, 2] }],
  });
  const outcome = await oneCall(file, "deck.chart", (slide) => ({
    ops: [fills(slide, "Fonio"), fills(slide, "Teff")],
  }));
  const now = await reread(file, 2);
  expect({ outcome, empty: /empty placeholder/u.test(now) }).toEqual({
    outcome: "batch_overlap",
    empty: true,
  });
});
