// New pieces one deck call adds, each in a box of its own over a slide's one empty content placeholder, are all
// written, and the placeholder goes once, as each of them would clear it alone.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { pathsOf, readHost } from "@agentic-office/host/state";
import { openDeckTurn, type DeckTool } from "./deck/engine.ts";
import { aoPorts } from "./ports.ts";
import { ao, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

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

/** One call of `tool` on the deck's last slide, its ops given that slide's anchor: "applied", or the refusal's code. */
async function oneCall(
  file: string,
  tool: DeckTool,
  ops: (slide: string) => readonly object[],
): Promise<string> {
  const p = pathsOf(file);
  const host = readHost(p);
  if (host === null) throw new Error("the deck is not open");
  const ports = aoPorts({ PATH: "" });
  const t = openDeckTurn(p, host, ports);
  try {
    const read = await t.s.read({}, t.call(), t.render);
    if ("outcome" in read || !("projection" in read)) throw new Error("the deck was not read");
    const { header, slides } = read.projection;
    const out = await t.write(tool, { base: header.draft, ops: ops(slides.at(-1)?.anchor ?? "") });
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
  const outcome = await oneCall(file, "deck.chart", (slide) => [
    column(slide, "Fonio", 0.5, [12, 18, 9]),
    column(slide, "Teff", 4.6, [7, 11, 15]),
    column(slide, "Sorghum", 8.7, [5, 6, 13]),
  ]);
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
