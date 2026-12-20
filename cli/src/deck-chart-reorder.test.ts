// A chart's categories and its series' values written in a new order in one save are written together: each value
// stays under the name its line puts it beside, and the receipt says the categories were set. A rename alone of one
// category is still a word edit.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slideWith } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The deck's one chart: each category's value in its first series, in the chart's order. */
function pairs(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || deck?.ok !== true) throw new Error("the deck does not read");
  const part = deck.model.kept.find((k) => k.kind === "chart")?.part;
  const x = part === undefined ? undefined : partXml(opened.doc, part);
  if (x?.ok !== true) throw new Error("no chart");
  const ser = /<c:ser>[\s\S]*?<\/c:ser>/u.exec(x.xml.text)?.[0] ?? "";
  const vs = (tag: string): string[] =>
    [...(new RegExp(`<c:${tag}>[\\s\\S]*?</c:${tag}>`, "u").exec(ser)?.[0] ?? "").matchAll(/<c:v>([^<]*)<\/c:v>/gu)].map(
      (m) => m[1] ?? "",
    );
  const vals = vs("val");
  return vs("cat").map((c, i) => `${c} ${Number(vals[i])}`);
}

async function withChart(): Promise<string> {
  const file = written("Kester rates.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides", "02.md"),
    [
      '# slide · layout "Title and Content"',
      "title: Kester rates",
      "content: chart column",
      "  title: Kester rates",
      "  categories: Sloop · Ketch · Yawl",
      '  series "each week": 3 · 7 · 11',
      "",
    ].join("\n"),
  );
  await ao("save", file);
  expect(pairs(file)).toEqual(["Sloop 3", "Ketch 7", "Yawl 11"]);
  return file;
}

it("writes a chart's categories and values reordered in one save together", async () => {
  const file = await withChart();
  const n = slideWith(file, /categories: Sloop/u);
  edit(file, n, /categories: /u, () => "  categories: Yawl · Ketch · Sloop");
  edit(file, n, /series "each week"/u, () => '  series "each week": 11 · 7 · 3');
  const out = (await ao("save", file)).text;
  expect(pairs(file)).toEqual(["Yawl 11", "Ketch 7", "Sloop 3"]);
  expect(out).toContain("categories set to Yawl · Ketch · Sloop");
  expect(out).not.toContain("Not written");
});

it("renames one category alone as a word edit", async () => {
  const file = await withChart();
  const n = slideWith(file, /categories: Sloop/u);
  edit(file, n, /categories: /u, () => "  categories: Sloop · Ketch · Lugger");
  const out = (await ao("save", file)).text;
  expect(pairs(file)).toEqual(["Sloop 3", "Ketch 7", "Lugger 11"]);
  expect(out).toContain('category: "Yawl" → "Lugger"');
});
