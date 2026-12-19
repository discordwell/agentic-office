// A new slide's chart written in the guide's form, its `alt:` line last, is made with that alt text in the one save,
// as a new table's is: the save refuses no line of it and the folder shows the alt line under the chart.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ALT = "Column chart of crates per bed: Gourd 14, Gherkin 9, Calabash 21.";

/** The descr of each chart frame on slide 2 of the saved file. */
function chartAlts(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<p:graphicFrame>.*?<\/p:graphicFrame>/gsu)]
    .filter((m) => m[0].includes("/chart"))
    .map((m) => /descr="([^"]*)"/u.exec(m[0])?.[1] ?? "");
}

it("makes a new slide's chart with the alt text written under it in the guide's form", async () => {
  const file = written("Pumpkin beds.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Crates per bed",
      "content: chart column",
      "  title: Crates per bed, 2031",
      "  categories: Gourd · Gherkin · Calabash",
      '  series "Crates": 14 · 9 · 21',
      `  alt: ${ALT}`,
      "",
    ].join("\n"),
  );
  const s = await ao("save", file);
  const refused = s.text.split("\n").filter((l) => l.includes("not written"));
  expect({ exit: s.exit, refused }).toEqual({ exit: 0, refused: [] });
  expect(chartAlts(file)).toEqual([ALT]);
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain(`  alt: ${ALT}`);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
