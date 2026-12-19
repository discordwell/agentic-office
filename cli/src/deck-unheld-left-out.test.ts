// A save whose file, read back, does not hold one of its lines while it holds the others writes the file again
// without that line: a line the receipt lists as not written is not in the file. A text size under the smallest a
// slide is read at is such a line, on a title that stands and on a new text box, beside a bullet's new words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, edit, pieceAdded } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The first layout whose placeholders are `places`, by theme.md. */
function layoutWith(file: string, places: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const name = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1];
  if (name === undefined) throw new Error(`no layout's placeholders are ${places}`);
  return name;
}

async function bobbinDeck(): Promise<string> {
  const file = written("Bobbins.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layoutWith(file, "title, content")}"`,
      "title: Bobbin counts",
      "content:",
      "  • Spindles oiled weekly",
      "  • Treadles checked daily",
      "",
    ].join("\n"),
  );
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  return file;
}

/** Slide 2's runs in the file, each as its words with its size in hundredths of a point, or "" for none. */
function runs(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:r>(?:<a:rPr([^>]*)\/?>)?[\s\S]*?<a:t>([^<]*)<\/a:t>/gu)].map(
    (m) => `${m[2] ?? ""} ${/ sz="(\d+)"/u.exec(m[1] ?? "")?.[1] ?? ""}`.trim(),
  );
}

const reworded = (file: string): void =>
  edit(file, 2, /Spindles oiled weekly$/u, (l) => l.replace("weekly", "monthly"));

it("leaves a title's refused size out of the file and writes the bullet's words", async () => {
  const file = await bobbinDeck();
  edit(file, 2, /^\{[a-z0-9]+\} title · /u, (l) => `${l} · text 1 pt`);
  reworded(file);
  const s = await ao("save", file);
  expect(s.text).toMatch(/^Saved Bobbins\.pptx: 1 change written, 1 not\./u);
  expect(s.text).toMatch(/: \{[a-z0-9]+\} text set to 1 pt\. Not written: /u);
  expect(runs(file)).toEqual(["Bobbin counts", "Spindles oiled monthly", "Treadles checked daily"]);
});

it("makes a new text box without its refused size and writes the bullet's words", async () => {
  const file = await bobbinDeck();
  pieceAdded(file, 2, "text box · x 0.60 y 5.20 w 12.00 h 0.80 · text 1 pt: Lanolin stock is low.");
  reworded(file);
  const s = await ao("save", file);
  expect(s.text).toMatch(/: its text set to 1 pt\. Not written: /u);
  expect(runs(file)).toEqual([
    "Bobbin counts",
    "Spindles oiled monthly",
    "Treadles checked daily",
    "Lanolin stock is low.",
  ]);
});
