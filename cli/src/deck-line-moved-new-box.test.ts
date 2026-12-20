// An anchored paragraph line put under a new piece's line moves there, as one put under a piece that exists does: the
// new box holds it and its old box no longer does, so the slide shows its words once.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** How many times slide 2 of the saved file draws `words` as a run of their own. */
function drawn(file: string, words: string): number {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
  const xml = read?.ok === true ? read.xml.text : "";
  return xml.split(`<a:t>${words}</a:t>`).length - 1;
}

it("moves an anchored line put under a new text box's line out of its old box", async () => {
  const file = written("Dyke reading.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    `# slide · layout "${layout}"\ntitle: Dyke reading\ntext box · x 0.90 y 2.00 w 11.50 h 3.00 · text 16 pt\n  notes on sedges by the dyke\n  Rushes of the north fen\n  Lichens on the old gate\n`,
  );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const k = lines.findIndex((l) => l.endsWith(" Lichens on the old gate"));
  const [moved] = lines.splice(k, 1);
  lines.splice(lines.findLastIndex((l) => /^ {2}\{/u.test(l)) + 1, 0, "text box · x 0.90 y 5.40 w 11.50 h 0.60 · text 16 pt", moved ?? "");
  writeFileSync(path, lines.join("\n"));
  const saved = await ao("save", file);
  const now = readFileSync(path, "utf8");
  const boxes = now.split(/\n(?=\{[a-z0-9]+\} text box · )/u).slice(1);
  expect({
    refused: /not written/iu.test(saved.text),
    old: boxes[0]?.includes("Lichens on the old gate"),
    new: boxes[1]?.includes("Lichens on the old gate"),
    drawn: drawn(file, "Lichens on the old gate"),
  }).toEqual({ refused: false, old: false, new: true, drawn: 1 });
});
