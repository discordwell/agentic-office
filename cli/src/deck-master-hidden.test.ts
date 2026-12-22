// A slide or a layout that hides its master's pieces says so where the folder names it, once the master has some; a new
// slide's first line may say it too, copied from another's: true of its layout it asks nothing, else it names those that do.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterAll, expect, test } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckOf, pointSlide } from "./testing/foot.ts";
import { framedSquarePng } from "./testing/png.ts";

afterAll(removeCopies);

const read = (file: string, name: string): string => readFileSync(join(`${file}.ao`, name), "utf8");
const onMasters = (file: string, text: string): void =>
  writeFileSync(join(`${file}.ao`, "master.md"), read(file, "master.md").replace(/^## /mu, () => `${text}\n\n## `));

/** A deck of two slides on two layouts, the first hiding its master's pieces, opened with a logo on its master. */
async function depot(name: string): Promise<string> {
  const made = await deckOf(name, [pointSlide("Van routes"), pointSlide("Depot hours")]);
  const file = written(
    `hidden ${name}`,
    partsRewritten(
      new Uint8Array(readFileSync(made)),
      (d) => d.slides.slice(0, 1).map((s) => s.layout),
      (xml) => xml.replace(/<p:sldLayout /u, '<p:sldLayout showMasterSp="0" '),
    ),
  );
  await ao("open", file);
  writeFileSync(join(dirname(file), "logo.png"), framedSquarePng(40, 4, 35));
  onMasters(file, "picture · x 10.40 y 6.80 w 0.50 h 0.50: logo.png\n  alt: Depot logo");
  expect(await ao("save", file)).toMatchObject({ exit: 0 });
  return file;
}

test("the words on a new slide's first line ask nothing on a layout that hides them, and else name the one that does", async () => {
  const file = await depot("tyres.pptx");
  const [hiding = "", other = ""] = [1, 2].map((n) => /layout "([^"]+)"/u.exec(readFileSync(slidePath(file, n), "utf8"))?.[1]);
  const typed = (name: string, layout: string, title: string): void =>
    writeFileSync(join(`${file}.ao`, "slides", name), `# slide · layout "${layout}" · hides the master's pieces\ntitle: ${title}\n`);
  typed("04a.md", hiding, "Night vans");
  const texts = (): string[] => readdirSync(join(`${file}.ao`, "slides")).map((f) => read(file, join("slides", f)));
  expect(await ao("save", file)).toMatchObject({ exit: 0 });
  expect(texts().filter((x) => /^# .* · hides the master's pieces\n[\s\S]*Night vans/u.test(x))).toHaveLength(1);
  typed("05a.md", other, "Day vans");
  const told = await ao("save", file);
  expect(told.text).toContain(`"hides the master's pieces" is its layout's to say: the layout "${hiding}" hides them, so name it on the slide's first line, or leave the words out`);
  expect(texts().filter((x) => x.includes("Day vans"))).toHaveLength(1);
});

test("a slide and its layout say they hide the master's pieces once it has some, and a save sends nothing for it", async () => {
  const made = await deckOf("depot.pptx", [pointSlide("Van routes"), pointSlide("Depot hours")]);
  const file = written(
    "depot hidden.pptx",
    partsRewritten(
      new Uint8Array(readFileSync(made)),
      (d) => d.slides.slice(0, 1).map((s) => s.layout),
      (xml) => xml.replace(/<p:sldLayout /u, '<p:sldLayout showMasterSp="0" '),
    ),
  );
  await ao("open", file);
  writeFileSync(join(dirname(file), "logo.png"), framedSquarePng(40, 4, 35));
  const head = (n: number): string => readFileSync(slidePath(file, n), "utf8").split("\n")[0] ?? "";
  expect(head(1)).not.toContain("hides");
  onMasters(file, "picture · x 10.40 y 6.80 w 0.50 h 0.50: logo.png\n  alt: Depot logo");
  expect(await ao("save", file)).toMatchObject({ exit: 0 });
  expect(head(1)).toMatch(/ · hides the master's pieces$/u);
  expect(head(2)).not.toContain("hides");
  expect(read(file, "theme.md").match(/^- .* · hides the master's pieces$/gmu)).toHaveLength(1);
  // A copy of that slide brings the words with it, which ask nothing.
  writeFileSync(join(`${file}.ao`, "slides", "03a.md"), readFileSync(slidePath(file, 1), "utf8"));
  const copied = await ao("save", file);
  expect(copied).toMatchObject({ exit: 0 });
  expect(copied.text).not.toContain("hides the master's pieces\"");
});
