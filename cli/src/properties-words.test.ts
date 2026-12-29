// The keywords, description and category of a Word file (File > Info in Word: Tags, Comments, Categories): styles.md's
// last line shows those the file has, so a name or a day they still hold can be written anew there, and a save writes
// one the line is given. A long description, or one of several lines, stays off the line.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { editCore, open, para } from "./testing/paragraphs.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A file whose text names Ulvar Brisk twice, with these elements in its core properties. */
const rules = (core: string): string =>
  editCore(
    wordFile(
      "Yard rules.docx",
      [para("Ask Ulvar Brisk for the key."), para("Ulvar Brisk signs the book each night.")].join(""),
      undefined,
      "Yard rules",
    ),
    (xml) => xml.replace("</cp:coreProperties>", `${core}</cp:coreProperties>`),
  );

const stylesAt = (file: string): string => join(`${file}.ao`, "styles.md");
const line = (file: string): string =>
  readFileSync(stylesAt(file), "utf8").split("\n").find((l) => l.startsWith("File properties: ")) ?? "";

function write(file: string, from: string, to: string): void {
  chmodSync(stylesAt(file), 0o644);
  const was = readFileSync(stylesAt(file), "utf8");
  expect(was).toContain(from);
  writeFileSync(stylesAt(file), was.replace(from, to));
}

async function saved(file: string): Promise<void> {
  const { exit, text } = await runAo(["save", file], {});
  expect(exit, text).toBe(0);
  expect(text).toContain("Proven unchanged");
}

const HELD =
  "<cp:keywords>keys, Ulvar Brisk</cp:keywords><dc:description>Changes go to Ulvar Brisk</dc:description><cp:category/>";

describe("the keywords, description and category of a Word file", () => {
  it("stand on their line, and a save there writes them", async () => {
    const file = rules(HELD);
    await open(file);
    write(file, 'keywords "keys, Ulvar Brisk"', 'keywords "keys, Ysolt Fenn"');
    write(file, 'description "Changes go to Ulvar Brisk"', 'description "Changes go to Ysolt Fenn"');
    await saved(file);
    const core = mainXml(file, "/docProps/core.xml");
    expect(core).toContain("<cp:keywords>keys, Ysolt Fenn</cp:keywords>");
    expect(core).toContain("<dc:description>Changes go to Ysolt Fenn</dc:description>");
    const closed = await runAo(["close", file], {});
    expect(closed.exit, closed.text).toBe(0);
  });

  it("stand on the line where the file has them, and an emptied one leaves it", async () => {
    const file = rules(HELD);
    await open(file);
    expect(line(file)).toContain('manager "" · keywords "keys, Ulvar Brisk" · description "Changes go to Ulvar Brisk" · language');
    expect(line(file)).not.toContain("category");
    write(file, 'keywords "keys, Ulvar Brisk"', 'keywords ""');
    await saved(file);
    expect(mainXml(file, "/docProps/core.xml")).toContain("<cp:keywords></cp:keywords>");
    expect(line(file)).toContain('manager "" · description "Changes go to Ulvar Brisk" · language');
  });

  it("are written where the line is given one the file has not", async () => {
    const file = rules("");
    await open(file);
    expect(line(file)).toContain('manager "" · language');
    write(file, 'manager "" · ', 'manager "" · category "Yard" · ');
    await saved(file);
    expect(mainXml(file, "/docProps/core.xml")).toContain("<cp:category>Yard</cp:category>");
    expect(line(file)).toContain('category "Yard"');
  });

  it("stay off the line where they are long or of several lines", async () => {
    const file = rules(
      `<cp:keywords>${"yard, ".repeat(60)}Ulvar Brisk</cp:keywords><dc:description>Kept in the hut.\nChanges go to Ulvar Brisk</dc:description>`,
    );
    await open(file);
    expect(line(file)).toContain('manager "" · language');
  });
});
