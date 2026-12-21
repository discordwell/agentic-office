// A line split in two, its second sentence on a new line marked with a language of its own: the receipt says the
// words moved to the new line, not that the first line's words from its full stop on were replaced by "", and its
// line for the new paragraph names the language the line marks it with.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const EN = "Zorbel gate opens on Fridays.";
const ES = "Toque la campana en la puerta los viernes.";
const FR = "Sonnez la cloche le vendredi.";

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** body.md with its first line's words after its anchor put as `lines`, the first keeping the anchor. */
function split(file: string, lines: readonly string[]): void {
  const path = join(`${file}.ao`, "body.md");
  const text = readFileSync(path, "utf8").split("\n");
  const anchor = /^\{[0-9a-z]{6}\} /u.exec(text[0] ?? "")?.[0] ?? "";
  expect(anchor, "body.md's first line has an anchor").not.toBe("");
  writeFileSync(path, [`${anchor}${lines[0] ?? ""}`, ...lines.slice(1), ...text.slice(1)].join("\n"));
}

/** Each paragraph's words in the document part. */
const paragraphs = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((p) =>
    [...p[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join(""),
  );

const changes = (receipt: string): string[] => receipt.split("\n").filter((l) => l.startsWith("- "));

describe("a line split in two", () => {
  it("says the words moved to the new line, and names the new line's language", async () => {
    const file = wordFile("Zorbel gate.docx", para(`${EN} ${ES}`));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    split(file, [EN, `[lang es-ES] ${ES}`]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(paragraphs(file).slice(0, 2)).toEqual([EN, ES]);
    expect(changes(saved.text)).toEqual([
      `- body.md line 1: moved "${ES}" to new line 2`,
      `- body.md line 2: new line "${ES}" (Normal · lang es-ES)`,
    ]);
  });

  it("says the words moved to each of several new lines", async () => {
    const file = wordFile("Zorbel gate.docx", para(`${EN} ${ES} ${FR}`));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    split(file, [EN, ES, FR]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(changes(saved.text)).toEqual([
      `- body.md line 1: moved "${ES} ${FR}" to new lines 2 to 3`,
      `- body.md line 2: new line "${ES}" (Normal)`,
      `- body.md line 3: new line "${FR}" (Normal)`,
    ]);
  });
});
