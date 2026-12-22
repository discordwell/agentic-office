// A note on words inside a link: its [^N] typed there is written there, as Word puts one, and the link keeps its words
// and its address; one that stands in a link already goes with its notes.md line and keeps its note when it is numbered
// anew. A save read the marks of a line outside its links alone, and told the note was in no line of the body.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { link, linkedFile, par, run } from "./testing/word-links.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const URL = "https://maps.example/field";
const field = (): string =>
  linkedFile(
    "Survey.docx",
    `${par(run("See "), link("rIdL1", "the field map"), run(" for the pits."))}${par(run("Clay lies under loam."))}`,
    { rIdL1: URL },
  );
const notes = (file: string): string => join(`${file}.ao`, "notes.md");
const readNotes = (file: string): string[] =>
  existsSync(notes(file)) ? readFileSync(notes(file), "utf8").split("\n").filter((l) => l !== "") : [];
const writeNotes = (file: string, lines: readonly string[]): void =>
  writeFileSync(notes(file), [...lines, ""].join("\n"));

/** The main part's first paragraph: its words, [n] for a note's reference, and < > round what a link holds. */
const shown = (file: string): string => {
  const p = /<w:p[ >][\s\S]*?<\/w:p>/u.exec(mainXml(file))?.[0] ?? "";
  return [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<|<w:(?:foot|end)noteReference |<w:hyperlink |<\/w:hyperlink>/gu)]
    .map((m) => m[1] ?? (m[0].includes("noteReference") ? "[n]" : m[0].startsWith("</") ? ">" : "<"))
    .join("");
};

/** The file with `line` for its first body line and a note, saved. */
async function noted(line: string, flags: readonly string[] = []) {
  const file = field();
  await runAo(["open", file, ...flags], {});
  editBody(file, (ls) => ls.map((l) => (l.includes("the field map") ? l.replace(/ See .*/u, ` ${line}`) : l)));
  writeNotes(file, ["[^1]: Drawn in May."]);
  const saved = await runAo(["save", file], {});
  return { file, saved };
}

describe("a note typed inside a link's words", () => {
  it.each([
    ["directly", []],
    ["tracked", ["--track"]],
  ] as const)("%s, stands after those words and the link stays whole", async (_, flags) => {
    const { file, saved } = await noted(`See [the field[^1] map](${URL}) for the pits.`, flags);
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(file)).toBe("See <the field[n] map> for the pits.");
    expect(bodyLines(file)[0]).toContain(`See [the field[^1] map](${URL}) for the pits.`);
    expect(readNotes(file).join()).toContain("Drawn in May.");
  });

  it("at the link's last words, the note is on them", async () => {
    const { file, saved } = await noted(`See [the field map[^1]](${URL}) for the pits.`);
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(file).replace(/[<>]/gu, "")).toBe("See the field map[n] for the pits.");
  });

  it("beside words of the link changed in the same save", async () => {
    const { file, saved } = await noted(`See [the old field[^1] map](${URL}) for the pits.`);
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(file)).toBe("See <the old field[n] map> for the pits.");
  });

  it("in a new line's new link", async () => {
    const file = field();
    await runAo(["open", file], {});
    const ask = `Ask [the map[^1] room](${URL}) first.`;
    editBody(file, (ls) => ls.flatMap((l) => (l.includes("Clay") ? [l, ask] : [l])));
    writeNotes(file, ["[^1]: Open on Mondays."]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(bodyLines(file).join("\n").replace(/<\/?u>/gu, "")).toContain(ask);
  });
});

describe("a note that stands inside a link's words", () => {
  it("goes when its line in notes.md is deleted, and the link keeps its words", async () => {
    const { file } = await noted(`See [the field[^1] map](${URL}) for the pits.`);
    writeNotes(file, []);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(file)).toBe("See <the field map> for the pits.");
  });

  it("keeps its note when a note typed before it takes its number", async () => {
    const { file } = await noted(`See [the field[^1] map](${URL}) for the pits.`);
    const [first = ""] = readNotes(file);
    editBody(file, (ls) => ls.map((l) => l.replace("See [the field[^1] map]", "See[^1] [the field[^2] map]")));
    writeNotes(file, ["[^1]: Look it up first.", first.replace("[^1]", "[^2]")]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(file)).toBe("See[n] <the field[n] map> for the pits.");
    expect(readNotes(file).map((l) => l.replace(/^\{\w+\} /u, ""))).toEqual([
      "[^1]: Look it up first.",
      "[^2]: Drawn in May.",
    ]);
  });
});
