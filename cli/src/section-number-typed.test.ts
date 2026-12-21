// The number in ⟨…⟩ is the document's to compute: one typed as the save makes it is taken, and any other is put right
// and said, on a line moved, a new line and a line that keeps its place.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { otherTool, para } from "./testing/lists.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LEVEL = (l: number, text: string): string =>
  `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/></w:lvl>`;
const OUTLINE = `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/>${LEVEL(0, "%1")}${LEVEL(1, "%1.%2")}</w:abstractNum>`;
const head = (s: string): string =>
  para(
    s,
    `<w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr>`,
  );
const PARTS = ["Loom", "Bobbin", "Spindle", "Carder"];

/** A file of four headings the document numbers 1 to 4, each with a line under it, its folder open. */
async function numbered(...flags: string[]): Promise<string> {
  const file = otherTool(
    "Weaving.docx",
    PARTS.map((s) => `${head(s)}${para(`About the ${s.toLowerCase()}.`)}`).join(""),
    OUTLINE,
    `<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>`,
  );
  expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
  return file;
}

const words = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => l.startsWith("{"))
    .map((l) => l.replace(/^\{[^}]*\} /u, ""));

/** Moves the Carder part before the Bobbin part, and writes the numbers the save then gives. */
const carderSecond = (ls: string[]): string[] => {
  const at = ls.findIndex((l) => l.endsWith("Carder"));
  const carder = ls.slice(at, at + 2);
  const rest = [...ls.slice(0, at), ...ls.slice(at + 2)];
  const bobbin = rest.findIndex((l) => l.endsWith("Bobbin"));
  return [...rest.slice(0, bobbin), ...carder, ...rest.slice(bobbin)].map((l) =>
    l.replace("⟨4⟩ Carder", "⟨2⟩ Carder").replace("⟨2⟩ Bobbin", "⟨3⟩ Bobbin").replace("⟨3⟩ Spindle", "⟨4⟩ Spindle"),
  );
};
const RIGHT = [
  "# ⟨1⟩ Loom",
  "About the loom.",
  "# ⟨2⟩ Carder",
  "About the carder.",
  "# ⟨3⟩ Bobbin",
  "About the bobbin.",
  "# ⟨4⟩ Spindle",
  "About the spindle.",
];

describe("a section number typed in ⟨…⟩", () => {
  it("is taken on every heading where a part moves and the numbers are written as the save makes them", async () => {
    const file = await numbered();
    editBody(file, carderSecond);
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).not.toMatch(/write instead|was put right|was dropped/u);
    expect(words(file)).toEqual(RIGHT);
    const again = await runAo(["save", file], {});
    expect(again.text).toMatch(/^Nothing to save/u);
  });

  it("is taken in a tracked save", async () => {
    const file = await numbered("--track");
    editBody(file, carderSecond);
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).not.toMatch(/write instead|was put right/u);
    expect(words(file).filter((l) => l.startsWith("#"))).toEqual(
      RIGHT.filter((l) => l.startsWith("#")),
    );
  });

  it("is put right and said where the document numbers the line otherwise", async () => {
    const file = await numbered();
    editBody(file, (ls) =>
      ls.map((l) => l.replace("⟨3⟩ Spindle", "⟨7⟩ Spindle").replace("the spindle", "a spindle")),
    );
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain(
      "note: body.md line 5: the document numbers this line ⟨3⟩, by its place, so the ⟨7⟩ typed was put right",
    );
    expect(words(file).slice(4, 6)).toEqual(["# ⟨3⟩ Spindle", "About a spindle."]);
  });

  it("is put right and said where nothing else changed", async () => {
    const file = await numbered();
    editBody(file, (ls) => ls.map((l) => l.replace("⟨2⟩ Bobbin", "⟨5⟩ Bobbin")));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain("⟨2⟩, by its place, so the ⟨5⟩ typed was put right");
    expect(words(file)[2]).toBe("# ⟨2⟩ Bobbin");
  });

  it("is no word of a new heading, and is said where the heading gets another", async () => {
    const file = await numbered();
    editBody(file, (ls) =>
      ls.flatMap((l) => (l.endsWith("the bobbin.") ? [l, "# ⟨9⟩ Trellis", "It stands."] : [l])),
    );
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain(
      "note: body.md line 5: the document numbers this line ⟨3⟩, by its place, so the ⟨9⟩ typed was put right",
    );
    expect(words(file).slice(4, 7)).toEqual(["# ⟨3⟩ Trellis", "It stands.", "# ⟨4⟩ Spindle"]);
  });

  it("is taken off a new heading, and said, where the document numbers no heading", async () => {
    const file = wordFile("Dowel.docx", para("Rakes hang here."));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.flatMap((l) => (l.endsWith("hang here.") ? ["# ⟨1⟩ Dowel", l] : [l])),
    );
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain(
      "note: body.md line 1: ⟨1⟩ was taken off, since the document gives this line no number",
    );
    expect(words(file)[0]).toBe("# Dowel");
  });
});

describe("an item number typed in ⟨…⟩", () => {
  const listed = async (): Promise<string> => {
    const file = wordFile("Rasp.docx", para("Bring these."));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.flatMap((l) => (l.endsWith("these.") ? [l, "- ⟨1.⟩ Chisel", "- ⟨2.⟩ Mallet"] : [l])),
    );
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).not.toMatch(/was put right|was dropped/u);
    return file;
  };

  it("makes new lines a numbered list", async () => {
    expect(words(await listed()).slice(1)).toEqual(["- ⟨1.⟩ Chisel", "- ⟨2.⟩ Mallet"]);
  });

  it("is put right, and said once, on a new item the list numbers otherwise", async () => {
    const file = await listed();
    editBody(file, (ls) => ls.flatMap((l) => (l.endsWith("Mallet") ? [l, "- ⟨5.⟩ Awl"] : [l])));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain("⟨3.⟩, by its place, so the ⟨5.⟩ typed was put right");
    expect(out.text).not.toContain("was dropped");
    expect(words(file)[3]).toBe("- ⟨3.⟩ Awl");
  });
});
