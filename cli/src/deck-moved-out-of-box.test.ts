// A text box's paragraph lines moved under a placeholder's line, the box's own line deleted: every paragraph is moved
// into the placeholder, the last one too, and the box goes. Where a move is not written, the box is not deleted
// either, so no words the save was given are in neither the file nor a refusal; a refusal is in words, with no
// engine code in it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BOX = ["Skein work", "Carding comes first", "Spinning comes after"];

/** The first layout whose placeholders are `places`, by theme.md. */
function layoutWith(file: string, places: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const name = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1];
  if (name === undefined) throw new Error(`no layout's placeholders are ${places}`);
  return name;
}

/** A deck whose slide 2 has a title, a left and a right placeholder of one line each, and a text box of BOX. */
async function loomDeck(): Promise<string> {
  const file = written("Looms.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layoutWith(file, "title, left, right")}"`,
      "title: Loom rota",
      "left:",
      "  Warp threads",
      "right:",
      "  Heddle checks",
      `text box · x 0.60 y 5.40 w 12.00 h 1.00: ${BOX[0] ?? ""}`,
      ...BOX.slice(1).map((t) => `  ${t}`),
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Slide 2's box lines moved under the right placeholder's line, `reword` applied to each, the box's line deleted. */
function movedIntoRight(file: string, reword: (line: string) => string = (l) => l): void {
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const box = lines.findIndex((l) => / text box · /u.test(l));
  const paras = lines.slice(box + 1, box + 1 + BOX.length).map(reword);
  const kept = lines.filter((_, i) => i < box || i > box + BOX.length);
  const right = kept.findIndex((l) => l.endsWith("Heddle checks"));
  writeFileSync(path, [...kept.slice(0, right + 1), ...paras, ...kept.slice(right + 1)].join("\n"));
}

/** Each piece line of a slide's file with the words of the paragraph lines under it. */
function pieces(text: string): string[] {
  const out: string[] = [];
  for (const l of text.split("\n")) {
    const head = /^\{[a-z0-9]+\} ([a-z ]+?) · /u.exec(l);
    if (head !== null) {
      const words = / · [^:]*: (\S.*)$/u.exec(l)?.[1];
      out.push(words === undefined ? (head[1] ?? "") : `${head[1] ?? ""} | ${words}`);
    }
    const para = /^ {2}\{[a-z0-9]+\} (?:• )?(.+)$/u.exec(l);
    if (para !== null && out.length > 0) out[out.length - 1] += ` | ${para[1] ?? ""}`;
  }
  return out;
}

describe("a box's paragraphs moved into a placeholder and the box deleted", () => {
  it("moves every paragraph, the last one too, and deletes the box", async () => {
    const file = await loomDeck();
    movedIntoRight(file);
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/Not written/u);
    expect(pieces(await reread(file, 2))).toEqual([
      "title | Loom rota",
      "left | Warp threads",
      `right | Heddle checks | ${BOX.join(" | ")}`,
      "slide number | ⟦slide number⟧",
    ]);
    expect(s.exit).toBe(0);
  });

  it("keeps the box a refused move leaves a paragraph in, saying so in words", async () => {
    const file = await loomDeck();
    // The last line's words take a tag a slide's text does not carry: its edit is refused, and so its move.
    movedIntoRight(file, (l) => l.replace("comes after", "comes <kbd>after</kbd>"));
    const s = await ao("save", file);
    expect(s.text).toMatch(
      / text box deleted\. Not written: .*\{[a-z0-9]+\}, moved out of it, is not written/u,
    );
    expect(s.text).not.toMatch(/Not written: [a-z]+_[a-z_]+:/u);
    expect(s.text).not.toMatch(/^- .* text box deleted$/mu);
    expect(pieces(await reread(file, 2))).toEqual([
      "title | Loom rota",
      "left | Warp threads",
      `right | Heddle checks | ${BOX.slice(0, 2).join(" | ")}`,
      "slide number | ⟦slide number⟧",
      `text box | ${BOX[2] ?? ""}`,
    ]);
    expect(s.exit).toBe(1);
  });
});
