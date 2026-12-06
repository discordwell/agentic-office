// A deck save's receipt against the file it wrote, on generated decks: a line is "written" only when the file read
// back holds it, every changed line the file does not hold is named, and a fault the file held before the save is
// the file's, never a reason to write nothing.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, notesLine, notesOf, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, notesBackLinkCut, rowGroupOn } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("a deck save's receipt is the file read back", () => {
  it("writes the file under a fault it held before the save, and names the fault as the file's", async () => {
    const file = written("Deck.pptx", notesBackLinkCut(generatedDeck("briefing.6")));
    await ao("open", file);
    edit(
      file,
      2,
      /^\{[a-z0-9]+\} title\b.*: /u,
      (l) => `${l.split(": ")[0] ?? ""}: Words the agent wrote`,
    );
    const save = await ao("save", file);
    expect({
      head: save.text.split("\n")[0],
      inFile: (await reread(file, 2)).includes(": Words the agent wrote"),
      named: save.text.includes("do not point at each other, as the file held it before this turn"),
    }).toEqual({ head: "Saved Deck.pptx: 1 change written.", inFile: true, named: true });
  });

  it("writes a number typed at the start of a paragraph the deck draws no bullet for, and takes it off again", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const { n, line } = notesLine(file);
    edit(file, n, line, (l) => l.replace(/^( {2}\{[a-z0-9]+\} )/u, "$19. "));
    const first = await ao("save", file);
    const numbered = notesOf(await reread(file, n));
    edit(file, n, line, (l) => l.replace(/^( {2}\{[a-z0-9]+\} )9\. /u, "$1"));
    const second = await ao("save", file);
    expect({
      first: first.text.split("\n")[0],
      numbered: /^ {2}\{[a-z0-9]+\} 9\. \S/mu.test(numbered),
      second: second.text.split("\n")[0],
      taken: /^ {2}\{[a-z0-9]+\} 9\. /mu.test(notesOf(await reread(file, n))),
    }).toEqual({
      first: "Saved Deck.pptx: 1 change written.",
      numbered: true,
      second: "Saved Deck.pptx: 1 change written.",
      taken: false,
    });
  });

  it("names a changed line in its receipt as written only when the file holds it, and as not written otherwise", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const { n, line } = notesLine(file);
    edit(file, n, line, (l) => l.replace(/(\S) (\S+)$/u, "$1⍽$2"));
    const save = await ao("save", file);
    const held = /⍽/u.test(notesOf(await reread(file, n)));
    const receipt = save.text.split("\n");
    const listed = receipt.findIndex((l) => l.includes("⍽"));
    const notWritten = receipt.findIndex((l) => l.startsWith("Not written"));
    expect({
      listed: listed >= 0,
      asWritten: listed >= 0 && (notWritten < 0 || listed < notWritten),
    }).toEqual({ listed: true, asWritten: held });
  });
});

describe("slides by their head lines", () => {
  it("renames a section from its slides' head lines and touches no other section", async () => {
    const file = written("Deck.pptx", generatedDeck("drift.sections.1"));
    await ao("open", file);
    const name = /section "([^"]+)"/u.exec(readFileSync(slidePath(file, 1), "utf8"))?.[1] ?? "";
    const dir = join(`${file}.ao`, "slides");
    for (const f of readdirSync(dir)) {
      const text = readFileSync(join(dir, f), "utf8");
      writeFileSync(join(dir, f), text.replace(`section "${name}"`, `section "${name} renamed"`));
    }
    const save = await ao("save", file);
    const copy = copied(file, "Copy.pptx");
    await ao("open", copy);
    const deckMd = readFileSync(join(`${copy}.ao`, "deck.md"), "utf8");
    expect({
      receipt: save.text.split("\n").filter((l) => l.startsWith("- ")),
      renamed: deckMd.includes(`## section "${name} renamed"`),
    }).toEqual({
      receipt: [
        `- slides/${readdirSync(dir).sort()[0] ?? ""} line 1: section "${name}" renamed "${name} renamed"`,
      ],
      renamed: true,
    });
  });

  it("hides a new slide whose head line says hidden", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const layout = /layout "([^"]+)"/u.exec(readFileSync(slidePath(file, 2), "utf8"))?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/02a.md"),
      `# slide · layout "${layout}" · hidden\ntitle: A slide kept back\n`,
    );
    const save = await ao("save", file);
    expect({
      saved: /^Saved Deck\.pptx: \d+ changes? written\.$/u.test(save.text.split("\n")[0] ?? ""),
      hidden: /^# [^\n]* · hidden/mu.test(await reread(file, 3)),
    }).toEqual({ saved: true, hidden: true });
  });
});

describe("a copied slide", () => {
  it("writes the lines added on a copy in the same save as the copy", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const text = readFileSync(slidePath(file, 2), "utf8");
    const copy = text.replace(
      /^(\{[a-z0-9]+\} content\b[^\n]*\n(?: {2}[^\n]*\n)*)/mu,
      "$1  A point only the copy has\n",
    );
    if (copy === text) throw new Error("slide 2 has no content piece");
    writeFileSync(join(`${file}.ao`, "slides/02a.md"), copy);
    const save = await ao("save", file);
    const [two, three] = [await reread(file, 2), await reread(file, 3)];
    expect({
      exit: save.exit,
      copy: three.includes("A point only the copy has"),
      original: two.includes("A point only the copy has"),
    }).toEqual({ exit: 0, copy: true, original: false });
  });
});

describe("a slide split in two by a copy", () => {
  it("keeps on each slide the lines its own file kept, in one save", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const text = readFileSync(slidePath(file, 2), "utf8");
    const paras = [...text.matchAll(/^ {2}\{[a-z0-9]+\} ([^\n]*)$/gmu)].map((m) => m[0]);
    const [first, last] = [paras[0] ?? "", paras.at(-1) ?? ""];
    if (paras.length < 2) throw new Error("slide 2 has no two paragraphs");
    writeFileSync(slidePath(file, 2), text.replace(`${last}\n`, ""));
    writeFileSync(join(`${file}.ao`, "slides/02a.md"), text.replace(`${first}\n`, ""));
    const save = await ao("save", file);
    const words = (l: string): string => l.replace(/^ *\{[a-z0-9]+\} /u, "");
    const [two, three] = [await reread(file, 2), await reread(file, 3)];
    expect({
      exit: save.exit,
      original: [two.includes(words(first)), two.includes(words(last))],
      copy: [three.includes(words(first)), three.includes(words(last))],
    }).toEqual({ exit: 0, original: [true, false], copy: [false, true] });
  });
});

describe("slides by their anchors", () => {
  it("hides, in a later save, a slide a save added", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const layout = /layout "([^"]+)"/u.exec(readFileSync(slidePath(file, 2), "utf8"))?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/02a.md"),
      `# slide · layout "${layout}"\ntitle: A slide to hide later\ncontent:\n  One point\n`,
    );
    // Slide 3 is the added slide only if this save wrote it. One that wrote nothing makes the second save hide the
    // deck's own slide 3 and add this one unhidden.
    const add = await ao("save", file);
    edit(file, 3, /^# /u, (l) => `${l} · hidden`);
    const hide = await ao("save", file);
    expect({
      added: add.text.split("\n")[0],
      exit: hide.exit,
      hidden: /^# [^\n]* · hidden/mu.test(await reread(file, 3)),
    }).toEqual({ added: "Saved Deck.pptx: 1 change written.", exit: 0, hidden: true });
  });
});

describe("paragraphs moved in one save", () => {
  it("rewords a paragraph and moves it in one save", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const count = readdirSync(join(`${file}.ao`, "slides")).length;
    const pair = /\n( {2}\{[a-z0-9]+\} [^\n]*)\n( {2}\{([a-z0-9]+)\} ([^\n]*))\n/u;
    const n = Array.from({ length: count }, (_, i) => i + 1).find((k) =>
      /^\{[a-z0-9]+\} content\b/mu.test(readFileSync(slidePath(file, k), "utf8")),
    );
    if (n === undefined) throw new Error("no slide has a content piece");
    const path = slidePath(file, n);
    const text = readFileSync(path, "utf8");
    const m = pair.exec(text.slice(text.search(/^\{[a-z0-9]+\} content\b/mu)));
    if (m === null) throw new Error("the content piece has no two paragraphs");
    const [, one = "", two = ""] = m;
    // A copy opened afresh draws its own anchors: its lines are read by their words.
    const words = (l: string): string =>
      l.replace(/^ *\{[a-z0-9]+\} /u, "").replace(/^[^\p{L}\p{N}]+ /u, "");
    const head = two.slice(0, two.length - words(two).length);
    // Its first word changed, so the words it had are no longer in it.
    const reworded = words(two).replace(/^\S+/u, "Changed");
    writeFileSync(path, text.replace(`${one}\n${two}`, `${head}${reworded}\n${one}`));
    const save = await ao("save", file);
    const lines = (await reread(file, n)).split("\n").map(words);
    const moved = lines.indexOf(reworded);
    expect({
      exit: save.exit,
      moved: moved >= 0,
      next: lines[moved + 1] === words(one),
    }).toEqual({ exit: 0, moved: true, next: true });
  });

  it("moves every paragraph of a box into another and deletes the box, and the file holds them all", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const count = readdirSync(join(`${file}.ao`, "slides")).length;
    const n = Array.from({ length: count }, (_, i) => i + 1).find(
      (k) =>
        (/^\{[a-z0-9]+\} content\b[^\n]*\n((?: {2}\{[a-z0-9]+\} [^\n]*\n){3,})/mu.exec(
          readFileSync(slidePath(file, k), "utf8"),
        ) ?? null) !== null,
    );
    if (n === undefined) throw new Error("no slide has a content piece of three paragraphs");
    edit(file, n, /^notes \{/u, (l) => `text box · x 0.50 y 6.20 w 6.00 h 1.00: Words kept\n${l}`);
    await ao("save", file);
    const lines = readFileSync(slidePath(file, n), "utf8").split("\n");
    const content = lines.findIndex((l) => /^\{[a-z0-9]+\} content\b/u.test(l));
    const end = lines.findIndex((l, i) => i > content && !l.startsWith(" "));
    const paras = lines
      .splice(content, end - content)
      .slice(1)
      .filter((l) => !l.trim().startsWith("⚑"));
    const box = lines.findIndex((l) => l.endsWith(": Words kept"));
    lines.splice(box + 1, 0, ...paras);
    writeFileSync(slidePath(file, n), lines.join("\n"));
    const moved = await ao("save", file);
    const after = await reread(file, n);
    // Each paragraph by its words: its bullet can change with the box it moves into.
    const words = paras.map((l) =>
      l.replace(/^ *\{[a-z0-9]+\} /u, "").replace(/^[^\p{L}\p{N}]+ /u, ""),
    );
    expect({
      moved: moved.text.split("\n")[0]?.startsWith("Saved ") === true && moved.exit === 0,
      lost: words.filter((w) => !after.includes(w)),
    }).toEqual({ moved: true, lost: [] });
  });
});

describe("a group's row of pieces", () => {
  it("takes a piece from a new line among its members, and keeps its span", async () => {
    const file = written("Deck.pptx", rowGroupOn(generatedDeck("briefing.6"), 2));
    await ao("open", file);
    edit(file, 2, /: Three$/u, (l) => `${l}\n${/^ */u.exec(l)?.[0] ?? ""}rectangle: Four`);
    const save = await ao("save", file);
    const box = (text: string, words: string): number[] =>
      (
        / x ([\d.]+) y [\d.]+ w ([\d.]+) h /u.exec(
          text.split("\n").find((l) => l.endsWith(`: ${words}`)) ?? "",
        ) ?? []
      )
        .slice(1)
        .map(Number);
    const after = await reread(file, 2);
    const [x1] = box(after, "One");
    const [x4, w4] = box(after, "Four");
    expect({
      head: save.text.split("\n")[0],
      start: x1,
      end: Number(((x4 ?? 0) + (w4 ?? 0)).toFixed(2)),
    }).toEqual({ head: "Saved Deck.pptx: 1 change written.", start: 1, end: 7 });
  });
});
