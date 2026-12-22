// Where a deck's folder keeps things, on generated decks: the same file names and anchors after a close and an open,
// a new chart on a slide whose content placeholder is gone, and a group's member placed at the group's edge as the
// folder prints it.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, markedRowOn, rowGroupOn, ruleRowOn } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const head = (text: string): string => text.split("\n")[0] ?? "";
const slideFiles = (file: string): string[] => readdirSync(join(`${file}.ao`, "slides")).sort();

describe("a deck's folder after a close and an open", () => {
  it("has the same slide files and anchors as before the close, after a save too", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    edit(file, 2, /^\{[a-z0-9]+\} title\b/u, (l) =>
      l.replace(/: .*$/u, ": What the new fee pays for"),
    );
    await ao("save", file);
    const [files, text] = [slideFiles(file), readFileSync(slidePath(file, 2), "utf8")];
    await ao("close", file);
    await ao("open", file);
    expect({ files: slideFiles(file), text: readFileSync(slidePath(file, 2), "utf8") }).toEqual({
      files,
      text,
    });
  });
});

describe("a new chart with no box", () => {
  it("goes where the slide's layout has its content placeholder when the slide's own was deleted", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    // The content piece's line and its paragraphs' lines give way to a new chart's lines.
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    const at = lines.findIndex((l) => /^\{[a-z0-9]+\} content\b/u.test(l));
    const end = lines.findIndex((l, i) => i > at && !l.startsWith(" "));
    const chart = [
      "chart column",
      "  title: Riders",
      "  categories: Q1 · Q2",
      '  series "Riders": 10 · 20',
    ];
    writeFileSync(path, [...lines.slice(0, at), ...chart, ...lines.slice(end)].join("\n"));
    const save = await ao("save", file);
    expect({
      head: head(save.text),
      placed:
        /^\{[a-z0-9]+\} (?:content · )?chart\b[^\n]* · x 0\.92 y 2\.00 w 11\.50 h 4\.76/mu.test(
          await reread(file, 2),
        ),
    }).toEqual({ head: "Saved Deck.pptx: 2 changes written.", placed: true });
  });
});

describe("a group's row of pieces with no words", () => {
  it("takes a piece from a new line that copies a member's line with no words", async () => {
    const file = written("Deck.pptx", ruleRowOn(generatedDeck("briefing.6"), 2));
    await ao("open", file);
    const members = (text: string): number =>
      (text.match(/^ {2}\{[a-z0-9]+\} rectangle\b/gmu) ?? []).length;
    const before = members(readFileSync(slidePath(file, 2), "utf8"));
    edit(
      file,
      2,
      /^ {2}\{[a-z0-9]+\} rectangle · x 5\.50 /u,
      (l) => `${l}\n  rectangle · x 5.50 y 4.00 w 0.01 h 2.00`,
    );
    const save = await ao("save", file);
    expect({ head: head(save.text), members: members(await reread(file, 2)) - before }).toEqual({
      head: "Saved Deck.pptx: 1 change written.",
      members: 1,
    });
  });
});

describe("a group's member placed at the group's edge", () => {
  it("is placed when the folder prints that edge, rounded to the hundredth", async () => {
    // The group starts at 1.003 in, which the folder prints as 1.00.
    const file = written("Deck.pptx", rowGroupOn(generatedDeck("briefing.6"), 2, 1.003));
    await ao("open", file);
    const group = /^\{[a-z0-9]+\} group\b[^\n]* · x ([\d.]+) /mu.exec(
      readFileSync(slidePath(file, 2), "utf8"),
    );
    edit(file, 2, /: Two$/u, (l) => l.replace(/ x [\d.]+ /u, ` x ${group?.[1] ?? ""} `));
    const save = await ao("save", file);
    expect({ x: group?.[1], head: head(save.text) }).toEqual({
      x: "1.00",
      head: "Saved Deck.pptx: 1 change written.",
    });
  });

  it("grows the group where it goes past that edge, as PowerPoint does", async () => {
    // The row spans x 1.00 to 7.00 in; "Three", 1.50 in wide, moved to x 5.70 ends 0.20 in past it.
    const file = written("Deck.pptx", rowGroupOn(generatedDeck("briefing.6"), 2));
    await ao("open", file);
    edit(file, 2, /: Three$/u, (l) => l.replace(/ x [\d.]+ /u, " x 5.70 "));
    const save = await ao("save", file);
    expect({ exit: save.exit, head: head(save.text) }).toEqual({ exit: 0, head: "Saved Deck.pptx: 1 change written." });
    const now = await reread(file, 2);
    expect(now).toMatch(/^\{[a-z0-9]+\} group\b[^\n]* · x 1\.00 y [\d.]+ w 6\.20 h /mu);
    expect(now).toMatch(/ x 5\.70 [^\n]*: Three$/mu);
  });
});

describe("a table's height", () => {
  it("is written with the table's move on the same line", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const table = /^\{[a-z0-9]+\} content · table\b/u;
    const boxOf = (text: string): string => / y [\d.]+ w [\d.]+ h [\d.]+/u.exec(text.split("\n").find((l) => table.test(l)) ?? "")?.[0] ?? "";
    let asked = "";
    edit(file, 4, table, (l) =>
      l.replace(/ y ([\d.]+) w ([\d.]+) h ([\d.]+)/u, (_, y: string, w: string, h: string) => {
        asked = ` y ${(Number(y) + 0.1).toFixed(2)} w ${w} h ${(Number(h) + 1).toFixed(2)}`;
        return asked;
      }),
    );
    const save = await ao("save", file);
    expect({ head: head(save.text), box: boxOf(await reread(file, 4)) }).toEqual({
      head: "Saved Deck.pptx: 2 changes written.",
      box: asked,
    });
  });
});

describe("a new line among a group's members", () => {
  it("stands at its own box past the group's, whose box grows to hold it, and no other member moves", async () => {
    const file = written("Deck.pptx", rowGroupOn(generatedDeck("briefing.6"), 2));
    await ao("open", file);
    const before = readFileSync(slidePath(file, 2), "utf8");
    edit(file, 2, /: Three$/u, (l) => `${l}\n  rectangle · x 7.75 y 6.00 w 1.50 h 0.50: Four`);
    const save = await ao("save", file);
    const now = await reread(file, 2);
    const members = (text: string): string[] =>
      text.split("\n").filter((l) => /^ {2}\{[a-z0-9]+\} rectangle\b/u.test(l));
    const foot = (text: string): number => {
      const [, x = "", y = "", w = "", h = ""] =
        /^\{[a-z0-9]+\} group\b[^\n]* · x (\S+) y (\S+) w (\S+) h (\S+)/mu.exec(text) ?? [];
      return Math.min(Number(x) + Number(w) - 9.25, Number(y) + Number(h) - 6.5);
    };
    const fresh = members(now).filter((l) => !members(before).includes(l));
    expect({
      exit: save.exit,
      kept: members(before).every((l) => members(now).includes(l)),
      fresh: fresh.map((l) => l.replace(/^ {2}\{[a-z0-9]+\} (rectangle · x \S+ y \S+ w \S+ h \S+) .*(: .*)$/u, "$1$2")),
      held: foot(now) >= -0.011,
    }).toEqual({
      exit: 0,
      kept: true,
      fresh: ["rectangle · x 7.75 y 6.00 w 1.50 h 0.50: Four"],
      held: true,
    });
  });

  it("names each other member a row add scaled to keep the row's span", async () => {
    const file = written("Deck.pptx", markedRowOn(generatedDeck("briefing.6"), 2));
    await ao("open", file);
    edit(file, 2, /: Three$/u, (l) => `${l}\n  rectangle: Four`);
    const save = await ao("save", file);
    const refit = save.text
      .split("\n")
      .find((l) => / rectangle: x 4\.00 y 6\.60 w 0\.30 h 0\.20 → /u.test(l));
    expect({ head: head(save.text), refit: refit !== undefined }).toEqual({
      head: "Saved Deck.pptx: 1 change written.",
      refit: true,
    });
  });
});
