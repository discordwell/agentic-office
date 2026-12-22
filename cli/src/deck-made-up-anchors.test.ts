// Lines typed with anchors the deck does not have, or with one sign of an anchor wrong, are read as the new or the
// standing lines they are.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { anchorAt, chartOpened, joined, lineIn, step } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const slide = (file: string): string => readFileSync(slidePath(file, 2), "utf8");

describe("paragraphs", () => {
  const SLIDE = '# slide · layout "Title and Content"\ntitle: The oast house\ncontent:\n- Sacks go in dry\n- The doors stay open\nnotes: Ask who has the key.\n';

  async function oast(): Promise<string> {
    const file = written("Oast house.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  const paragraphs = (file: string, part: string): string[] =>
    [...deckPart(file, part).matchAll(/<a:p>.*?<\/a:p>/gsu)]
      .map(([p]) => [...p.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1]).join(""))
      .filter((t) => t !== "" && !/^\d+$/u.test(t));

  it("writes lines typed with made-up anchors as new ones, and says so", async () => {
    const file = await oast();
    writeFileSync(
      slidePath(file, 2),
      slide(file).replace(/^( *)(\{\w+\} • Sacks go in dry)$/mu, "$1$2\n$1{qq1rr2} • Wet sacks wait outside\n$1{ss3tt4} • No lamps inside"),
    );
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(text).toContain("{qq1rr2} and {ss3tt4} are no anchors of this deck and are left out: new lines get their own");
    expect(paragraphs(file, "/ppt/slides/slide2.xml")).toEqual([
      "The oast house",
      "Sacks go in dry",
      "Wet sacks wait outside",
      "No lamps inside",
      "The doors stay open",
    ]);
    expect(slide(file)).not.toContain("{qq1rr2}");
  });

  it("writes a line typed so under the notes", async () => {
    const file = await oast();
    writeFileSync(slidePath(file, 2), `${slide(file).trimEnd()}\n  {qq1rr2} Show the ladder last.\n`);
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(slide(file)).toMatch(/Ask who has the key\.\n {2}\{(?!qq1rr2)\w+\} Show the ladder last\./u);
  });

  it("reads a mistyped anchor of a line that is gone as that line's", async () => {
    const file = await oast();
    const [, a = ""] = /\{(\w+)\} • Sacks go in dry/u.exec(slide(file)) ?? [];
    const off = `${a.slice(0, 5)}${a.endsWith("q") ? "w" : "q"}`;
    writeFileSync(slidePath(file, 2), slide(file).replace(`{${a}} • Sacks go in dry`, `{${off}} • Sacks go in when dry`));
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(text).toContain(`{${off}} is no anchor of this deck: read as {${a}}, which is on no other line`);
    expect(slide(file)).toContain(`{${a}} • Sacks go in when dry`);
  });
});

describe("boxes and arrows", () => {
  const two = (): Promise<string> =>
    chartOpened([
      step("card the wool", 1, 2),
      step("wet the felt", 4, 2),
      step("dry it flat", 4, 4),
      joined("card the wool", "wet the felt", [2.6, 2.4, 1.4, 0]),
    ]);

  const at = (file: string, words: string): string => anchorAt(file, new RegExp(`: ${words}$`, "u"));

  it("makes the arrow where its line has no anchor and the box's lines each have one made up", async () => {
    const file = await two();
    const b = at(file, "wet the felt");
    const box = "{n1b2ra} rounded rectangle · x 7.00 y 2.00 w 1.60 h 0.80";
    pieceAdded(file, 1, [box, "  {k3w9da} **roll the mat**", "  {k3w9db} twice over", `arrow from ${b} right to {n1b2ra} left`].join("\n"));
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/not written/iu);
    expect(exit).toBe(0);
    const made = /^(\{\w+\}) rounded rectangle · x 7\.00 [^\n]*\n {2}\{\w+\} \*\*roll the mat\*\*\n {2}\{\w+\} twice over$/mu.exec(await reread(file, 1));
    expect(await lineIn(file, / x 5\.60 /u)).toContain(`arrow from ${b} right to ${made?.[1] ?? "no box"} left`);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("reads an anchor mistyped by a sign as the slide's own that is on no line", async () => {
    const file = await two();
    const own = at(file, "dry it flat");
    const off = own.replace(/.\}$/u, (s) => (s === "q}" ? "r}" : "q}"));
    edit(file, 1, /: dry it flat$/u, (l) => l.replace(own, off).replace("x 4.00", "x 7.00"));
    const { exit, text } = await ao("save", file);
    expect(text).toContain(`${own} moved to x 7.00 y 4.00`);
    expect(text).toContain(`${off} is no anchor of this deck: read as ${own}, which is on no other line`);
    expect(text).not.toMatch(/deleted|rectangle added|not written/iu);
    expect(exit).toBe(0);
    expect(at(file, "dry it flat")).toBe(own);
  });

  it("leads a new slide's arrows by the names made up for its boxes", async () => {
    const file = await two();
    writeFileSync(
      join(`${file}.ao`, "slides", "02-mats.md"),
      [
        '# slide · layout "Title Only"',
        "title: Mats",
        "{bx0001} rounded rectangle · x 1.00 y 2.00 w 2.00 h 1.00: cut the mat",
        "{bx0002} rounded rectangle · x 5.00 y 2.00 w 2.00 h 1.00: sew the hem",
        "{ar0001} arrow from {bx0001} right to {bx0002} left",
        "",
      ].join("\n"),
    );
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/not written/iu);
    expect(exit).toBe(0);
    const slide = deckPart(file, "/ppt/slides/slide2.xml");
    const idOf = (words: string): string | undefined =>
      slide.split("<p:sp>").find((s) => s.includes(words))?.match(/<p:cNvPr id="(\d+)"/u)?.[1];
    expect(slide).toContain(`<a:stCxn id="${idOf("cut the mat") ?? ""}" idx="3"/><a:endCxn id="${idOf("sew the hem") ?? ""}" idx="1"/>`);
  });
});

describe("rows", () => {
  const SLIDE = [
    '# slide · layout "Title and Content"',
    "title: Bales by month",
    "content:",
    "  | Month | Bales |",
    "  | May | 14 |",
    "  | June | 19 |",
    "",
  ].join("\n");

  async function bales(): Promise<string> {
    const file = written("Bales.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  const rowsOf = (file: string): string[] =>
    [...deckPart(file, "/ppt/slides/slide2.xml").matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].map(([tr]) =>
      [...tr.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1]).join(" | "),
    );

  it("writes a row typed with made-up anchors as a new row, and says so", async () => {
    const file = await bales();
    writeFileSync(slidePath(file, 2), slide(file).replace(/^( *\|.* June \|.*)$/mu, "$1\n  | {qq1rr2} July | {ss3tt4} 23 |\n  | {uu5vv6} August | 31 |"));
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(0);
    expect(text).not.toContain("Not written");
    expect(text).toContain("{qq1rr2} and {ss3tt4} are no anchors of this deck: read as a new row, whose cells get anchors of their own");
    expect(rowsOf(file)).toEqual(["Month | Bales", "May | 14", "June | 19", "July | 23", "August | 31"]);
    expect(slide(file)).toMatch(/\| \{(?!qq1rr2)[a-z0-9]+\} July \| \{(?!ss3tt4)[a-z0-9]+\} 23 \|/u);
  });

  it("reads a row whose anchors are mistyped as the row it was, with the words it has now", async () => {
    const file = await bales();
    const off = (l: string): string => l.replace(/\{([a-z0-9]{5})([a-z0-9])\}/gu, (_, a: string, b: string) => `{${a}${b === "q" ? "w" : "q"}}`).replace("19", "20");
    const was = /^ *\|.* June \|.*$/mu.exec(slide(file))?.[0] ?? "";
    writeFileSync(slidePath(file, 2), slide(file).replace(was, off(was)));
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(0);
    expect(text).not.toContain("row deleted");
    expect(rowsOf(file)).toEqual(["Month | Bales", "May | 14", "June | 20"]);
    expect(slide(file)).toContain(was.replace("19", "20"));
  });
});

describe("a sign that only looks like the folder's", () => {
  it("names a look-alike of ⍽ typed on a new line, and writes it as typed", async () => {
    const file = written("Coot nests.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const slide = [
      '# slide · layout "Title and Content"',
      "title: Coot nests",
      "content:",
      "  Nests counted at 5⍨m from the bank",
      "  Shallows at 12⍽°C",
    ];
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${slide.join("\n")}\n`);
    const first = await ao("save", file);
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace("12⍽°C", "13⍽°C"));
    const second = await ao("save", file);
    expect({
      named: first.text.includes(
        "- ⍨ (U+2368) in slides/02.md line 4: ao's mark for a no-break space is ⍽",
      ),
      kept: readFileSync(path, "utf8").includes("• Nests counted at 5⍨m from the bank\n"),
      again: second.text.includes("U+2368"),
    }).toEqual({ named: true, kept: true, again: false });
  });
});

describe("a new piece's line", () => {
  const BOX = "text box · x 0.90 y 2.00 w 11.50 h 1.00 · text 24 pt: Kittiwakes nested on the ledges.";

  async function deck(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    writeFileSync(join(`${file}.ao`, "slides", "02-seabirds.md"), '# slide · layout "Title Only"\ntitle: Seabird colony\n');
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  it("adds the piece of a new line headed by a made-up anchor, under an anchor of its own", async () => {
    const file = await deck("Seabird colony.pptx");
    pieceAdded(file, 2, `{qv7kx2} ${BOX}`);
    const saved = await ao("save", file);
    expect(saved.text).toContain('a text box added: "Kittiwakes nested on the ledges."');
    expect(saved.text).toContain("{qv7kx2} is no anchor of this deck: read as the name of a new piece, which gets an anchor of its own");
    expect(saved.exit).toBe(0);
    const shown = readFileSync(slidePath(file, 2), "utf8");
    expect(shown).toMatch(/^\{[a-z0-9]+\} text box · .*: Kittiwakes nested/mu);
    expect(shown).not.toContain("qv7kx2");
  });
});
