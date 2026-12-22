// What a deck's ⚑ lines ask of the agent: a change only where its own edit made what they name. On a deck as it was
// opened, a piece's own look or place is its author's, and no ⚑ offers to put it back; a ⚑ line deleted with the line
// it sits under asks for nothing; a free text box is measured against no class size, since captions, labels and big
// figures share that class; and a line that wrapped before the save, or one in pieces ao composed, takes no ⚑ for
// its length, which never asks for words to be cut; a ⚑ quotes words as the folder writes them.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BACK = "(delete this line to put it back)";
const offers = (text: string): string[] =>
  text.split("\n").filter((l) => l.trim().startsWith("⚑") && l.endsWith(BACK));

const THEME = {
  name: "Office",
  colors: {
    dk1: "000000",
    lt1: "FFFFFF",
    dk2: "44546A",
    lt2: "E7E6E6",
    accent1: "4472C4",
    accent2: "ED7D31",
    accent3: "A5A5A5",
    accent4: "FFC000",
    accent5: "5B9BD5",
    accent6: "70AD47",
    hlink: "0563C1",
    folHlink: "954F72",
  },
  major: "Calibri Light",
  minor: "Calibri",
} as const;

/** One slide whose content placeholder its author narrowed to make room for a card beside it. */
const narrowed = (): Uint8Array =>
  writePptx({
    title: "Cider press",
    theme: THEME,
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title and Content",
        pieces: [
          {
            kind: "shape",
            name: "Title 1",
            ph: { type: "title", idx: 0 },
            body: { paras: [{ runs: [{ text: "Hollowmere press, first week" }] }] },
          },
          {
            kind: "shape",
            name: "Content 2",
            ph: { type: "obj", idx: 1 },
            box: box(0.92, 2.0, 5.5, 4.76),
            body: {
              paras: [
                {
                  runs: [{ text: "Apples pressed over six days by the whole crew at the far barn" }],
                },
                { runs: [{ text: "Two presses shared by the crew" }] },
              ],
            },
          },
          {
            kind: "shape",
            name: "Rounded Rectangle 3",
            geom: "roundRect",
            box: box(7.0, 2.4, 4.4, 2.2),
            fill: { slot: "accent1" },
            body: { paras: [{ runs: [{ text: "312 crates", size: 28, bold: true }] }] },
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

describe("a deck as it was opened", () => {
  it("offers to put back no piece's look or place, and a ⚑ line deleted there changes nothing", async () => {
    const file = written("Press.pptx", narrowed());
    await ao("open", file);
    const path = slidePath(file, 1);
    const opened = readFileSync(path, "utf8");
    writeFileSync(
      path,
      opened
        .split("\n")
        .filter((l) => !l.trim().startsWith("⚑ "))
        .join("\n"),
    );
    await ao("save", file);
    const now = await reread(file, 1);
    expect({
      offers: offers(opened),
      width: /\} content · x 0\.92 y 2\.00 w 5\.50 /u.test(now),
      over: now.includes("overlapping"),
    }).toEqual({ offers: [], width: true, over: false });
  });
});

/** A new deck whose slides are `slides`, each file's text in order, saved; the deck's path. */
async function made(name: string, slides: readonly string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  slides.forEach((s, i) =>
    writeFileSync(join(`${file}.ao`, "slides", `${String(i + 2).padStart(2, "0")}.md`), s),
  );
  const save = await ao("save", file);
  if (save.exit !== 0) throw new Error(save.text);
  return file;
}

/** Slide n's file with `edit` applied to its lines, saved: the receipt and the file after. */
async function saved(
  file: string,
  n: number,
  edit: (lines: string[]) => string[],
): Promise<{ receipt: string; now: string }> {
  const path = slidePath(file, n);
  writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
  const receipt = (await ao("save", file)).text;
  return { receipt, now: readFileSync(path, "utf8") };
}

describe("a ⚑ line deleted with the line it sits under", () => {
  it("leaves the look the agent set on the rest of its box", async () => {
    const file = await made("Tally.pptx", [
      [
        '# slide · layout "Title and Content"',
        "title: Crates by row",
        "content:",
        "  • Pellam rows gave 41 crates",
        "  • Corve rows gave 17 crates",
        "  • Wistow rows gave 9 crates",
        "  • Garnock rows gave 3 crates",
        "",
      ].join("\n"),
    ]);
    await saved(file, 2, (ls) =>
      ls.map((l) =>
        /^\{[a-z0-9]+\} content · /u.test(l)
          ? l.replace(/( · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+).*$/u, "$1 · text 18 pt")
          : l,
      ),
    );
    const { receipt } = await saved(file, 2, (ls) => {
      const at = ls.findIndex((l) => l.includes("Garnock rows"));
      const flag = ls[at + 1]?.trim().startsWith("⚑") === true ? 2 : 1;
      return [...ls.slice(0, at), ...ls.slice(at + flag)];
    });
    const now = await reread(file, 2);
    expect({
      put: receipt.includes("put back"),
      gone: now.includes("Garnock"),
      size: /\} content · [^\n]*text 18 pt/u.test(now),
    }).toEqual({ put: false, gone: false, size: true });
  });
});

describe("a free text box", () => {
  it("is measured against no size of the deck's big figures", async () => {
    const figure = (n: number): string =>
      [
        '# slide · layout "Title Only"',
        `title: Share ${n}`,
        `text box · x 0.90 y 2.10 w 11.50 h 3.00 · text 110 pt: ${n}7%`,
        "",
      ].join("\n");
    const file = await made("Loam.pptx", [figure(2), figure(3), figure(4)]);
    const { receipt, now } = await saved(file, 2, (ls) => [
      ...ls,
      "text box · x 0.90 y 5.30 w 11.50 h 1.20 · text 20 pt: Orders sent within a week, up from 19% last spring.",
    ]);
    expect({
      receipt: receipt.includes("class text is"),
      slide: now.includes("class text is"),
    }).toEqual({ receipt: false, slide: false });
  });

  it("left as it was gains no ⚑ when other boxes are set to one size", async () => {
    const small = (n: number): string =>
      [
        '# slide · layout "Title Only"',
        `title: Hive check ${n}`,
        `text box · x 0.80 y 2.00 w 6.00 h 1.00 · text ${n + 8} pt: Frames looked at: ${n * 3}`,
        `text box · x 0.80 y 6.00 w 6.00 h 0.40 · text ${n + 8} pt: From the keeper's log, week ${n}`,
        "",
      ].join("\n");
    const file = await made("Hives.pptx", [
      small(2),
      small(3),
      small(4),
      small(5),
      [
        '# slide · layout "Title Only"',
        "title: Next visits",
        "text box · x 0.80 y 2.00 w 3.50 h 2.00 · text 16 pt: Hive A: a new queen in May",
        "text box · x 4.80 y 2.00 w 3.50 h 2.00 · text 16 pt: Hive B: add a box",
        "",
      ].join("\n"),
    ]);
    const flags = (): string[] =>
      readFileSync(slidePath(file, 6), "utf8")
        .split("\n")
        .filter((l) => l.trim().startsWith("⚑"));
    const before = flags();
    for (const n of [2, 3, 4, 5])
      await saved(file, n, (ls) => ls.map((l) => l.replace(/ · text 1[0-3] pt/u, " · text 14 pt")));
    expect(flags()).toEqual(before);
  });
});

const LONG =
  "The retaining wall along the lower terrace (700 mm thick) leaves a 350 mm drainage gap behind it there";

describe("a line's length", () => {
  it("takes no ⚑ where the line already took two lines before the save", async () => {
    const file = await made("Terrace.pptx", [
      [
        '# slide · layout "Title and Content"',
        "title: Chosen scheme",
        "content:",
        "  • Paths on both terraces, the shed by the west gate",
        "  • The lower terrace is 40 m wide with no posts",
        `  • ${LONG}`,
        "  • Ponds on the south shelf, clear of the brook",
        "",
      ].join("\n"),
    ]);
    await ao("close", file);
    await ao("open", file);
    const { receipt, now } = await saved(file, 2, (ls) =>
      ls.map((l) => l.replace("(700 mm thick)", "(1,150 mm thick)")),
    );
    expect({
      receipt: receipt.includes("takes 2 lines"),
      slide: now.includes("takes 2 lines"),
    }).toEqual({ receipt: false, slide: false });
  });

  it("takes no ⚑ in pieces ao composed itself", async () => {
    const file = await made("Wexcombe.pptx", [
      [
        '# slide · layout "Title and Content"',
        "title: How the rollout runs",
        "content: pieces · timeline",
        "- heading: 3 March 2031",
        "  text: Council picks the supplier",
        "- heading: 17 March 2031",
        "  text: Terms agreed",
        "- heading: 2 April 2031",
        "  text: Fitting and record move begin",
        "- heading: 20 May 2031",
        "  text: Wardens and yard leads trained",
        "- heading: 9 June 2031",
        "  text: Brimble and Lusk yards go live",
        "- heading: 7 July 2031",
        "  text: Tadley and Hesk yards go live",
        "",
      ].join("\n"),
      [
        '# slide · layout "Title and Content"',
        "title: What changed at Brimble yard",
        "content: pieces · row",
        "- label: Loads per warden per day",
        "  stat: 6.2",
        "  text: Trial, autumn 2030. Before (summer 2030): 5.1",
        "- label: First-lift rate",
        "  stat: 88%",
        "  text: Trial, autumn 2030. Before (summer 2030): 79%",
        "- label: Idle hours per warden per week",
        "  stat: 3.4",
        "  text: Trial, autumn 2030. Before (summer 2030): 6.0",
        "",
      ].join("\n"),
    ]);
    const files = [2, 3].map((n) => readFileSync(slidePath(file, n), "utf8"));
    expect(files.map((t) => t.includes("where every other line in its box"))).toEqual([
      false,
      false,
    ]);
  });

  it("asks for no words to be cut where a new line wraps among one-line siblings", async () => {
    const file = await made("Shed.pptx", [
      [
        '# slide · layout "Title and Content"',
        "title: Shed risks",
        "content:",
        "  • Rain gets in",
        "  • Door sticks",
        "  • Lock is old",
        "",
      ].join("\n"),
    ]);
    const { now } = await saved(file, 2, (ls) =>
      ls.flatMap((l) =>
        l.includes("Lock is old") ? [l, l.replace(/\{[a-z0-9]+\} • Lock is old/u, `• ${LONG}`)] : [l],
      ),
    );
    const flag = now.split("\n").find((l) => l.includes("takes 2 lines")) ?? "";
    expect({
      flagged: flag !== "",
      cut: /match their length|put the detail in the notes|fewer words/u.test(flag),
    }).toEqual({ flagged: true, cut: false });
  });
});

describe("a ⚑ line's quoted words", () => {
  it("are written as the folder writes them, a no-break space as ⍽", async () => {
    const file = await made("Kiln door.pptx", [
      [
        '# slide · layout "Title and Content"',
        "title: Firing plan",
        "content:",
        "  • Glaze trials in the small kiln first",
        "  • Two loads a week through March",
        "  • Cone 6 for every load",
        "",
      ].join("\n"),
    ]);
    const seal =
      "The long kiln door seal (1,150⍽mm wide) leaves a 35⍽mm gap at the hinge that the fitters will close next spring";
    const { now } = await saved(file, 2, (ls) =>
      ls.flatMap((l) => (l.includes("Two loads") ? [l, `  • ${seal}`] : [l])),
    );
    const flag = now.split("\n").find((l) => l.includes('⚑ "The long kiln')) ?? "";
    expect({ sign: flag.includes("1,150⍽mm wide"), raw: flag.includes("\u00a0") }).toEqual({
      sign: true,
      raw: false,
    });
  });
});
