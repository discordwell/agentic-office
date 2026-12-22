// Words a save colours because of the fill they sit on take the slide's text or background colour, whichever has the
// higher contrast on that fill, as a header a workbook save fills does: a badge's pill and an accent card on a dark
// slide in a deck whose second colour is a mid orange (white on it is 2.8 to 1, the deck's dark text 5.6), and a new
// table's header in a deck whose first colour is a pale amber (white 1.7 to 1). An accent the composer gives words for
// emphasis, such as a dark card's figure, keeps its colour only where it reads on the card at the words' size.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { pathsOf, readHost } from "@agentic-office/host/state";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { openDeckTurn } from "./deck/engine.ts";
import { aoPorts } from "./ports.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { withoutTableStyles } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/**
 * A new deck, its theme's colours in `colours` changed on theme.md and saved, then `slides` added and saved; `made`
 * changes the new file before its folder is read.
 */
async function deckWith(
  colours: Readonly<Record<string, string>>,
  slides: readonly string[],
  made: (bytes: Uint8Array) => Uint8Array = (b) => b,
): Promise<string> {
  const file = written("Kites.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  await ao("close", file);
  writeFileSync(file, made(new Uint8Array(readFileSync(file))));
  await ao("open", file);
  const theme = join(`${file}.ao`, "theme.md");
  let text = readFileSync(theme, "utf8");
  for (const [slot, rgb] of Object.entries(colours))
    text = text.replace(new RegExp(`\\b${slot} [0-9A-F]{6}\\b`, "u"), `${slot} ${rgb}`);
  writeFileSync(theme, text);
  const first = Object.keys(colours).length === 0 ? null : await ao("save", file);
  if (first !== null && first.exit !== 0) throw new Error(first.text);
  slides.forEach((s, i) => writeFileSync(join(`${file}.ao`, `slides/01${"abc"[i] ?? "z"}.md`), s));
  const second = await ao("save", file);
  if (second.exit !== 0) throw new Error(second.text);
  return file;
}

/** The saved deck's parts whose names `name` matches, as text. */
function partsText(file: string, name: RegExp): string {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!o.ok) throw new Error(o.refusal.reason);
  return packageParts(o.doc)
    .filter((p) => name.test(p.name))
    .map((p) => partXml(o.doc, p.name))
    .map((x) => (x?.ok === true ? x.xml.text : ""))
    .join("");
}

/** The theme colour each run of `words` on the saved deck's slides is set in; "none" for a run that sets none. */
function inksOf(file: string, words: string): string[] {
  const xml = partsText(file, /^\/ppt\/slides\/slide\d+\.xml$/u);
  return [...xml.matchAll(/<a:rPr\b[^>/]*>(.*?)<\/a:rPr><a:t>([^<]*)<\/a:t>/gu)]
    .filter((m) => m[2] === words)
    .map((m) => /<a:schemeClr val="(\w+)"/u.exec(m[1] ?? "")?.[1] ?? "none");
}

const ORANGE = { accent2: "ED7D31" };

describe("words a save draws on a fill", () => {
  it("on a badge's pill in the deck's second colour take the text colour, which reads on a mid orange", async () => {
    const file = await deckWith(ORANGE, [
      [
        '# slide · layout "Title Only"',
        "title: The kite season",
        "pieces · timeline",
        "  - heading: 2 May\n    text: Sleds out",
        "  - heading: 9 May\n    text: Darts out\n    tone: accent\n    badge: Launch day",
        "  - heading: 16 May\n    text: Gliders out",
        "",
      ].join("\n"),
    ]);
    expect(inksOf(file, "Launch day")).toEqual(["tx1"]);
  });

  it("on an accent card on a dark slide take the text colour, its figure and its words alike", async () => {
    const file = await deckWith(ORANGE, [
      [
        '# slide · layout "Closing"',
        "title: Fly with us",
        "content: pieces · row",
        "- stat: 64%\n  text: of kites flown twice\n  tone: accent",
        "- stat: 12\n  text: new kites this year",
        "",
      ].join("\n"),
    ]);
    expect({ stat: inksOf(file, "64%"), text: inksOf(file, "of kites flown twice") }).toEqual({
      stat: ["tx1"],
      text: ["tx1"],
    });
  });

  it("in a new table's header, in a table style the save writes, take dk1 on a pale first colour", async () => {
    const file = await deckWith({ accent1: "F2C14E" }, [
      [
        '# slide · layout "Title Only"',
        "title: Kite costs",
        "table · x 1.00 y 2.00 w 6.00 h 1.50",
        "  | Kite | Cost |",
        "  | Sled | 18 |",
        "",
      ].join("\n"),
    ], withoutTableStyles);
    const styles = partsText(file, /^\/ppt\/tableStyles\d*\.xml$/u);
    const head = /<a:firstRow><a:tcTxStyle\b[^>]*>(.*?)<\/a:tcTxStyle>/u.exec(styles)?.[1] ?? "";
    expect(/<a:schemeClr val="(\w+)"\/>$/u.exec(head)?.[1]).toBe("dk1");
  });
});

/** Office's theme's colours, and a theme of warm browns whose second colour is a dark teal. */
const OFFICE = {
  dk1: "000000",
  lt1: "FFFFFF",
  dk2: "44546A",
  lt2: "E7E6E6",
  accent1: "4472C4",
  accent2: "ED7D31",
};
const BROWNS = {
  dk1: "262222",
  dk2: "3A2E2A",
  lt2: "F5EEE8",
  accent1: "A63D2A",
  accent2: "2F6F8F",
};

const FUND = [
  '# slide · layout "Title and Content"',
  "title: The kite fund",
  "content: pieces · row",
  "- stat: 41%\n  text: of kites sold online\n  tone: dark",
  "- stat: 9\n  text: shops that stock them",
  "",
].join("\n");

// A dark card is filled tx2 and sets its figure, 28 pt or more in bold, in accent2: kept at 3 to 1 or more (WCAG 2's
// least for large text), else the ink textOn picks on tx2, bg1 in each theme here (lt1 on dk2 7.7 and 13.1).
describe("an accent the composer gives a dark card's figure", () => {
  it.each([
    ["Office's theme, accent2 on dk2 2.8 to 1", OFFICE, "bg1"],
    ["a theme of warm browns, 2.4 to 1", BROWNS, "bg1"],
    ["the starter's theme, 5.1 to 1", {}, "accent2"],
  ])("keeps its colour only where it reads on the card: %s", async (_name, colours, ink) => {
    const file = await deckWith(colours, [FUND]);
    expect(inksOf(file, "41%")).toEqual([ink]);
  });
});

// An accent card is filled accent1 and sets its label in a muted text colour, 1.9 to 1 on this teal; its chip and its
// circle were accent1 too, so neither was seen on it.
describe("an accent card on a light first colour", () => {
  it("draws its label in the ink that reads on it and its chip and circle in a colour that shows", async () => {
    const file = await deckWith({ accent1: "22AC9F" }, [
      [
        '# slide · layout "Title Only"',
        "title: Which kite to buy",
        "pieces · row",
        "- label: Sled\n  number: 1\n  heading: sold most\n  text: flown in any wind\n  chip: from 18\n  tone: accent",
        "- label: Dart\n  heading: sold least\n  text: flown in a strong wind",
        "",
      ].join("\n"),
    ]);
    expect({ accent: inksOf(file, "Sled"), plain: inksOf(file, "Dart") }).toEqual({ accent: ["tx1"], plain: ["tx1"] });
    const muted = partsText(file, /^\/ppt\/slides\/slide\d+\.xml$/u).split("<a:t>Sled</a:t>")[0]?.split("<a:rPr").at(-1) ?? "";
    expect(muted).not.toContain("<a:lum");
    const text = readFileSync(slidePath(file, 2), "utf8").split("\n");
    // Each stands right behind its words: the filled shape's line is the one before.
    const behind = (words: string): string => text[text.findIndex((l) => l.endsWith(words)) - 1] ?? "";
    expect([behind("**from 18**"), behind("**1**")].map((l) => / · fill (\w+)/u.exec(l)?.[1])).toEqual(["bg1", "bg1"]);
  });
});

/** The deck's last slide given a part of one table, `emphasis` its column marked with `badge`, by deck.shapes. */
async function tablePart(file: string, emphasis: string, badge: string): Promise<void> {
  const p = pathsOf(file);
  const host = readHost(p);
  if (host === null) throw new Error("the deck is not open");
  const ports = aoPorts({ PATH: "" });
  const t = openDeckTurn(p, host, ports);
  try {
    const read = await t.s.read({ slides: "1" }, t.call(), t.render);
    if ("outcome" in read || !("projection" in read)) throw new Error("the deck was not read");
    const { header, lines } = read.projection;
    const table = [
      ["Kite", "Sled", "Dart"],
      ["Price", "18", "26"],
    ];
    const out = await t.write("deck.shapes", {
      base: header.draft,
      ops: [{ add: lines.at(-1)?.anchor, parts: [{ table, emphasis, badge }] }],
    });
    if (out.outcome !== "applied") throw new Error(JSON.stringify(out.reason));
  } finally {
    await t.close();
    await ports.close();
  }
}

/** The theme colour a composed table cell's list style sets its badge's words in. */
function badgeInk(file: string): string | undefined {
  const xml = partsText(file, /^\/ppt\/slides\/slide\d+\.xml$/u);
  const level = /<a:lvl2pPr\b[^>]*><a:defRPr\b[^>]*cap="all"[^>]*>(.*?)<\/a:defRPr>/u.exec(xml);
  return /<a:schemeClr val="(\w+)"/u.exec(level?.[1] ?? "")?.[1];
}

// A composed table's emphasised column heads with a cell filled tx2, its badge above in accent2 where that reads on
// tx2 at the badge's size (WCAG 2), else in the ink textOn picks on tx2, bg1 in Office's theme (lt1 on dk2 7.7).
describe("an accent the composer gives a composed table's head badge", () => {
  it.each([
    ["Office's theme, accent2 on dk2 2.8 to 1", OFFICE, "bg1"],
    ["the starter's theme, 5.1 to 1", {}, "accent2"],
  ])("keeps its colour only where it reads on the head: %s", async (_name, colours, ink) => {
    const file = await deckWith(colours, [
      ['# slide · layout "Title Only"', "title: Kite prices", ""].join("\n"),
    ]);
    await tablePart(file, "Dart", "Best buy");
    expect(badgeInk(file)).toBe(ink);
  });
});
