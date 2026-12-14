// Words a save colours because of the fill they sit on take the slide's text or background colour, whichever has the
// higher contrast on that fill, as a header a workbook save fills does: a badge's pill and an accent card on a dark
// slide in a deck whose second colour is a mid orange (white on it is 2.8 to 1, the deck's dark text 5.6), and a new
// table's header in a deck whose first colour is a pale amber (white 1.7 to 1).
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck, its theme's colours in `colours` changed on theme.md and saved, then `slides` added and saved. */
async function deckWith(
  colours: Readonly<Record<string, string>>,
  slides: readonly string[],
): Promise<string> {
  const file = written("Kites.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = join(`${file}.ao`, "theme.md");
  let text = readFileSync(theme, "utf8");
  for (const [slot, rgb] of Object.entries(colours))
    text = text.replace(new RegExp(`\\b${slot} [0-9A-F]{6}\\b`, "u"), `${slot} ${rgb}`);
  writeFileSync(theme, text);
  const first = await ao("save", file);
  if (first.exit !== 0) throw new Error(first.text);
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
    ]);
    const styles = partsText(file, /^\/ppt\/tableStyles\d*\.xml$/u);
    const head = /<a:firstRow><a:tcTxStyle\b[^>]*>(.*?)<\/a:tcTxStyle>/u.exec(styles)?.[1] ?? "";
    expect(/<a:schemeClr val="(\w+)"\/>$/u.exec(head)?.[1]).toBe("dk1");
  });
});
