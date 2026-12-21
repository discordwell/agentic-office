// PowerPoint draws a paragraph's text in the size, colour and bold its own a:pPr states (a:defRPr) where its runs state
// none, over the shape's list style; a run's own size wins, and the paragraph's colour then still holds. So ao reads
// such text, and what a save writes beside it or on it, as it reads the same words whose runs state that look.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const emu = (inches: number): number => Math.round(inches * 914_400);
const ink = (rgb: string): string => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;

interface Look {
  readonly sz?: number;
  readonly b?: true;
  readonly rgb?: string;
}
const props = (tag: string, l: Look, lang = ""): string =>
  `<a:${tag}${lang}${l.sz === undefined ? "" : ` sz="${l.sz}"`}${l.b === true ? ' b="1"' : ""}>${l.rgb === undefined ? "" : ink(l.rgb)}</a:${tag}>`;

/** Where a paragraph states its look: on the paragraph, its run stating nothing or a language only, or on the run. */
type On = "paragraph" | "paragraph, its run a language" | "run";
const LANG = ' lang="en-US"';

/** A paragraph of `words` in `look`, stated where `on` says; what `own` holds stands on its run either way. */
function para(on: On, words: string, look: Look, own: Look = {}): string {
  const lang = on === "paragraph" ? "" : LANG;
  if (on === "run")
    return `<a:p><a:r>${props("rPr", { ...look, ...own }, lang)}<a:t>${words}</a:t></a:r></a:p>`;
  const run = lang === "" && Object.keys(own).length === 0 ? "" : props("rPr", own, lang);
  return `<a:p><a:pPr>${props("defRPr", look)}</a:pPr><a:r>${run}<a:t>${words}</a:t></a:r></a:p>`;
}

const LIST = `<a:lstStyle><a:lvl1pPr>${props("defRPr", { sz: 2800, rgb: "0A5C36" })}</a:lvl1pPr></a:lstStyle>`;
/** A text box 5 in wide on a pale fill of its own, holding the paragraphs. */
const box = (id: number, y: number, h: number, paras: string, list = "<a:lstStyle/>"): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Note ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(1)}" y="${emu(y)}"/><a:ext cx="${emu(5)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ink("F4EBDD")}</p:spPr><p:txBody><a:bodyPr wrap="square"><a:noAutofit/></a:bodyPr>${list}${paras}</p:txBody></p:sp>`;

const TITLE_ONLY = '# slide · layout "Title Only"\ntitle: Evening round\n';

/** A new deck whose second slide is `slide` with its XML rewritten by `to`, opened. */
async function deckOf(to: (xml: string) => string, slide = TITLE_ONLY): Promise<string> {
  const made = written("Round.pptx", new Uint8Array());
  rmSync(made);
  await ao("new", made);
  writeFileSync(join(`${made}.ao`, "slides/01a.md"), slide);
  if ((await ao("save", made)).exit !== 0) throw new Error("the slide was not added");
  const bytes = partsRewritten(
    new Uint8Array(readFileSync(made)),
    (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
    to,
  );
  const file = written("Round again.pptx", bytes);
  if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
  return file;
}
const withShapes = (shapes: string): Promise<string> =>
  deckOf((xml) => xml.replace("</p:spTree>", `${shapes}</p:spTree>`));

/** What the folder says of slide 2 and of the deck's usual colours, its anchors left out. */
function said(file: string): string {
  const usual = readFileSync(join(`${file}.ao`, "deck.md"), "utf8").match(/^A text piece's words .*$/mu);
  const slide = readFileSync(slidePath(file, 2), "utf8");
  return `${usual?.[0] ?? ""}\n${slide}`.replace(/\{\w+\}/gu, "{}");
}

/** What a copy of the deck opened afresh says once `change` rewrote slide 2's file and a save wrote it. */
async function saidAfter(file: string, change: (text: string) => string): Promise<string> {
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  const next = change(text);
  expect(next, "the line the change rewrites").not.toBe(text);
  writeFileSync(path, next);
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  const copy = copied(file, "Copy.pptx");
  await ao("open", copy);
  return said(copy);
}

const SMALL = { sz: 1200, rgb: "7A3B12" } as const;
const HEAD = { ...SMALL, b: true } as const;
const LONG = "winch greased, capstan oiled, gate shut by dusk and gauge read at noon";

describe("text whose look stands on its paragraph", () => {
  it.each<On>(["paragraph", "paragraph, its run a language"])("is read in it: %s", async (on) => {
    const text = said(await withShapes(box(41, 2, 0.55, para(on, LONG, HEAD))));
    expect(text).toMatch(/text box .* · fits · autofit off · text 12 pt/u);
    expect(text).toContain(`**${LONG}**`);
    expect(text).toContain("7A3B12 on F4EBDD");
  });

  it("is read in it over the shape's list style", async () => {
    const text = said(await withShapes(box(41, 2, 0.55, para("paragraph", LONG, SMALL), LIST)));
    expect(text).toMatch(/ · fits · autofit off · text 12 pt/u);
    expect(text).toContain("7A3B12 on F4EBDD");
    expect(text).not.toContain("0A5C36");
  });

  it("takes a run's own size, and still the paragraph's colour", async () => {
    const text = said(
      await withShapes(box(41, 2, 0.6, para("paragraph", "gate shut", SMALL, { sz: 1600 }), LIST)),
    );
    expect(text).toContain("text 16 pt");
    expect(text).toContain("7A3B12 on F4EBDD");
  });
});

/** A box of three lines, the first bold, and a box of one line in the deck's own look, their looks stated `on`. */
const boxes = (on: On): Promise<string> =>
  withShapes(
    box(
      41,
      2,
      1.4,
      para(on, "Winch greased", HEAD) + para(on, "gate shut by dusk", SMALL) + para(on, "gauge read", SMALL),
    ) + box(42, 4, 1.4, para("run", "Capstan oiled", {}) + para("run", "ropes dry", {})),
  );

describe("an edit of text whose look stands on its paragraph", () => {
  it.each<[string, (text: string) => string, RegExp]>([
    [
      "keeps the look of a reworded line and gives it to a line written beside it",
      (t) => t.replace("by dusk", "by noon").replace(/( gauge read)\n/u, "$1\n  gauge read twice\n"),
      /text 12 pt.*\n.*\*\*Winch greased\*\*\n.* gate shut by noon\n.* gauge read\n.* gauge read twice\n/u,
    ],
    [
      "gives a line written under a bold one its size and colour, and no bold",
      (t) => t.replace(/(Winch greased\*\*)\n/u, "$1\n  by the lower crew\n"),
      /text 12 pt.*\n.*\*\*Winch greased\*\*\n\s+\{\} by the lower crew\n/u,
    ],
    ["takes the bold off", (t) => t.replace("**Winch greased**", "Winch greased"), /\} Winch greased\n/u],
    ["gives another size", (t) => t.replace("text 12 pt", "text 15 pt"), / · text 15 pt.*\n.*Winch/u],
    [
      "gives another colour",
      (t) => t.replace("words 7A3B12 on F4EBDD", "words 0A5C36 on F4EBDD"),
      /0A5C36 on F4EBDD/u,
    ],
    [
      "keeps the look of a line moved to another box",
      (t) => {
        const line = /^ {2}\{\w+\} \*\*Winch greased\*\*\n/mu.exec(t)?.[0] ?? "";
        return t.replace(line, "").replace(/(^ {2}\{\w+\} ropes dry\n)/mu, `$1${line}`);
      },
      /text 12 pt.*\n.* Capstan oiled\n.* ropes dry\n.*\*\*Winch greased\*\*\n/u,
    ],
  ])("%s", async (_, change, shown) => {
    const now = await saidAfter(await boxes("paragraph, its run a language"), change);
    expect(now).toMatch(shown);
    expect(now).toBe(await saidAfter(await boxes("run"), change));
  });
});
