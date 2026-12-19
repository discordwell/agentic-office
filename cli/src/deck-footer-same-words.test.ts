// deck.md's footer and a slide's own footer line changed to the same words in one save, beside titles and a bullet
// that change the same word: the save writes every line, the footer line as the deck's footer sets it, and a later
// save has nothing to write.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SLIDE = (title: string, point: string): string =>
  `# slide · layout "Title and Content"\ntitle: ${title}\ncontent:\n  ${point}\n`;

/** A new deck with two slides of its own and a footer, saved. */
async function newDeck(): Promise<string> {
  const file = written("Gannet tally.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE("Wk7 spindle tally", "Bobbins up in Wk7"));
  writeFileSync(join(`${file}.ao`, "slides/01b.md"), SLIDE("Wk7 at a glance", "Looms idle twice"));
  const at = join(`${file}.ao`, "deck.md");
  writeFileSync(
    at,
    readFileSync(at, "utf8").replace(/^footer: .*$/mu, "footer: Gannet Mills · Wk7 tally"),
  );
  await ao("save", file);
  return file;
}

/** `from` changed to `to` on deck.md's footer line and on every line of every slide file. */
function changedEverywhere(file: string, from: string, to: string): void {
  const dir = `${file}.ao`;
  const deck = join(dir, "deck.md");
  writeFileSync(
    deck,
    readFileSync(deck, "utf8").replace(/^footer: .*$/mu, (l) => l.replaceAll(from, to)),
  );
  for (const f of readdirSync(join(dir, "slides"))) {
    const text = readFileSync(join(dir, "slides", f), "utf8");
    writeFileSync(join(dir, "slides", f), text.replaceAll(from, to));
  }
}

/** The lines of every slide file that hold `words`. */
const holding = (file: string, words: string): string[] =>
  readdirSync(join(`${file}.ao`, "slides")).flatMap((f) =>
    readFileSync(join(`${file}.ao`, "slides", f), "utf8")
      .split("\n")
      .filter((l) => l.includes(words)),
  );

/** The saved deck's words: each slide's footer, and every text of its slides, layouts and masters. */
function wordsOf(file: string): { footers: string[]; texts: string[] } {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!o.ok) throw new Error(o.refusal.reason);
  const shapes = packageParts(o.doc)
    .filter((p) => /^\/ppt\/(slides|slideLayouts|slideMasters)\/\w+\.xml$/u.test(p.name))
    .flatMap((p) => {
      const x = partXml(o.doc, p.name);
      return (x?.ok === true ? x.xml.text : "").split("</p:sp>").map((s) => ({ part: p.name, s }));
    });
  const text = (s: string): string => [...s.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1]).join("");
  const footer = (x: { part: string; s: string }): boolean =>
    x.part.startsWith("/ppt/slides/") && /<p:ph type="ftr"/u.test(x.s);
  return {
    footers: shapes.filter(footer).map((x) => text(x.s)),
    texts: shapes.map((x) => text(x.s)).filter((w) => w !== ""),
  };
}

describe("the deck's footer and a slide's footer line set to the same words", () => {
  it("are written in one save with the other lines that change", async () => {
    const file = await newDeck();
    const footers = holding(file, "Gannet Mills · Wk7 tally").length;
    changedEverywhere(file, "Wk7", "Wk8");
    const save = await ao("save", file);
    const again = await ao("save", file);
    const words = wordsOf(file);
    expect({
      footers: footers > 1,
      exit: save.exit,
      notWritten: save.text.split("\n").filter((l) => /not written/iu.test(l)),
      again: again.text.split("\n")[0] ?? "",
      inFile: words.footers,
      changed: ["Wk8 spindle tally", "Bobbins up in Wk8", "Wk8 at a glance"].map((w) => words.texts.includes(w)),
      old: words.texts.filter((w) => w.includes("Wk7")),
    }).toEqual({
      footers: true,
      exit: 0,
      notWritten: [],
      again: expect.stringMatching(/^Nothing to save: /u),
      inFile: Array.from({ length: footers }, () => "Gannet Mills · Wk8 tally"),
      changed: [true, true, true],
      old: [],
    });
  });
});
