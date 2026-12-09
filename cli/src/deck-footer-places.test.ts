// deck.md's footer line on decks ao did not make: it changes the words of the footers the slides show; a slide that
// shows none stays without one; a deck none of whose slides shows a footer has no footer place, and the line is not
// written, with what to write instead. Decks from python-pptx's (testing/python-pptx-notes.py:
// a title slide, two "Title and Content" slides and a "Title Only" one, no slide with a footer), their footer
// placeholders taken off or put on as other tools write them. Expected values are the rule's: which slides show the
// words, deck.md's line, and the file's bytes.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import type { DeckModel } from "@agentic-office/service/core/pml";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const FIXTURE = readFileSync(join(import.meta.dirname, "testing/python-pptx-notes.pptx"));
const WORDS = "Board pack, 11 March";

/** Each `<p:sp>` of a part that is a footer placeholder. */
const footers = (xml: string): string[] =>
  [...xml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/gu)]
    .map((m) => m[0])
    .filter((sp) => /<p:ph [^>]*type="ftr"/u.test(sp));

const layout = (d: DeckModel, name: string) =>
  d.masters.flatMap((m) => m.layouts).find((l) => l.name === name);

/** No footer placeholder on the master or any layout. */
const noPlace = (): Uint8Array =>
  partsRewritten(
    FIXTURE,
    (d) =>
      d.masters
        .flatMap((m) => [m, ...m.layouts])
        .filter((x) => x.placeholders.some((p) => p.type === "ftr"))
        .map((x) => x.part),
    (xml) => footers(xml).reduce((x, sp) => x.replace(sp, ""), xml),
  );

/**
 * "Title Only" with no footer placeholder; each "Title and Content" slide showing "Kitchen ops, March" in its layout's
 * footer placeholder (idx 11), as python-pptx writes a placeholder; the title slide showing none, though its layout
 * has one.
 */
const someShown = (): Uint8Array =>
  partsRewritten(
    FIXTURE,
    (d) => {
      const content = layout(d, "Title and Content");
      const idx = content?.placeholders.find((p) => p.type === "ftr")?.idx;
      if (idx !== 11) throw new Error(`the layout's footer placeholder is idx ${String(idx)}`);
      const only = layout(d, "Title Only");
      return [
        ...(only === undefined ? [] : [only.part]),
        ...d.slides.filter((s) => s.layout === content?.part).map((s) => s.part),
      ];
    },
    (xml) => {
      const own = footers(xml)[0];
      if (own !== undefined) return xml.replace(own, "");
      const sp =
        '<p:sp><p:nvSpPr><p:cNvPr id="90" name="Footer Placeholder 89"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ftr" sz="quarter" idx="11"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Kitchen ops, March</a:t></a:r></a:p></p:txBody></p:sp>';
      return xml.replace("</p:spTree>", `${sp}</p:spTree>`);
    },
  );

/** The deck opened, its footer line written and saved: the receipt, each slide's footers, deck.md's line. */
async function footerWritten(bytes: Uint8Array) {
  const file = written("Theirs.pptx", bytes);
  await ao("open", file);
  const at = join(`${file}.ao`, "deck.md");
  writeFileSync(at, readFileSync(at, "utf8").replace(/^footer:.*$/mu, `footer: ${WORDS}`));
  const saved = await ao("save", file);
  return { file, saved, shown: shownOn(file, 4), line: footerLine(file) };
}

const shownOn = (file: string, n: number): string[][] =>
  Array.from({ length: n }, (_, i) =>
    readFileSync(slidePath(file, i + 1), "utf8")
      .split("\n")
      .filter((l) => /^\{[a-z0-9]+\} footer · /u.test(l))
      .map((l) => l.replace(/^.*: /u, "")),
  );
const footerLine = (file: string): string =>
  /^footer:.*$/mu.exec(readFileSync(join(`${file}.ao`, "deck.md"), "utf8"))?.[0] ?? "";

describe("deck.md's footer line on a deck ao did not make", () => {
  it("is a line not written where the deck has no footer place, saying what to write instead", async () => {
    const bytes = noPlace();
    const { file, saved, line } = await footerWritten(bytes);
    expect({
      exit: saved.exit,
      named: new RegExp(
        `^- deck\\.md line \\d+: footer set to "${WORDS}"\\. Not written: the deck has no footer place: no layout holds a footer placeholder.*expected the words in a text box`,
        "mu",
      ).test(saved.text),
      unchanged: Buffer.compare(readFileSync(file), Buffer.from(bytes)) === 0,
      line,
    }).toEqual({ exit: 1, named: true, unchanged: true, line: `footer: ${WORDS}` });
  });

  it("changes the words of the footers the slides show, and a slide that shows none stays without one", async () => {
    const { saved, shown, line } = await footerWritten(someShown());
    expect({ exit: saved.exit, shown, line }).toEqual({
      exit: 0,
      shown: [[], [WORDS], [], [WORDS]],
      line: `footer: ${WORDS}`,
    });
  });

  it("is a line not written where no slide shows a footer, though the layouts hold its place", async () => {
    const { file, saved, shown, line } = await footerWritten(FIXTURE);
    expect({
      exit: saved.exit,
      named: new RegExp(
        `^- deck\\.md line \\d+: footer set to "${WORDS}"\\. Not written: the deck has no footer place: no slide shows a footer.*expected the words in a text box`,
        "mu",
      ).test(saved.text),
      unchanged: Buffer.compare(readFileSync(file), FIXTURE) === 0,
      shown,
      line,
    }).toEqual({
      exit: 1,
      named: true,
      unchanged: true,
      shown: [[], [], [], []],
      line: `footer: ${WORDS}`,
    });
  });
});
