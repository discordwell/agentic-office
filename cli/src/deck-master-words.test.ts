// Words and pictures the layouts draw on their slides are one line each, changed or taken off every layout at once.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { PieceModel } from "@agentic-office/service/core/pml";
import { afterAll, beforeEach, describe, expect, test } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { drawnDeck } from "./testing/drawn-deck.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile, oldDeck, partTexts } from "./testing/like-deck.ts";

describe("words", () => {
  afterAll(removeCopies);

  const masterMd = (file: string): string => join(`${file}.ao`, "master.md");

  const read = (file: string): string => readFileSync(masterMd(file), "utf8");

  /** A box on a layout, two paragraphs in it, the first in two runs of their own look. */
  const NOTE = `<p:sp><p:nvSpPr><p:cNvPr id="801" name="Note"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="3657600" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-GB" b="1"/><a:t>Internal</a:t></a:r><a:r><a:rPr lang="en-GB" i="1"/><a:t> until May</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-GB"/><a:t>Quay office</a:t></a:r></a:p></p:txBody></p:sp>`;

  /** The old deck with that box on its first two layouts. */
  async function opened(): Promise<string> {
    const bytes = partsRewritten(
      oldDeck(),
      (d) => (d.masters[0]?.layouts ?? []).slice(0, 2).map((l) => l.part),
      (xml) => xml.replace(/<p:sp>/u, `${NOTE}<p:sp>`),
    );
    const file = written("Ferries.pptx", bytes);
    expect(await ao("open", file)).toMatchObject({ exit: 0 });
    return file;
  }

  /** master.md written with `from` as `to`, and saved. */
  async function saved(file: string, from: string | RegExp, to: string): Promise<string> {
    const was = read(file);
    expect(was).toMatch(from);
    writeFileSync(masterMd(file), was.replace(from, to));
    const r = await ao("save", file);
    expect(r).toMatchObject({ exit: 0 });
    return r.text;
  }

  const layouts = (file: string): string[] =>
    [...partTexts(file)].flatMap(([name, text]) => (/\/slideLayouts\/[^/]+$/u.test(name) ? [text] : []));

  test("a text two layouts draw is one line, and new words go on both in the look of those they replace", async () => {
    const file = await opened();
    expect(read(file)).toMatch(/^\{\w+\} words on the layouts "Title Slide", "Title and Content": Internal until May$/mu);
    const text = await saved(file, "Internal until May", "Internal until June");
    expect(text).toMatch(/words: "Internal until June"/u);
    const now = layouts(file).filter((t) => t.includes("Quay office"));
    expect(now).toHaveLength(2);
    for (const t of now) expect(t).toContain('b="1"/><a:t>Internal</a:t></a:r><a:r><a:rPr lang="en-GB" i="1"/><a:t> until June</a:t>');
    expect(read(file)).toContain("Internal until June");
  });

  test("a line deleted takes its words off every layout and leaves the box and its other words", async () => {
    const file = await opened();
    await saved(file, /^\{\w+\} words on [^\n]*: Internal until May\n/mu, "");
    const now = layouts(file).filter((t) => t.includes("Quay office"));
    expect(now).toHaveLength(2);
    for (const t of now) {
      expect(t).not.toContain("until May");
      expect(t).toContain('name="Note"');
    }
  });
});

describe("pictures", () => {
  afterAll(removeCopies);

  const LINE = /^\{[a-z0-9]+\} picture "Mark" on the layouts "[^\n]+$/mu;

  const ALT = "  alt: Ring on a wine square";

  describe("a picture the layouts draw", () => {
    let file = "";
    beforeEach(async () => {
      file = freeFile("Hives.pptx");
      expect(await ao("new", file, "--like", written("Loom.pptx", drawnDeck()))).toMatchObject({ exit: 0 });
      writeFileSync(join(`${file}.ao`, "slides", "01.md"), '# slide · layout "Title and table"\ntitle: Honey by hive\n');
      expect(await ao("save", file)).toMatchObject({ exit: 0 });
    });
    const md = (): string => join(`${file}.ao`, "master.md");
    const text = (): string => readFileSync(md(), "utf8");
    const line = (): string => LINE.exec(text())?.[0] ?? "";
    /** Each layout's pictures, those of a layout that draws none left out. */
    const drawn = (): PieceModel[][] =>
      savedDeck(file).deck.masters.flatMap((m) => m.layouts.map((l) => l.shapes.filter((p) => p.kind === "picture"))).filter((ps) => ps.length > 0);
    const save = async (): Promise<string> => {
      const r = await ao("save", file);
      expect(r).toMatchObject({ exit: 0 });
      return r.text;
    };

    test("takes another alt text and keeps its image", async () => {
      const was = drawn();
      writeFileSync(md(), text().replace(ALT, "  alt: Hill apiary"));
      await save();
      expect(drawn().map((ps) => ps.map((p) => [p.alt, p.picture?.media]))).toEqual(was.map((ps) => ps.map((p) => ["Hill apiary", p.picture?.media])));
    });

    test("comes off every layout with its line, and its image out of the file", async () => {
      writeFileSync(md(), text().replace(`${line()}\n${ALT}\n`, ""));
      expect(await save()).toContain("taken off the layouts that draw it");
      expect(drawn()).toEqual([]);
      expect([...partTexts(file).keys()].filter((n) => n.includes("/media/"))).toEqual([]);
      expect(text()).not.toMatch(LINE);
    });
  });
});
