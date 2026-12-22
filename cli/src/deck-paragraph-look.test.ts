// A paragraph that states its own look, or a box that states none, is read as PowerPoint draws it.
import { readFileSync, writeFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { box, ink, said, withShapes } from "./testing/planted-deck.ts";

afterEach(removeCopies);

describe("stated by the paragraph", () => {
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
    it("is read in it over the shape's list style", async () => {
      const text = said(await withShapes(box(41, 2, 0.55, para("paragraph", LONG, SMALL), LIST)));
      expect(text).toMatch(/ · fits · autofit off · text 12 pt/u);
      expect(text).toContain("7A3B12 on F4EBDD");
      expect(text).not.toContain("0A5C36");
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
      ["gives another size", (t) => t.replace("text 12 pt", "text 15 pt"), / · text 15 pt.*\n.*Winch/u],
      [
        "keeps the look of a line moved to another box",
        (t) => {
          const line = /^ {2}\{\w+\} \*\*Winch greased\*\*\n/mu.exec(t)?.[0] ?? "";
          return t.replace(line, "").replace(/(^ {2}\{\w+\} ropes dry\n)/mu, `$1${line}`);
        },
        /text 12–18 pt.*\n.* Capstan oiled\n.* ropes dry\n.*\*\*Winch greased\*\*\n/u,
      ],
    ])("%s", async (_, change, shown) => {
      const now = await saidAfter(await boxes("paragraph, its run a language"), change);
      expect(now).toMatch(shown);
      expect(now).toBe(await saidAfter(await boxes("run"), change));
    });
  });
});

describe("stated nowhere", () => {
  const MAIN = "/ppt/presentation.xml" as PartName;

  const STYLE = /<p:defaultTextStyle>[\s\S]*<\/p:defaultTextStyle>/u;

  const line = (words: string, level = 0): string =>
    `<a:p>${level === 0 ? "" : `<a:pPr lvl="${level}"/>`}<a:r><a:rPr lang="en-US"/><a:t>${words}</a:t></a:r></a:p>`;

  const PLAIN = box(41, 2, 1.2, line("Cleat oiled") + line("hinges dry", 1));

  /** An XML part of the file at `path`. */
  function part(path: string, name: string): string {
    const opened = openPackage(new Uint8Array(readFileSync(path)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, name as PartName) : undefined;
    if (read?.ok !== true) throw new Error(`${name} does not read`);
    return read.xml.text;
  }

  describe("a free text box that states no colour", () => {
    it("is in the theme's text colour in a new deck, at each level", async () => {
      const file = await withShapes(PLAIN);
      const style = STYLE.exec(part(file, MAIN))?.[0] ?? "";
      const levels = [...style.matchAll(/<a:(lvl\dpPr)[\s\S]*?<\/a:\1>/gu)];
      expect(levels.map((m) => m[1])).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => `lvl${n}pPr`));
      for (const [xml] of levels)
        expect(xml).toContain('<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>');
      expect(said(file)).toMatch(/words (?!000000)[0-9A-F]{6} on F4EBDD/u);
    });
  });
});
