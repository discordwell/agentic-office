// A deck's folder is the same after a close and an open, or an undo, and a file by another program is read as one of
// ao's own.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { versionAt } from "@agentic-office/host/door";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterAll, afterEach, describe, expect, it, test } from "vitest";
import { aoServer } from "./mcp.ts";
import { ao, edit, notesOf, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, ruleRowOn } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { deckOf } from "./testing/foot.ts";
import { framedSquarePng } from "./testing/png.ts";
import { type Naming, partsOf, renamePrefixes } from "./testing/prefixes.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

describe("the same files and anchors", () => {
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
});

describe("kept outside the folder", () => {
  afterEach(removeCopies);

  const TITLE = /^\{[a-z0-9]+\} title\b.*: /u;

  const WORDS = ": Words the agent wrote";

  const retitled = (l: string): string => `${l.split(": ")[0] ?? ""}${WORDS}`;

  const SAVED = { head: "Saved Deck.pptx: 1 change written.", inFile: true };

  /** The map kept for a deck's version removed, as the store's pruning or a temp-folder cleaner leaves it. */
  const dropKeptMap = (version: string): void =>
    rmSync(join(tmpdir(), "ao-anchors", `${version}.json`), { force: true });

  /** briefing.3, which no other test opens: removing its kept map leaves every other test's alone. */
  const bytes = (): Uint8Array => generatedDeck("briefing.3");

  /** A folder of briefing.3 laid out from the map an earlier open of the same bytes kept, by `open`. */
  async function openedFromKeptMap(
    open: (file: string) => Promise<unknown> = (f) => ao("open", f),
  ): Promise<string> {
    await ao("open", written("Deck.pptx", bytes()));
    const file = written("Deck.pptx", bytes());
    await open(file);
    return file;
  }

  /** Slide 2's title changed and saved by `save` once the kept map is gone: the save's head and the file's words. */
  async function savedWithoutKeptMap(
    file: string,
    save: (file: string) => Promise<{ readonly text: string }> = (f) => ao("save", f),
  ): Promise<{ head: string | undefined; inFile: boolean }> {
    dropKeptMap(versionAt(file));
    edit(file, 2, TITLE, retitled);
    const head = (await save(file)).text.split("\n")[0];
    return { head, inFile: (await reread(file, 2)).includes(WORDS) };
  }

  /** The anchors the folder's slide files are named by and name. */
  function anchorsOf(file: string): string[] {
    const dir = join(`${file}.ao`, "slides");
    return readdirSync(dir)
      .flatMap((n) => [n, ...(readFileSync(join(dir, n), "utf8").match(/\{[a-z0-9]+\}/gu) ?? [])])
      .sort();
  }

  describe("a deck folder laid out from a kept anchor map keeps its anchors once that map is gone", () => {
    it("saves a file closed and opened again", async () => {
      const file = written("Deck.pptx", bytes());
      await ao("open", file);
      await ao("close", file);
      await ao("open", file);
      expect(await savedWithoutKeptMap(file)).toEqual(SAVED);
    });

    it("saves through ao mcp a file ao mcp opened", async () => {
      const s = aoServer({ PATH: "" });
      try {
        const file = await openedFromKeptMap((f) => s.service.call("open", { path: f }));
        const saved = await savedWithoutKeptMap(file, (f) => s.service.call("save", { path: f }));
        expect(saved).toEqual(SAVED);
      } finally {
        await s.close();
      }
    });

    it("lays the folder out again with the same anchors when ao undo takes a save back", async () => {
      const file = await openedFromKeptMap();
      const [before, opened] = [anchorsOf(file), versionAt(file)];
      edit(file, 2, TITLE, retitled);
      await ao("save", file);
      dropKeptMap(opened);
      const undo = await ao("undo", file);
      expect({ exit: undo.exit, anchors: anchorsOf(file) }).toEqual({ exit: 0, anchors: before });
    });
  });
});

describe("other names for the namespaces", () => {
  afterEach(removeCopies);

  const SLIDES = [
    [
      '# slide · layout "Title and Content"',
      "title: Kiln loads",
      "content: table",
      "  | Kiln | Loads |",
      "  | North | 12 |",
      "  | South | 9 |",
      "notes:",
      "  Read the totals out",
    ],
    [
      '# slide · layout "Title and Content"',
      "title: Loads by week",
      "content: chart column",
      "  title: Loads",
      "  categories: May · June",
      '  series "North": 3 · 5',
      "  alt: Loads of the north kiln in May and June",
    ],
    [
      '# slide · layout "Title Only"',
      "title: From clay to shelf",
      "pieces · row · x 1.00 y 2.00 w 6.60 h 1.00",
      "  - heading: Dry",
      "  - heading: Fire",
      "text box · x 1.00 y 4.00 w 6.00 h 0.90",
      "  Shelves are wiped on Monday",
      "  Trays go back on Friday",
    ],
  ];

  type Edit = (file: string) => void;

  const page = (n: number, edit: (text: string) => string): Edit => (file) => {
    const path = slidePath(file, n);
    const text = readFileSync(path, "utf8");
    const to = edit(text);
    if (to === text) throw new Error(`nothing to edit on slide ${n}:\n${text}`);
    writeFileSync(path, to);
  };

  const beside = (name: string, edit: (text: string) => string): Edit => (file) => {
    const path = join(`${file}.ao`, name);
    const text = readFileSync(path, "utf8");
    const to = edit(text);
    if (to === text) throw new Error(`nothing to edit in ${name}:\n${text}`);
    writeFileSync(path, to);
  };

  const under = (...lines: string[]) => (text: string): string => `${text.trimEnd()}\n${lines.join("\n")}\n`;

  const picture: Edit = (file) => {
    writeFileSync(join(dirname(file), "mark.png"), framedSquarePng(40, 4, 35));
  };

  const anchorOf = (text: string, line: RegExp): string => line.exec(text)?.[1] ?? "none";

  const SAVES: Readonly<Record<string, readonly Edit[]>> = {
    "words, rows, a chart's numbers and notes changed": [
      page(2, (t) => t.replace("Kiln loads", "Kiln loads in spring").replace(/^( {2}\|.*South.*)$/mu, "$1\n  | East | 4 |")),
      page(2, (t) => t.replace("Read the totals out", "Read the totals out **twice**")),
      page(3, (t) => t.replace("3 · 5", "3 · 8")),
      page(4, (t) => t.replace(/^( *(?:\{\w+\} )?Trays go back on Friday)$/mu, "$1\n  Lids stay by the [door](https://example.org/lids)")),
    ],
    "an arrow, a text box, a shape, a picture, a table and a chart added": [
      picture,
      page(4, (t) => {
        const [dry, fire] = [anchorOf(t, /^\s*\{(\w+)\}.*Dry\W*$/mu), anchorOf(t, /^\s*\{(\w+)\}.*Fire\W*$/mu)];
        return under(
          `arrow from {${dry}} to {${fire}}`,
          "text box · x 8.40 y 2.00 w 4.00 h 0.50: Doors open at nine",
          "pieces · row · x 8.40 y 2.80 w 2.00 h 0.90",
          "  - heading: Glaze",
          "picture · x 10.60 y 2.80 w 0.80 h 0.80: mark.png",
          "  alt: The kiln's mark",
          "table · x 8.40 y 4.00 w 4.00 h 1.20",
          "  | Day | Loads |",
          "  | Friday | 4 |",
        )(t);
      }),
      page(1, under("notes:", "  Greet the guests")),
      page(3, (t) => (t.includes("\nnotes") ? `${t.trimEnd()}\n  Count twice\n` : under("notes:", "  Count twice")(t))),
      (file) => {
        const [first, second] = [SLIDES[1] ?? [], ["title: Loads by month", "notes:", "  Say who counted"]];
        writeFileSync(join(`${file}.ao`, "slides", "05.md"), [first[0], second[0], ...first.slice(2), ...second.slice(1), ""].join("\n"));
      },
    ],
    "a slide copied and one taken out": [
      (file) => {
        const text = readFileSync(slidePath(file, 3), "utf8");
        writeFileSync(join(`${file}.ao`, "slides", "04z.md"), text.replace("Loads by week", "Loads by week, again"));
      },
      page(2, (t) => t.replace(/^.*South.*\n/mu, "")),
    ],
    "a logo, a footer, slide numbers and a theme colour": [
      picture,
      beside("master.md", (t) => t.replace(/^## /mu, "picture · x 12.00 y 0.10 w 0.60 h 0.30: mark.png\n  alt: Kiln logo\n\n## ")),
      beside("deck.md", (t) => t.replace(/^footer:.*$/mu, "footer: Kiln club").replace(/^slide numbers:.*$/mu, "slide numbers: on")),
      beside("theme.md", (t) => t.replace(/^(.*accent2 )[0-9A-F]{6}/mu, "$1207A5C")),
    ],
  };

  /** The deck's parts in Office's prefixes after the edits and one save, times left out. */
  async function saved(file: string, edits: readonly Edit[]): Promise<Record<string, string>> {
    await ao("open", file);
    for (const edit of edits) edit(file);
    const r = await ao("save", file);
    expect(r.exit, r.text).toBe(0);
    const parts = Object.entries(partsOf(file, "presentation", "office"));
    return Object.fromEntries(parts.map(([name, text]) => [name, text.replace(/\d{4}-\d\d-\d\dT[\d:.]+Z/gu, "time")]));
  }

  const NAMINGS = ["numbered on the root", "on each element", "with no prefix for the root's", "by each other's prefixes"] satisfies Naming[];

  describe("a deck in other prefixes", () => {
    it.each(Object.entries(SAVES))("holds the same parts with %s", { timeout: 240_000 }, async (_, edits) => {
      const made = new Uint8Array(readFileSync(await deckOf("Kilns.pptx", SLIDES.map((s) => `${s.join("\n")}\n`))));
      const office = await saved(written("Kilns.pptx", made), edits);
      for (const naming of NAMINGS) {
        const file = written("Kilns.pptx", made);
        renamePrefixes(file, naming, "presentation");
        expect(await saved(file, edits), naming).toEqual(office);
      }
    });
  });

  it("keeps the bytes of each part no edit writes", async () => {
    const file = copied(join(import.meta.dirname, "testing", "python-pptx-notes.pptx"), "Tablets.pptx");
    renamePrefixes(file, "numbered on the root", "presentation");
    const before = partsOf(file, "presentation", "written");
    await saved(file, [page(2, (t) => t.replace("What changes", "What changes in March"))]);
    const after = partsOf(file, "presentation", "written");
    const changed = Object.keys(after).filter((k) => after[k] !== before[k]);
    // The package's own list names the picture of the first page, which goes with every save.
    expect(changed.filter((k) => !k.startsWith("/docProps/"))).toEqual(["/_rels/.rels", "/ppt/slides/slide2.xml"]);
    expect(after["/ppt/slides/slide1.xml"]).toContain("<ns0:sld ");
    expect(readdirSync(`${file}.ao/slides`)).toHaveLength(4);
  });
});

describe("a file by python-pptx", () => {
  afterEach(removeCopies);

  const FIXTURE = join(import.meta.dirname, "testing/python-pptx-notes.pptx");

  /** Each slide's notes as the script wrote them, a paragraph a line; slide 3 has none. */
  const NOTES: readonly (readonly [number, readonly string[]])[] = [
    [1, ["Open with the one decision we need today."]],
    [2, ["Two points only.", "Keep the second one short."]],
    [4, ["Ask for the decision, then stop."]],
  ];

  /** The fixture with every relationship to its notes master pointed at a part the package lacks. */
  function withoutNotesMaster(): Uint8Array {
    const o = openPackage(new Uint8Array(readFileSync(FIXTURE)), DEFAULT_LIMITS, ["presentation"]);
    if (!o.ok) throw new Error(o.refusal.reason);
    const rels = [
      "/ppt/_rels/presentation.xml.rels",
      ...[1, 2, 3].map((k) => `/ppt/notesSlides/_rels/notesSlide${k}.xml.rels`),
    ] as PartName[];
    const edits = rels.flatMap((part) => {
      const x = partXml(o.doc, part);
      if (x === undefined || !x.ok || !x.xml.text.includes("notesMaster1.xml")) return [];
      return [{ part, text: x.xml.text.replaceAll("notesMaster1.xml", "notesMaster9.xml") }];
    });
    if (edits.length !== rels.length)
      throw new Error("a part that relates to the notes master is missing");
    const r = replaceParts(o.doc, edits);
    if (!r.ok) throw new Error(r.refusal.reason);
    return savePackage(r.doc);
  }

  const notesShown = (file: string, n: number): string =>
    notesOf(readFileSync(slidePath(file, n), "utf8"));

  describe("a deck python-pptx wrote", () => {
    it("opens, shows each slide's speaker notes, and saves a change to one", async () => {
      const file = written("Deck.pptx", new Uint8Array(readFileSync(FIXTURE)));
      expect((await ao("open", file)).exit).toBe(0);
      for (const [n, lines] of NOTES) for (const l of lines) expect(notesShown(file, n)).toContain(l);
      edit(file, 4, /then stop\.$/u, (l) => l.replace("then stop.", "then wait."));
      expect((await ao("save", file)).exit).toBe(0);
      expect(notesOf(await reread(file, 4))).toContain("Ask for the decision, then wait.");
    });

    it("with its notes master missing, opens and shows each slide's notes", async () => {
      const file = written("Deck.pptx", withoutNotesMaster());
      expect((await ao("open", file)).exit).toBe(0);
      for (const [n, lines] of NOTES) for (const l of lines) expect(notesShown(file, n)).toContain(l);
    });
  });
});

describe("hundreds of slides", () => {
  afterAll(removeCopies);

  const SLIDES = 410;

  test("a deck of 410 full slides is laid out, every slide of it", { timeout: 120_000 }, async () => {
    const words = "The ferry leaves at six and comes back at nine. ".repeat(180);
    const slides = Array.from({ length: SLIDES }, (_, i) => ({ layout: "Title Only" as const, pieces: [titleOf(`Sailing ${i + 1}`), boxOf("Log", 2, words, { size: 1 })] }));
    const file = written("Sailings.pptx", smallDeck("Sailings", slides));
    expect(await ao("open", file)).toMatchObject({ exit: 0 });
    expect(readdirSync(join(`${file}.ao`, "slides")).filter((f) => f.endsWith(".md"))).toHaveLength(SLIDES);
  });
});
