// A save that cannot write what a line says leaves the file as it was, or without that line alone, and says so.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("the file put back", () => {
  const SLIDE = [
    '# slide · layout "Title and Content"',
    "title: What the rope shed needs",
    "content:",
    "  Tar and hemp",
    "  A longer bench",
    "",
  ].join("\n");

  async function shed(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
    if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
    return file;
  }

  const slides = (file: string): number => readdirSync(join(`${file}.ao`, "slides")).length;

  /** The save, the file's bytes after it against before, slide 2's file, and what an undo then takes back. */
  async function savedOnce(file: string): Promise<Record<string, unknown>> {
    const was = readFileSync(file);
    const saved = await ao("save", file);
    const same = readFileSync(file).equals(was);
    const kept = readFileSync(slidePath(file, 2), "utf8");
    const undo = await ao("undo", file);
    return {
      head: saved.text.split("\n")[0],
      same,
      kept,
      undo: undo.text.split("\n")[0],
      // The undo takes back the save before this one, which added slide 2.
      slides: slides(file),
    };
  }

  it("puts the file back where the one line it wrote is not what the file then holds", async () => {
    const file = await shed("Ropes.pptx");
    // A title at 1 pt is drawn as text under 4 pt, so its line can never read back as written.
    edit(file, 2, /\} title · .* · fits$/u, (l) => l.replace(" · fits", " · text 1 pt"));
    expect(await savedOnce(file)).toEqual({
      head: "Not saved: no line of the folder was written to Ropes.pptx by this save; it keeps what the folder's earlier save wrote.",
      same: true,
      kept: expect.stringMatching(/\} title · [^\n]* · text 1 pt\n/u),
      undo: expect.stringMatching(/^Undone: /u),
      slides: 1,
    });
  });

  it("puts the file back where the marks it wrote beside a refused line are not what the file holds", async () => {
    const file = await shed("Ropes two.pptx");
    // The title's style is bold, so bold on one of its words prints nowhere on the line the file gives.
    edit(file, 2, /\} What the rope shed needs$/u, (l) => l.replace("rope shed", "**rope** shed"));
    // Marks on part of a word are refused.
    edit(file, 2, /• A longer bench$/u, (l) => l.replace("longer", "long**er**"));
    expect(await savedOnce(file)).toEqual({
      head: "Not saved: no line of the folder was written to Ropes two.pptx by this save; it keeps what the folder's earlier save wrote.",
      same: true,
      kept: expect.stringContaining("• A long**er** bench\n"),
      undo: expect.stringMatching(/^Undone: /u),
      slides: 1,
    });
  });

  it("says of a copy's added lines that none was written, not that the save saved nothing", async () => {
    const file = written("Plan.pptx", generatedDeck("briefing.12"));
    await ao("open", file);
    const was = readFileSync(file);
    const two = readFileSync(slidePath(file, 2), "utf8");
    // A picture of no file beside the deck, with no alt text, is refused.
    const picture = "picture · x 1.00 y 2.00 w 3.00 h 2.00: harbour.png";
    const copy = /^notes \{/mu.test(two)
      ? two.replace(/^notes \{/mu, `${picture}\nnotes {`)
      : `${two.trimEnd()}\n${picture}\n`;
    writeFileSync(join(`${file}.ao`, "slides/02a.md"), copy);
    const saved = await ao("save", file);
    expect({
      copied: saved.text.startsWith("Saved Plan.pptx: 1 change written."),
      then: saved.text.includes(
        "Then the copied slides' added and deleted lines:\nNone of them was written to Plan.pptx.\n",
      ),
      notSaved: saved.text.includes("Not saved"),
      same: readFileSync(file).equals(was),
    }).toEqual({ copied: true, then: true, notSaved: false, same: false });
  });
});

describe("a line the file does not take", () => {
  /** The first layout whose placeholders are `places`, by theme.md. */
  function layoutWith(file: string, places: string): string {
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const name = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1];
    if (name === undefined) throw new Error(`no layout's placeholders are ${places}`);
    return name;
  }

  async function bobbinDeck(): Promise<string> {
    const file = written("Bobbins.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        `# slide · layout "${layoutWith(file, "title, content")}"`,
        "title: Bobbin counts",
        "content:",
        "  • Spindles oiled weekly",
        "  • Treadles checked daily",
        "",
      ].join("\n"),
    );
    if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
    return file;
  }

  /** Slide 2's runs in the file, each as its words with its size in hundredths of a point, or "" for none. */
  function runs(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<a:r>(?:<a:rPr([^>]*)\/?>)?[\s\S]*?<a:t>([^<]*)<\/a:t>/gu)].map(
      (m) => `${m[2] ?? ""} ${/ sz="(\d+)"/u.exec(m[1] ?? "")?.[1] ?? ""}`.trim(),
    );
  }

  const reworded = (file: string): void =>
    edit(file, 2, /Spindles oiled weekly$/u, (l) => l.replace("weekly", "monthly"));

  it("leaves a title's refused size out of the file and writes the bullet's words", async () => {
    const file = await bobbinDeck();
    edit(file, 2, /^\{[a-z0-9]+\} title · /u, (l) => `${l} · text 1 pt`);
    reworded(file);
    const s = await ao("save", file);
    expect(s.text).toMatch(/^Saved Bobbins\.pptx: 1 change written, 1 not\./u);
    expect(s.text).toMatch(/: \{[a-z0-9]+\} text set to 1 pt\. Not written: /u);
    expect(runs(file)).toEqual(["Bobbin counts", "Spindles oiled monthly", "Treadles checked daily"]);
  });
});

describe("named with what of it", () => {
  /** One slide: a title, and a box of two paragraphs, so its words are on lines under its piece line. */
  const fete = (): Uint8Array =>
    writePptx({
      title: "Fete",
      theme: {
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
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "Summer fete" }] }] },
            },
            {
              kind: "shape",
              name: "Notice 2",
              textBox: true,
              box: box(1, 2, 8, 1.5),
              body: {
                paras: [
                  { runs: [{ text: "Gates open at noon on the green.", size: 18 }] },
                  { runs: [{ text: "Bring a flask and a folding chair.", size: 18 }] },
                ],
              },
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  it("names words moved onto a piece line whose words are on lines under it as not written, with the form that writes them", async () => {
    const file = written("Fete.pptx", fete());
    await ao("open", file);
    const path = slidePath(file, 1);
    const lines = readFileSync(path, "utf8").split("\n");
    const piece = lines.findIndex((l) => /^\{[a-z0-9]+\} text box /u.test(l));
    const child = lines.findIndex((l) => l.includes("Gates open at noon on the green."));
    expect([piece >= 0, child > piece]).toEqual([true, true]);
    const moved = lines.flatMap((l, k) =>
      k === piece ? [`${l}: Gates open at noon on the green.`] : k === child ? [] : [l],
    );
    writeFileSync(path, moved.join("\n"));
    const saved = await ao("save", file);
    const notWritten = saved.text
      .split("\n")
      .slice(saved.text.split("\n").findIndex((l) => l.startsWith("Not written")));
    expect({
      exit: saved.exit,
      named: notWritten.some(
        (l) =>
          l.includes(`line ${piece + 1}`) &&
          l.includes("not written: {") &&
          l.includes(
            'are on the lines under it, not after its line\'s `: `: write "Gates open at noon on the green." on a line of its own under it',
          ),
      ),
    }).toEqual({ exit: 1, named: true });
  });

  it("reads a piece's line copied under a new slide's text box as a piece's line, not as the box's words", async () => {
    const file = written("New.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        '# slide · layout "Title Only"',
        "title: Gate times",
        "text box · x 0.90 y 5.60 w 11.50 h 0.45: Gates open at noon.",
        "date · x 0.92 y 6.95 w 3.00 h 0.40: 24 June 2027",
        "",
      ].join("\n"),
    );
    const saved = await ao("save", file);
    expect(saved.text.split("\n").filter((l) => l.includes("a text box added"))).toEqual([
      expect.stringMatching(/a text box added: "Gates open at noon\."$/u) as unknown,
    ]);
  });
});

describe("words taken out of the file", () => {
  const layoutWith = (file: string, places: string): string =>
    new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(
      readFileSync(join(`${file}.ao`, "theme.md"), "utf8"),
    )?.[1] ?? "";

  it("names the words a save took out of the file, and does not say no fault is left", async () => {
    const file = written("Haddlesey.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [`# slide · layout "${layoutWith(file, "title, content")}"`, "title: Godwit count", "content:", "  Knot", ""].join(
        "\n",
      ),
    );
    expect((await ao("save", file)).exit).toBe(0);
    // The divider layout places no slide number: the slide's goes with its old layout, while its line stays.
    const path = slidePath(file, 2);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const divider = /^- "([^"]+)": title, content · .* · a divider/mu.exec(theme)?.[1] ?? "";
    writeFileSync(path, readFileSync(path, "utf8").replace(/ layout "[^"]+"/u, ` layout "${divider}"`));
    const s = await ao("save", file);
    const tail = s.text.split("\n");
    const from = tail.findIndex((l) => l.startsWith("Words and places this save took out of the file"));
    expect(from).toBeGreaterThan(-1);
    expect(tail.slice(from + 1).map((l) => /: (".*")$/u.exec(l)?.[1])).toEqual(['"⟦slide number⟧"']);
    expect(s.text).not.toMatch(/No fault new since ao open is left in the file/u);
  });
});

describe("nothing written after an earlier save", () => {
  const head = (text: string): string => text.split("\n")[0] ?? "";

  /** A deck of a title slide and one slide of bullets, saved, closed and opened afresh. */
  async function deck(): Promise<string> {
    const file = written("Rope walk.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [`# slide · layout "${layout}"`, "title: Rope walk shifts", "content:", "  Hemp in at six", ""].join(
        "\n",
      ),
    );
    expect((await ao("save", file, "--close")).exit).toBe(0);
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  it("says a save that wrote nothing leaves the file holding the folder's earlier save", async () => {
    const file = await deck();
    edit(file, 2, /\} Rope walk shifts$/u, (l) => l.replace("shifts", "shifts this week"));
    pieceAdded(file, 2, "content: grid 2 × 2 · x 1.00 y 4.00 w 6.00 h 1.00");
    const first = await ao("save", file);
    expect(head(first.text)).toBe("Saved Rope walk.pptx: 1 change written, 1 not.");
    const retry = await ao("save", file);
    expect(head(retry.text)).toBe(
      "Not saved: no line of the folder was written to Rope walk.pptx by this save; it keeps what the folder's earlier save wrote.",
    );
    expect(await reread(file, 2)).toMatch(/\} Rope walk shifts this week$/mu);
  });
});

describe("words typed after the colon of a line that has lines under it", () => {
  /** A new deck with one slide after its cover, of these lines, saved: slide 2. */
  async function deckOf(lines: readonly string[]): Promise<string> {
    const file = written("Kelp rafts.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
    await ao("save", file);
    return file;
  }

  const slideLines = (file: string): string[] =>
    readFileSync(slidePath(file, 2), "utf8").split("\n");

  describe("words written after a piece's `: ` while lines stay under it", () => {
    it("are refused, and a line deleted under it in the same save is not deleted", async () => {
      const file = await deckOf([
        '# slide · layout "Title and Content"',
        "title: Rafts at the slipway",
        "content:",
        "  Ropes are tarred",
        "  Floats are checked",
      ]);
      const before = slideLines(file);
      const content = /^\{[a-z0-9]+\} content · /u;
      const floats = /^ {2}\{[a-z0-9]+\} • Floats are checked$/u;
      // The content's line takes words after its `: `, and its second bullet's line goes.
      writeFileSync(
        slidePath(file, 2),
        before
          .flatMap((l) => (floats.test(l) ? [] : [content.test(l) ? `${l}: Net weights` : l]))
          .join("\n"),
      );
      const saved = await ao("save", file);
      const bullets = /^ {2}\{[a-z0-9]+\} • (Ropes are tarred|Floats are checked)$/u;
      expect({
        laid: [before.some((l) => content.test(l)), before.some((l) => floats.test(l))],
        head: saved.text.split("\n")[0],
        deleted: saved.text.includes("deleted:"),
        refused:
          /: not written: \{[a-z0-9]+\}'s words are on the lines under it, .*; \{[a-z0-9]+\}, deleted under it, is not deleted either$/mu.test(
            saved.text,
          ),
        back: slideLines(file).filter((l) => bullets.test(l)).length,
      }).toEqual({
        laid: [true, true],
        head: "Not saved: no line of the folder was written to Kelp rafts.pptx by this save; it keeps what the folder's earlier save wrote.",
        deleted: false,
        refused: true,
        back: 2,
      });
    });
  });
});
