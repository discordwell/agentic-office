// What a save adds has the look the deck's slides show, where they set another by hand than their theme names.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, type GSlide, writePptx } from "@agentic-office/bench/generator/pptx";
import { effectiveRun, type PieceModel, type SlideModel } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import { afterAll, afterEach, beforeAll, describe, expect, it, test } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { blankShapeOn, generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile, partTexts } from "./testing/like-deck.ts";
import { contentOf, titleOf } from "./testing/small-deck.ts";

describe("shown", () => {
  afterAll(removeCopies);

  const HEAD = "1F4E56";

  const table: GPiece = {
    kind: "table",
    name: "Table 5",
    box: box(1, 4, 8, 1.2),
    rows: [["Reach", "Silt"], ["Bends", "4%"], ["Straight", "22%"]],
  };

  /** A deck of four slides whose words follow the theme, one with a table, under a master whose titles are in capitals. */
  function plain(look: { readonly font?: string } = {}): Uint8Array {
    const slide = (title: string, more: readonly GPiece[] = []): GSlide => ({
      layout: "Title and Content",
      pieces: [titleOf(title, look), contentOf([`${title} in full`, "Counted twice"], look), ...more],
    });
    const bytes = writePptx({
      title: "Beck",
      theme: {
        name: "Beck",
        colors: {
          ...{ dk1: "1B1F2A", lt1: "FFFFFF", dk2: "14304A", lt2: "E7E6E6", accent1: "1B7F8C", accent2: "C55A11" },
          ...{ accent3: "70AD47", accent4: "FFC000", accent5: "5B9BD5", accent6: "A5A5A5" },
          ...{ hlink: "0563C1", folHlink: "954F72" },
        },
        major: "Georgia",
        minor: "Georgia",
      },
      sectionTitleSize: 40,
      charts: [],
      media: [],
      slides: [slide("Silt"), slide("Shade", [table]), slide("Gravel"), slide("Next winter")],
    });
    return partsRewritten(bytes, (d) => d.masters.map((m) => m.part), (xml) =>
      xml.replace(/(<p:titleStyle>.*?<a:defRPr )/su, '$1cap="all" '),
    );
  }

  /** That deck with its look set by hand: Arial on every run, no capitals, and a table that fills its own cells. */
  function handmade(): Uint8Array {
    const off = partsRewritten(plain({ font: "Arial" }), (d) => d.slides.map((s) => s.part), (xml) =>
      xml.replace(/(type="title".*?<a:rPr )/su, '$1cap="none" '),
    );
    const bare = partsRewritten(off, () => ["/ppt/tableStyles.xml" as PartName], (xml) =>
      xml.replace(/<a:tblStyle .*<\/a:tblStyle>/su, ""),
    );
    let row = 0;
    return partsRewritten(bare, (d) => d.slides.slice(1, 2).map((s) => s.part), (xml) =>
      xml.replace(/<a:tr .*?<\/a:tr>/gsu, (tr) => {
        const fill = `<a:solidFill><a:srgbClr val="${row++ === 0 ? HEAD : "D9F0F1"}"/></a:solidFill>`;
        return tr
          .replace(/<a:tcPr[^>]*?(?:\/>|>.*?<\/a:tcPr>)/gsu, `<a:tcPr>${fill}</a:tcPr>`)
          .replace(/<a:rPr([^>]*?)\/>/gu, '<a:rPr$1><a:latin typeface="Arial"/></a:rPr>');
      }),
    );
  }

  const NEW: Readonly<Record<string, string>> = {
    "05.md": '# slide · layout "Title and Content"\ntitle: A volunteer day\ncontent:\n  • Forty metres planted\n',
    "06.md": '# slide · layout "Title and Content"\ntitle: Redds by bed\ncontent: chart column\n  categories: Upper · Lower\n  series "Redds": 19 · 17\n  alt: Redds by bed\n',
    "07.md": '# slide · layout "Title and Content"\ntitle: What it costs\ncontent: pieces · row\n  - stat: £18\n    text: a metre by hand\n  - stat: £64\n    text: a metre by machine\n',
    "08.md": '# slide · layout "Title Only"\ntitle: Who does what\ntable\n  | Team | Work |\n  | Bank | Planting |\n  | Bed | Gravel |\ntext box · x 1.00 y 6.00 w 8.00 h 0.50: Meet at the ford.\n',
  };

  async function saved(name: string, bytes: Uint8Array): Promise<string> {
    const file = written(name, bytes);
    expect(await ao("open", file)).toMatchObject({ exit: 0 });
    for (const [path, text] of Object.entries(NEW)) writeFileSync(join(`${file}.ao`, "slides", path), text);
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    return file;
  }

  /** Each run of a slide's words: its face as drawn, and whether it is in capitals. */
  function drawn(file: string, slide: SlideModel): { readonly text: string; readonly face: string; readonly caps: string }[] {
    const { deck } = savedDeck(file);
    const visit = (p: PieceModel, path: readonly number[]): ReturnType<typeof drawn> => [
      ...(p.text?.paragraphs ?? []).flatMap((q, i) =>
        q.runs.flatMap((r, j) => {
          const { face, caps } = effectiveRun(deck, slide, { piece: path }, i, j);
          return r.kind === "text" ? [{ text: r.text, face, caps }] : [];
        }),
      ),
      ...(p.table?.rows ?? []).flatMap((row, r) =>
        row.cells.flatMap((c, k) => {
          const { face, caps } = effectiveRun(deck, slide, { piece: path, cell: [r, k] }, 0, 0);
          return [{ text: String(c.text.paragraphs.length), face, caps }];
        }),
      ),
      ...p.children.flatMap((c, i) => visit(c, [...path, i])),
    ];
    return slide.pieces.flatMap((p, i) => (p.placeholder?.type === "sldNum" ? [] : visit(p, [i])));
  }

  let file = "";

  beforeAll(async () => {
    file = await saved("Beck.pptx", handmade());
  });

  const added = (of = file): SlideModel[] => savedDeck(of).deck.slides.slice(4);

  test("the words of every new slide, card, table and text box are in the face the slides show", () => {
    for (const s of added()) for (const r of drawn(file, s)) expect(r).toMatchObject({ face: "Arial" });
  });

  test("a new chart's words are in it too", () => {
    const charts = [...partTexts(file)].filter(([name]) => /\/charts\/chart[^/]*\.xml$/u.test(name));
    expect(charts).toHaveLength(1);
    const faces = [...(charts[0]?.[1] ?? "").matchAll(/<a:latin typeface="([^"]*)"/gu)].map((m) => m[1]);
    expect(faces.length).toBeGreaterThan(2);
    expect(new Set(faces)).toEqual(new Set(["Arial"]));
  });

  test("a new table takes the fills of the deck's, whose cells fill themselves", () => {
    const parts = partTexts(file);
    const made = parts.get(added().at(-1)?.part ?? "") ?? "";
    const rows = [...made.matchAll(/<a:tr .*?<\/a:tr>/gsu)].map((m) => /<a:tcPr[^>]*>.*?val="([0-9A-F]{6})"/su.exec(m[0])?.[1]);
    expect(rows).toEqual([HEAD, "D9F0F1", "D9F0F1"]);
  });

  test("a new deck in its look has the face and the capitals its slides show, not those of its theme", async () => {
    const like = freeFile("Weir.pptx");
    expect(await ao("new", like, "--like", written("Beck.pptx", handmade()))).toMatchObject({ exit: 0 });
    const layout = /^- "([^"]+)": title, content/mu.exec(readFileSync(join(`${like}.ao`, "theme.md"), "utf8"))?.[1];
    writeFileSync(join(`${like}.ao`, "slides", "01.md"), `# slide · layout "${layout ?? ""}"\ntitle: The weir\ncontent:\n  • Two gates\n`);
    expect(await ao("save", like)).toMatchObject({ exit: 0 });
    const [first] = savedDeck(like).deck.slides;
    const words = first === undefined ? [] : drawn(like, first);
    expect(words.map((w) => [w.text, w.face, w.caps])).toEqual([["The weir", "Arial", "none"], ["Two gates", "Arial", "none"]]);
  });
});

describe("bold on words that are bold", () => {
  afterEach(removeCopies);

  const SLIDE = [
    '# slide · layout "Title and Content"',
    "title: Where the tide money goes",
    "content:",
    "  Moorings and chains",
    "  A second slipway",
    "",
  ].join("\n");

  async function harbour(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
    if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
    return file;
  }

  // The title's words, on its paragraph's line or on the piece's own.
  const TITLE = /[}:] Where the tide money goes$/u;

  /** The save of a title line with `to`'s marks, the bytes after it against before, the line after, the next save. */
  async function marked(file: string, to: string): Promise<Record<string, unknown>> {
    edit(file, 2, TITLE, (l) => l.replace("Where the tide money goes", to));
    const was = readFileSync(file);
    const saved = await ao("save", file);
    const line = readFileSync(slidePath(file, 2), "utf8")
      .split("\n")
      .find((l) => l.includes("money goes"));
    return {
      exit: saved.exit,
      head: saved.text.split("\n")[0],
      answered: saved.text.match(/already so/gu)?.length ?? 0,
      same: readFileSync(file).equals(was),
      line,
      again: (await ao("save", file)).text.split("\n")[0],
    };
  }

  const ANSWER = {
    exit: 0,
    head: expect.stringMatching(/^Nothing to write: /u),
    answered: 1,
    same: true,
    line: expect.stringMatching(TITLE),
    again: expect.stringMatching(/^Nothing to save: /u),
  };

  it("answers bold on a word of a bold title as already so, and writes nothing", async () => {
    const file = await harbour("Tide.pptx");
    expect(await marked(file, "Where the **tide** money goes")).toEqual(ANSWER);
  });

  it("answers bold on a word whose own run is bold already in a bold title, and writes nothing", async () => {
    const made = await harbour("Tide runs made.pptx");
    // The title's word in a run of its own with b="1", as a file may hold it: the line still shows no **.
    const file = written(
      "Tide runs.pptx",
      partsRewritten(
        new Uint8Array(readFileSync(made)),
        (d) => [d.slides[1]?.part].filter((x) => x !== undefined),
        (xml) =>
          xml.replace(
            /<a:r>(<a:rPr[^>]*?)(\/>|>[\s\S]*?<\/a:rPr>)<a:t>Where the tide money goes<\/a:t><\/a:r>/u,
            (_, open: string, rest: string) =>
              `<a:r>${open}${rest}<a:t>Where the </a:t></a:r>` +
              `<a:r>${open} b="1"${rest}<a:t>tide</a:t></a:r>` +
              `<a:r>${open}${rest}<a:t> money goes</a:t></a:r>`,
          ),
      ),
    );
    await ao("open", file);
    expect(await marked(file, "Where the **tide** money goes")).toEqual(ANSWER);
  });
});

describe("a fill for a shape that draws nothing", () => {
  afterEach(removeCopies);

  it("writes a fill given on the line of a shape that draws nothing", async () => {
    const file = written("Blank box.pptx", blankShapeOn(generatedDeck("briefing.6"), 4));
    await ao("open", file);
    const box = / · x 1\.00 y 1\.00 w 2\.00 h 1\.00/u;
    edit(file, 4, box, (l) => l.replace(/ · draws nothing[^·:]*/u, " · fill 1F5C8A"));
    const saved = await ao("save", file);
    const line = (await reread(file, 4)).split("\n").find((l) => box.test(l)) ?? "";
    expect({
      said: /filled with 1F5C8A/u.test(saved.text),
      notWritten: /Not written/u.test(saved.text),
      line: / · fill 1F5C8A\b/u.test(line),
    }).toEqual({ said: true, notWritten: false, line: true });
  });
});
