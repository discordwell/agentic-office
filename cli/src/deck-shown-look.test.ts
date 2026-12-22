// A deck whose slides set another look by hand than its theme and layouts name, as a person makes one: every slide in
// Arial over a theme in Georgia, titles whose layout's capitals are switched off, tables whose cells fill themselves in
// a style the file does not define. What a save adds looks like the slides beside it, not like the theme.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, beforeAll, expect, test } from "vitest";
import type { PartName } from "@agentic-office/types";
import { box, writePptx, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { effectiveRun, type PieceModel, type SlideModel } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile, partTexts } from "./testing/like-deck.ts";
import { contentOf, titleOf } from "./testing/small-deck.ts";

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

test("a new title has no capitals where the deck's titles switch their layout's off", () => {
  const titles = added().map((s) => drawn(file, s)[0]);
  expect(titles.map((t) => t?.caps)).toEqual(["none", "none", "none", "none"]);
});

test("a new table takes the fills of the deck's, whose cells fill themselves", () => {
  const parts = partTexts(file);
  const made = parts.get(added().at(-1)?.part ?? "") ?? "";
  const rows = [...made.matchAll(/<a:tr .*?<\/a:tr>/gsu)].map((m) => /<a:tcPr[^>]*>.*?val="([0-9A-F]{6})"/su.exec(m[0])?.[1]);
  expect(rows).toEqual([HEAD, "D9F0F1", "D9F0F1"]);
});

test("a deck whose slides follow its theme has no face named on what a save adds", async () => {
  const themed = await saved("Plain.pptx", plain());
  const parts = partTexts(themed);
  for (const s of added(themed)) expect(parts.get(s.part)).not.toMatch(/<a:latin typeface="(?!\+)/u);
  for (const s of added(themed)) for (const r of drawn(themed, s)) expect(r.face).toBe("Georgia");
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
