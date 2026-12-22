// A deck whose slides name a typeface by hand for their East Asian letters, and leave the theme's: words new to it are
// drawn in that one too, wherever they stand, and words with no such letter name none.
import { readdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const LOOK = { size: 18, font: "Marker" };
const NAMES = ["码头", "船坞", "渡船", "灯塔"];

/** Four slides of Chinese words whose runs name Cambria and, in titles and elsewhere, `title` and `text` ("" for none). */
function deck(title: string, text: string): Uint8Array {
  const slides = NAMES.map((name) => ({
    layout: "Title and Content" as const,
    pieces: [
      titleOf(`${name}夏季报告`, { font: "Marker" }),
      contentOf([`${name}在九点开门`, `${name}在六点关门`], LOOK),
      boxOf("Note 3", 6, `${name}办公室管理`, { size: 14, font: "Marker" }),
    ],
  }));
  const faces = (ea: string): string => `<a:latin typeface="Cambria"/>${ea === "" ? "" : `<a:ea typeface="${ea}"/>`}`;
  return partsRewritten(
    smallDeck("码头", slides),
    (d) => d.slides.map((s) => s.part),
    (xml) =>
      xml.replaceAll(/<p:sp>.*?<\/p:sp>/gsu, (sp) =>
        sp.replaceAll(/<a:latin typeface="Marker"\/>(?:<a:(?:ea|cs) typeface="[^"]*"\/>)*/gu, faces(sp.includes('type="title"') ? title : text)),
      ),
  );
}

/** The deck with the slide `typed` put after its first, saved; the East Asian typeface of the run with some words. */
async function withSlide(bytes: Uint8Array, typed: readonly string[]) {
  const file = written("Quay.pptx", bytes);
  expect((await ao("open", file)).exit).toBe(0);
  const folder = join(`${file}.ao`, "slides");
  writeFileSync(join(folder, `${readdirSync(folder)[0]?.slice(0, 2) ?? "01"}a.md`), `${typed.join("\n")}\n`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toContain("not written");
  expect(exit).toBe(0);
  const slide = deckPart(file, "/ppt/slides/slide5.xml");
  const eastAsian = (words: string): string | undefined => {
    const run = slide.split("<a:r>").find((r) => r.includes(words))?.split("</a:r>")[0];
    expect(run, words).toBeDefined();
    return /<a:ea typeface="([^"]*)"/u.exec(run ?? "")?.[1];
  };
  return { file, eastAsian };
}

const HEAD = ['# slide · layout "Title and Content"', "title: 新的标题", "content:"];

describe("words new to a deck whose East Asian words name a typeface by hand", () => {
  it("are drawn in it: a title's in the titles', a bullet's and a text box's in the others'", async () => {
    const { eastAsian } = await withSlide(deck("SimHei", "KaiTi"), [
      ...HEAD,
      "  - 新的第一点",
      "  - The gate",
      "text box · x 1.00 y 6.00 w 4.00 h 0.50 · text 14 pt: 新的脚注",
      "text box · x 6.00 y 6.00 w 4.00 h 0.50: 另一条",
      "text box · x 10.50 y 6.00 w 2.00 h 0.50 · text 14 pt: Office",
    ]);
    expect(eastAsian("新的标题")).toBe("SimHei");
    expect([eastAsian("新的第一点"), eastAsian("新的脚注"), eastAsian("另一条")]).toEqual(["KaiTi", "KaiTi", "KaiTi"]);
    expect([eastAsian("The gate"), eastAsian("Office")]).toEqual([undefined, undefined]);
  });

  it("are in a table's cells too", async () => {
    const { eastAsian } = await withSlide(deck("SimHei", "KaiTi"), [...HEAD, "  | 船名 | Length |", "  | 白鹭 | 12 m |"]);
    expect([eastAsian("船名"), eastAsian("白鹭")]).toEqual(["KaiTi", "KaiTi"]);
    expect([eastAsian("Length"), eastAsian("12 m")]).toEqual([undefined, undefined]);
  });

  it("are in a shape and a drawing", async () => {
    const { eastAsian } = await withSlide(deck("SimHei", "KaiTi"), [
      '# slide · layout "Title Only"',
      "title: 新的标题",
      "rectangle · x 1.00 y 2.00 w 4.00 h 1.00 · fill accent1: 渡船停在这里",
      'drawing "Plan" · x 6.00 y 2.00 w 4.00 h 2.00',
      '  <text x="20" y="40" font-size="16">缆绳在这里</text>',
      "  alt: 缆绳的位置",
    ]);
    expect([eastAsian("渡船停在这里"), eastAsian("缆绳在这里")]).toEqual(["KaiTi", "KaiTi"]);
  });

  it("are in a chart", async () => {
    const { file } = await withSlide(deck("SimHei", "KaiTi"), [
      '# slide · layout "Title and Content"',
      "title: 新的图表",
      "content: chart column",
      "  categories: 上午 · 下午",
      '  series "乘客": 210 · 260',
      "  alt: 下午的乘客比上午多",
    ]);
    const chart = deckPart(file, "/ppt/charts/chart1.xml");
    expect(new Set([...chart.matchAll(/<a:ea typeface="([^"]*)"/gu)].map((m) => m[1]))).toEqual(new Set(["KaiTi"]));
  });

  it("name none where the deck's own name none", async () => {
    const { eastAsian } = await withSlide(deck("", ""), [...HEAD, "  - 新的第一点", "text box · x 1.00 y 6.00 w 4.00 h 0.50 · text 14 pt: 新的脚注"]);
    expect([eastAsian("新的标题"), eastAsian("新的第一点"), eastAsian("新的脚注")]).toEqual([undefined, undefined, undefined]);
  });
});
