// A typeface typed on a line draws the letters it is for, in every script the words have, and new words take the
// deck's own.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, type GSlide, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("letters of several scripts", () => {
  interface Faces {
    readonly latin?: string;
    readonly ea?: string;
    readonly cs?: string;
  }

  const FACES: Faces = { latin: "Cambria", ea: "SimSun", cs: "Arial" };

  const kids = (f: Faces): string => Object.entries(f).map(([slot, name]) => `<a:${slot} typeface="${name}"/>`).join("");

  /** One slide, "Quay", with a text box of `words`, whose run names `faces`; the theme names `themed` for East Asian letters. */
  function deck(words: string, faces: Faces, themed = ""): Uint8Array {
    const bytes = smallDeck("Quay", [
      { layout: "Title Only", pieces: [titleOf("Quay"), boxOf("Note 2", 2, words, { size: 18, font: "Marker" })] },
    ]);
    const set = partsRewritten(
      bytes,
      (d) => d.slides.map((s) => s.part),
      (xml) => xml.replaceAll(/<a:latin typeface="Marker"\/>(?:<a:(?:ea|cs) typeface="[^"]*"\/>)*/gu, kids(faces)),
    );
    if (themed === "") return set;
    return partsRewritten(
      set,
      (d) => d.masters.flatMap((m) => m.theme.part ?? []),
      (xml) => xml.replaceAll(/<a:ea typeface="[^"]*"\/>/gu, `<a:ea typeface="${themed}"/>`),
    );
  }

  /** The typefaces the run with `words` names in the saved file, by slot. */
  function facesOf(file: string, words: string, slide = 1): Record<string, string> {
    const run = deckPart(file, `/ppt/slides/slide${slide}.xml`).split("<a:r>").find((r) => r.includes(words))?.split("</a:r>")[0] ?? "";
    return Object.fromEntries([...run.matchAll(/<a:(latin|ea|cs) typeface="([^"]*)"/gu)].map((m) => [m[1] ?? "", m[2] ?? ""]));
  }

  /** The fonts a line shows, less what draws each here. */
  const fontsOn = (line: string): string[] =>
    (line.split(": ")[0] ?? "").split(" · ").filter((f) => / ?fonts? \S/u.test(f)).map((f) => f.replaceAll(/ \([^()]*\)/gu, ""));

  const lineOf = (text: string, words: string): string => text.split("\n").find((l) => l.includes(words)) ?? "";

  /** The deck opened, the line of `words` given `typed` in place of the fonts it shows, saved, and read anew. */
  async function saved(bytes: Uint8Array, words: string, typed: readonly string[]) {
    const file = written("Quay.pptx", bytes);
    expect((await ao("open", file)).exit).toBe(0);
    const shown = fontsOn(lineOf(readFileSync(slidePath(file, 1), "utf8"), words));
    edit(file, 1, new RegExp(words, "u"), (l) => {
      const [head = "", ...rest] = l.split(": ");
      const facts = head.split(" · ").filter((f) => !/ ?fonts? \S/u.test(f));
      return [[...facts, ...typed].join(" · "), ...rest].join(": ");
    });
    const { exit, text } = await ao("save", file);
    return { file, exit, text, shown, now: fontsOn(lineOf(await reread(file, 1), words)) };
  }

  describe("a font typed on a slide's words", () => {
    it.each([
      ["Chinese", "这座码头有船", "SimHei", { ...FACES, ea: "SimHei" }],
    ])("is the one %s letters are drawn in, and the others stay", async (_, words, font, faces) => {
      const { file, exit, text, now } = await saved(deck(words, FACES), words, [`font ${font}`]);
      expect(exit).toBe(0);
      expect(text).toContain(`font set to ${font}`);
      expect(facesOf(file, words)).toEqual(faces);
      expect(now).toEqual([`font ${font}`]);
    });

    it("is that of every letter of words in two scripts", async () => {
      const { file, shown, now } = await saved(deck("码头2026年由Quay管理", FACES), "码头2026", ["font SimHei"]);
      expect(shown).toEqual(["Latin font Cambria", "East Asian font SimSun"]);
      expect(facesOf(file, "码头2026")).toEqual({ latin: "SimHei", ea: "SimHei", cs: "Arial" });
      expect(now).toEqual(["font SimHei"]);
    });
  });

  describe("the font of one script on a slide's line", () => {
    const mixed = "码头2026年由Quay管理";

    it("is changed alone", async () => {
      const { file, text, now } = await saved(deck(mixed, FACES), "码头2026", ["Latin font Cambria", "East Asian font KaiTi"]);
      expect(text).toContain("East Asian font set to KaiTi");
      expect(facesOf(file, "码头2026")).toEqual({ ...FACES, ea: "KaiTi" });
      expect(now).toEqual(["Latin font Cambria", "East Asian font KaiTi"]);
    });

    it("is taken off alone", async () => {
      const { file, text, now } = await saved(deck(mixed, FACES), "码头2026", ["Latin font Cambria"]);
      expect(text).toContain("East Asian font taken off");
      expect(facesOf(file, "码头2026")).toEqual({ latin: "Cambria", cs: "Arial" });
      expect(now).toEqual(["Latin font Cambria"]);
    });
  });
});

describe("new words in a deck with an East Asian face", () => {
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
  });
});

describe("words with no spaces", () => {
  const HEAD = '# slide · layout "Title and Content"\ntitle: ';

  const cards = (title: string, all: readonly (readonly [string, string])[]): string =>
    [`${HEAD}${title}`, "content: pieces · row", ...all.flatMap(([h, t]) => [`  - heading: ${h}`, `    text: ${t}`])].join("\n");

  const SCRIPTS: readonly (readonly [string, string, readonly (readonly [string, string])[]])[] = [
    ["Korean", "여름 부두 보고서", [["오전 운항", "나룻배는 아홉 시에 부두를 떠납니다."], ["야간 정박", "밤에는 배를 띄우지 않고 북쪽에 묶습니다."]]],
  ];

  describe("new cards on a slide", () => {
    it.each(SCRIPTS)("hold words in %s", async (_, title, all) => {
      const { file, saved } = await newDeck(cards(title, all));
      expect(saved).not.toContain("cannot be measured");
      expect(saved).toContain("2 pieces composed on the slide");
      for (const [heading] of all) expect(slideXml(file, 2)).toContain(`<a:t>${heading}</a:t>`);
    });
  });

  it("Chinese words that run past their box are told with the height they need", async () => {
    const lines = Array.from({ length: 14 }, (_, i) => `  - 第${i + 1}条：渡船在九点离开码头，十点半到达对岸，途中经过灯塔和两座小岛，请提前到码头。`);
    const { saved } = await newDeck([`${HEAD}夏季码头报告`, "content:", ...lines].join("\n"));
    expect(saved).toMatch(/needs \d+\.\d+ in/u);
  });
});

describe("a theme of one typeface", () => {
  const words = (text: string, x: number, font?: string): GPiece => ({
    kind: "shape",
    name: "TextBox 2",
    textBox: true,
    box: box(x, 2.0, 5.0, 1.0),
    body: { paras: [{ runs: [{ text, ...(font === undefined ? {} : { font }) }] }] },
  });

  /** Three slides of two text boxes each in a theme whose heading and body fonts are both Calibri. */
  const tolls = (): Uint8Array => {
    const slides: GSlide[] = [2, 3, 4].map((n) => ({
      layout: "Title Only",
      pieces: [
        {
          kind: "shape",
          name: "Title 1",
          ph: { type: "title", idx: 0 },
          body: { paras: [{ runs: [{ text: `Toll board ${n}` }] }] },
        },
        words("Ticket kiosk opens at 7", 1.0, n === 2 ? "Arial" : undefined),
        words("Late boats leave at 21", 7.0),
      ],
    }));
    return writePptx({
      title: "Toll board",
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
        major: "Calibri",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides,
      charts: [],
      media: [],
    });
  };

  it("names the body font for text boxes where heading and body share a face", async () => {
    const file = written("Toll board.pptx", tolls());
    expect((await ao("open", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const slide = readFileSync(slidePath(file, 1), "utf8");
    expect({
      klass: /^- text: body font\b/mu.test(theme),
      flag: /⚑ in Arial where the deck's other text boxes are in the body font$/mu.test(slide),
      heading: [theme, slide].some((t) => /in the heading font|^- text: heading font/mu.test(t)),
    }).toEqual({ klass: true, flag: true, heading: false });
  });
});
