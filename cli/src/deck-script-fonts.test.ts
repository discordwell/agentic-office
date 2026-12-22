// The typefaces of a slide's words in more scripts than Latin: each letter is drawn in the one its script's slot names,
// so a font typed on a line is written there, and the line shows the font its words are drawn in, that of each script
// where the words are in two.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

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
    ["Japanese", "この桟橋には船がある", "MS Gothic", { ...FACES, ea: "MS Gothic" }],
    ["Korean", "부두에는 배가 있다", "Dotum", { ...FACES, ea: "Dotum" }],
    ["Arabic", "في الرصيف قوارب", "Tahoma", { ...FACES, cs: "Tahoma" }],
    ["Latin", "The office shuts", "Georgia", { ...FACES, latin: "Georgia" }],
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

  it("is written on words that named it for Latin letters alone, whose line showed none", async () => {
    const { file, shown, now } = await saved(deck("这座码头有船", { latin: "SimHei" }), "这座码头", ["font SimHei"]);
    expect(shown).toEqual([]);
    expect(facesOf(file, "这座码头")).toEqual({ latin: "SimHei", ea: "SimHei" });
    expect(now).toEqual(["font SimHei"]);
  });

  it("is a new text box's", async () => {
    const file = written("Quay.pptx", deck("The office shuts", FACES));
    expect((await ao("open", file)).exit).toBe(0);
    const path = slidePath(file, 1);
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\ntext box · x 1.00 y 4.00 w 7.00 h 0.60 · font SimHei: 船坞在冬天关门\n`);
    const { exit, text } = await ao("save", file);
    expect(text).not.toContain("not written");
    expect(exit).toBe(0);
    expect(facesOf(file, "船坞")).toMatchObject({ ea: "SimHei" });
    expect(fontsOn(lineOf(await reread(file, 1), "船坞"))).toEqual(["font SimHei"]);
  });
});

it("is no fault of words that hold none of the letters it draws", async () => {
  const [plain, odd] = [{ size: 18 }, { size: 18, font: "Marker" }];
  const notes = ["Boats", "Lofts", "Ropes"].map((t, i) => ({
    layout: "Title Only" as const,
    pieces: [titleOf(t), boxOf("Note 2", 2, "The office shuts at six", plain), boxOf("Note 3", 3, i === 0 ? "这座码头有船" : "The gate is shut", i === 0 ? odd : plain)],
  }));
  const file = written("Quay.pptx", smallDeck("Quay", notes));
  expect((await ao("open", file)).exit).toBe(0);
  expect(readFileSync(slidePath(file, 1), "utf8")).not.toMatch(/font Marker/u);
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

  it("sets nothing on words with no letter of it, and says what does", async () => {
    const { file, text, now } = await saved(deck("The office shuts", FACES), "The office", ["font Cambria", "East Asian font KaiTi"]);
    expect(text).toMatch(/its words hold no East Asian letters: `font KaiTi` is the typeface of all its words/u);
    expect(facesOf(file, "The office")).toEqual(FACES);
    expect(now).toEqual(["font Cambria"]);
  });

  it("is the theme's where the theme names it, and the line then states none", async () => {
    const bytes = deck("这座码头有船", FACES, "DengXian");
    const { file, text, now } = await saved(bytes, "这座码头", ["font DengXian"]);
    expect(readFileSync(`${file}.ao/theme.md`, "utf8")).toMatch(/East Asian heading font DengXian · East Asian body font DengXian/u);
    expect(text).toMatch(/font set to DengXian, the theme's, so its line states none/u);
    expect(text).not.toContain("not written");
    expect(facesOf(file, "这座码头").ea).toMatch(/^\+m[jn]-ea$/u);
    expect(now).toEqual([]);
  });
});
