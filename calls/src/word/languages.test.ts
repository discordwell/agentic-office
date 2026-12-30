// The language Word checks words in: the document's on styles.md's first lines with what is marked otherwise, a style's
// on its line, and that of a line, of some words or of a cell in its [ ]. A save changes the marks that are written, and
// says which stay.
import { describe, expect, it } from "vitest";
import { each } from "../testing/each.ts";
import { cell, file, grid, laidOut, p, saved, under, written, type SaveAs, type WordSaved } from "../testing/word-folder.ts";
import { marks, words } from "../testing/word-marks.ts";
import { para, partOf, run, textBox, word } from "../testing/word.ts";

const ST = "styles.md";
const spoken = (text: string, lang: string): string => `<w:r><w:rPr><w:lang ${lang}/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const it_IT = 'w:val="it-IT"';
/** A notice in the starter's English, three runs of it marked Italian. */
const notice = (): Uint8Array => file(para(spoken("Bring your own cup.", it_IT)), para(spoken("Biscuits are shared.", it_IT) + run(" Crumbs go in the bin.")), para(spoken("Wash up.", it_IT)));
const properties = async (f: Uint8Array): Promise<string> => ((await laidOut(f)).get(ST) ?? "").split("\n").find((l) => l.startsWith("File properties: "))?.replace(/^.*? · (?=language)/u, "") ?? "";
/** The language each word's run is marked in, "" for none. */
const spokenIn = (xml: string, text: string): string => /<w:lang [^>]*?w:(?:val|eastAsia|bidi)="([^"]+)"/u.exec(xml.match(/<w:r>.*?<\/w:r>/gsu)?.find((r) => r.replace(/<[^>]*>/gu, "").includes(text)) ?? "")?.[1] ?? "";
const reworded = (f: Uint8Array, was: string | RegExp, now: string, as?: SaveAs): Promise<WordSaved> => saved(f, { [ST]: written([was, now]) }, as);

describe("the document's language", () => {
  it("shows with every other its words are marked in, each with how much carries it", async () => {
    expect(await properties(notice())).toMatch(/^language "en-\w\w" · also marked "it-IT \(3 runs\)"$/u);
    expect(await properties(file(p("One tongue only.")))).toMatch(/^language "en-\w\w"$/u);
  });
  it("set anew takes the marks that were it, and leaves the others, which the save says", async () => {
    const own = /language "(en-\w\w)"/u.exec(await properties(notice()))?.[1] ?? "";
    const f = file(para(spoken("One.", `w:val="${own}"`) + spoken("Uno.", it_IT)));
    const s = await reworded(f, `language "${own}"`, 'language "nl-NL"');
    expect([spokenIn(s.xml(), "One."), spokenIn(s.xml(), "Uno."), /it-IT/u.test(s.told)]).toEqual(["nl-NL", "it-IT", true]);
    expect(partOf(s.file, "/word/styles.xml")).toMatch(/<w:docDefaults>.*?<w:lang w:val="nl-NL"/su);
  });
  it("goes on words whose other mark is taken off its line, all or one of them", async () => {
    const s = await reworded(notice(), / · also marked "[^"]*"/u, "");
    expect([s.xml().includes("w:lang"), await properties(s.file)]).toEqual([false, expect.stringMatching(/^language "en-\w\w"$/u)]);
    const two = file(para(spoken("Uno.", it_IT) + spoken("Eins.", 'w:val="de-DE"')));
    const t = await reworded(two, /it-IT \(1 run\),? ?|, it-IT \(1 run\)/u, "");
    expect([spokenIn(t.xml(), "Uno."), spokenIn(t.xml(), "Eins.")]).toEqual(["", "de-DE"]);
  });
  it("in a tracked save waits on the words, and the styles' is said to be changed directly", async () => {
    const s = await reworded(notice(), / · also marked "[^"]*"/u, "", { tracked: true });
    expect(marks(s.xml())).toEqual(["rPrChange", "rPrChange", "rPrChange"]);
    const t = await reworded(file(p("One.")), /language "en-\w\w"/u, 'language "nl-NL"', { tracked: true });
    expect(t.told).toMatch(/not tracked|directly/u);
  });
  it("is refused with a tag that is none, with what to write", () =>
    each([
      ["a name for a language", 'language "Dutch"'],
      ["a mark the file has not", 'language "en-GB" · also marked "fr-FR"'],
    ], async (_, now) => {
      const s = await reworded(file(p("One.")), /language "en-\w\w"/u, now);
      expect([s.outcome === "applied" && !/not written/iu.test(s.told), /language/u.test(s.told)]).toEqual([false, true]);
    }));
  it("counts and sets the language of East Asian words in a place of its own", async () => {
    const f = file(para(spoken("会議は九時です。", 'w:val="en-GB" w:eastAsia="ja-JP"')), para(spoken("Plain.", 'w:val="en-GB" w:eastAsia="zh-CN"')));
    expect(await properties(f)).toMatch(/ja-JP/u);
    const s = await saved(f, written(["[lang ja-JP]", "[lang ko-KR]"]));
    expect(s.xml()).toMatch(/w:eastAsia="ko-KR"/u);
  });
  it("goes with the words of a text box, a cell and a header", async () => {
    const box = para(run("Box: ") + textBox(para(spoken("Una caja", it_IT))));
    const f = word(box + grid("", cell("x").replace(run("x"), spoken("Una cella", it_IT))) + p("End."), { header: para(spoken("Capo", it_IT)) });
    const s = await reworded(f, / · also marked "[^"]*"/u, "");
    expect([s.xml(), s.xml("/word/header1.xml")].map((x) => x.includes("it-IT"))).toEqual([false, false]);
  });
});

describe("a style's language", () => {
  const styles = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Aside"><w:name w:val="Aside"/><w:basedOn w:val="Normal"/><w:rPr><w:lang w:val="nl-NL"/></w:rPr></w:style>';
  const f = (): Uint8Array => word(para(run("Koffie om tien uur."), { props: '<w:pStyle w:val="Aside"/>' }), { styles });
  it("stands on its line, takes another there, and goes with the word", async () => {
    const own = async (now: string) => /w:styleId="Aside".*?<\/w:style>/su.exec(partOf((await reworded(f(), /lang nl-NL(?: · )?/u, now)).file, "/word/styles.xml"))?.[0].match(/<w:lang [^>]*>/gu);
    expect([await own("lang de-DE · "), await own("")]).toEqual([['<w:lang w:val="de-DE"/>'], null]);
  });
  it("is no language in words, and changes directly in a tracked save, which the save says", async () => {
    expect((await reworded(f(), "lang nl-NL", "lang Dutch")).told).toMatch(/nl-NL|language tag/u);
    expect((await reworded(f(), "lang nl-NL", "lang de-DE", { tracked: true })).told).toMatch(/not tracked|directly/u);
  });
});

describe("the language of a line, of some words and of a cell", () => {
  it("shows in its [ ], and is set and taken off there alone", async () => {
    const f = file(para(spoken("la tienda abre a las nueve.", 'w:val="es-ES"')), p("The shop opens at nine."), p("Use the side door."));
    expect((await words(f))[0]).toBe("[lang es-ES] la tienda abre a las nueve.");
    const s = await saved(f, written(["[lang es-ES] ", ""], [/(\} )(The shop)/u, "$1[lang fr-FR] $2"], ["side door", "[side door]{lang nl-NL}"]));
    expect(["la tienda", "The shop", "side door", "Use"].map((w) => spokenIn(s.xml(), w))).toEqual(["", "fr-FR", "nl-NL", ""]);
  });
  it("in a new table's cells is each cell's, and each paragraph's that says its own", async () => {
    const rows = ["| Wick | Mecha |", "| Cut it. | [lang es-ES] Corte poco. ¶ Una [Tür]{lang de-DE} ancha. ¶ [lang fr-FR] Une porte. |"];
    const s = await saved(file(p("Rules"), p("End.")), under("Rules", "", ...rows, ""));
    expect(["Cut it", "Corte", "Una", "Tür", "Une"].map((w) => spokenIn(s.xml(), w))).toEqual(["", "es-ES", "es-ES", "de-DE", "fr-FR"]);
  });
  it("is no language in words, and is refused with the tag to write", async () => {
    const f = file(p("The shop opens."));
    expect((await saved(f, written([/(\} )(The)/u, "$1[lang German] $2"]))).told).toContain("lang de-DE");
    expect((await saved(f, written(["shop", "[shop]{lang English}"]))).told).toContain("lang en-US");
  });
});

describe("words typed in another language than the document's", () => {
  const ENGLISH = p("The shed is open to all members of the club from nine to five.") + p("Please sign the book by the door as you leave.");
  const FRENCH = ["Le hangar est ouvert à tous les membres du club de neuf à cinq heures.", "Apportez un sac pour les pièces et signez le livre avec la date."];
  it("are marked in it over several lines, which the save says once, and keep one that their line says", async () => {
    for (const as of [{}, { tracked: true }]) {
      const s = await saved(file(ENGLISH), under("as you leave", ...FRENCH), as);
      expect([spokenIn(s.xml(), "Le hangar"), spokenIn(s.xml(), "Apportez"), spokenIn(s.xml(), "The shed"), s.told.split("the words are French").length]).toEqual(["fr-FR", "fr-FR", "", 2]);
    }
    const t = await saved(file(ENGLISH), under("as you leave", `[lang fr-BE] ${FRENCH[0]}`, FRENCH[1] ?? ""));
    expect(spokenIn(t.xml(), "Le hangar")).toBe("fr-BE");
  });
  it("are marked in a table's column, and the column beside it is not", async () => {
    const s = await saved(file(ENGLISH), under("as you leave", "", "| Rule | Règle |", `| The shed is open to all of the members. | ${FRENCH[0]} |`, `| Bring a bag for the parts and sign the book. | ${FRENCH[1]} |`, ""));
    expect([spokenIn(s.xml(), "Le hangar"), spokenIn(s.xml(), "Bring a bag")]).toEqual(["fr-FR", ""]);
  });
  it("tell none in a name, a short line or a title in quotes", async () => {
    const s = await saved(file(ENGLISH), under("as you leave", "Café Lumière", "Merci pour le thé.", "“Sur le pont d’Avignon”", "“Dans le port d’Amsterdam”", "The club sings at five."));
    expect(s.xml()).not.toContain("w:lang");
  });
});
