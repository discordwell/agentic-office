// How a line of the folder is read when it lost its name, its tag, its number or its line break, or holds a space, a
// break or a hyphen of its own kind: what the line says is written, and what it does not say stays as the file has it.
import { describe, expect, it } from "vitest";
import { bare, file, itemOf, listed, p, saved, under, written } from "../testing/word-folder.ts";
import { marks, reviewed, turned, words } from "../testing/word-marks.ts";
import { commented, HEADING, para, partOf, picture, run, table, textBox, tracked, word } from "../testing/word.ts";

const RED = '<w:color w:val="FF0000"/>';
const looked = (text: string, look: string): string => `<w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const styleOf = (f: Uint8Array, text: string): string => /<w:pStyle w:val="(\w+)"/u.exec(partOf(f).match(/<w:p>.*?<\/w:p>/gsu)?.find((x) => x.includes(text)) ?? "")?.[1] ?? "Normal";
const unnamed = (lines: string[]): string[] => lines.map(bare);

describe("a line without its name or its tag", () => {
  const club = (): Uint8Array => file(para(run("Club rules"), { props: HEADING }), p("Boats are booked."), p("Oars are dried.", '<w:jc w:val="right"/>'), table([["Berth", "Fee"], ["North", "4"]]), para(textBox(p("Ring twice."))), p("Ask at the desk."));
  it("is the line of the file with its words, and typing all again changes nothing", async () => {
    const s = await saved(club(), unnamed);
    expect(partOf(s.file ?? club())).toBe(partOf(club()));
  });
  it("keeps its look as its words change, and goes with its words to where it is typed", async () => {
    const s = await saved(club(), (l) => unnamed(l).map((x) => x.replace("Oars are dried", "Oars are dried and stored")));
    expect(partOf(s.file)).toMatch(/<w:jc w:val="right"\/><\/w:pPr><w:r><w:t[^>]*>Oars are dried and stored/u);
    const t = await saved(club(), (l) => { const [a = "", b = "", c = "", ...rest] = unnamed(l); return [a, ...rest.slice(0, 3), b, c, ...rest.slice(3)]; });
    expect(await words(t.file)).toEqual(["# Club rules", "| Berth | Fee |", "| North | 4 |", "Boats are booked.", expect.stringContaining("Oars are dried."), '⟦text box: "Ring twice."⟧', "Ask at the desk."]);
  });
  it("is in the style the text's plain lines share where it is new, and in Normal where the one plain line is a title", async () => {
    const body = (style: string, ...of: string[]) => file(...of.map((t) => para(run(t), { props: `<w:pStyle w:val="${style}"/>` })));
    expect(styleOf((await saved(body("BodyText", "One.", "Two."), under("Two.", "Three."))).file, "Three")).toBe("BodyText");
    expect(styleOf((await saved(body("Title", "One."), under("One.", "Two."))).file, "Two")).toBe("Normal");
  });
  it("with spaces before its name or its words is that line, and holds none of them", async () => {
    const s = await saved(club(), (l) => under("Boats", "   Nets are mended.")(l.map((x) => (x.includes("Boats") ? `  \t${x.replace("booked", "let")}` : x))));
    expect((await words(s.file)).slice(1, 3)).toEqual(["Boats are let.", "Nets are mended."]);
  });
});

describe("a line that ran into the ↳ line over or under it", () => {
  const f = (): Uint8Array => word(para(commented(1, run("It opened in May."))) + p("Nobody was sure.") + p("It did."), { comments: { 1: "Is it so?" } });
  const ran = (now: (line: string) => string) => (l: string[]) => {
    const k = l.findIndex((x) => x.includes("↳"));
    return [...l.slice(0, k), `${l[k]}${now(l[k + 1] ?? "")}`, ...l.slice(k + 2)];
  };
  it("is still the paragraph it was, its words changed or not, and the comment stays", async () => {
    for (const now of ["Nobody was sure.", "Nobody knew."]) {
      const s = await saved(f(), ran((x) => x.replace("Nobody was sure.", now)));
      expect([await words(s.file ?? f()), partOf(s.file ?? f()).includes("commentReference")]).toEqual([["It opened in May.", now, "It did."], true]);
    }
  });
  it("holds the save where both were changed, named, and nothing is lost", async () => {
    const s = await saved(f(), (l) => ran((x) => x.replace("Nobody", "No one"))(l.map((x) => x.replace("Is it so?", "Is it not?"))));
    expect([s.outcome, s.problems.map((x) => x.at?.line)]).toEqual(["refused", [2]]);
  });
});

describe("a list's line", () => {
  const tasks = (...of: string[]): Uint8Array => listed(file(...of.map((t) => p(t, itemOf(7))), p("End.")), { 7: [["decimal", "%1.", 900]] });
  const indent = (f: Uint8Array): (string | undefined)[] => [...partOf(f).matchAll(/w:numId w:val="(\d+)"/gu)].map((m) => m[1]);
  it("typed with another form of number takes the form, each new line under it too, and keeps the list's indent", async () => {
    const s = await saved(tasks("Sweep.", "Lock up."), (l) => under("Lock up.", "- c) Put the lights out.")(written(["⟨1.⟩", "a)"], ["⟨2.⟩", "b)"])(l)));
    expect((await words(s.file)).slice(0, 3)).toEqual(["- ⟨a)⟩ Sweep.", "- ⟨b)⟩ Lock up.", "- ⟨c)⟩ Put the lights out."]);
    expect(new Set(indent(s.file)).size).toBe(1);
    expect(partOf(s.file, "/word/numbering.xml").match(/w:left="900"/gu)?.length ?? 0).toBeGreaterThan(1);
  });
  it("typed with its own number again has it once, and one after the last goes on in the list", async () => {
    const s = await saved(tasks("Sweep.", "Lock up."), (l) => under("Lock up.", "3. Put the lights out.")(written(["⟨1.⟩ Sweep.", "1. Sweep the hall."])(l)));
    expect((await words(s.file)).slice(0, 3)).toEqual(["- ⟨1.⟩ Sweep the hall.", "- ⟨2.⟩ Lock up.", "- ⟨3.⟩ Put the lights out."]);
  });
  it("typed 1. after other text starts a list of its own", async () => {
    const s = await saved(tasks("Sweep.", "Lock up."), under("End.", "1. Ring the bell."));
    expect((await words(s.file)).at(-1)).toBe("- ⟨1.⟩ Ring the bell.");
  });
  it("made in a tracked save has its number as a change of the paragraph, and one added goes whole; both answers hold", async () => {
    const f = (): Uint8Array => tasks("Sweep.", "Lock up.");
    const made = await reviewed(f(), written(["End.", "- End."]));
    expect([marks(partOf(made.pending.file)), (await words(made.accepted.file)).at(-1), await words(made.rejected.file)]).toEqual([["pPrChange"], "- ⟨3.⟩ End.", await words(f())]);
    const added = await reviewed(f(), under("Lock up.", "- Put the lights out."));
    expect([(await words(added.accepted.file))[2], await words(added.rejected.file)]).toEqual(["- ⟨3.⟩ Put the lights out.", await words(f())]);
  });
  it("that ends the text under a table, taken out, leaves no number alone there, and Reject gives it back", async () => {
    const items = listed(file(table([["Berth", "Fee"]]), p("Sweep.", itemOf(7)), p("Lock up.", itemOf(7))), { 7: [["decimal", "%1."]] });
    const last = (f: Uint8Array): string => /<w:p>(?:(?!<w:p>).)*<\/w:p>(?=<w:sectPr|<\/w:body)/su.exec(partOf(f))?.[0] ?? "";
    const without = (l: string[]): string[] => l.filter((x) => !/Sweep|Lock/u.test(x));
    const r = await reviewed(items, without);
    for (const f of [(await saved(items, without)).file, r.accepted.file]) expect(last(f)).not.toMatch(/<w:t|<w:numId w:val="7"/u);
    expect(await words(r.rejected.file)).toEqual(await words(items));
  });
});

describe("spaces, breaks and hyphens in a line", () => {
  it("beside a break typed ↵ are no part of the words, and those of the file's own break stay", async () => {
    const own = para('<w:r><w:t xml:space="preserve">Opens at nine </w:t><w:br/><w:t xml:space="preserve"> each day.</w:t></w:r>');
    const s = await saved(file(own, p("Tea is sold.")), written(["Tea is", "Tea ↵ is"], ["each day", "each dry day"]));
    expect(partOf(s.file).replace(/<w:br\/>/gu, "/").replace(/<\/w:p>/gu, "|").replace(/<[^>]*>/gu, "")).toContain("Opens at nine / each dry day.|Tea/is sold.|");
  });
  it("at the line's end goes where the line showed it and no longer does, and stays where it never did", async () => {
    const f = file(para(run("Tea is sold.") + looked(" ", '<w:highlight w:val="yellow"/>')), p("Ask here. "));
    const s = await saved(f, written(["[ ]{highlight yellow}", ""], ["Ask here.", "Ask there."]));
    expect(partOf(s.file).match(/<w:t[^>]*>[^<]*/gu)?.map((x) => x.replace(/^[^>]*>/u, ""))).toEqual(["Tea is sold.", "Ask there. "]);
  });
  it("kept in the file as a line's end holds back no change of the words", async () => {
    const s = await saved(file(para(run("Term:\n      12 months ") + tracked("del", 5, "flat ") + tracked("ins", 6, "firm ") + run("and fixed."))), (l) => written(["fixed", "sure"])([...turned("accept")(l)]));
    expect(partOf(s.file).replace(/<[^>]*>/gu, "").replace(/\s+/gu, " ")).toContain("Term: 12 months firm and sure.");
  });
  it("typed as a hyphen that does not break, or a soft one, are Word's own elements in the text and a table", async () => {
    const s = await saved(file(p("Tickets are sold.")), under("Tickets", "Cash\u2011free, in \u00adadvance.", "", "| Light\u2011house |", "", "End."));
    expect([s.xml().match(/<w:noBreakHyphen\/>/gu)?.length, s.xml().match(/<w:softHyphen\/>/gu)?.length]).toEqual([2, 1]);
    expect((await words(s.file)).slice(1, 3)).toEqual(["Cash\u2011free, in \u00adadvance.", expect.stringContaining("Light\u2011house |")]);
  });
  it("show a look of their own, which goes with that of the words beside them", async () => {
    const f = file(para(run("If you begin") + looked(" ", RED) + run("now.")), para(run("The ") + looked("actual", RED) + looked(" ", RED) + run("day.")));
    expect(await words(f)).toEqual(["If you begin[ ]{colour FF0000}now.", "The [actual ]{colour FF0000}day."]);
    const s = await saved(f, written(["[actual ]{colour FF0000}", "actual "]));
    expect(partOf(s.file).slice(partOf(s.file).indexOf("actual") - 60)).not.toContain("FF0000");
  });
  it("lose a mark with the words of the line or the cell that lose it", async () => {
    const bold = looked("Fees", "<w:b/>") + looked(" ", "<w:b/>") + looked("due", "<w:b/>");
    const s = await saved(file(para(bold), table([["x"]]).replace(run("x"), bold), p("End.")), (l) => l.map((x) => x.replace(/\*\*/gu, "")));
    expect(partOf(s.file)).not.toContain("<w:b/>");
  });
});

describe("what a line cannot be", () => {
  it("an empty one typed as a spacer is refused, with the space to give the line beside it", async () => {
    const s = await saved(file(p("High water.")), under("High water.", "Low water.", "⍽", "Boats leave."));
    expect(s.told).toMatch(/\[12 pt before\] Boats leave\./u);
    const t = await saved(file(p("High water.")), under("High water.", "Low water.", "⍽"));
    expect(t.told).toMatch(/\[12 pt after\] Low water\./u);
  });
  it("a look that a row's cells do not take is refused with where it goes, and is never written as words", async () => {
    const f = file(p("Fees."), table([["Berth", "Fee"]]), p("End."));
    const s = await saved(f, written([/(\} )\| Berth/u, "$1[12 pt after] | Berth"]));
    expect([s.outcome, /\[cells 12 pt after\]/u.test(s.told), partOf(s.file ?? f).includes("12 pt")]).toEqual(["refused", true, false]);
  });
  it("a line ao writes itself in styles.md is put back and said, and the rest of the save is written", async () => {
    const s = await saved(file(p("Fees."), table([["Berth", "Fee"]])), { "body.md": written(["Fees.", "Dues."]), "styles.md": (l) => l.map((x) => (x.startsWith("To change") ? `${x} or not` : x.startsWith("table ") ? x.replace("0.5 pt", "2 pt") : x)) });
    expect([(await words(s.file))[0], s.told.match(/styles\.md line \d+(?=:.*put back)/gu)]).toEqual(["Dues.", ["styles.md line 2", "styles.md line 4"]]);
  });
});

it("a picture's line taken out takes the picture out of the file", async () => {
  const f = word(p("Fees.") + para(picture) + p("End."), { image: '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"/>' });
  const s = await saved(f, (l) => l.filter((x) => !/picture|image/iu.test(x)));
  expect([partOf(s.file).includes("w:drawing"), partOf(s.file, "/word/_rels/document.xml.rels").includes("image1")]).toEqual([false, false]);
});
