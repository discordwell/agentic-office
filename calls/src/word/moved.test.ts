// Lines put elsewhere in the text: a line goes to its new place as it stands, with its marks, its notes, its boxes and
// the looks no line shows, and with changes tracked it is one move in Word's form, which one word decides.
import { describe, expect, it, test } from "vitest";
import { each } from "../testing/each.ts";
import { body, marks, turned, words } from "../testing/word-marks.ts";
import { file, laidOut, p, saved, under, type WordSaved } from "../testing/word-folder.ts";
import { commented, link, marked, noteMark, para, partOf, run, SECTION_END, table, textBox, tracked, word } from "../testing/word.ts";

type Lines = (lines: string[]) => readonly string[];
const isUnder = (l: string): boolean => /^\s*↳ /u.test(l);
/** The line that holds `text`, with its ↳ lines, put under the one that holds `after`, "" for the top; `edit` made in it. */
const move = (text: string, after: string, edit: (l: string) => string = (l) => l): Lines => (all) => {
  const at = all.findIndex((l) => !isUnder(l) && l.includes(text));
  let end = at + 1;
  while (/^\s*↳ |^\{\w+\} ⟦text box/u.test(all[end] ?? "")) end++;
  const rest = all.toSpliced(at, end - at);
  let to = after === "" ? 0 : rest.findIndex((l) => l.includes(after)) + 1;
  while (isUnder(rest[to] ?? "")) to++;
  return rest.toSpliced(to, 0, ...all.slice(at, end).map((l, k) => (k === 0 ? edit(l) : l)));
};
const both = (...edits: readonly Lines[]): Lines => (all) => edits.reduce<readonly string[]>((ls, e) => e([...ls]), all);
const done = async (made: Uint8Array, edit: Lines, track = false): Promise<WordSaved> => {
  const s = await saved(made, edit, { tracked: track });
  expect(s.problems).toEqual([]);
  return s;
};
const TAIL = [p("Oats and rye."), p("Pay at the hut."), p("End.")].join("");

describe("a line moved in a direct save takes along what stands on it", () => {
  const run2 = '<w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:spacing w:val="20"/><w:caps/></w:rPr><w:t>harbour</w:t></w:r>';
  const made = { comments: { 3: "How deep?" }, footnotes: { 2: "By the slip." }, links: { rId20: "https://alder.example/rules" } };
  it("whatever it is", () =>
    each([
      ["a bookmark and a comment on its words", run("The ") + marked("Bond", 5, commented(3, run("berth"))) + run(" is dry.")],
      ["a footnote", run("The berth") + noteMark(2) + run(" is dry.")],
      ["a text box, whose line goes with it", textBox(p("Boxed words.")) + run("The berth is dry.")],
      ["a link", run("The berth is ") + link("rId20", run("dry")) + run(".")],
      ["looks that no line shows", run("The berth in the ") + run2 + run(" is dry.")],
    ], async (_, runs) => {
      const line = para(runs);
      const s = await done(word(line + TAIL, made), move("The berth", "Pay at"));
      expect(s.xml()).toContain(p("Pay at the hut.") + line + p("End."));
      // An edit of its words goes with it, and nothing else of it changes.
      const edited = await done(word(line + TAIL, made), move("The berth", "Pay at", (l) => l.replace("The berth", "The new berth")));
      expect(body(edited.file).replace("The new ", "The ")).toBe(body(s.file));
    }));
  it("a bookmark that runs on into the next line stays with the rest of its words", async () => {
    const first = para(`${run("The berth ")}<w:bookmarkStart w:id="5" w:name="Bond"/>${run("is dry.")}`);
    const s = await done(file(first, para(`${run("It is let")}<w:bookmarkEnd w:id="5"/>`), TAIL), move("The berth", "Pay at"));
    const xml = s.xml();
    expect(xml.indexOf("<w:bookmarkStart")).toBeLessThan(xml.indexOf("It is let"));
    expect(xml.match(/<w:bookmark(?:Start|End)/gu)).toHaveLength(2);
  });
  it("a look or a link that its line shows no more goes, and is said to", async () => {
    const made2 = word(para(run("The berth is ") + link("rId20", run("dry")) + run("."), { props: '<w:jc w:val="center"/>' }) + TAIL, made);
    const s = await done(made2, move("The berth", "Pay at", (l) => l.replace("[centered] ", "").replace(/\[dry\]\([^)]*\)/u, "dry")));
    expect([await words(s.file), /w:jc w:val="center"|w:hyperlink/u.test(s.xml())]).toEqual([["Oats and rye.", "Pay at the hut.", "The berth is dry.", "End."], false]);
    expect(s.told.split("\n").filter((l) => /aligned left|link taken off/u.test(l))).toHaveLength(2);
  });
});

test("the last line moved up leaves no empty paragraph behind it, and Reject puts a tracked one back", async () => {
  const last = para(run("The ") + marked("Bond", 5, run("berth")) + run(" is dry."));
  const made = file(p("Oats."), p("Pay."), last);
  expect(body((await done(made, move("The berth", "Oats."))).file)).toContain(p("Oats.") + last + p("Pay.") + "<w:sectPr>");
  const s = await done(made, move("The berth", "Oats."), true);
  expect(await words((await saved(s.file, turned("reject"))).file)).toEqual(["Oats.", "Pay.", "The berth is dry."]);
  expect((await words((await saved(s.file, turned("accept"))).file)).filter((l) => l !== "")).toEqual(["Oats.", "The berth is dry.", "Pay."]);
});

describe("a line moved with changes tracked", () => {
  const made = word(para(run("The ") + marked("Bond", 5, commented(3, run("berth"))) + run(" is dry.")) + TAIL, { comments: { 3: "How deep?" } });
  const moved = async (): Promise<Uint8Array> => (await done(made, move("The berth", "Pay at"), true)).file;
  it("is one move with one ↳ line, whose word decides both its places, its marks with it", async () => {
    const pending = await moved();
    const under = ((await laidOut(pending)).get("body.md") ?? "").split("\n").filter((l) => l.includes("↳ your pending"));
    expect([under.length, new Set(partOf(pending).match(/w:name="move[^"]*"/gu)).size]).toEqual([1, 1]);
    const accepted = await saved(pending, turned("accept"));
    expect(await words(accepted.file)).toEqual(["Oats and rye.", "Pay at the hut.", "The berth is dry.", "End."]);
    expect(accepted.xml()).toMatch(/<w:bookmarkStart [^>]*Bond[^>]*>(?:(?!<\/w:p>).)*berth/su);
    expect(body((await saved(pending, turned("reject"))).file)).toBe(body(made));
  });
  it("takes a later save's edits in the move: a word in it, a comment on it, a line under it, and its removal", async () => {
    const pending = await moved();
    const more = await done(pending, (all) => all.map((l) => (isUnder(l) ? l : l.replace("is dry", "is very dry"))), true);
    expect(await words((await saved(more.file, turned("accept"))).file)).toContain("The berth is very dry.");
    expect((await words((await saved(more.file, turned("reject"))).file))[0]).toBe("The berth is dry.");
    const next = await done(pending, under("Pay at", "Ring first."), true);
    expect(await words((await saved(next.file, turned("reject", "Ring first"))).file)).toContain("The berth is dry.");
    const gone = await done(pending, (all) => all.filter((l) => !l.includes("The berth") && !l.includes("↳")), true);
    expect([...new Set(marks(gone.xml()))].filter((m) => m.includes("moveTo"))).toEqual([]);
    expect(await words((await saved(gone.file, turned("reject"))).file)).toEqual(await words(made));
  });
});

describe("a line goes into a table's cell and out of one", () => {
  const grid = table([["Oats", "Bin 1"], ["Rye", "Bin 2"]]);
  const id = async (made: Uint8Array, text: string): Promise<string> => /\{(\w{6})\}/u.exec(((await laidOut(made)).get("body.md") ?? "").split("\n").find((l) => l.includes(text)) ?? "")?.[1] ?? "";
  it("as the paragraph it is, tracked or not", () =>
    each([[false], [true]], async (track) => {
      const line = para(run("The ") + marked("Bond", 5, run("berth")) + run(" is dry."));
      const made = file(line, grid, p("End."));
      const anchor = await id(made, "The berth");
      const into = await done(made, (all) => all.flatMap((l) => (l.includes("The berth") ? [] : [l.replace("Bin 1 |", `Bin 1 ¶ {${anchor}} The berth is dry. |`)])), track);
      const now = track ? (await saved(into.file, turned("accept"))).file : into.file;
      expect(partOf(now)).toContain(`${p("Bin 1")}${line}</w:tc>`);
      if (track) expect(body((await saved(into.file, turned("reject"))).file)).toBe(body(made));
      const held = await id(now, "The berth is dry.");
      const inside = /\{(\w{6})\} The berth/u.exec((await laidOut(now)).get("body.md") ?? "")?.[1] ?? held;
      const out = await done(now, (all) => all.flatMap((l) => (l.includes("The berth") ? [l.replace(/ ¶ \{\w+\} The berth is dry\./u, "")] : l.includes("End.") ? [`{${inside}} The berth is dry.`, l] : [l])), track);
      expect((await words((track ? await saved(out.file, turned("accept")) : out).file)).map((l) => l.replace(" ¶ |", " |"))).toEqual(["| Oats | Bin 1 |", "| Rye | Bin 2 |", "The berth is dry.", "End."]);
    }));
});

describe("a table and its rows moved", () => {
  const cells = [[noteMark(2), "a footnote"], [commented(3, run("dry")), "a comment"]] as const;
  it("a table goes past a line as it stands, whatever its cells hold", () =>
    each(cells, async (runs) => {
      const grid = table([["Oats", "Bin 1"], ["Rye", "HERE"]]).replace(run("HERE"), run("Bin 2") + runs);
      const made = word(grid + p("Pay at the hut.") + p("End."), { comments: { 3: "How dry?" }, footnotes: { 2: "By the slip." } });
      const down: Lines = (all) => {
        const of = all.filter((l) => /⟦table|\} \|/u.test(l) || isUnder(l));
        return under("Pay at", ...of)(all.filter((l) => !of.includes(l)));
      };
      expect((await done(made, down)).xml()).toContain(p("Pay at the hut.") + grid + p("End."));
    }));
  it("rows change places directly as they stand; tracked, the row is struck where it stood and put in where it goes", async () => {
    const made = file(table([["Oats", "1"], ["Rye", "2"], ["Spelt", "3"]]), p("End."));
    const s = await done(made, move("| Spelt", "⟦table"));
    expect(await words(s.file)).toEqual(["| Spelt | 3 |", "| Oats | 1 |", "| Rye | 2 |", "End."]);
    const t = await done(made, move("| Spelt", "⟦table"), true);
    expect(marks(t.xml()).filter((m) => m.startsWith("row"))).toEqual(["row ins", "row del"]);
    expect(await words((await saved(t.file, turned("reject"))).file)).toEqual(await words(made));
  });
});

test("a line goes over the break of its section, which stays where it is, and so do lines typed over and under it", async () => {
  const held = para(run("The berth is dry."), { props: /<w:sectPr>.*<\/w:sectPr>/su.exec(SECTION_END)?.[0] ?? "" });
  const made = file(p("Oats and rye."), held, p("End."));
  for (const track of [false, true]) {
    const s = await done(made, both(under("The berth", "Ring first."), move("Oats", "The berth")), track);
    const now = await words((track ? await saved(s.file, turned("accept")) : s).file);
    expect(now.filter((l) => !l.includes("⟦section")).filter((l) => l !== "")).toEqual(["The berth is dry.", "Oats and rye.", "Ring first.", "End."]);
    expect(now.findIndex((l) => l.includes("⟦section"))).toBe(now.indexOf("Ring first.") + 1);
  }
});

test("a line with somebody's pending words moves with changes tracked and keeps them pending", async () => {
  const made = file(para(run("The berth") + tracked("ins", 7, " by the slip") + run(" is dry.")), TAIL);
  const s = await done(made, move("The berth", "Pay at"), true);
  expect(body((await saved(s.file, turned("reject", "your "))).file)).toBe(body(made));
  expect(await words((await saved(s.file, turned("accept"))).file)).toEqual(["Oats and rye.", "Pay at the hut.", "The berth by the slip is dry.", "End."]);
});
