// What somebody made of a cut, put onto the whole file it was cut from: as it is, or changed since. The rest of the file
// stays the same bytes, and the answer has the cut for the next join.
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
import { expect, test } from "vitest";
import { cut, forget, join, type CutFile } from "../index.ts";
import { changed, linesOf, named, reading, texts } from "../testing/calls.ts";
import { BY, cutOf, joined } from "../testing/cuts.ts";
import { HEADING, ITEM, link, noteMark, para, partOf, replaced, run, table, word } from "../testing/word.ts";
import type { WordReading } from "../types.ts";

/** The parts of two files that are not the same bytes. */
function partsApart(a: Uint8Array, b: Uint8Array): string[] {
  const [x, y] = [a, b].map((bytes) => {
    const r = openPackage(bytes, DEFAULT_LIMITS);
    if (!r.ok) throw new Error(r.refusal.detail);
    return r.doc;
  });
  if (x === undefined || y === undefined) return [];
  const bytes = (doc: typeof x, name: string): string => {
    const r = partBytes(doc, name);
    return r?.ok === true ? Buffer.from(r.bytes).toString("latin1") : "";
  };
  return [...new Set([...packageParts(x), ...packageParts(y)].map((p) => p.name as string))].filter((name) => bytes(x, name) !== bytes(y, name));
}

const items = ["Dues are paid monthly.", "The club keeps a list.", "A berth may not be let.", "Guests sign the book.", "Keys are handed back."];
const rules = word(
  para(run("Loft rules"), { props: HEADING }) +
    para(run("The loft is swept weekly."), { id: "1A2B3C4D" }) +
    items.map((t) => para(run(t), { props: ITEM })).join("") +
    para(run("The gate is shut at dusk.") + noteMark(1), { id: "2A2B3C4D" }) +
    table([["Berth", "Length"], ["Tern", "9 m"], ["Heron", "7 m"]]) +
    para(run("The beam is tarred ") + link("rIdTar", run("in May")) + run(".")),
  { links: { rIdTar: "https://example.org/tar" }, header: para(run("Heron Rowers")), footnotes: { 1: "By the last one out." } },
);

test("words, new lines and a line taken out in the cut stand in the whole file, and every other part is the same bytes", async () => {
  const base = await cutOf(rules, "swept", "gate is shut", "Tern |");
  const theirs = await changed(base.file, [
    { find: "swept weekly", text: "swept **daily**" },
    { after: await named(base.file, "swept"), text: "The oars are oiled." },
    { find: "9 m", text: "10 m" },
  ]);
  const r = await joined({ base, theirs: theirs.file, now: rules });
  const want = await texts(rules);
  want.splice(1, 1, "The loft is swept **daily**.", "The oars are oiled.");
  expect(await texts(r.file)).toEqual(want.map((t) => t.replace("9 m", "10 m")));
  expect(partsApart(rules, r.file)).toEqual(["/word/document.xml"]);
  expect(r.differs).toEqual([]);
  expect(r.changes.map((c) => c.kind)).toEqual(["text", "added", "text"]);
  // The two gone lines of a longer cut go, and what stands between them stays.
  const more = await cutOf(rules, "Dues", "club keeps", "Guests");
  const fewer = await changed(more.file, [{ remove: await named(more.file, "Dues") }]);
  expect((await texts((await joined({ base: more, theirs: fewer.file, now: rules })).file)).filter((t) => t.includes("⟨"))).toEqual([
    expect.stringMatching(/⟨1\.⟩ The club keeps a list\.$/u),
    expect.stringMatching(/⟨2\.⟩ A berth may not be let\.$/u),
    expect.stringMatching(/⟨3\.⟩ Guests sign the book\.$/u),
    expect.stringMatching(/⟨4\.⟩ Keys are handed back\.$/u),
  ]);
});

test("the cut in the answer is the base of the next join, and a file held open gives the bytes of one opened anew", async () => {
  const run_ = async (fresh: boolean): Promise<Uint8Array> => {
    let [now, base]: [Uint8Array, CutFile] = [rules, await cutOf(rules, "swept", "club keeps")];
    for (const [find, text] of [["weekly", "daily"], ["a list", "a list of berths"], ["daily.", "daily.\nThe oars are oiled."]] as const) {
      const line = await named(base.file, find);
      const was = (await linesOf(base.file)).find((l) => l.line === line)?.text ?? "";
      const theirs = await changed(base.file, [{ line, text: was.replace(find, text) }]);
      if (fresh) forget();
      const r = await joined({ base: { file: base.file, places: JSON.parse(JSON.stringify(base.places)) as CutFile["places"] }, theirs: theirs.file, now });
      [now, base] = [r.file, r.cut];
      for (const p of base.places.blocks) {
        const [small, long] = [(await linesOf(base.file)).find((l) => l.at === p.cutAt), (await linesOf(now)).find((l) => l.at === p.at)];
        expect(small?.text).toBe(long?.text);
      }
    }
    return now;
  };
  const held = await run_(false);
  expect((await texts(held)).slice(1, 5)).toEqual(["The loft is swept daily.", "The oars are oiled.", expect.stringContaining("Dues"), expect.stringMatching(/⟨2\.⟩ The club keeps a list of berths\.$/u)]);
  expect(Buffer.compare(held, await run_(true))).toBe(0);
});

test("lines are found in a file that has moved on, by their id or their words, and both sides' words stand", async () => {
  const base = await cutOf(rules, "swept", "berth may not", "Heron |");
  const theirs = await changed(base.file, [{ find: "swept weekly", text: "swept daily" }, { find: "may not be let", text: "may never be let" }, { find: "7 m", text: "8 m" }]);
  const now = await changed(rules, [
    { after: await named(rules, "Loft rules"), text: "Read them once a year.\nAnd keep them." },
    { find: "The loft is", text: "The old loft is" },
    { find: "Tern", text: "Gull" },
    { remove: await named(rules, "Dues") },
  ]);
  const r = await joined({ base, theirs: theirs.file, now: now.file });
  const all = await texts(r.file);
  expect(all).toContain("The old loft is swept daily.");
  expect(all).toContain("| Heron | 8 m |");
  expect(all).toContain("| Gull | 9 m |");
  expect(all.find((t) => t.includes("never"))).toMatch(/⟨2\.⟩ A berth may never be let\.$/u);
  expect(r.clashes).toEqual([]);
  // The whole table is in the cut, and so is what the other side made of its other row.
  expect(r.differs.map((c) => c.now)).toEqual(["The old loft is swept daily.", expect.stringContaining("never"), "| Gull | 9 m |"]);
});

test("words written into a line that `now` has no more stand where the line stood, as a clash, whatever `prefer` says and whether any line of the cut is left", async () => {
  const at = (await texts(rules)).findIndex((t) => t.includes("swept"));
  const now = await changed(rules, [{ remove: await named(rules, "swept") }]);
  for (const lines of [["Loft rules", "swept"], ["swept"]])
    for (const prefer of ["now", "theirs"] as const) {
      const base = await cutOf(rules, ...lines);
      const theirs = await changed(base.file, [{ find: "swept weekly", text: "swept daily" }]);
      const r = await joined({ base, theirs: theirs.file, now: now.file }, { prefer });
      expect(r.notes.map((n) => n.code)).toContain("line_gone");
      expect(await texts(r.file)).toEqual((await texts(rules)).with(at, "The loft is swept daily."));
      expect(r.clashes).toMatchObject([{ theirs: "The loft is swept daily.", now: null, stands: "theirs" }]);
      // The line is one of the cut's again, and its place is not said to be empty.
      expect(r.cut.places.blocks.filter((p) => p.count === 0)).toEqual([]);
      expect(await joined({ base: r.cut, theirs: r.cut.file, now: r.file })).toMatchObject({ clashes: [], notes: [] });
    }
});

test("a line that went and that nobody wrote in stays away, and with none of the lines beside it left there is no place for words", async () => {
  const now = await changed(rules, [{ remove: await named(rules, "swept") }]);
  const base = await cutOf(rules, "swept");
  expect(await texts((await joined({ base, theirs: base.file, now: now.file })).file)).toEqual(await texts(now.file));
  const theirs = await changed(base.file, [{ find: "weekly", text: "daily" }]);
  expect(await join({ base, theirs: theirs.file, now: word(para(run("Something else."))) }, BY)).toMatchObject({ ok: false, refused: [{ code: "lines_gone" }] });
});

test("where the whole file tracks changes, what was made of the cut is tracked in it, under an id that is free there", async () => {
  const other = await changed(rules, [{ find: "Loft rules", text: "Barn rules" }], { tracked: true });
  const base = await cutOf(other.file, "gate is shut");
  const theirs = await changed(base.file, [{ find: "at dusk", text: "at nine" }], { tracked: false });
  const r = await joined({ base, theirs: theirs.file, now: other.file }, { tracked: true });
  const ids = [...partOf(r.file).matchAll(/<w:(?:ins|del) [^>]*w:id="(\d+)"/gu)].map((m) => m[1]);
  expect(ids.length).toBeGreaterThan(3);
  expect(new Set(ids).size).toBe(ids.length);
  expect((await linesOf(r.file)).find((l) => l.text.includes("nine"))?.pending.map((p) => `${p.kind} ${p.text}`).sort()).toEqual(["deletion dusk", "insertion nine"]);
});

test("a note put in the cut comes with its words, under an id that no other note of the file has", async () => {
  const file = word(para(run("The gate is shut.") + noteMark(1)) + para(run("The keys hang there.") + noteMark(2)) + para(run("The beam is tarred.")), { footnotes: { 1: "At dusk.", 2: "By the door." } });
  const base = await cutOf(file, "gate", "beam");
  const noted = replaced(base.file, "/word/footnotes.xml", (xml) => xml.replace("</w:footnotes>", `<w:footnote w:id="2">${para(`<w:r><w:footnoteRef/></w:r>${run(" Twice.")}`)}</w:footnote></w:footnotes>`));
  const theirs = replaced(noted, "/word/document.xml", (xml) => xml.replace(run("The beam is tarred."), run("The beam is tarred.") + noteMark(2)));
  const r = await joined({ base, theirs, now: file });
  expect(await texts(r.file)).toEqual(["The gate is shut.[^1]", "The keys hang there.[^2]", "The beam is tarred.[^3]", "[^1]: At dusk.", "[^2]: By the door.", "[^3]: Twice."]);
  expect(partOf(r.file)).toContain('<w:footnoteReference w:id="3"/>');
});

test("where nothing was changed in the cut, the bytes of now come back", async () => {
  const base = await cutOf(rules, "gate is shut", "beam");
  const r = await joined({ base, theirs: base.file, now: rules });
  expect(r.file).toBe(rules);
  expect(r.changes).toEqual([]);
});

test("a base that is no cut's answer is refused", async () => {
  const { file } = await cutOf(rules, "swept");
  expect(await join({ base: { file, places: {} as CutFile["places"] }, theirs: file, now: rules }, BY)).toMatchObject({ ok: false, refused: [{ code: "places_unread" }] });
});

test("a line that both sides changed is found though nothing else of the file is left beside it", async () => {
  const file = word(para(run("The rent is £612.40 a month and is paid on the first day.")));
  const base = await cut(file, [{ at: 0 }]);
  if (!base.ok) throw new Error("no cut");
  const other = (sum: string, from: Uint8Array): Uint8Array => replaced(from, "/word/document.xml", (x) => x.replace("£612.40", sum));
  const r = await joined({ base, theirs: other("£634.40", base.file), now: other("£612.90", file) });
  // No sum comes out that neither side wrote.
  expect(await texts(r.file)).toEqual(["The rent is £612.90 a month and is paid on the first day."]);
  expect(r.clashes).toMatchObject([{ stands: "now" }]);
});

test("read says behind each join onto a cut what it says of that file opened anew, whoever read or changed the one before", async () => {
  const held: { readonly file: Uint8Array; readonly said: WordReading }[] = [];
  let now = rules;
  for (const [words, author] of [["swept", "Ann Teal"], ["gate is shut", "Kim Ash"], ["club keeps", "Ann Teal"]] as const) {
    await reading(now);
    const base = await cutOf(now, words);
    const theirs = await changed(base.file, [{ line: await named(base.file, words), text: "**Nobody** comes." }, { comment: await named(base.file, words), text: "Who says so?" }]);
    const { file } = await joined({ base, theirs: theirs.file, now }, { author, tracked: true });
    held.push({ file, said: await reading(file) });
    now = (await changed(file, [{ after: await named(file, "Nobody"), text: "Put in beside it." }], { author: "Kim Ash", tracked: true })).file;
  }
  for (const { file, said } of held) {
    forget();
    expect(await reading(file)).toEqual(said);
  }
});

test("a line of a cut that somebody cut in several meanwhile is there with all its parts, whichever of them has its name", async () => {
  const [swept, tar] = ["The loft is swept every Monday by its older members.", "Fresh tar stands outside."];
  const [as, tarred] = [{ id: "1A2B3C4D" }, para(run(tar), { id: "2A2B3C4D" })];
  const file = word(para(run("Rules"), { props: HEADING }) + para(run(swept), as) + tarred);
  const base = await cutOf(file, "swept", "Fresh tar");
  const added = (await changed(base.file, [{ after: await named(base.file, "swept"), text: "Ladders stay upstairs." }], { ...BY, tracked: false })).file;
  const sum = (await changed(base.file, [{ find: "older", text: "younger" }], { ...BY, tracked: false })).file;
  const parts = ["The loft is swept", " every Monday", " by its older members."];
  for (const own of [0, 2]) {
    const now = word(para(run("Rules"), { props: HEADING }) + parts.map((t, k) => para(run(t), k === own ? as : {})).join("") + tarred);
    expect(await texts((await joined({ base, theirs: added, now }, { tracked: false })).file)).toEqual(["# Rules", ...parts, "Ladders stay upstairs.", tar]);
    const r = await joined({ base, theirs: sum, now }, { tracked: false });
    expect([r.clashes, await texts(r.file)]).toEqual([[], ["# Rules", parts[0], parts[1], " by its younger members.", tar]]);
  }
});
