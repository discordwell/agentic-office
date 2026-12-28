// What was taken out of the whole file through a cut and comes back: in one step or several, in any order, also where
// somebody else changed the file meanwhile. At the end the markup is what it was.
import { brokenMarks, DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { expect, test } from "vitest";
import { cut, type CutFile } from "../index.ts";
import { changed, linesOf, texts } from "../testing/calls.ts";
import { cutOf, joined } from "../testing/cuts.ts";
import { commented, field, HEADING, ITEM, para, partOf, replaced, run, table, word } from "../testing/word.ts";

const DOC = "/word/document.xml";
const asKept = ({ file, places }: CutFile): CutFile => ({ file, places: JSON.parse(JSON.stringify(places)) as CutFile["places"] });
const swap = (file: Uint8Array, was: string | RegExp, now: string, part = DOC): Uint8Array => replaced(file, part, (x) => x.replace(was, () => now));
const bodyOf = (file: Uint8Array): string => (/<w:body>(.*)<\/w:body>/su.exec(partOf(file))?.[1] ?? "").replace(/<w:p><\/w:p>/gu, "<w:p/>");
const parasOf = (file: Uint8Array): string[] => bodyOf(file).match(/<w:p(?: [^>]*)?>.*?<\/w:p>|<w:p\/>/gsu) ?? [];
/** A small file with these paragraphs, as an editor writes it. */
const holding = (small: Uint8Array, paras: readonly string[]): Uint8Array =>
  replaced(small, DOC, (x) => x.replace(/(<w:body>).*?(<w:sectPr(?:(?!<w:sectPr).)*<\/w:body>)/su, (_, open: string, end: string) => `${open}${paras.join("")}${end}`));
const orders = (all: readonly string[]): string[][] => (all.length < 2 ? [[...all]] : all.flatMap((one) => orders(all.filter((x) => x !== one)).map((rest) => [one, ...rest])));

test("lines taken out one by one come back one by one, in every order, each where it stood and as it was", async () => {
  const names = ["Alpha.", "Beta.", "Gamma.", "Delta.", "Epsilon."];
  const props = ["", ITEM, HEADING, ITEM, '<w:jc w:val="center"/>'];
  for (const ids of [true, false]) {
    // A blank line on both sides of some.
    const file = word(names.map((t, k) => para(run(t), { ...(ids ? { id: `1111000${k + 1}` } : {}), props: props[k] ?? "" }) + (k % 2 === 0 ? para("") : "")).join(""));
    for (const out of [["Beta.", "Gamma."], ["Beta.", "Gamma.", "Delta."], ["Gamma.", "Epsilon."]])
      for (const elsewhere of [false, true])
        for (const back of orders(out))
          for (const isKept of [true, false]) {
          const first = await cutOf(file, ...out);
          const paras = parasOf(first.file);
          const gone = new Set<string>();
          // An editor cannot take the last paragraph out: it is emptied, and is so until its words come back, or another line's.
          let emptied = "";
          let [base, now]: [CutFile, Uint8Array] = [first, file];
          const step = async (): Promise<void> => {
            if (gone.size === out.length) emptied ||= [...gone].at(-1) ?? "";
            else if (!isKept || !gone.has(emptied)) emptied = "";
            const kept = paras.flatMap((p) => (emptied !== "" && p.includes(emptied) ? [p.replace(/<w:r>.*<\/w:r>/su, "")] : [...gone].some((t) => p.includes(t)) ? [] : [p]));
            const r = await joined({ base, theirs: holding(base.file, kept), now });
            [base, now] = [asKept(r.cut), r.file];
            expect((await texts(now)).map((t) => t.replace(/^.*[ ⟩]/u, "")).filter((t) => names.includes(t))).toEqual(names.filter((t) => !gone.has(t)));
          };
          for (const t of out) {
            gone.add(t);
            await step();
          }
          if (elsewhere) now = swap(now, "<w:body>", `<w:body>${para(run("New."))}`);
          for (const t of back) {
            gone.delete(t);
            await step();
          }
          expect(bodyOf(now).replace(para(run("New.")), "")).toBe(bodyOf(file));
        }
  }
});

test("a line typed after one of the cut and another taken out in the next step: both undone at once, each has its own place", async () => {
  const file = word(["One.", "Two.", "Three.", "Four.", "Five."].map((t) => para(run(t))).join(""));
  const base = await cutOf(file, "Two.", "Four.");
  const typed = await joined({ base, theirs: swap(base.file, para(run("Two.")), para(run("Two.")) + para(run("Typed."))), now: file });
  const out = await joined({ base: asKept(typed.cut), theirs: swap(typed.cut.file, para(run("Four.")), ""), now: typed.file });
  expect(await texts(out.file)).toEqual(["One.", "Two.", "Typed.", "Three.", "Five."]);
  const back = await joined({ base: asKept(out.cut), theirs: base.file, now: out.file });
  expect(await texts(back.file)).toEqual(await texts(file));
});

test("a line stands right behind the one it was typed after, though a line further on was taken out before; that one comes back to its own place, also with the words it had before it was changed", async () => {
  const names = ["The gate is shut at dusk.", "Dogs are kept on a lead.", "The slip is swept each week.", "Boats are washed after use.", "Keys hang by the office door."];
  const file = word(names.map((t) => para(run(t))).join(""));
  const [, dogs = "", , boats = ""] = names;
  const base = await cutOf(file, dogs, boats);
  const changedLine = await joined({ base, theirs: swap(base.file, "washed after use", "washed after each use"), now: file });
  const out = await joined({ base: asKept(changedLine.cut), theirs: swap(changedLine.cut.file, para(run("Boats are washed after each use.")), ""), now: changedLine.file });
  const typed = await joined({ base: asKept(out.cut), theirs: swap(out.cut.file, para(run(dogs)), para(run(dogs)) + para(run("Cats go where they like."))), now: out.file });
  expect(await texts(typed.file)).toEqual([names[0], dogs, "Cats go where they like.", names[2], names[4]]);
  // Both undone at once, past the change.
  const back = await joined({ base: asKept(typed.cut), theirs: base.file, now: typed.file });
  expect(await texts(back.file)).toEqual(names);
});

test("where a line of a cut goes as a tracked change its paragraph does, one that is emptied stays, and a row goes with its words", async () => {
  const file = word(para(run("One.")) + para(run("Two.")) + para(run("Three.")) + table([["Berth", "Length"], ["Tern", "9 m"]]) + para(run("End.")));
  const two = await cutOf(file, "Two.", "Three.");
  const empty = await joined({ base: two, theirs: swap(two.file, run("Two."), ""), now: file }, { tracked: true });
  expect(parasOf(empty.file)[1]).toMatch(/^<w:p><w:del .*Two\./su);
  const out = await joined({ base: two, theirs: holding(two.file, parasOf(two.file).slice(1)), now: file }, { tracked: true });
  expect(parasOf(out.file)[1]).toMatch(/<w:pPr><w:rPr><w:del [^>]*\/><\/w:rPr><\/w:pPr><w:del .*Two\./su);
  expect(parasOf(out.file)).toHaveLength(parasOf(file).length);
  const rows = await cutOf(file, "Tern |");
  const struck = await joined({ base: rows, theirs: swap(rows.file, /<w:tr>(?:(?!<w:tr>).)*Tern.*?<\/w:tr>/su, ""), now: file }, { tracked: true });
  expect(partOf(struck.file)).toMatch(/<w:trPr><w:del [^>]*\/><\/w:trPr><w:tc>.*Tern/su);
  // A property that a row had none of is in the whole file too.
  const head = await joined({ base: rows, theirs: swap(rows.file, "<w:tr>", "<w:tr><w:trPr><w:tblHeader/></w:trPr>"), now: file });
  expect(partOf(head.file)).toContain("<w:tr><w:trPr><w:tblHeader/></w:trPr>");
});

test("of two tables that read alike the one that was cut is changed, also when the same join comes twice", async () => {
  const form = table([["Name", "Berth"], ["Owner", "none yet"], ["Phone", "not given"]]);
  const file = word(para(run("First.")) + form + para(run("Between.")) + form + para(run("Last.")));
  for (const [at, wanted] of [[1, "First.,Berth 12"], [8, "Between.,Berth 12"]] as const) {
    const base = await cut(file, [{ at }]);
    if (!base.ok) throw new Error("no cut");
    const theirs = swap(base.file, "none yet", "Berth 12");
    const once = await joined({ base, theirs, now: file });
    const twice = await joined({ base, theirs, now: once.file });
    expect(await texts(twice.file)).toEqual(await texts(once.file));
    const all = [...partOf(twice.file).matchAll(/<w:t[^>]*>([^<]*)</gu)].map((m) => m[1] ?? "");
    expect(`${all.slice(0, all.indexOf("Berth 12")).findLast((t) => /^(?:First|Between)\./u.test(t))},${all.find((t) => t === "Berth 12")}`).toBe(wanted);
  }
});

test("a line that still reads as it did is the cut's, and not one like it that somebody put right above", async () => {
  const names = ["The gate is shut at five.", "The keys hang by the door.", "The loft is swept weekly.", "The boats lie on the slip.", "The lamps are lit at dusk."];
  const file = word(names.map((t) => para(run(t))).join(""));
  const base = await cutOf(file, "gate", "boats");
  const now = swap(file, para(run(names[3] ?? "")), para(run("The boats lie on the quay.")) + para(run(names[3] ?? "")));
  const r = await joined({ base, theirs: swap(base.file, "on the slip", "on the new slip"), now });
  expect((await texts(r.file)).slice(3, 5)).toEqual(["The boats lie on the quay.", "The boats lie on the new slip."]);
  expect(r.clashes).toEqual([]);
});

test("a line of a header goes, and comes back though the file has changed", async () => {
  const file = word(para(run("One.")) + para(run("Two.")), { header: para(run("Club of boats")) + para(run("Rules")) });
  const base = await cutOf(file, "Club of", "Rules");
  const [part = ""] = base.places.blocks.map((b) => b.partName);
  const out = await joined({ base, theirs: swap(base.file, para(run("Rules")), "", part), now: file });
  expect((await texts(out.file)).filter((t) => t.includes("header"))).toHaveLength(1);
  const back = await joined({ base: asKept(out.cut), theirs: base.file, now: swap(out.file, "Two.", "Two!") });
  expect(await texts(back.file)).toEqual((await texts(file)).map((t) => t.replace("Two.", "Two!")));
});

test("text typed below a table of contents is not in its field, which goes when the contents are made anew", async () => {
  const [begin = "", rest = ""] = field(' TOC \\o "1-3" ', "First part").split(/(?=<w:r><w:fldChar w:fldCharType="end")/u);
  const file = word(para(begin) + para(run("Second part")) + para(rest) + para(run("First part"), { props: HEADING }) + para(run("Words.")));
  const base = await cut(file, [{ at: 1 }, { at: 3 }]);
  if (!base.ok) throw new Error("no cut");
  const heading = parasOf(base.file).find((p) => p.includes("Heading1")) ?? "";
  const r = await joined({ base, theirs: swap(base.file, heading, para(run("Typed.")) + heading), now: file });
  const body = bodyOf(r.file);
  expect(body.indexOf("Typed.")).toBeGreaterThan(body.indexOf('fldCharType="end"'));
  expect(body.indexOf("Typed.")).toBeLessThan(body.indexOf("Heading1"));
});

test("a blank line that a join put in is there once when the same join comes again", async () => {
  const file = word(["One.", "Two.", "", "Three."].map((t) => para(t === "" ? "" : run(t))).join(""));
  const base = await cutOf(file, "One.", "Two.");
  const theirs = swap(base.file, para(run("One.")), para(run("One.")) + para(""));
  const once = await joined({ base, theirs, now: file });
  expect(await texts(once.file)).toEqual(["One.", "", "Two.", "", "Three."]);
  expect(await texts((await joined({ base, theirs, now: once.file })).file)).toEqual(await texts(once.file));
});

test("a comment over several lines stays with those that stay, and covers the line again that comes back", async () => {
  const [first = "", last = ""] = commented(1, "|").split("|");
  const file = word(para(first + run("One.")) + para(run("Two.")) + para(run("Three.") + last) + para(run("End.")), { comments: { 1: "Is this right?" } });
  for (const line of ["One.", "Two."]) {
    const base = await cutOf(file, line, "End.");
    const mine = parasOf(base.file).find((p) => p.includes(line)) ?? "";
    const out = await joined({ base, theirs: swap(base.file, mine, ""), now: file });
    expect(out.changes.map((c) => c.kind)).toEqual(["removed"]);
    const back = await joined({ base: asKept(out.cut), theirs: base.file, now: out.file });
    const marks = (xml: string): string[] => xml.match(/One\.|Two\.|Three\.|<w:comment(?:RangeStart|RangeEnd|Reference)/gu) ?? [];
    expect(marks(bodyOf(back.file))).toEqual(marks(bodyOf(file)));
    expect(partOf(back.file, "/word/comments.xml").match(/<w:comment /gu)).toHaveLength(1);
    expect(await linesOf(back.file)).toHaveLength((await linesOf(file)).length);
  }
});

/** What the comments of a file say, on which words, and their answers. */
const remarksOf = async (file: Uint8Array): Promise<string[]> => [
  ...new Map((await linesOf(file)).flatMap((l) => (l.comments ?? []).map((c) => [c.id, `${c.text} | ${(c.on ?? "").replace(/\s+/gu, " ")} | ${c.answers.map((a) => a.text).join(" ")}`] as const))).values(),
];
const halvesIn = (file: Uint8Array): string[] => {
  const r = openPackage(file, DEFAULT_LIMITS);
  return r.ok ? brokenMarks(r.doc).map((b) => b.said) : ["does not open"];
};

test("a comment that reaches beyond the cut is answered, settled, taken off or left on the other lines whole, whichever of its lines the cut has", async () => {
  const [first = "", last = ""] = commented(1, "|").split("|");
  const file = word(para(first + run("One.")) + para(run("Two.")) + para(run("Three.") + last) + para(run("End.")), { comments: { 1: "Is this right?" } });
  for (const line of ["One.", "Two.", "Three."]) {
    const base = await cutOf(file, line);
    const own = (await linesOf(base.file)).find((l) => l.text.includes(line));
    const id = own?.comments?.[0]?.id ?? "";
    const others = ["One.", "Two.", "Three."].filter((t) => t !== line).join(" ");
    for (const [edit, want] of [
      [{ answer: id, text: "It is." }, ["Is this right? | One. Two. Three. | It is."]],
      [{ uncomment: id }, []],
      [{ remove: own?.line ?? "" }, [`Is this right? | ${others} | `]],
    ] as const) {
      const theirs = await changed(base.file, [edit]);
      for (const now of [file, swap(file, "End.", "End!")]) {
        const r = await joined({ base, theirs: theirs.file, now });
        expect(await remarksOf(r.file)).toEqual(want);
        expect(halvesIn(r.file)).toEqual([]);
        expect(halvesIn(r.cut.file)).toEqual([]);
      }
    }
  }
});

test("a comment on a line whose words were all deleted is on them again when they come back", async () => {
  const file = word(para(run("One.")) + para(commented(1, run("Two."))) + para(run("Three.")), { comments: { 1: "Is this right?" } });
  const base = await cutOf(file, "Two.");
  const out = await joined({ base, theirs: swap(base.file, run("Two."), ""), now: file });
  expect(await texts(out.file)).toEqual(["One.", "", "Three."]);
  const back = await joined({ base: asKept(out.cut), theirs: base.file, now: out.file });
  expect(await remarksOf(back.file)).toEqual(["Is this right? | Two. | "]);
});

test("a file that came with half a mark is still joined with, and a whole one is told from it", async () => {
  const [first = ""] = commented(1, "|").split("|");
  const file = word(para(first + run("One.")) + para('<w:bookmarkEnd w:id="7"/>' + run("Two.")) + para(run("Three.")), { comments: { 1: "Is this right?" } });
  expect(halvesIn(file)).toHaveLength(2);
  const base = await cutOf(file, "Three.");
  const r = await joined({ base, theirs: swap(base.file, "Three.", "Three and more."), now: file });
  expect((await texts(r.file)).at(-1)).toBe("Three and more.");
  expect(halvesIn(word(para(commented(1, run("One."))), { comments: { 1: "Yes?" } }))).toEqual([]);
});

test("the words of a line come back into the empty line they left, though a line that reads much like it was taken out before", async () => {
  const names = ["The gate is shut at dusk.", "The tenant asks for a copy of the list in writing.", "Dogs are kept on a lead.", "Either side asks for a copy of the list in writing.", "Keys hang by the office door."];
  const [, tenant = "", , either = ""] = names;
  const file = word(names.map((t) => para(run(t))).join(""));
  const base = await cutOf(file, tenant, either);
  const one = await joined({ base, theirs: holding(base.file, [para(run(either))]), now: file });
  const none = await joined({ base: asKept(one.cut), theirs: holding(one.cut.file, ["<w:p/>"]), now: one.file });
  expect((await texts(none.file)).filter((t) => t !== "")).toEqual([names[0], names[2], names[4]]);
  const back = await joined({ base: asKept(none.cut), theirs: holding(none.cut.file, [para(run(either))]), now: none.file });
  expect(await texts(back.file)).toEqual([names[0], names[2], either, names[4]]);
  const both = await joined({ base: asKept(back.cut), theirs: holding(back.cut.file, [para(run(tenant)), para(run(either))]), now: back.file });
  expect(await texts(both.file)).toEqual(names);
});

test("lines taken out together come back in the order that the small file has them in", async () => {
  const names = ["One.", "Two.", "Three.", "Four."];
  const file = word(names.map((t) => para(run(t))).join(""));
  const base = await cutOf(file, ...names);
  const only = (...some: readonly string[]): Uint8Array => replaced(base.file, DOC, (x) => x.replace(/<w:p>.*<\/w:p>/su, some.map((t) => para(run(t))).join("")));
  const out = await joined({ base, theirs: only("One.", "Four."), now: file });
  const back = await joined({ base: out.cut, theirs: only("One.", "Three.", "Two.", "Four."), now: out.file });
  expect(await texts(back.file)).toEqual(["One.", "Three.", "Two.", "Four."]);
});

test("a line that comes back in place of one that goes has its own id in the small file too, and is found by it at the next join", async () => {
  const names = ["One.", "Two boats.", "Three berths.", "Four."];
  const file = word(names.map((t, k) => para(run(t), { id: `1111000${k}` })).join(""));
  const base = await cutOf(file, "Two", "Three");
  const without = await joined({ base, theirs: swap(base.file, para(run("Three berths."), { id: "11110002" }), ""), now: file });
  const parted = swap(without.cut.file, para(run("Two boats."), { id: "11110001" }), para(run("Two"), { id: "11110001" }) + para(run(" boats."), { id: "2222000A" }));
  const first = await joined({ base: without.cut, theirs: parted, now: without.file });
  const undone = await joined({ base: first.cut, theirs: base.file, now: first.file });
  const idsOf = (f: Uint8Array): (string | undefined)[] => [...partOf(f).matchAll(/w14:paraId="(\w+)"/gu)].map((m) => m[1]);
  expect(idsOf(undone.file)).toEqual(idsOf(file));
  expect(idsOf(undone.cut.file)).toEqual(["11110001", "11110002"]);
  const now = replaced(undone.file, DOC, (x) => x.replace("One.", "One more."));
  const next = await joined({ base: undone.cut, theirs: replaced(undone.cut.file, DOC, (x) => x.replace("berths", "ropes")), now });
  expect(await texts(next.file)).toEqual(["One more.", "Two boats.", "Three ropes.", "Four."]);
  expect(await texts(next.cut.file)).toEqual(["Two boats.", "Three ropes."]);
});

test("a blank line that Enter makes behind a line of the cut stands there, though another blank one was taken out elsewhere before", async () => {
  const at = (k: number): { id: string } => ({ id: `1111000${k}` });
  const file = word(para(run("One."), at(1)) + para(run("Two."), at(2)) + para(run("Three."), at(3)) + para("", at(4)) + para(run("Four."), at(5)));
  const base = await cut(file, [{ at: 0 }, { at: 3 }, { at: 4 }]);
  if (!base.ok) throw new Error("no cut");
  const blank = await joined({ base, theirs: swap(base.file, /<w:p w14:paraId="11110004">.*?<\/w:p>|<w:p w14:paraId="11110004"\/>/u, ""), now: file });
  const entered = await joined({ base: blank.cut, theirs: swap(blank.cut.file, para(run("One."), at(1)), para(run("One."), at(1)) + para("", { id: "2222000A" })), now: blank.file });
  const typed = await joined({ base: entered.cut, theirs: swap(entered.cut.file, /(<w:p w14:paraId="2222000A">|<w:p w14:paraId="2222000A"\/>)(?:<\/w:p>)?/u, para(run("New."), { id: "2222000A" })), now: entered.file });
  expect((await texts(typed.file)).filter((t) => t !== "")).toEqual(["One.", "New.", "Two.", "Three.", "Four."]);
});

test("a line that comes back beside one with a blank line in front, a link to another line, and one of two pictures are where and what they were", async () => {
  const at = (k: number): { id: string } => ({ id: `1111000${k}` });
  const names = ["One.", "Two boats.", "Three men.", "Four ropes.", "Five."];
  const file = word(names.map((t, k) => para(run(t), at(k))).join(""));
  const base = await cut(file, [{ at: 1 }, { at: 3 }, { at: 4 }]);
  if (!base.ok) throw new Error("no cut");
  const one = await joined({ base, theirs: swap(base.file, para(run("Two boats."), at(1)) + para(run("Four ropes."), at(3)), para(run("Two boats.") + run("Four ropes."), at(1))), now: file });
  const line = parasOf(one.cut.file).find((p) => p.includes("Four")) ?? "";
  const two = await joined({ base: asKept(one.cut), theirs: swap(swap(one.cut.file, line, para(run("Two boats."), at(1)) + para(run("Four ropes."))), para(run("Five."), at(4)), para("", at(4)) + para(run("Five."))), now: one.file });
  expect(parasOf(two.file).map((p) => p.replace(/<[^>]*>/gu, ""))).toEqual(["One.", "Two boats.", "Three men.", "Four ropes.", "", "Five."]);

  const linked = word(para(run("See ") + `<w:hyperlink w:anchor="Aim">${run("the aim")}</w:hyperlink>`, at(1)) + para(run("Two."), at(2)) + para(`<w:bookmarkStart w:id="7" w:name="Aim"/>${run("Aim.")}<w:bookmarkEnd w:id="7"/>`, at(3)));
  const some = await cut(linked, [{ at: 0 }, { at: 1 }]);
  if (!some.ok) throw new Error("no cut");
  const out = await joined({ base: some, theirs: holding(some.file, parasOf(some.file).slice(1)), now: linked });
  expect(bodyOf((await joined({ base: asKept(out.cut), theirs: some.file, now: out.file })).file)).toBe(bodyOf(linked));

  const picture = (id: number): string => `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="9" cy="9"/><wp:docPr id="${id}" name="p${id}"/></wp:inline></w:drawing></w:r>`;
  const shown = word(para(run("One.")) + para(picture(1)) + para(run("Two.")) + para(picture(2)) + para(run("Three.")));
  const both = await cut(shown, [{ at: 1 }, { at: 3 }]);
  if (!both.ok) throw new Error("no cut");
  const left = await joined({ base: both, theirs: holding(both.file, parasOf(both.file).slice(1)), now: shown });
  expect(parasOf(left.file).map((p) => /docPr id="(\d)"/u.exec(p)?.[1] ?? p.replace(/<[^>]*>/gu, ""))).toEqual(["One.", "Two.", "2", "Three."]);
});

test("where one of two lines that read alike is taken out of a cut, the other stays where it is in the file", async () => {
  const [asks, sends] = ["The yard also asks for a copy of the list in writing.", "The yard asks for a copy of the list at its own cost."];
  const [fee, keys] = ["Each side pays the fee within six years.", "The keys are sent back in writing."];
  for (const ids of [true, false])
    for (const all of [[asks, fee, keys, sends], [fee, asks, keys, sends], [sends, fee, asks, keys]])
      for (const out of [asks, sends]) {
        const file = word(all.map((t, k) => para(run(t), ids ? { id: `1111000${k + 1}` } : {})).join(""));
        const first = await cutOf(file, asks, sends);
        // No neighbours in the file, and neighbours in the cut; the one that stays gets another word meanwhile, or none.
        for (const more of ["", " indeed"]) {
          const kept = parasOf(first.file).flatMap((p) => (p.includes(out) ? [] : [p.replace(/\.<\/w:t>/u, `${more}.</w:t>`)]));
          const r = await joined({ base: first, theirs: holding(first.file, kept), now: file });
          expect(parasOf(r.file).map((p) => p.replace(/<[^>]*>/gu, ""))).toEqual(all.flatMap((t) => (t === out ? [] : [t === asks || t === sends ? t.replace(/\.$/u, `${more}.`) : t])));
        }
      }
});

test("a line put in behind another one, with the line above it taken out, comes back in one step, also where the lines have no names", async () => {
  const names = ["Sweep the loft weekly.", "Keep tar and pitch outside.", "Shut both gates.", "Bring the keys."];
  const file = word(names.map((t) => para(run(t))).join(""));
  const base = await cut(file, [{ at: 0 }, { at: 1 }, { at: 2 }]);
  if (!base.ok) throw new Error("no cut");
  const blank = await joined({ base, theirs: holding(base.file, [para(run("Keep tar and pitch outside.")), para(""), para(run("Shut both gates."))]), now: file });
  const behind = await joined({ base: asKept(blank.cut), theirs: holding(blank.cut.file, [para(""), para(run("Shut both gates.") + run("Keep tar and pitch outside."))]), now: blank.file });
  const one = await joined({ base: asKept(behind.cut), theirs: holding(behind.cut.file, [para(run("Shut both gates.") + run("Keep tar and pitch outside."))]), now: behind.file });
  const back = await joined({ base: asKept(one.cut), theirs: base.file, now: one.file });
  expect(bodyOf(back.file)).toBe(bodyOf(file));
});
