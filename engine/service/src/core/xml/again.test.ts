import { describe, expect, it } from "vitest";
import { nameElements } from "../wml/names.ts";
import { earlier, madeFrom, tokenizeAgain } from "./again.ts";
import { isRoom, tokenizeXml, type XmlTokens } from "./tokenize.ts";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const p = (k: number, words = `Clause ${k} stands as it was agreed between the two of them, and nothing in it is new.`): string =>
  `<w:p w:id="${k}"><w:r><w:t>${words}</w:t></w:r></w:p>`;
const part = (body: string): string => `<?xml version="1.0"?>\n<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`;
const all = (n: number, but: (k: number) => string = p): string => part(Array.from({ length: n }, (_, k) => but(k)).join("\n"));
const whole = (text: string): XmlTokens => {
  const r = tokenizeXml(text);
  if (!r.ok) throw new Error(r.fault.detail);
  return r.tokens;
};

/** The tokens without the room for edits, each naming the others by their places among these; and the names they have. */
function read(t: XmlTokens): unknown {
  const said = Array.from({ length: t.count }, (_, i) => i).filter((i) => !isRoom(t, i));
  const at = new Map(said.map((i, k) => [i, k]));
  const n = nameElements(t);
  const of = (i: number | undefined): number => at.get(i ?? -1) ?? -1;
  return said.map((i) => [t.kind[i], t.start[i], t.nameEnd[i], of(t.pair[i]), of(t.parent[i]), n.name[i], n.scope[i]]);
}

describe("a part tokenized again where its text changed", () => {
  const was = all(400);
  const cases: readonly (readonly [string, string])[] = [
    ["a word", all(400, (k) => (k === 7 ? p(k, "Clause 7 is new.") : p(k)))],
    ["two far apart", all(400, (k) => (k === 3 || k === 390 ? p(k, "New.") : p(k)))],
    ["one gone, one put in", all(400, (k) => (k === 5 ? "" : k === 200 ? p(k) + p(999) : p(k)))],
    ["the first and the last", all(400, (k) => (k === 0 || k === 399 ? p(k, "") : p(k)))],
    ["a word struck in its run", was.replace("Clause 7 stands", "Clause 7 </w:t></w:r><w:del><w:r><w:delText>stands</w:delText></w:r></w:del><w:r><w:t>")],
    ["text beside the first", was.replace("<w:body>", "<w:body>  ")],
    ["an element round one", all(400, (k) => (k === 9 ? `<w:x xmlns:v="urn:v" v:a="1">${p(k)}</w:x>` : p(k)))],
    ["none left", part("")],
  ];
  const readsAsWhole = (before: string, now: string): void => {
    const old = whole(before);
    nameElements(old);
    const again = tokenizeAgain(old, now);
    if (again === null) throw new Error("the change is inside the root");
    madeFrom(again.tokens, old, again.copied);
    expect(read(again.tokens)).toEqual(read(whole(now)));
    expect(again.tokens.start.at(-1)).toBe(now.length);
  };
  it.each(cases)("gives the tokens and the names a whole reading gives: %s", (_, now) => readsAsWhole(was, now));

  it("gives them where one of two paragraphs alike is gone after a change", () => {
    readsAsWhole(all(401, (k) => p(k > 300 ? k - 1 : k)), all(400, (k) => (k === 3 ? p(k, "New.") : p(k))));
  });

  it("takes one of three like elements side by side out of a long stretch that changed at its start too", () => {
    const old = whole(all(400, (k) => (k === 300 ? p(k).repeat(3) : p(k))));
    const now = all(400, (k) => (k === 3 ? p(k, "New.") : k === 300 ? p(k).repeat(2) : p(k)));
    const again = tokenizeAgain(old, now);
    expect(again === null ? null : read(again.tokens)).toEqual(read(whole(now)));
  });

  it("reads only what is new, however many of the elements changed", () => {
    const old = whole(was);
    const now = all(400, (k) => (k % 4 === 1 ? p(k, `New ${k}.`) : k % 40 === 2 ? "" : p(k)));
    const again = tokenizeAgain(old, now);
    if (again === null) throw new Error("the change is inside the root");
    expect(read(again.tokens)).toEqual(read(whole(now)));
    expect(again.fresh.join("")).not.toContain("as it was agreed");
  });

  it("leaves the blocks after an edit at the tokens they were at", () => {
    const old = whole(was);
    const struck = was.replace("Clause 7 stands", "Clause 7 </w:t></w:r><w:del><w:r><w:delText>stands</w:delText></w:r></w:del><w:r><w:t>");
    const there = tokenizeAgain(old, struck);
    const back = there === null ? null : tokenizeAgain(there.tokens, was);
    expect(there?.copied.at(-1)).toMatchObject({ from: there?.copied.at(-1)?.at, to: old.count });
    expect(back?.copied.at(-1)).toMatchObject({ from: back?.copied.at(-1)?.at, to: old.count });
    expect(back === null ? null : read(back.tokens)).toEqual(read(old));
  });

  it("leaves the blocks between two edits at the tokens they were at", () => {
    const old = whole(was);
    const now = was.replace("Clause 7 stands", "Clause 7 <w:b/>stands").replace("Clause 390 stands", "Clause 390 <w:b/>stands");
    const again = tokenizeAgain(old, now);
    expect(again?.fresh.length).toBe(2);
    expect(again?.copied.filter((c) => c.at !== c.from)).toEqual([]);
  });

  it("says over two changes what is still where it was", () => {
    const [a, b, c] = [whole(was), all(400, (k) => p(k, k === 100 ? "New." : undefined)), all(400, (k) => p(k, k === 100 ? "New." : k === 50 ? "New too." : undefined))];
    const one = tokenizeAgain(a, b);
    const two = one === null ? null : tokenizeAgain(one.tokens, c);
    if (one === null || two === null) throw new Error("the changes are inside the root");
    madeFrom(one.tokens, a, one.copied);
    madeFrom(two.tokens, one.tokens, two.copied);
    const from = earlier(two.tokens, (t) => (t === a ? t : undefined));
    const text = (t: XmlTokens, i: number): string => t.source.slice(t.start[i], t.start[i + 1]);
    for (const x of from?.copied ?? []) for (let i = 0; i < x.to - x.from; i++) expect(text(two.tokens, x.at + i)).toBe(text(a, x.from + i));
    expect(from?.copied.length).toBe(3);
  });

  it("tokenizes a word struck in its run with its paragraph, and nothing more", () => {
    const again = tokenizeAgain(whole(was), was.replace("Clause 7 stands", "Clause 7 </w:t></w:r><w:del/><w:r><w:t>"));
    expect(again?.fresh.join("").length).toBeLessThan(400);
  });

  it("leaves to a whole reading what is not well formed, or is outside the root", () => {
    const old = whole(was);
    expect(tokenizeAgain(old, was.replace("Clause 7 ", "Clause <w:b> "))).toBeNull();
    expect(tokenizeAgain(old, was.replace("Clause 7 ", "Clause & "))).toBeNull();
    expect(tokenizeAgain(old, was.replace("Clause 7 ", '<?xml version="1.0"?>'))).toBeNull();
    expect(tokenizeAgain(old, `${was}<!-- end -->`)).toBeNull();
  });
});
