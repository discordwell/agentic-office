// Comments where a file can hold them and where not: in a footnote the part of the notes leads to the comments, without
// which LibreOffice does not open the file; in a header or a footer Word has none, so a join leaves one out and says so.
import { DEFAULT_LIMITS, openPackage, relationshipsOf } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { expect, test } from "vitest";
import { compare, join, type CutFile } from "../index.ts";
import { changed, linesOf, texts } from "../testing/calls.ts";
import { BY, cutOf, joined } from "../testing/cuts.ts";
import { commented, noteMark, para, replaced, run, word } from "../testing/word.ts";

const NOTES = "/word/footnotes.xml" as PartName;
/** The kinds of what a part leads to. */
const ledTo = (file: Uint8Array, part: PartName): string[] => {
  const r = openPackage(file, DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  return relationshipsOf(r.doc, part).map((x) => x.type.slice(x.type.lastIndexOf("/") + 1));
};
const saidIn = async (file: Uint8Array): Promise<string[]> => (await linesOf(file)).flatMap((l) => l.comments.map((c) => [`${l.part}: ${c.text}`, ...c.answers.map((a) => a.text)].join(" / ")));

test("a comment on a footnote comes over with what leads to it, also through a cut, and so do an answer to it and a cut of it", async () => {
  const file = word(para(run("The beds are dug.") + noteMark(1)) + para(run("Roses grow.") + noteMark(2)), { footnotes: { 1: "At dusk.", 2: "By the wall." } });
  const asked = async (f: Uint8Array): Promise<Uint8Array> => (await changed(f, [{ comment: (await linesOf(f)).find((l) => l.text.includes("At dusk"))?.line ?? "", text: "Which dusk?" }])).file;
  const whole = await join({ base: file, theirs: await asked(file), now: file }, BY);
  if (!whole.ok) throw new Error("refused");
  expect([await saidIn(whole.file), ledTo(whole.file, NOTES)]).toEqual([["footnotes: Which dusk?"], ["comments"]]);

  const base = await cutOf(file, "The beds");
  const first = await joined({ base, theirs: await asked(base.file), now: file });
  expect([await saidIn(first.file), ledTo(first.file, NOTES)]).toEqual([["footnotes: Which dusk?"], ["comments"]]);
  const answer = async ({ file: small }: CutFile): Promise<Uint8Array> => (await changed(small, [{ answer: (await linesOf(small)).flatMap((l) => l.comments)[0]?.id ?? "", text: "The late one." }])).file;
  const second = await joined({ base: first.cut, theirs: await answer(first.cut), now: first.file });
  expect(await saidIn(second.file)).toEqual(["footnotes: Which dusk? / The late one."]);
  expect(ledTo((await cutOf(second.file, "The beds")).file, NOTES)).toEqual(["comments"]);
});

test("a comment that somebody put into a header is left out and told with all its words, and the rest comes over", async () => {
  const file = word(para(run("The beds are dug.")) + para(run("Roses grow.")), { header: para(run("Garden club")) });
  const HEAD = "/word/header1.xml";
  const remarked = async (f: Uint8Array): Promise<Uint8Array> => {
    // An editor that lets a person do so: the comment is made on a line of the body, and its marks are put on the header.
    const on = (await changed(f, [{ comment: (await linesOf(f)).find((l) => l.text.includes("beds"))?.line ?? "", text: "Which club?" }])).file;
    const id = (await linesOf(on)).flatMap((l) => l.comments)[0]?.id.replace("cmt:", "") ?? "";
    const bare = replaced(on, "/word/document.xml", (x) => x.replace(/<w:commentRange(?:Start|End) [^>]*\/>/gu, "").replace(/<w:r>(?:<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>)?<w:commentReference [^>]*\/><\/w:r>/gu, "").replace("beds are", "borders are"));
    return replaced(bare, HEAD, (x) => x.replace(run("Garden club"), commented(Number(id), run("Garden club"))));
  };
  const base = await cutOf(file, "The beds", "Garden club");
  const theirs = await remarked(file);
  const whole = await join({ base: file, theirs, now: file }, BY);
  for (const r of [whole, await joined({ base, theirs: await remarked(base.file), now: file })]) {
    if (!r.ok) throw new Error(JSON.stringify(r.refused));
    expect(await texts(r.file)).toEqual((await texts(file)).map((t) => t.replace("beds", "borders")));
    expect(await saidIn(r.file)).toEqual([]);
    expect(ledTo(r.file, "/word/document.xml" as PartName)).not.toContain("comments");
    expect(r.notes.filter((n) => n.code === "no_comment_here").map((n) => n.said)).toEqual([expect.stringContaining('"Which club?" by Ann Teal')]);
  }
  // What somebody who has `theirs` open must still take in: the comment is not there.
  const differs = await compare(theirs, whole.ok ? whole.file : file);
  expect(whole.ok && differs.ok && [whole.differs.map((c) => c.id), whole.differs.map((c) => c.kind)]).toEqual([differs.ok && differs.changes.map((c) => c.id), ["uncommented"]]);
});

test("the sign of a note that its file has not is refused with the line and the number, and one that came so is let stand", async () => {
  const file = word(para(run("The beds are dug.") + noteMark(1)) + para(run("Roses grow.")), { footnotes: { 1: "At dusk." } });
  const signed = (f: Uint8Array): Uint8Array => replaced(f, "/word/document.xml", (x) => x.replace(run("Roses grow."), run("Roses grow.") + noteMark(7)));
  const base = await cutOf(file, "Roses");
  for (const r of [await join({ base: file, theirs: signed(file), now: file }, BY), await join({ base, theirs: signed(base.file), now: file }, BY)]) {
    expect(r.ok ? [] : r.refused.map((x) => x.code)).toEqual(["marks_broken"]);
    expect(r.ok ? "" : r.refused[0]?.said).toMatch(/footnote 7 in "Roses grow\./u);
  }
  const came = signed(file);
  const typed = await join({ base: came, theirs: replaced(came, "/word/document.xml", (x) => x.replace("beds", "borders")), now: came }, BY);
  expect(typed.ok && (await texts(typed.file))[0]).toMatch(/^The borders are dug\./u);
});

test("the first comment comes over also where a part of comments that nothing leads to lies in the file", async () => {
  const plain = word(para(run("The beds are dug.")) + para(run("Roses grow.")));
  const file = replaced(plain, "/word/comments.xml", () => '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>');
  const base = await cutOf(file, "The beds");
  const asked = async (f: Uint8Array): Promise<Uint8Array> => (await changed(f, [{ comment: (await linesOf(f))[0]?.line ?? "", text: "Which beds?" }])).file;
  expect(await saidIn((await joined({ base, theirs: await asked(base.file), now: file })).file)).toEqual(["body: Which beds?"]);
  const whole = await join({ base: file, theirs: await asked(file), now: file }, BY);
  expect(whole.ok && (await saidIn(whole.file))).toEqual(["body: Which beds?"]);
});
