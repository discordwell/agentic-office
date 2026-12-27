// ao check on an answer to a note, or to a deck's comment, that is gone while what it answers still stands.
import { afterEach, expect, it } from "vitest";
import { CONTENT_TYPES_PART, DEFAULT_LIMITS, openPackage, packagePart, replaceParts, savePackage } from "@agentic-office/service/core/opc";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { notedPdf, sticky } from "./testing/noted-pdf.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function said(name: string, now: Uint8Array, was: Uint8Array): Promise<string[]> {
  const { text } = await runAo(["check", written(`Now, ${name}`, now), "--against", written(name, was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const ASKED = sticky({ y: 604, by: "Ines Ode", text: "Is this summer time?" });
const answer = (text: string): string => sticky({ y: 580, by: "Tove Berg", text, more: "/IRT {a0} /RT /R" });
const paper = (...notes: string[]): Uint8Array => notedPdf([{ lines: ["Tides at the quay"], notes }]);

it("names an answer in a PDF that is gone where its note still stands", async () => {
  const was = paper(ASKED, answer("Karl, can you look at this?"));
  expect(await said("Tides.pdf", paper(ASKED), was)).toEqual(['- page 1: the answer "Karl, can you look at this?" to "Is this summer time?" is gone.']);
  // The whole thread gone is one note gone, and an answer worded anew is none.
  expect(await said("Tides.pdf", paper(), was)).toEqual(['- page 1: the note "Is this summer time?" is gone.']);
  expect(await said("Tides.pdf", paper(ASKED, answer("Yes, it is.")), was)).toEqual([]);
});

const P188 = "http://schemas.microsoft.com/office/powerpoint/2018/8/main";
const words = (text: string): string => `<p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-GB"/><a:t>${text}</a:t></a:r></a:p></p188:txBody>`;
/** A deck of one slide with a comment and its answers, as PowerPoint keeps them. */
function deck(...answers: string[]): Uint8Array {
  const opened = openPackage(smallDeck("Tides", [{ layout: "Title Only", pieces: [titleOf("Tides at the quay")] }]), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const [rels, note] = ["/ppt/slides/_rels/slide1.xml.rels", "/ppt/comments/modernComment_1.xml"] as [PartName, PartName];
  const over = (part: PartName, was: string, now: string) => ({ part, text: (packagePart(opened.doc, part)?.xml?.text ?? "").replace(was, `${now}${was}`) });
  const replies = answers.map((a, k) => `<p188:reply id="{0000000${k + 1}-0000-4000-8000-000000000000}" authorId="{A}" created="2031-05-0${k + 3}T09:00:00.000">${words(a)}</p188:reply>`).join("");
  const made = replaceParts(opened.doc, [
    { part: note, text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p188:cmLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p188="${P188}"><p188:cm id="{00000000-0000-4000-8000-000000000000}" authorId="{A}" created="2031-05-02T09:00:00.000">${replies === "" ? "" : `<p188:replyLst>${replies}</p188:replyLst>`}${words("Is this summer time?")}</p188:cm></p188:cmLst>` },
    over(rels, "</Relationships>", '<Relationship Id="rIdNote" Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" Target="../comments/modernComment_1.xml"/>'),
    over(CONTENT_TYPES_PART, "</Types>", '<Override PartName="/ppt/comments/modernComment_1.xml" ContentType="application/vnd.ms-powerpoint.comments+xml"/>'),
  ]);
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}

it("names an answer to a deck's comment that is gone where the comment still stands", async () => {
  const seen = '- slide 1 "Tides at the quay": the answer "Karl, can you look at this?" to "Is this summer time?" is gone.';
  expect(await said("Tides.pptx", deck(), deck("Karl, can you look at this?"))).toEqual([seen]);
  expect(await said("Tides.pptx", deck("Yes, it is."), deck("Karl, can you look at this?", "Yes, it is."))).toEqual([seen]);
  expect(await said("Tides.pptx", deck("Yes, it is.", "Thanks."), deck("Yes, it is."))).toEqual([]);
});
