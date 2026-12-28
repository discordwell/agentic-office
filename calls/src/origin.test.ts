// Which earlier version a file was made from that came back from another program.
import { xlsxStarter } from "@agentic-office/service/core";
import { expect, test } from "vitest";
import { origin } from "./index.ts";
import { changed, named } from "./testing/calls.ts";
import { book, hires } from "./testing/books.ts";
import { bullets, deck, partOf, rewritten, title } from "./testing/decks.ts";
import { edited, para, run, word } from "./testing/word.ts";

const lines = (...some: readonly string[]): Uint8Array => word(some.map((l) => para(run(l))).join(""));
const one = lines("The loft is swept weekly.", "The gate is shut at dusk.", "The tar is kept outside.");
const two = lines("The loft is swept daily.", "The gate is shut at dusk.", "The tar is kept outside.");
const three = lines("The loft is swept daily.", "The gate is shut at nine.", "The tar is kept outside.");
/** Written by another program: other ids, other runs. */
const elsewhere = (file: Uint8Array): Uint8Array =>
  edited(file, "/word/document.xml", (xml) => xml.replace(/<w:p>/gu, '<w:p w:rsidR="00AB12CD">').replace(/(<w:t[^>]*>)(\w+) /gu, "$1$2 </w:t></w:r><w:r>$1"));

test("a file is told to be made from the version it differs least from, whatever was done to it", async () => {
  const back = elsewhere((await changed(two, [{ after: await named(two, "tar"), text: "The oars are oiled." }])).file);
  expect(await origin(back, [one, two, three])).toEqual({ ok: true, format: "word", index: 1, sure: true, alike: [1] });
  expect(await origin(elsewhere(three), [one, two, three])).toMatchObject({ index: 2, sure: true });
  expect(await origin(three, [one, two, three])).toMatchObject({ index: 2, sure: true });
});

test("two versions that would do as well leave it unsure, and a file of none of them has no origin", async () => {
  expect(await origin(elsewhere(two), [one, two, two])).toMatchObject({ index: 2, sure: false, alike: [1, 2] });
  expect(await origin(lines("Dues are paid monthly."), [one, two])).toMatchObject({ index: null, sure: false, alike: [] });
  expect(await origin(xlsxStarter(), [one])).toMatchObject({ ok: true, format: "workbook", index: null });
  expect(await origin(new Uint8Array([1, 2, 3]), [one])).toMatchObject({ ok: false, refused: [{ code: "file_unreadable" }] });
});

test("two versions between which a line only moved are told apart", async () => {
  const moved = lines("The gate is shut at dusk.", "The tar is kept outside.", "The loft is swept weekly.");
  for (const [index, its] of [one, moved].entries()) {
    const back = elsewhere((await changed(its, [{ find: "outside", text: "indoors" }])).file);
    expect(await origin(back, [one, moved])).toMatchObject({ index, sure: true });
  }
});

test("a line that was changed last and is changed again comes from the later version, however much longer that is", async () => {
  const later = lines("The loft is swept weekly.", "The gate is shut at dusk, and the keys go to the keeper.", "The tar is kept outside.");
  const back = elsewhere((await changed(later, [{ find: "keeper", text: "warden" }])).file);
  expect(await origin(back, [one, later])).toMatchObject({ index: 1, sure: true });
});

test("where nothing in the file tells two versions apart, both are named", async () => {
  // The word that the second version changed, changed again.
  expect(await origin(lines("The loft is swept yearly.", "The gate is shut at dusk.", "The tar is kept outside."), [one, two])).toMatchObject({ index: 1, sure: false, alike: [0, 1] });
  // Two versions that differ in a look alone, and a program that writes every paragraph its own way.
  const bold = edited(one, "/word/document.xml", (xml) => xml.replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>"));
  expect(await origin(elsewhere(bold), [one, bold])).toMatchObject({ sure: false, alike: [0, 1] });
  expect(await origin((await changed(bold, [{ find: "outside", text: "indoors" }])).file, [one, bold])).toMatchObject({ index: 1, sure: true });
});

test("a row put into a workbook leaves its other rows what they were, and slides count in the order they are shown in", async () => {
  const rows = (...more: readonly (readonly [string, number, number])[]): Uint8Array => book({ Hires: hires([["Gig", 7, 8], ...more, ["Skiff", 3, 20], ["Yawl", 5, 4], ["Punt", 2, 9]]) });
  const [first, second] = [rows(), book({ Hires: hires([["Gig", 7, 8], ["Skiff", 3, 20], ["Yawl", 5, 4], ["Dory", 6, 11], ["Punt", 2, 9]]) })];
  expect(await origin(rows(["Coble", 4, 12]), [first, second])).toMatchObject({ format: "workbook", index: 0, sure: true });

  const slide = (id: number, words: string): { id: number; shapes: string } => ({ id, shapes: title(words) + bullets(`${words}, in short.`) });
  const shown = deck([slide(256, "Keys hang by the door"), slide(257, "Oars are oiled"), slide(258, "Tar is kept outside")]);
  const turned = rewritten(shown, "/ppt/presentation.xml", (xml) => xml.replace(/(<p:sldId [^>]*>)(<p:sldId [^>]*>)/u, "$2$1"));
  expect(partOf(turned, "/ppt/presentation.xml")).not.toBe(partOf(shown, "/ppt/presentation.xml"));
  for (const [index, its] of [shown, turned].entries())
    expect(await origin(rewritten(its, "/ppt/slides/slide3.xml", (xml) => xml.replaceAll("outside", "indoors")), [shown, turned])).toMatchObject({ format: "deck", index, sure: true });
});

test("what a version has that no other had outweighs what was struck again, or left out by the other program", async () => {
  const later = lines("The loft is swept daily.", "The gate is shut at dusk.", "The tar is kept outside.", "Every boat has a lamp of its own, and a keeper who fills it once a week.");
  // Somebody took the new clause out and left the new word.
  expect(await origin(elsewhere(two), [one, later])).toMatchObject({ index: 1, sure: true });
  // Each added a line at one place, and the two lines have the small words in common alone.
  const page = (...added: readonly string[]): Uint8Array =>
    lines("The loft of the mill is swept by the boy.", "The gate of the yard is shut by the warden.", "The tar of the shed is stirred by the cook.", ...added, "The oars of the skiff are oiled by the clerk.", "The nets of the pier are dried by the wind.");
  const [first, second] = [page(), page("The lamp of the quay is lit by the keeper.")];
  expect(await origin(page("The rope of the boat is held by the mate."), [first, second])).toMatchObject({ index: 0, sure: true });
});

test("how a program writes an empty paragraph, a sum's last digits or a value that is worked out tells nothing", async () => {
  const empty = (file: Uint8Array, as: string): Uint8Array => edited(file, "/word/document.xml", (xml) => xml.replaceAll("<w:p/>", as));
  const [first, second] = [one, two].map((file) => edited(file, "/word/document.xml", (xml) => xml.replace("<w:p>", "<w:p/><w:p/><w:p/><w:p/><w:p>"))) as [Uint8Array, Uint8Array];
  const its = empty((await changed(first, [{ find: "outside", text: "indoors" }])).file, "<w:p><w:pPr/></w:p>");
  expect(await origin(its, [first, empty(second, "<w:p><w:pPr/></w:p>")])).toMatchObject({ index: 0, sure: true });

  const fees = (rate: number, hours: number, digits = ""): Uint8Array =>
    book({ Fees: [["Rate", rate], ...[3, 5, hours, 9, 2].map((n, k) => [`Boat ${k}`, n, { f: `B${k + 2}*$B$1`, v: `${n * rate}${digits}` }])] });
  // The rate of the first, and with it every fee, though the hours of the second are what one of the fees was.
  expect(await origin(fees(3, 4), [fees(2, 4), fees(2, 6)])).toMatchObject({ index: 0, sure: true });
  expect(await origin(fees(2.1, 4), [fees(2.1, 4, "00000000000004"), fees(2.1, 6)])).toMatchObject({ index: 0, sure: true });
});

test("what is no file is refused", async () => {
  expect(await origin(one, [null as unknown as Uint8Array])).toMatchObject({ ok: false, refused: [{ code: "file_unread" }] });
});

test("a word that only one version has where the file has it speaks for that one, and where nothing speaks both are named", async () => {
  const policy = (words: string, more = "The tar is kept outside."): Uint8Array => lines(words, "The gate is shut at dusk.", more);
  const [first, second] = [policy("The policy begins in"), policy("The policy begins in lamp quarter")];
  // A part of what the later version added was struck: nobody types that word by chance.
  expect(await origin(policy("The policy begins in lamp"), [first, second])).toMatchObject({ index: 1, sure: true });
  // The word that was typed stands in the later version too, but elsewhere in the line.
  const offers = ["We asked three firms.", "We asked three firms. We told the bridge office."] as const;
  expect(await origin(policy("We asked bridge firms."), offers.map((x) => policy(x)))).toMatchObject({ index: 0, sure: true });
  // The very word that was changed between the two was written over.
  expect(await origin(policy("The policy begins in June"), [policy("The policy begins in May"), first])).toMatchObject({ sure: false, alike: [0, 1] });
  // One blank line between two others, and not two.
  const spaced = (n: number, last: string): Uint8Array => word([para(run("The loft is swept.")), ...Array.from({ length: n }, () => para("")), para(run("The gate is shut.")), para(run(last))].join(""));
  expect(await origin(spaced(1, "The tar is kept in the shed."), [spaced(2, "The tar is kept."), spaced(1, "The tar is kept.")])).toMatchObject({ index: 1, sure: true });
});

test("of two versions in which a line only stands elsewhere it is the one that has the lines in the order of the file", async () => {
  const moved = lines("The gate is shut at dusk.", "The tar is kept outside.", "The loft is swept daily.");
  for (const [version, index] of [[two, 0], [moved, 1]] as const) {
    const back = elsewhere((await changed(version, [{ after: await named(version, "gate"), text: "The oars are oiled." }])).file);
    expect(await origin(back, [two, moved])).toMatchObject({ index, sure: true, alike: [index] });
  }
});
