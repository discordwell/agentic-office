// Which earlier version a file was made from that came back from another program.
import { xlsxStarter } from "@agentic-office/service/core";
import { expect, test } from "vitest";
import { origin } from "./index.ts";
import { changed, named } from "./testing/calls.ts";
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

test("of two versions in which a line only stands elsewhere it is the one that has the lines in the order of the file", async () => {
  const moved = lines("The gate is shut at dusk.", "The tar is kept outside.", "The loft is swept daily.");
  for (const [version, index] of [[two, 0], [moved, 1]] as const) {
    const back = elsewhere((await changed(version, [{ after: await named(version, "gate"), text: "The oars are oiled." }])).file);
    expect(await origin(back, [two, moved])).toMatchObject({ index, sure: true, alike: [index] });
  }
});
