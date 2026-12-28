// A comment or a reply on struck-out words alone does not show in Word's usual view. ao check names a new one, and says
// nothing of one that stood there before, whoever struck its words: its marks are its author's. A save of ao's own lets
// the range of a comment it answers take in one living word, for the comment and its replies alike, and leaves one whose
// words it strikes on them.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, packagePart } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HERS = 'w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"';
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const struck = (id: number, text: string): string => `<w:del w:id="${id}" ${HERS}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const on = (id: number, inner: string): string => `<w:commentRangeStart w:id="${id}"/>${inner}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const note = (id: number, text: string): string => `<w:comment w:id="${id}" ${HERS} w:initials="IT"><w:p>${t(text)}</w:p></w:comment>`;

/** The licence with its first two comments on `first` and `second`, and comments of `notes`. */
function licence(name: string, first: string, second: string, ...notes: string[]): string {
  const file = wordFile(name, `<w:p>${t("The fee is due in March. ")}${first}</w:p><w:p>${second}</w:p><w:p>${t("Rubbish goes to the skip.")}</w:p>`);
  withComments(file, notes.join(""));
  return file;
}
const OLD_ONE = on(7, struck(20, "It rises each year."));

it("ao check names a new comment on struck-out words, with the mend, and none that stood on them before they were struck", async () => {
  const was = licence("licence.docx", OLD_ONE, on(8, t("Dogs stay on a lead.")), note(7, "Never agreed."), note(8, "In doubt."));
  const now = licence("licence-new.docx", OLD_ONE, on(8, struck(21, "Dogs stay on a lead.")), note(7, "Never agreed."), note(8, "In doubt."));
  const { text } = await runAo(["check", now, "--against", was], {});
  expect(text).not.toContain("Word's usual view");
  const fresh = licence("licence-new.docx", OLD_ONE, on(9, struck(21, "Dogs stay on a lead.")), note(7, "Never agreed."), note(9, "They may run free."));
  const bare = licence("licence.docx", OLD_ONE, t("Dogs stay on a lead."), note(7, "Never agreed."));
  const [said = ""] = (await runAo(["check", fresh, "--against", bare], {})).text.split("\n").filter((l) => l.includes("Word's usual view"));
  expect(said).toContain("They may run free.");
  expect(said).toMatch(/reach one living word and still hold the struck ones: move one end of it alone,.*w:id 9\)/u);
});

/** The words each comment's range holds, living and struck, by its w:id. */
function ranges(file: string): Record<string, string> {
  const doc = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  const xml = doc.ok ? (packagePart(doc.doc, "/word/document.xml" as never)?.xml?.text ?? "") : "";
  const ids = [...xml.matchAll(/<w:commentRangeStart w:id="(\d+)"/gu)].map((m) => m[1] ?? "");
  return Object.fromEntries(
    ids.map((id) => {
      const held = xml.slice(xml.indexOf(`<w:commentRangeStart w:id="${id}"`), xml.indexOf(`<w:commentRangeEnd w:id="${id}"`));
      return [id, [...held.matchAll(/<w:(t|delText)[^>]*>([^<]*)/gu)].map((m) => (m[1] === "t" ? m[2] : `[${m[2]}]`)).join("")];
    }),
  );
}

it("a save lets the range of a comment that it answers take in one living word, and leaves one whose words it strikes on them", async () => {
  const file = licence("licence.docx", on(7, t("It rises each year.")), on(8, struck(21, "Dogs stay on a lead.")), note(7, "Never agreed."), note(8, "In doubt."));
  await runAo(["open", file, "--track"], {});
  editBody(file, (lines) => lines.flatMap((l) => (/↳ comment #2/u.test(l) ? [l, "    ↳ reply #2: They may run free."] : [/↳/u.test(l) ? l : l.replace(" It rises each year.", "")])));
  const { exit, text } = await runAo(["save", file], {});
  expect(exit, text).toBe(0);
  const held = ranges(file);
  expect(held["7"]).toBe("[It rises each year.]");
  expect(Object.values(held).filter((w) => w === "[Dogs stay on a lead.]Rubbish")).toHaveLength(2);
});
