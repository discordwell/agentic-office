// A comment on words that a tracked save writes over: its marks stand outside the insertion, so the comment is on the
// new words, and on its own again once the change is rejected.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const COMMENT = `<w:comment w:id="3" w:author="Wenna Polglaze" w:date="2026-12-01T09:00:00Z" w:initials="WP">${p(r("Is it not yearly?"))}</w:comment>`;

/** The words from the comment's first mark to its last, struck ones too; null where it has no such marks. */
function commentOn(file: string): string | null {
  const on = /<w:commentRangeStart\b[^>]*>(.*?)<w:commentRangeEnd\b/su.exec(mainXml(file))?.[1];
  return on === undefined ? null : [...on.matchAll(/<w:(?:t|delText)\b[^>]*>([^<]*)</gu)].map((m) => m[1]).join("");
}

it.each(["Nobody pays any more.", "Rent is due yearly in advance.", "The berth costs nothing."])("a line rewritten as %j", async (text) => {
  const on = `<w:commentRangeStart w:id="3"/>${r("monthly")}<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>`;
  const file = wordFile("Berths.docx", `${p(r("Rent is due "), on, r(" in advance."))}${p(r("Dogs are kept on a lead."))}`);
  withComments(file, COMMENT);
  const save = async (edit: (l: string) => string): Promise<void> => {
    editBody(file, (ls) => ls.map(edit));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
  };
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  await save((l) => (l.includes("Rent is due") && !l.includes("↳") ? `${l.slice(0, 9)}${text}` : l));
  expect(commentOn(file)).toContain("monthly");
  await save((l) => l.replace("↳ your pending ", "↳ your reject "));
  expect(bodyLines(file).join("\n")).toContain("Rent is due monthly in advance.");
  expect(commentOn(file)).toContain("monthly");
});
