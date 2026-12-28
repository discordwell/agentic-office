// What somebody marked, a comment or a bookmark, stands on the same words once a tracked edit of its line is rejected:
// the edit moves no mark against the words that were there. While the edit is pending, a comment whose words all go is on
// what takes their place, and on struck words alone where nothing does.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const COMMENT = `<w:comment w:id="3" w:author="Wenna Polglaze" w:date="2026-12-01T09:00:00Z" w:initials="WP">${p(r("How much is it?"))}</w:comment>`;
const commented = (words: string): string =>
  `<w:commentRangeStart w:id="3"/>${words}<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>`;
const marked = (words: string): string => `<w:bookmarkStart w:id="5" w:name="Bond"/>${words}<w:bookmarkEnd w:id="5"/>`;

/** The words from the first mark of `kind` to its last, struck ones in [ ]. */
function held(file: string, kind: "commentRange" | "bookmark"): string {
  const inside = new RegExp(`<w:${kind}Start\\b[^>]*>(.*?)<w:${kind}End\\b`, "su").exec(mainXml(file))?.[1] ?? "no marks";
  return [...inside.matchAll(/<w:(t|delText)\b[^>]*>([^<]*)</gu)].map((m) => (m[1] === "t" ? m[2] : `[${m[2]}]`)).join("");
}
async function edited(file: string, edit: (l: string) => string): Promise<void> {
  editBody(file, (ls) => ls.map(edit));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
}

describe.each(["commentRange", "bookmark"] as const)("a %s on one word of a line", (kind) => {
  it.each([
    ["The keys are held by the agent.", "[deposit]keys are"],
    ["A new sentence altogether, with other words.", null],
    ["The deposits are held by the landlord.", "[deposit]deposits are"],
    ["The is held by the landlord.", "[deposit]"],
    ["The deposit is held by the agent.", "deposit"],
  ])("rewritten as %j", async (text, pending) => {
    const on = kind === "bookmark" ? marked(r("deposit")) : commented(r("deposit"));
    const file = wordFile("Berths.docx", `${p(r("The "), on, r(" is held by the landlord."))}${p(r("Dogs are kept on a lead."))}`);
    if (kind === "commentRange") withComments(file, COMMENT);
    expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
    await edited(file, (l) => (l.includes("The deposit") && !l.includes("↳") ? `${l.slice(0, 9)}${text}` : l));
    if (pending !== null && kind === "commentRange") expect(held(file, kind)).toBe(pending);
    await edited(file, (l) => l.replace("↳ your pending ", "↳ your reject "));
    expect(held(file, kind)).toBe("deposit");
  });
});
