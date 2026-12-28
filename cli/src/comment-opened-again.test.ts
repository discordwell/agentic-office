// A resolved comment's ↳ line turned back from "resolved" to "comment" opens its thread again, and a comment on a picture
// that stands alone in its paragraph has a ↳ line as one on words has.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const on = (id: number, runs: string): string =>
  `<w:commentRangeStart w:id="${id}"/>${runs}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const says = (id: number, words: string): string =>
  `<w:comment w:id="${id}" w:author="Wenna Polglaze" w:date="2026-12-01T09:00:00Z" w:initials="WP">${p(r(words))}</w:comment>`;
const PICTURE =
  '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="s1" style="width:20pt;height:20pt"/></w:pict></w:r>';

it("opens a resolved comment again, and lists one on a picture", async () => {
  const file = wordFile("Quay.docx", `${p(on(3, r("The quay is wet.")))}${p(on(4, PICTURE))}`);
  withComments(file, says(3, "Since when?") + says(4, "Which quay is this?"));
  await runAo(["open", file], {});
  const turn = async (from: string, to: string): Promise<void> => {
    editBody(file, (ls) => ls.map((l) => l.replace(from, to)));
    const { exit, text } = await runAo(["save", file], {});
    expect(exit, text).toBe(0);
  };
  await turn("↳ comment #", "↳ resolved #");
  expect(bodyLines(file).filter((l) => l.includes("↳ resolved #"))).toHaveLength(2);
  await turn("↳ resolved #1", "↳ comment #1");
  expect(bodyLines(file).filter((l) => l.includes("↳")).map((l) => l.trim().split(" by ")[0])).toEqual(["↳ comment #1", "↳ resolved #2"]);
  expect(mainXml(file, "/word/commentsExtended.xml").match(/w15:done="[01]"/gu)).toEqual(['w15:done="0"', 'w15:done="1"']);
});
