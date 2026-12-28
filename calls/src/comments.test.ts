// A colleague's comment on words that an edit changes: it is on them still, and on what stands there when the change
// is accepted or rejected.
import { expect, test } from "vitest";
import type { Edit } from "./index.ts";
import { changed, decided, named, texts } from "./testing/calls.ts";
import { commented, para, partOf, run, word } from "./testing/word.ts";

/** The words of the body from a comment's first mark to its last, those of a pending deletion too. */
function commentOn(file: Uint8Array): string | null {
  const on = /<w:commentRangeStart\b[^>]*>(.*?)<w:commentRangeEnd\b/su.exec(partOf(file))?.[1];
  return on === undefined ? null : [...on.matchAll(/<w:(?:t|delText)\b[^>]*>([^<]*)</gu)].map((m) => m[1]).join("");
}
const berth = word(
  para(run("Rent is due ") + commented(3, run("monthly")) + run(" in advance.")) + para(run("Dogs are kept on a lead.")),
  { comments: { 3: "Is it not yearly?" } },
);
const edit = async (text: string): Promise<Edit[]> => [{ line: await named(berth, "Rent"), text }];

test("a comment on words that a tracked edit takes out is on them alone when that is rejected", async () => {
  for (const text of ["Nobody pays any more.", "Rent is due in advance.", "Rent is due yearly in advance.", "Rent was paid yearly at once."]) {
    const { file } = await changed(berth, await edit(text), { tracked: true });
    const rejected = await decided(file, "reject");
    expect(await texts(rejected)).toEqual(await texts(berth));
    expect(commentOn(rejected)).toBe("monthly");
    expect(commentOn(await decided(file, "accept"))).not.toBeNull();
  }
});

test("a comment on a paragraph that a tracked edit takes out stays on it, and on no other", async () => {
  const { file } = await changed(berth, [{ remove: await named(berth, "Rent") }], { tracked: true });
  expect(commentOn(file)).toBe("monthly");
  const rejected = await decided(file, "reject");
  expect([await texts(rejected), commentOn(rejected)]).toEqual([await texts(berth), "monthly"]);
});
