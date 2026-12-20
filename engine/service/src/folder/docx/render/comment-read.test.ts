// A comment's ↳ line reads back as it was printed, whatever its author's name or the name of the reviewer its words
// and note give holds: brackets, a colon, straight or curly quote marks, an apostrophe, even the words that end the
// note. Where the quote holds ` on "`, the author is the name before the first one, and the longer names a ` on "`
// after it could end are the line's other readings.
import type { ProjectedComment } from "@agentic-office/contracts";
import type { CommentKey } from "@agentic-office/types";
import * as fc from "fast-check";
import { describe, expect, it } from "vitest";
import { asideText } from "../../../core/bring/aside.ts";
import { commentWords, readCommentLine, readCommentWords } from "./attach.ts";

const PIECES = ["Ysolde", "Quillet", " ", "(", ")", " (x)", ":", ": ", '"', "\u201c", "\u201d", "'", "'s change)", "'s change): "];
const name = fc
  .array(fc.constantFrom(...PIECES), { minLength: 1, maxLength: 6 })
  .map((ps) => `R${ps.join("")}`);
const quote = fc.constantFrom("340", "fee is 340", "340 (net)", "dues: 340");
const struck = fc.constantFrom<ProjectedComment["struck"]>(
  undefined,
  { kept: null },
  { kept: "for" },
  { kept: "for", stays: true },
);

const comment = (
  author: string,
  q: string,
  text: string,
  resolved: boolean,
  s: ProjectedComment["struck"],
  aside = false,
): ProjectedComment => ({
  key: "cmt:4" as CommentKey,
  author,
  quote: q,
  text,
  replyTo: null,
  resolved,
  ...(s === undefined ? {} : { struck: s }),
  ...(aside ? { aside: true as const } : {}),
});

const readBack = (c: ProjectedComment) => readCommentWords(commentWords(c).replace(/^↳ /u, ""));

describe("a comment's ↳ line read back", () => {
  it("gives the author, quote and words of a set-aside change's comment, the reviewer named in its words", () => {
    fc.assert(
      fc.property(name, name, quote, fc.boolean(), struck, (author, reviewer, q, resolved, s) => {
        const text = asideText(reviewer, { deleted: q, inserted: "365" });
        expect(readBack(comment(author, q, text, resolved, s, true))).toEqual({
          n: "4",
          author,
          quote: q,
          text,
          ...(resolved ? {} : { aside: true }),
        });
      }),
      { numRuns: 400, seed: 5150 },
    );
  });

  it("gives them for a person's comment in the very words of one, with no take", () => {
    fc.assert(
      fc.property(name, name, quote, struck, (author, reviewer, q, s) => {
        const text = asideText(reviewer, { deleted: q, inserted: "365" });
        expect(readBack(comment(author, q, text, false, s))).toEqual({ n: "4", author, quote: q, text });
      }),
      { numRuns: 400, seed: 5152 },
    );
  });

  it("gives them for one in the older form, under the reviewer's own name", () => {
    fc.assert(
      fc.property(name, quote, fc.boolean(), struck, (author, q, resolved, s) => {
        const text = `Replace "${q}" with "365"`;
        expect(readBack(comment(author, q, text, resolved, s))).toEqual({ n: "4", author, quote: q, text });
      }),
      { numRuns: 400, seed: 5151 },
    );
  });

  it("gives the author before the first ` on \"` of the line when the quote holds one, the longer name after it", () => {
    const words = fc.constantFrom('rests on "dry" dock', '340 on "net" terms', 'on "a" on "b"');
    fc.assert(
      fc.property(name, name, words, fc.boolean(), (author, reviewer, q, aside) => {
        const text = asideText(reviewer, { deleted: q, inserted: "365" });
        const line = commentWords(comment(author, q, text, false, undefined, aside)).replace(/^↳ /u, "");
        const read = readCommentLine(line);
        expect(read?.read).toEqual({ n: "4", author, quote: q, text, ...(aside ? { aside: true } : {}) });
        expect(read?.authors[0]).toBe(author);
        expect(read?.authors.length).toBeGreaterThan(1);
      }),
      { numRuns: 300, seed: 5153 },
    );
  });

  it("gives a person's comment whose author holds a colon, its words one too", () => {
    const c = comment("Wicket: Ysolde Quillet (Hulks)", "fee is 340", "Wicket: check the toll.", false, undefined);
    expect(readBack(c)).toEqual({ n: "4", author: c.author, quote: c.quote, text: c.text });
  });

  it("reads a person's long comment full of colons, brackets and quote marks in a time that grows with its length", () => {
    const text = Array.from(
      { length: 120 },
      (_, i) => `tally ${i}: see the note on "dock ${i}" (row ${i}): it says "toll ${i}" (draft).`,
    ).join(" ");
    const c = comment("Ysolde Quillet (Hulks: Tarn)", "340", text, false, undefined);
    const start = performance.now();
    for (let i = 0; i < 200; i++) {
      expect(readBack(c)).toEqual({ n: "4", author: c.author, quote: "340", text });
      expect(performance.now() - start).toBeLessThan(5000);
    }
  }, 60_000);

  it("reads no line ao does not print so", () => {
    expect(readCommentWords('comment #4 by Ysolde on "340" (a note of my own) Replace "340" with "365"')).toBeNull();
  });
});
