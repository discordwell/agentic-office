// A comment's ↳ line reads back as it was printed, whatever its author's name or the name of the reviewer its words
// give holds, and in a time that grows with its length.
import type { ProjectedComment } from "@agentic-office/contracts";
import type { CommentKey } from "@agentic-office/types";
import * as fc from "fast-check";
import { describe, expect, it } from "vitest";
import { asideText } from "../../../core/bring/aside.ts";
import { commentWords, readCommentWords } from "./attach.ts";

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
        expect(readBack(comment(author, q, text, resolved, s, true))).toMatchObject({
          n: "4",
          author,
          quote: q,
          text,
        });
      }),
      { numRuns: 400, seed: 5150 },
    );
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
});
