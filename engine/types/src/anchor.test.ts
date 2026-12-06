// The check character: any single changed character and any swap of neighbours fails checkAnchor.
import fc from "fast-check";
import { describe, expect, it } from "vitest";
import { ANCHOR_ALPHABET, anchorWithCheck, checkAnchor } from "./anchor.ts";

const body = fc.string({
  unit: fc.constantFrom(...ANCHOR_ALPHABET.split("")),
  minLength: 5,
  maxLength: 5,
});
const runs = { seed: 20261120, numRuns: 2_000 };

describe("an anchor's check character", () => {
  it("an anchor with its check character parses bare, in braces and with spaces", () => {
    fc.assert(
      fc.property(body, (b) => {
        const a = anchorWithCheck(b);
        for (const form of [a, `{${a}}`, ` ${a} `])
          expect(checkAnchor(form)).toEqual({ ok: true, anchor: a });
      }),
      runs,
    );
  });

  it("every single changed character fails the check", () => {
    fc.assert(
      fc.property(body, (b) => {
        const a = anchorWithCheck(b);
        for (let i = 0; i < a.length; i++) {
          for (const c of ANCHOR_ALPHABET) {
            if (c === a[i]) continue;
            const typo = `${a.slice(0, i)}${c}${a.slice(i + 1)}`;
            expect(checkAnchor(typo)).toEqual({ ok: false, reason: "bad_check_char", text: typo });
          }
        }
      }),
      runs,
    );
  });

  it("every swap of two different neighbours fails the check", () => {
    fc.assert(
      fc.property(body, (b) => {
        const a = anchorWithCheck(b);
        for (let i = 0; i + 1 < a.length; i++) {
          if (a[i] === a[i + 1]) continue;
          const swapped = `${a.slice(0, i)}${a[i + 1]}${a[i]}${a.slice(i + 2)}`;
          expect(checkAnchor(swapped)).toEqual({
            ok: false,
            reason: "bad_check_char",
            text: swapped,
          });
        }
      }),
      runs,
    );
  });
});
