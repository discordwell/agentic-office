// The check character of a line's name: no slip of one sign gives another line's name.
import fc from "fast-check";
import { expect, test } from "vitest";
import { ANCHOR_ALPHABET, anchorWithCheck, checkAnchor } from "./anchor.ts";

const body = fc.string({ unit: fc.constantFrom(...ANCHOR_ALPHABET.split("")), minLength: 5, maxLength: 5 });

test("a name is read bare, in braces and with spaces, and is none with any one sign changed or two unlike neighbours swapped", () => {
  fc.assert(
    fc.property(body, (b) => {
      const a = anchorWithCheck(b);
      for (const form of [a, `{${a}}`, ` ${a} `]) expect(checkAnchor(form)).toEqual({ ok: true, anchor: a });
      const slips = [...a].flatMap((sign, i) => [
        ...[...ANCHOR_ALPHABET].filter((c) => c !== sign).map((c) => a.slice(0, i) + c + a.slice(i + 1)),
        ...(i + 1 < a.length && a[i + 1] !== sign ? [`${a.slice(0, i)}${a[i + 1]}${sign}${a.slice(i + 2)}`] : []),
      ]);
      for (const text of slips) expect(checkAnchor(text)).toEqual({ ok: false, reason: "bad_check_char", text });
    }),
    { seed: 20261120, numRuns: 60 },
  );
});
