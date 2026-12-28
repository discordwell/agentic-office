// The edit that a refusal is of, where a check of the whole file names none.
import { expect, test } from "vitest";
import { blamed } from "./blamed.ts";
import type { Refusal } from "./types.ts";

const why: Refusal = { edit: null, code: "check_failed", said: "The file would not open." };
const four = ["a", "b", "c", "d"].map((e, k) => [k + 3, e] as const);

test("a refusal that names no edit is that of the last of the fewest first edits that fail, and one that names its edit stays", async () => {
  const failsWith = (...of: readonly string[]) => (some: readonly (readonly [number, string])[]): Promise<readonly Refusal[]> => Promise.resolve(of.every((e) => some.some(([, x]) => x === e)) ? [why] : []);
  expect(await blamed(four, [why], failsWith("b"))).toEqual([{ ...why, edit: 4 }]);
  expect(await blamed(four, [why], failsWith("a", "d"))).toEqual([{ ...why, edit: 6 }]);
  expect(await blamed(four.slice(0, 1), [why], failsWith("a"))).toEqual([{ ...why, edit: 3 }]);
  const named = [{ ...why, edit: 5 }];
  expect(await blamed(four, named, () => Promise.reject(new Error("nothing is tried")))).toBe(named);
});
