// update_toc's pages name the page a layout drew each block on, so a long document's are as many as its blocks: a
// cap on them left every heading after it with an old number while the receipt said the pages were laid out.
import { expect, it } from "vitest";
import { z } from "zod";
import { DocOpSchema } from "./ops.ts";

const DIGITS = "0123456789abcdefghjkmnpqrstvwxyz";
const anchor = (k: number): string =>
  Array.from({ length: 6 }, (_, i) => DIGITS[Math.floor(k / 32 ** (5 - i)) % 32]).join("");

it("update_toc takes the page of every block of a document of more than five thousand blocks", () => {
  const pages = Array.from({ length: 6000 }, (_, k) => ({ anchor: anchor(k), page: 1 + (k >> 6) }));
  expect(z.safeParse(DocOpSchema, { op: "update_toc", pages }).success).toBe(true);
});
