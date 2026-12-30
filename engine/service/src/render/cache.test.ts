// The host's converter cache: unchanged bytes are converted once, and conversions run one at a time.
import { expect, test } from "vitest";
import { cachedConverter } from "./cache.ts";

const input = (...bytes: number[]): { bytes: Uint8Array; name: string } => ({ bytes: new Uint8Array(bytes), name: "a.docx" });

test("unchanged bytes are converted once and changed ones again, one at a time, and a refusal is not kept", async () => {
  const seen: string[] = [];
  let [running, most, late] = [0, 0, false];
  const c = cachedConverter({
    async convert({ bytes }) {
      seen.push(bytes.join());
      most = Math.max(most, ++running);
      await new Promise((r) => setTimeout(r, 5));
      running--;
      return late ? { ok: false, refusal: { code: "deadline", detail: "late" } } : { ok: true, target: "pdf", pdf: new TextEncoder().encode("%PDF-1.7\n%%EOF\n") };
    },
  });
  for (const bytes of [input(1, 2, 3), input(1, 2, 3), input(1, 2, 4)]) await c.convert(bytes, "pdf", 1000);
  expect(seen).toEqual(["1,2,3", "1,2,4"]);
  await Promise.all([7, 8, 9].map((n) => c.convert(input(n), "pdf", 1000)));
  expect(most).toBe(1);
  late = true;
  for (let k = 0; k < 2; k++) await c.convert(input(5), "pdf", 1);
  expect(seen.slice(-2)).toEqual(["5", "5"]);
});
