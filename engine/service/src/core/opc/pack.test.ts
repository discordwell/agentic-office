import { inflateSync } from "fflate";
import { expect, it } from "vitest";
import { deflated } from "./pack.ts";

const part = (words: (k: number) => string): Uint8Array =>
  new TextEncoder().encode(Array.from({ length: 9000 }, (_, k) => `<w:p><w:r><w:t>${words(k)}</w:t></w:r></w:p>`).join(""));
const clause = (k: number): string => `Clause ${k} stands, and ${(k * 7919) % 1009} of its words are the parties' own.`;

it("packs a long part so that any program unpacks it whole, before and after a change in it", () => {
  const [was, now] = [part(clause), part((k) => (k === 4000 ? "Another." : clause(k)))];
  const first = deflated(was);
  expect(inflateSync(first)).toEqual(was);
  expect(inflateSync(deflated(now))).toEqual(now);
  expect(deflated(was)).toEqual(first);
});
