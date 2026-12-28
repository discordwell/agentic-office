import { expect, it } from "vitest";
import { once } from "./once.ts";

it("keeps what was made of an object while something else of it was in the making", () => {
  const of = {};
  let made = 0;
  const inner = (): number => once(of, "inner", [], () => ++made);
  expect(once(of, "outer", [], () => inner() + 10)).toBe(11);
  expect(inner()).toBe(1);
  expect(once(of, "outer", [], () => inner() + 20)).toBe(11);
});
