// A generated malformed revision shape gives a typed refusal for its block, never an exception, and reading writes
// nothing; broken revision markup in a package gives a typed package refusal. Sound shapes, a deletion of another
// author's insertion included, give none.
import { describe, expect, test } from "vitest";
import { ALL_SEEN, brokenProblems, shapeProblems } from "./p24.fixture.ts";

describe("reading revision shapes", () => {
  test("a malformed revision shape gives a typed refusal for its block, never an exception or a write", () => {
    expect(shapeProblems(80)).toEqual({ problems: [], seen: ALL_SEEN });
  });

  test("broken revision markup in a package is refused as malformed XML, with a reason", () => {
    expect(brokenProblems()).toEqual([]);
  });
});
