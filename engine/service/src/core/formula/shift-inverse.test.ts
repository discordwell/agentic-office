import { describe, expect, it } from "vitest";
import { inverseCases } from "./fixtures/inverse.ts";
import { insertThenDelete } from "./fixtures/restore.ts";

describe("an insert and the matching delete restore every reference", () => {
  it.for(inverseCases(300, 7))("$formula, $insert.delta at $insert.axis $insert.at", (c) => {
    expect(insertThenDelete(c)).toEqual({ broken: 0, restored: c.formula });
  });
});
