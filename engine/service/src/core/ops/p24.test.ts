import { expect, test } from "vitest";
import { writeProblems } from "./p24.fixture.ts";

test("120 generated revision shapes: a malformed one refuses every write in its block with its typed reason", () => {
  const { wrong, malformed } = writeProblems(120);
  expect({ wrong, malformedSeen: malformed > 20 && malformed < 110 }).toEqual({
    wrong: [],
    malformedSeen: true,
  });
});
