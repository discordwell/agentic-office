// What a finder in a file of its own is given and how what it says is taken: only what the old file does not say too,
// and one that fails takes none of the others with it.
import type { Finding } from "@agentic-office/service/ao/check";
import { expect, it, vi } from "vitest";
import { fresh } from "@agentic-office/service/ao/found";
import type { Look } from "@agentic-office/service/ao/found";
import { foundBy } from "./check/parts.ts";

const NONE = new Uint8Array();
const look = (was: readonly string[] | null, now: readonly string[]): Look<readonly string[]> => ({ was, now, bytes: { was: null, now: NONE } });
const said = (key: string): Finding => ({ key, at: "the text", seen: `it holds ${key}`, fix: "Take it out", rank: 2 });

it("a finder's fault that the old file has under the same key is not said, and every one is where no old file is known", () => {
  const find = (words: readonly string[]): Finding[] => words.map(said);
  expect(fresh(look(["moss"], ["moss", "fern"]), find)).toEqual([said("fern")]);
  expect(fresh(look(null, ["moss"]), find)).toEqual([said("moss")]);
});

it("a finder that fails is named on standard error, and the others are heard in their order", async () => {
  const error = vi.spyOn(console, "error").mockImplementation(() => undefined);
  const broken = (): Finding[] => {
    throw new Error("no such row");
  };
  const found = await foundBy([() => [said("moss")], broken, async () => Promise.resolve([said("fern")])], look(null, []));
  expect(found).toEqual([said("moss"), said("fern")]);
  expect(error.mock.calls).toEqual([["ao check: broken failed: Error: no such row"]]);
  error.mockRestore();
});
