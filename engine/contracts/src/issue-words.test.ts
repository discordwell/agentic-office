// Whatever a schema finds wrong with an input is said in a person's words, never in the schema library's own.
import { z } from "zod";
import { expect, it } from "vitest";
import { issueWords } from "./issue-words.ts";

const Boat = z.strictObject({
  berths: z.array(z.string()).min(1).max(3),
  crew: z.array(z.string()).min(2),
  name: z.string().min(1).max(5),
  mooringFee: z.number().int().min(1).max(90),
  draught: z.number().gt(0).lt(9),
  tide: z.enum(["high", "low", "slack"]),
  kind: z.literal("ketch"),
  length: z.number().multipleOf(5),
  mark: z.string().regex(/^B\d+$/u),
  mail: z.email(),
  dock: z.union([z.string(), z.strictObject({ text: z.string() })]),
  covered: z.boolean(),
  ropes: z.record(z.string(), z.number()),
});
const RIGHT = {
  berths: ["A"],
  crew: ["Ada", "Lin"],
  name: "Wren",
  mooringFee: 12,
  draught: 2,
  tide: "low",
  kind: "ketch",
  length: 10,
  mark: "B7",
  mail: "quay@example.org",
  dock: "north",
  covered: true,
  ropes: {},
};
const RAW = /Too (?:small|big)|Invalid|Unrecognized|expected|received|[<>]=?/u;

function said(wrong: Readonly<Record<string, unknown>>): string {
  const r = Boat.safeParse({ ...RIGHT, ...wrong });
  const [issue] = r.error?.issues ?? [];
  if (issue === undefined) throw new Error("the input is right");
  expect(issue.message).toMatch(RAW);
  return issueWords(issue.message, `boats[0].${issue.path.join(".")}`);
}

const CASES: readonly (readonly [wrong: Readonly<Record<string, unknown>>, words: string])[] = [
  [{ berths: [] }, "berths is empty, where it takes one at least"],
  [{ berths: ["A", "B", "C", "D"] }, "berths has too many items: it takes 3 at most"],
  [{ crew: ["Ada"] }, "crew has too few items: it takes 2 at least"],
  [{ name: "" }, "name is empty, where it takes a character at least"],
  [{ name: "Bollards" }, "name has too many characters: it takes 5 at most"],
  [{ mooringFee: 0 }, "mooring fee is too small: it is at least 1"],
  [{ mooringFee: 91 }, "mooring fee is too big: it is at most 90"],
  [{ mooringFee: 1.5 }, "mooring fee is a whole number, and this is a number"],
  [{ draught: 0 }, "draught is too small: it is above 0"],
  [{ draught: 9 }, "draught is too big: it is below 9"],
  [{ tide: "neap" }, "tide is one of high, low or slack"],
  [{ kind: "yawl" }, "kind is ketch"],
  [{ length: 7 }, "length is a multiple of 5"],
  [{ mark: "7" }, "mark is in no form this takes"],
  [{ mail: "quay" }, "mail is in no form this takes"],
  [{ dock: 4 }, "dock is in no form this takes"],
  [{ covered: "yes" }, "covered is yes or no, and this is text"],
  [{ ropes: 3 }, "ropes is an entry with its own fields, and this is a number"],
  [{ name: undefined }, "name is missing"],
  [{ sail: "red" }, "there is no field sail"],
];
it("each fault is said of the field by its name, with what it takes", () => {
  expect(CASES.map(([wrong]) => said(wrong))).toEqual(CASES.map(([, words]) => words));
});

it("leaves a schema's own words as they are", () => {
  const own = "a chart item takes exactly one of add, edit and delete";
  expect(issueWords(own, "charts[0]")).toBe(own);
});
