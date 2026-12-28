// The list of the heads that findings' keys begin with, held against the rules that write them: a program tells one kind
// of finding from another by them.
import { readdirSync, readFileSync } from "node:fs";
import { expect, test } from "vitest";
import { findingCode } from "./codes.ts";

const FOLDERS = ["./", "../check/", "../stale/", "../../../../deck/src/found/"];
/** A key as a rule writes it: `key: "agenda"`, "key: `left behind chart ${book}`", or what a function of keys gives. */
const KEY = /(?:\bkey: ?|\bkey = ?|\bkeyOf = \([^)]*\)(?:: string)? =>\s*|\bKey = \([^)]*\)(?:: string)? =>\s*|\b(?:one|finding|line|saidOf)\()(?:`([^`$]*)|"([^"]*)")/gu;

test("every key that a rule writes has a code of its own", () => {
  const heads = FOLDERS.flatMap((folder) =>
    readdirSync(new URL(folder, import.meta.url))
      .filter((f) => f.endsWith(".ts") && !f.endsWith(".test.ts") && f !== "codes.ts")
      .flatMap((f) => [...readFileSync(new URL(`${folder}${f}`, import.meta.url), "utf8").matchAll(KEY)].flatMap((m) => /^[a-z][a-zA-Z _-]*/u.exec((m[1] ?? m[2] ?? "").trim())?.[0].trim() ?? [])),
  );
  expect(heads.length).toBeGreaterThan(300);
  expect([...new Set(heads)].filter((h) => findingCode(h) !== h.replace(/[ -]+/gu, "_").toLowerCase())).toEqual([]);
});

test("a code is the head alone, without the words and places of the file", () => {
  expect([findingCode("left behind strings Karl Wren"), findingCode("untrue sum Fees!B4"), findingCode("error 1 B2"), findingCode('untrue standing "4,200 kr" wd84py'), findingCode("lost zeros Fees/Code")]).toEqual(["left_behind_strings", "untrue_sum", "error", "untrue_standing", "lost_zeros"]);
});
