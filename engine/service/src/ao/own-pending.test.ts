// What a save says of a change to what its author has pending: one that only undoes it, and a direct one inside it.
import { expect, it } from "vitest";
import { ownPending, type OwnMark } from "./own-pending.ts";

const folder = (...lines: readonly string[]): Map<string, string> => new Map([["body.md", `${lines.join("\n")}\n`]]);
const NINE = "  ↳ your pending insertion, 2027-03-02: \"nine\"";
const NEW = "  ↳ your pending paragraph break insertion, 2027-03-02";
const marked = (was: Map<string, string>, now: Map<string, string>, tracked: boolean, k = "text"): OwnMark | null =>
  ownPending(was, now, tracked)({ k, anchor: "aaaaaa", at: { file: "body.md", line: 1 } });

it("a change that only undoes one's own pending change is said to leave no mark, and a direct one inside it to stay pending", () => {
  const [plain, nine] = [folder("{aaaaaa} It leaves at eight."), folder("{aaaaaa} It leaves at nine.", NINE)];
  const dusk = folder("{aaaaaa} It leaves at dusk.", NINE.replace("nine", "dusk"));
  expect(marked(nine, plain, true)).toBe("back");
  expect(marked(folder("{aaaaaa} Prime it.", NEW), folder("{bbbbbb} The end."), true, "deleted")).toBe("back");
  expect(marked(nine, dusk, false)).toBe("stays");
  expect(marked(nine, dusk, true)).toBeNull();
  expect(marked(plain, folder("{aaaaaa} It leaves at ten."), false)).toBeNull();
});
