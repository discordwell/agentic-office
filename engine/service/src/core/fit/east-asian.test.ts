// Where lines of East Asian letters break, and what a word of them is.
import { describe, expect, it } from "vitest";
import { letterEm, parted, widestWord } from "./east-asian.ts";
import { breakLines } from "./lines.ts";
import type { Break, Glyph } from "./measure.ts";

const LATIN = 0.5;
const glyphsOf = (text: string): readonly Glyph[] => {
  const said = Array.from(text);
  const brk = (c: string): Break => (c === " " ? "space" : c === "-" ? "after" : "none");
  return parted(said.map((c) => ({ w: letterEm(c) ?? LATIN, lh: 1, brk: brk(c) })), said);
};

/** `text` on lines `ems` wide. */
function linesOf(text: string, ems: number): string[] {
  const chars = Array.from(text);
  let at = 0;
  return breakLines(glyphsOf(text), { first: 0, rest: 0, column: ems, wrap: true, emptyLh: 1 }).map((l) => {
    const line = chars.slice(at, at + l.count).join("");
    at += l.count;
    return line;
  });
}

describe("a line of East Asian letters", () => {
  it("breaks between any two letters but before a closing mark or a small kana and after an opening mark, and keeps words of other scripts whole", () => {
    for (const [says, text, ems, lines] of [
      ["breaks between any two of them", "渡船在九点离开", 4, ["渡船在九", "点离开"]],
      ["starts with no closing mark", "渡船在九，点离开", 4, ["渡船在", "九，点离", "开"]],
      ["starts with no small kana", "ロープをチェック", 5, ["ロープを", "チェック"]],
      ["ends with no opening mark", "请到码头（北侧）", 5, ["请到码头", "（北侧）"]],
      ["keeps a Latin word and a figure whole", "停在North12点", 4, ["停在", "North12", "点"]],
      ["keeps a Korean word whole", "부두를 떠나 돌아온다", 5, ["부두를 ", "떠나 ", "돌아온다"]],
    ] as const) expect([says, linesOf(text, ems)]).toEqual([says, lines]);
  });

  it("counts a full-width letter an em and a half-width one half", () => {
    expect(["船", "あ", "한", "，", "ｱ", "a", "·"].map(letterEm)).toEqual([1, 1, 1, 1, 0.5, null, null]);
  });
});

it("a column holds a few letters of Chinese side by side, and a Korean or a Latin word whole", () => {
  expect(widestWord(glyphsOf("船名"))).toBe(2);
  expect(widestWord(glyphsOf("进港前请先用对讲机"))).toBe(4);
  expect(widestWord(glyphsOf("작은어선호가 돌아온다"))).toBe(6);
  expect(widestWord(glyphsOf("a pontoon"))).toBe(3.5);
});
