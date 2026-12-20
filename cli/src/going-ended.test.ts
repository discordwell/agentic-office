// What ao says of a workbook save whose worker ended with no answer. A worker that ran out of memory leaves Node's
// last words in its log: the answer then says so and what to write instead, where a worker ended from outside, with
// nothing in its log, is said to have been ended.
import { describe, expect, it } from "vitest";
import { endedText } from "./going.ts";

const NODE_LAST_WORDS =
  "<--- Last few GCs --->\n\nFATAL ERROR: Ineffective mark-compacts near heap limit Allocation failed - JavaScript heap out of memory\n";

describe("a save whose worker ended with no answer", () => {
  it("says it ran out of memory, that the file is as it was, and what to write instead", () => {
    const text = endedText("Tholes.xlsx", false, NODE_LAST_WORDS);
    expect(text).toContain("The save of Tholes.xlsx ran out of memory before it wrote anything");
    expect(text).toContain("the file is as it was");
    expect(text).toContain("`delete rows 500 to 90000`");
  });

  it("says it was ended where its log gives no reason", () => {
    expect(endedText("Tholes.xlsx", false, "")).toBe(
      "The save of Tholes.xlsx was ended before it wrote anything: the file is as it was, and the folder's lines stay as you wrote them.",
    );
  });

  it("says the file is written where the worker ended after writing it", () => {
    expect(endedText("Tholes.xlsx", true, NODE_LAST_WORDS)).toContain(
      "was ended after it wrote the file",
    );
  });
});
