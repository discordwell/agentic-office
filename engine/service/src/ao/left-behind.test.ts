// What a save changed in the body and left as it was elsewhere: a header that repeats it, an equation that shows the
// old figure, a list of contents typed by hand. The receipt names the line and what to write there.
import type { SaveReport } from "@agentic-office/contracts/folder";
import { describe, expect, it } from "vitest";
import { contentsByHand } from "./contents-by-hand.ts";
import { staleEquations } from "./stale-equations.ts";
import { staleHeaders } from "./stale-headers.ts";

type Lines = readonly string[];
const folder = (body: Lines, heads: Lines = []): Map<string, string> =>
  new Map([["body.md", body.join("\n")], ["header-footer.md", heads.join("\n")]]);
/** A save that wrote these lines of the body. */
const wrote = (...lines: readonly number[]) =>
  ({ outcome: "applied", lines: lines.map((line) => ({ at: { file: "body.md", line } })) }) as unknown as Exclude<SaveReport, { outcome: "refused" }>;

describe("a header that repeats words of the body", () => {
  const HEAD = "{hhhhhh} Pump house ⇥ Revision B ⇥ 4 May 2031";
  const REVS = ["{aaaaaa} Issued 4 May 2031.", "{bbbbbb} ⟦table⟧", "{cccccc} | Rev | Note |", "{dddddd} | A | First issue |", "{eeeeee} | B | New valve |"];
  it("is named once, with the line to write, for a revision under the last one or over the newest, and for a date on its line", () => {
    const cases: readonly (readonly [Lines, Lines, number, string])[] = [
      [REVS, [...REVS, "| C | New pump |"], 6, HEAD.replace("Revision B", "Revision C")],
      [[...REVS.slice(0, 3), REVS[4] ?? "", REVS[3] ?? ""], [...REVS.slice(0, 3), "| C | New pump |", REVS[4] ?? "", REVS[3] ?? ""], 4, HEAD.replace("Revision B", "Revision C")],
      [REVS, ["{aaaaaa} Issued 9 June 2031.", ...REVS.slice(1)], 1, HEAD.replace("4 May", "9 June")],
    ];
    for (const [was, now, line, write] of cases) {
      const said = staleHeaders(folder(was, [HEAD]), folder(now, [HEAD]), wrote(line));
      expect(said).toHaveLength(1);
      expect(said[0]).toContain("header-footer.md line 1 still says");
      expect(said[0]).toContain(write);
    }
  });
  it("is named with the other lines that say the same", () => {
    const heads = [HEAD, "{iiiiii} Annex ⇥ Revision B"];
    const said = staleHeaders(folder(REVS, heads), folder([...REVS, "| C | New pump |"], heads), wrote(6));
    expect(said.map((l) => /lines? [\d, ]+/u.exec(l)?.[0].trim())).toEqual(["lines 1, 2"]);
  });
  it("is not named where the body still says it on another line, nor where the save wrote the header too", () => {
    const [was, now] = [[...REVS, "{ffffff} Checked 4 May 2031."], ["{aaaaaa} Issued 9 June 2031.", ...REVS.slice(1), "{ffffff} Checked 4 May 2031."]];
    expect(staleHeaders(folder(was, [HEAD]), folder(now, [HEAD]), wrote(1))).toEqual([]);
    expect(staleHeaders(folder(REVS, [HEAD]), folder([...REVS, "| C | New pump |"], [HEAD.replace("Revision B", "Revision C")]), wrote(6))).toEqual([]);
  });
});

it("an equation that still shows a figure the save replaced in the text is named, and not where the text still has it", () => {
  const equation = "{bbbbbb} ⟦equation Q=240/12⟧";
  const was = ["{aaaaaa} The flow is 240 litres.", equation];
  const said = staleEquations(folder(was), folder(["{aaaaaa} The flow is 260 litres.", equation]));
  expect(said.join()).toContain("body.md line 2 shows 240");
  const twice = ["{cccccc} It was 240 before."];
  expect(staleEquations(folder([...was, ...twice]), folder(["{aaaaaa} The flow is 260 litres.", equation, ...twice]))).toEqual([]);
});

describe("a contents list typed by hand", () => {
  const WAS = ["{aaaaaa} 1 Scope⇥1", "{bbbbbb} 2 Pumps⇥2", "{cccccc} 3 Valves⇥3", "{dddddd} # 1 Scope", "{eeeeee} Text.", "{ffffff} # 2 Pumps", "{gggggg} # 3 Valves"];
  const after = (body: Lines): string => contentsByHand(folder(WAS), folder(body)).join();
  it("is named with what to write for a heading that changed, came or went", () => {
    expect(after([...WAS.slice(0, 5), "{ffffff} # 2 Motors", ...WAS.slice(6)])).toMatch(/body\.md .*write line 2 as "2 Motors"/u);
    expect(after([...WAS.slice(0, 6), "{hhhhhh} # 3 Pipes", "{gggggg} # 4 Valves"])).toMatch(/add "3 Pipes" after line 2; write line 3 as "4 Valves"/u);
    expect(after(WAS.slice(0, 6))).toMatch(/take out line 3/u);
  });
  it("is not named where the save wrote its lines too, or changed no heading; lines that merely stand twice are none", () => {
    expect(after(["{aaaaaa} 1 Scope⇥1", "{bbbbbb} 2 Motors⇥2", ...WAS.slice(2, 5), "{ffffff} # 2 Motors", WAS[6] ?? ""])).toBe("");
    expect(after(WAS.with(4, "{eeeeee} Other text."))).toBe("");
    const form = ["{aaaaaa} Name", "{bbbbbb} Date", "{cccccc} Place", "{dddddd} Name", "{eeeeee} Date", "{ffffff} Place"];
    expect(contentsByHand(folder(form), folder(form.with(5, "{ffffff} Town")))).toEqual([]);
  });
});
