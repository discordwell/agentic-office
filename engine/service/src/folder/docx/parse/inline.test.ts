// The inline parser and its match-text form for a claim's `now`. Every expected value follows the notation's rules:
// marks, link targets and escapes dropped, ⍽ a no-break space, [^n] ⟦fn n⟧.
import { describe, expect, it } from "vitest";
import { readAttach } from "./attach.ts";
import { matchText, NBSP, parseInline } from "@agentic-office/contracts/marks";

const MATCH_TEXT: readonly (readonly [string, string, string])[] = [
  ["bold", "**$7.40**", "$7.40"],
  ["italic beside plain words", "*within* 45 days", "within 45 days"],
  ["a link", "[appeals page](https://tolvey.example/appeals)", "appeals page"],
  ["marks inside a link", "see [the **page**](#appeals)", "see the page"],
  ["an escaped asterisk", "rates \\* 1.1", "rates * 1.1"],
  ["an unpaired asterisk", "rates * 1.1", "rates * 1.1"],
  ["⍽", "8⍽a.m. to 5⍽p.m.", `8${NBSP}a.m. to 5${NBSP}p.m.`],
  ["⇥", "Name⇥Fee", "Name⇥Fee"],
  ["↵", "first↵second", "first↵second"],
  ["a footnote", "to $7.25.[^1]", "to $7.25.⟦fn 1⟧"],
  ["an endnote", "see[^e2]", "see⟦en 2⟧"],
  ["the three tags", "<u>under</u>, x<sup>2</sup> and H<sub>2</sub>O", "under, x2 and H2O"],
  ["strike", "~~1 March~~ 1 April", "1 March 1 April"],
  ["escaped brackets", "\\[not a link](x)", "[not a link](x)"],
  ["an escaped ⍽", "\\⍽ is the sign", "⍽ is the sign"],
  ["an escaped backslash", "a \\\\ b", "a \\ b"],
  ["bold and italic", "***both*** words", "both words"],
  ["an atom", 'See ⟦field REF: "section 1"⟧ and', 'See ⟦field REF: "section 1"⟧ and'],
  ["lone tildes", "x ~ y ~~~ z", "x ~ y ~~~ z"],
  ["escapes at a line's start", "\\#1 and \\- item and \\{x}", "#1 and - item and {x}"],
];

describe("match text", () => {
  it.each(MATCH_TEXT)("match text: %s", (_, now, want) => {
    expect(matchText(now)).toBe(want);
  });
});

describe("the inline parser", () => {
  it("inline: a bold word in a sentence takes bold alone", () => {
    expect(parseInline("rises to **$7.25**.").tokens).toEqual([
      { t: "text", text: "rises to ", marks: [] },
      { t: "text", text: "$7.25", marks: ["b"] },
      { t: "text", text: ".", marks: [] },
    ]);
  });

  it("inline: nested marks, and a mark that runs through a link, reach the link's words", () => {
    expect(parseInline("*a **b** [c](u)*").tokens).toEqual([
      { t: "text", text: "a ", marks: ["i"] },
      { t: "text", text: "b", marks: ["b", "i"] },
      { t: "text", text: " ", marks: ["i"] },
      { t: "link", target: "u", children: [{ t: "text", text: "c", marks: ["i"] }] },
    ]);
  });

  it("inline: an asterisk with whitespace on both sides stays text, as CommonMark leaves it", () => {
    expect(parseInline("rates * 1.1 and 2 * 3").tokens).toEqual([
      { t: "text", text: "rates * 1.1 and 2 * 3", marks: [] },
    ]);
  });

  it("inline: a run beside punctuation still pairs, so **(b)** marks the parenthesis", () => {
    expect(parseInline("a**(b)**c").tokens).toEqual([
      { t: "text", text: "a", marks: [] },
      { t: "text", text: "(b)", marks: ["b"] },
      { t: "text", text: "c", marks: [] },
    ]);
  });

  it("inline: a target with spaces is read between angle brackets", () => {
    expect(parseInline("[x](<a b(c>)").tokens).toEqual([
      { t: "link", target: "a b(c", children: [{ t: "text", text: "x", marks: [] }] },
    ]);
  });

  it("inline: an unclosed tag, atom or link target is named, an unpaired * is not", () => {
    expect(parseInline("<u>under").unclosed).toBe("<u>");
    expect(parseInline("over</sup>").unclosed).toBe("</sup>");
    expect(parseInline("see ⟦field REF").unclosed).toBe("⟦");
    expect(parseInline("[page](https://x").unclosed).toBe("](");
    expect(parseInline("note[^1 here").unclosed).toBe("[^");
    expect(parseInline("*one* and *two").unclosed).toBeNull();
  });
});

describe("↳ lines read as what they say", () => {
  it("attach: a pending line, as written and turned to accept", () => {
    const line = 'pending deletion by Talia Ferro, 2026-11-02: "1 March"';
    expect(readAttach(line)).toEqual({
      k: "pending",
      verb: "pending",
      yours: false,
      kind: "deletion",
      author: "Talia Ferro",
      date: "2026-11-02",
      text: "1 March",
    });
    expect(readAttach(line.replace("pending", "accept"))).toMatchObject({ verb: "accept" });
  });

  it("attach: a comment, resolved, a new reply and a new comment", () => {
    const comment = 'comment #3 by Legal on "within 30 days": Check against ordinance 14-220';
    expect(readAttach(comment)).toEqual({
      k: "comment",
      state: "comment",
      id: "3",
      author: "Legal",
      quote: "within 30 days",
      text: "Check against ordinance 14-220",
    });
    expect(readAttach(comment.replace("comment", "resolved"))).toMatchObject({ state: "resolved" });
    expect(readAttach("reply #3: Checked; it holds.")).toEqual({
      k: "reply",
      to: "3",
      author: null,
      text: "Checked; it holds.",
    });
    expect(readAttach('comment on "45 days": Is this the ordinance\'s number?')).toEqual({
      k: "new_comment",
      quote: "45 days",
      text: "Is this the ordinance's number?",
    });
  });

  it("attach: a set-aside change's comment, its author's name with a colon and its reviewer's with brackets, as written and turned", () => {
    const [author, reviewer] = ["Wicket: Ysolde Quillet", "Iselt Varrow (Brine (Hulks))"];
    const text = `${reviewer} suggested: replace "30 days" with "45 days"`;
    const comment = `comment #2 by ${author} on "30 days" (turn "comment" into "pending" to make it ${reviewer}'s change): ${text}`;
    expect(readAttach(comment)).toEqual({ k: "comment", state: "comment", id: "2", author, quote: "30 days", text });
    expect(readAttach(comment.replace("comment #", "pending #"))).toEqual({
      k: "take",
      verb: "pending",
      id: "2",
      author,
      text,
    });
  });
});
