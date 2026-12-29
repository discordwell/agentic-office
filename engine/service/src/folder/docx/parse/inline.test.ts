// Two readings of a line of the folder: its words alone, as edits and comments name them, and a ↳ line as what it says.
import { expect, it } from "vitest";
import { readAttach } from "./attach.ts";
import { matchText, NBSP } from "@agentic-office/contracts/marks";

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

it("words are matched as they read: without marks, link targets and backslashes, a note's mark as its sign", () => {
  for (const [what, now, want] of MATCH_TEXT) expect([what, matchText(now)]).toEqual([what, want]);
});

it("a ↳ line is read as what it says: a change that waits, a comment and its state, an answer, a new one, whatever signs a name has", () => {
  const pending = 'pending deletion by Talia Ferro, 2026-11-02: "1 March"';
  expect(readAttach(pending)).toEqual({ k: "pending", verb: "pending", yours: false, kind: "deletion", author: "Talia Ferro", date: "2026-11-02", text: "1 March" });
  expect(readAttach(pending.replace("pending", "accept"))).toMatchObject({ verb: "accept" });
  const comment = 'comment #3 by Legal on "within 30 days": Check against ordinance 14-220';
  expect(readAttach(comment)).toEqual({ k: "comment", state: "comment", id: "3", author: "Legal", quote: "within 30 days", text: "Check against ordinance 14-220" });
  expect(readAttach(comment.replace("comment", "resolved"))).toMatchObject({ state: "resolved" });
  expect(readAttach("reply #3: Checked; it holds.")).toEqual({ k: "reply", to: "3", author: null, text: "Checked; it holds." });
  expect(readAttach('comment on "45 days": Is this the ordinance\'s number?')).toEqual({ k: "new_comment", quote: "45 days", text: "Is this the ordinance's number?" });
  const odd = 'comment #2 by Wicket: Ysolde Quillet on "30 days": Iselt Varrow (Brine (Hulks)) suggested: replace "30 days" with "45 days"';
  expect(readAttach(odd)).toMatchObject({ k: "comment", state: "comment", id: "2" });
  expect(readAttach(odd.replace("comment #", "pending #"))).toMatchObject({ k: "take", verb: "pending", id: "2" });
});
