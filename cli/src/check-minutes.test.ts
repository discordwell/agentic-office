// ao check on the minutes of a meeting, written over those of the one before: what they say of themselves can be so.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HELD = "Held on Monday 12 May 2031 at 19:00 in the oar loft";
const MAY = {
  held: HELD,
  present: "Present: Ines Ode (chair), Karl Wren, Tove Berg",
  apologies: "Apologies: Marta Lind",
  agreed: "The minutes of 14 April 2031 were agreed.",
  next: "The next meeting is on Monday 9 June 2031 at 19:00.",
  closed: "The meeting closed at 20:40.",
};
const JUNE: typeof MAY = {
  held: "Held on Monday 9 June 2031 at 19:00 in the oar loft",
  present: "Present: Ines Ode (chair), Karl Wren, Marta Lind",
  apologies: "Apologies: Tove Berg",
  agreed: "The minutes of 12 May 2031 were agreed.",
  next: "The next meeting is on Monday 14 July 2031 at 19:00.",
  closed: "The meeting closed at 20:25.",
};
function minutes(m: typeof MAY): string {
  const head = (t: string): string => para(t, "Heading1");
  return wordFile("Minutes.docx", [head("Minutes of the quay committee"), para(m.held), para(m.present), para(m.apologies), head("1. Minutes of the last meeting"), para(m.agreed), head("2. Next meeting"), para(m.next), para(m.closed)].join(""));
}
async function said(changed: Partial<typeof MAY>, was = MAY): Promise<string[]> {
  const { text } = await runAo(["check", minutes({ ...JUNE, ...changed }), "--against", minutes(was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const ASK = "Put it right, or, if it was given so, leave it and name this in your reply.";

it("says nothing of minutes that were brought on in every place", async () => {
  expect(await said({})).toEqual([]);
});

it.each([
  [{ next: MAY.next }, 'the next meeting is on "9 June 2031", and these minutes are of 9 June 2031'],
  [{ next: "The next meeting is on Tuesday 13 May 2031." }, 'the next meeting is on "13 May 2031", and these minutes are of 9 June 2031'],
  [{ next: "Next meeting of the committee: Tue 13 May 2031" }, 'the next meeting is on "13 May 2031", and these minutes are of 9 June 2031'],
  [{ next: "The next meeting will be held at 19:00 on Tuesday, 13 May 2031." }, 'the next meeting is on "13 May 2031", and these minutes are of 9 June 2031'],
  [{ next: "Tuesday 13 May 2031 at 19:00" }, 'the next meeting is on "13 May 2031", and these minutes are of 9 June 2031'],
  [{ agreed: MAY.agreed }, 'the minutes of "14 April 2031" are agreed here, as they were on 12 May 2031 already, and these are of 9 June 2031'],
  [{ agreed: "The minutes of 9 June 2031 were agreed." }, 'the minutes of "9 June 2031" are agreed at the meeting of that very day, 9 June 2031'],
  [{ apologies: MAY.apologies }, '"Marta Lind" is among those present and among the apologies'],
  [{ closed: "The meeting closed at 18:25." }, 'the meeting closes at "18:25", and it was to start at 19:00'],
])("names what the minutes of a meeting cannot say of it: %o", async (changed, seen) => {
  expect(await said(changed)).toEqual([expect.stringContaining(`${seen}. ${ASK}`)]);
});

it.each([
  [{ next: "The next meeting is on Monday 14 July at 19:00." }],
  [{ next: "There is no next meeting before the winter." }],
  [{ next: "The next meeting takes up the offer of 13 May 2031 for the slip." }],
  [{ next: "Tove Berg brings the offer of 13 May 2031 for the slip." }],
  [{ closed: "Karl Wren sends the minutes of 9 June 2031 to all members, as agreed." }],
  [{ agreed: "The minutes of 14 April 2031 and of 12 May 2031 were agreed." }],
  [{ apologies: "Apologies: Tove Berg, Marta Lind (from 20:00)" }],
  [{ held: "Held on Monday 9 June 2031 at 11:00 in the oar loft", closed: "The meeting closed at 1:15." }],
  [{ held: "Held on Monday 9 June 2031 at 21:00 in the oar loft", closed: "The meeting closed at 00:10." }],
])("says nothing where the minutes can be so: %o", async (changed) => {
  expect(await said(changed)).toEqual([]);
});

it("says nothing of what the old minutes said already", async () => {
  expect(await said({ closed: "The meeting closed at 18:25." }, { ...MAY, closed: "The meeting closed at 18:25." })).toEqual([]);
});
