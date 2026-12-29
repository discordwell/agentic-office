// A day of the week given to a date that falls on another is told with the day it is, in each language a text's words are
// told by; a day that is right, a date without its year and the days of an opening time are not.
import { expect, test } from "vitest";
import { wrongDayLine, wrongDays } from "./index.ts";

test("a day that is not its date's is read however the date is written, in the words' own language", () => {
  const right = (text: string): string[] => wrongDays(`Now ${text}, by the gate.`).map((d) => d.right);
  const is = (date: string, own = ""): string[] => [`${date} is a Wednesday${own === "" ? "" : ` (${own})`}`];
  expect(["Fri 5 May 2027", "Friday the 5th of May 2027", "5 May 2027 (Friday)", "**Friday** 5 May 2027", "Open Monday to Friday 5 May 2027"].map(right)).toEqual([is("5 May 2027"), is("5th of May 2027"), is("5 May 2027"), is("5 May 2027"), is("5 May 2027")]);
  expect(["fredag den 5. maj 2027", "vendredi 5 mai 2027", "Freitag, den 5. Mai 2027", "viernes 5 de mayo de 2027", "sexta-feira, 5 de maio de 2027", "venerdì 5 maggio 2027", "vrijdag 5 mei 2027", "piątek, 5 maja 2027"].map(right)).toEqual([
    is("5. maj 2027", "onsdag"), is("5 mai 2027", "mercredi"), is("5. Mai 2027", "Mittwoch"), is("5 de mayo de 2027", "miércoles"), is("5 de maio de 2027", "quarta-feira"), is("5 maggio 2027", "mercoledì"), is("5 mei 2027", "woensdag"), is("5 maja 2027", "środa"),
  ]);
});

test("a right day, a date without a year or that there is not, and the days a place is open are no wrong day", () => {
  const texts = ["Wednesday 5 May 2027", "mercredi 5 mai 2027", "Friday 5 May", "Friday 31 April 2027", "We sat 5 May 2027 out", "Room Friday 5, May 2027", "Monday to Friday, from 5 May 2027", "Open Mon–Fri, 5 May 2027 to 30 September 2027", "Geöffnet Montag bis Freitag, 5. Mai 2027 bis 30. September 2027"];
  expect(texts.flatMap((t) => wrongDays(t))).toEqual([]);
});

test("a save's own words are told with their place, and those that the file had before are not", () => {
  const added = [{ at: "Sheet1!A4", text: "Clears Monday, May 25, 2027" }, { at: "Sheet1!A5", text: "Opens Friday 5 May 2027" }];
  expect(wrongDayLine(added, ["The fair opens on **Friday** 5 May 2027."])).toEqual([expect.stringMatching(/"Monday, May 25, 2027" \(Sheet1!A4\), but May 25, 2027 is a Tuesday\.$/u)]);
  expect(wrongDayLine(added.slice(1), ["Friday 5 May 2027"])).toEqual([]);
});
