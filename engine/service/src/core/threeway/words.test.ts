import { describe, expect, it } from "vitest";
import { joinedText } from "./index.ts";

const both = (base: string, theirs: string, now: string) => joinedText(base, theirs, now, "now");
const oneOfTheTwo = (base: string, theirs: string, now: string): void => {
  const [mine, others] = [joinedText(base, theirs, now, "now"), joinedText(base, theirs, now, "theirs")];
  expect([mine.text, others.text]).toEqual([now, theirs]);
  expect([mine.clashes.length, others.clashes.length]).toEqual([1, 1]);
};

describe("a line that two people changed", () => {
  it("never holds a sum, a day or a number that neither of them wrote", () => {
    oneOfTheTwo("The fee is £612.40 in all.", "The fee is £634.40 in all.", "The fee is £612.90 in all.");
    oneOfTheTwo("Handed over on 3 March.", "Handed over on 3 April.", "Handed over on 5 March.");
    oneOfTheTwo("Open from 1 March to 3 April.", "Open from 2 March to 3 April.", "Open from 1 March to 4 April.");
    oneOfTheTwo("Call 0171 555 0142.", "Call 0171 555 0199.", "Call 0181 555 0142.");
    oneOfTheTwo("Due 2027-03-01, at 14:30.", "Due 2027-04-01, at 14:30.", "Due 2027-03-01, at 14:45.");
    oneOfTheTwo("Policy HM-2207-A holds.", "Policy HM-2307-A holds.", "Policy HM-2207-B holds.");
    oneOfTheTwo("It is 1\u00a0250 euros.", "It is 1\u00a0350 euros.", "It is 2\u00a0250 euros.");
    oneOfTheTwo("They shall not unreasonably refuse.", "They shall not refuse.", "They shall unreasonably refuse.");
  });

  it("has the changes of both where three words that nobody changed stand between, whatever figures are among them", () => {
    expect(both("The loft is swept weekly.", "The loft is swept daily.", "The old loft is swept weekly.")).toEqual({ text: "The old loft is swept daily.", clashes: [] });
    oneOfTheTwo("The loft is swept weekly.", "The loft is swept daily.", "The loft was swept weekly.");
    oneOfTheTwo("Yours faithfully", "Yours sincerely", "Yours faithfully, Joe");
    expect(both("The loft of berth 9 is swept weekly.", "The loft of berth 9 is swept daily.", "The barn of berth 9 is swept weekly.")).toEqual({ text: "The barn of berth 9 is swept daily.", clashes: [] });
    expect(both("You pay within 30 days of a notice.", "You pay within 30 days of a notice at the office.", "You pay within 14 days of a notice.")).toEqual({ text: "You pay within 14 days of a notice at the office.", clashes: [] });
    expect(both("今日は東の空の天気がいい。", "今日は東の空の天気がとてもいい。", "明日は東の空の天気がいい。").text).toBe("明日は東の空の天気がとてもいい。");
  });

  it("has them with two words between, a comma or the end of a sentence too, where neither changed a figure", () => {
    expect(both("Yours faithfully, with thanks", "Yours sincerely, with thanks", "Yours faithfully, with thanks and regards")).toEqual({ text: "Yours sincerely, with thanks and regards", clashes: [] });
    expect(both("We meet on Monday at nine.", "We meet on Tuesday at nine.", "We meet on Monday at nine in the hall.")).toEqual({ text: "We meet on Tuesday at nine in the hall.", clashes: [] });
    expect(both("Please pay by Friday. Thank you.", "Please pay by Monday. Thank you.", "Please pay by Friday. Thank you, Joe.")).toEqual({ text: "Please pay by Monday. Thank you, Joe.", clashes: [] });
    oneOfTheTwo("It is open from 9 a.m.", "It is open from 10 a.m.", "It is open from 9 p.m.");
    oneOfTheTwo("Less 10% as agreed £200.", "Less 15% as agreed £200.", "Less 10% as agreed £300.");
  });

  it("has both of two changed values only with eight words between, or the end of a sentence or of a line", () => {
    const pair = (line: string, a: string, A: string, b: string, B: string): readonly [string, string, string, string] => {
      const [i, k] = [line.indexOf(a), line.lastIndexOf(b)];
      const [first, second] = [line.slice(0, i) + A + line.slice(i + a.length), line.slice(0, k) + B + line.slice(k + b.length)];
      return [line, first, second, second.slice(0, i) + A + second.slice(i + a.length)];
    };
    for (const [line, first, second] of [
      pair("The fee is £500 for the hire of a boat and 3 keys.", "£500", "£560", "3", "4"),
      pair("The fee is £500 for each hire of three boats.", "£500", "£560", "three", "four"),
      pair("The keys are for flat No. 5 on the 3rd floor.", "5", "6", "3rd", "4th"),
      pair("Wir treffen uns am 3. Mai des Jahres 2027 im Saal.", "3.", "4.", "2027", "2028"),
      // One value, however long it is written.
      pair("We meet on the 9th day of the month of May in the year 2027 at noon.", "9th", "10th", "2027", "2028"),
      pair("The sum is one million two hundred and thirty-four thousand five hundred and sixty-seven pounds.", "one", "two", "sixty-seven", "sixty-eight"),
      pair("The sum is one million two hundred and thirty-four thousand five hundred and seven pounds.", "one", "two", "and seven", "and eighty seven"),
    ])
      oneOfTheTwo(line, first, second);
    for (const [line, first, second, all] of [
      pair("The fee is £500 for the hire of a boat and of 3 keys.", "£500", "£560", "3", "4"),
      pair("The fee is £500 for one hire. Bring 3 keys along.", "£500", "£560", "3", "4"),
      pair("3 chairs of old oak\n4 tables of old pine", "3", "5", "4", "6"),
      pair("30日以内に支払うこと。会議は5時から始まる。", "30", "14", "5", "6"),
      pair("The rent is £500 a month from 1 March 2027 to 28 February 2028 at most.", "£500", "£560", "2028", "2029"),
    ])
      expect(both(line, first, second)).toEqual({ text: all, clashes: [] });
    const [clause, typed] = ["The notice is 30 days long.", "It costs 5 pounds."];
    expect(both(clause, `${typed} ${clause}`, clause.replace("30", "14"))).toEqual({ text: `${typed} ${clause.replace("30", "14")}`, clashes: [] });
  });

  it("never holds a day or a sum in words that neither wrote, in the language of the line", () => {
    for (const [line, a, A, b, B] of [
      ["We meet on Monday the ninth of May in the hall.", "Monday", "Tuesday", "May", "June"],
      ["The fee is one thousand two hundred and fifty pounds a year.", "one", "two", "fifty", "sixty"],
      ["It ends on the 14th day of the month of December.", "14th", "15th", "December", "January"],
      ["You give notice of one month before the end of a year.", "one", "two", "a year", "a week"],
      ["Die Miete ist zweihundertfünfzig Euro und die Kaution ist eintausend Euro.", "zweihundertfünfzig", "dreihundert", "eintausend", "zweitausend"],
      ["Le bail court du premier mars et il finit le trois avril.", "premier", "deux", "avril", "mai"],
      ["A chave é entregue na segunda-feira, oito de junho, no escritório.", "segunda-feira", "terça-feira", "oito", "nove"],
      ["It is due on Montag, den neunten Mai at the office.", "Montag", "Dienstag", "Mai", "Juni"],
      ["Spotkanie jest w poniedziałek czyli dziewiątego dnia miesiąca maja na sali.", "poniedziałek", "wtorek", "maja", "czerwca"],
    ] as const)
      oneOfTheTwo(line, line.replace(a, A), line.replace(b, B));
    // Words that are values in another language, or in another sentence, are in nobody's way.
    for (const [line, a, A, b, B] of [
      ["The rent is due at the office and the tenant may not be late with it.", "due", "paid", "late", "slow"],
      ["Please pay by Friday. The hall is open on Monday.", "Friday", "Thursday", "Monday", "Tuesday"],
      ["The rent is £500 a month and is due in full on the first.", "£500", "£560", "first", "second"],
      ["The tenant paints the kitchen door and cleans the long garden path.", "kitchen", "cellar", "garden", "gravel"],
    ] as const)
      expect(both(line, line.replace(a, A), line.replace(b, B))).toEqual({ text: line.replace(a, A).replace(b, B), clashes: [] });
  });

  it("has one side's words over the whole stretch from the first changed word to the last", () => {
    const [base, theirs, now] = ["The loft swept weekly by the crew of the boat.", "The barn swept daily by the crew of the quay.", "The shed swept weekly by the crew of the boat."];
    expect(both(base, theirs, now)).toEqual({
      text: "The shed swept weekly by the crew of the quay.",
      clashes: [{ base: "loft swept weekly", theirs: "barn swept daily", now: "shed swept weekly", stands: "now" }],
    });
  });

  it("has once what both did alike", () => {
    expect(both("Pay on 3 March to the clerk of the club.", "Pay on 4 March to the clerk of the club.", "Pay on 4 March to the clerk of the town.")).toEqual({ text: "Pay on 4 March to the clerk of the town.", clashes: [] });
  });

  it("keeps words that somebody wrote into what the other took out, whoever is preferred, as a clash", () => {
    const [base, gone, wrote] = ["One two three four five.", "One five.", "One two three new four five."];
    expect(joinedText(base, gone, wrote, "theirs")).toMatchObject({ text: wrote, clashes: [{ stands: "now" }] });
    expect(joinedText(base, wrote, gone, "now")).toMatchObject({ text: wrote, clashes: [{ stands: "theirs" }] });
  });
});
