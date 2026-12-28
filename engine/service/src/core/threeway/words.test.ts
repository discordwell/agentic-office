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

  it("has the changes of both where three words that nobody changed stand between, and no digit", () => {
    expect(both("The loft is swept weekly.", "The loft is swept daily.", "The old loft is swept weekly.")).toEqual({ text: "The old loft is swept daily.", clashes: [] });
    oneOfTheTwo("The loft is swept weekly.", "The loft is swept daily.", "The loft was swept weekly.");
    oneOfTheTwo("The loft of berth 9 is swept weekly.", "The loft of berth 9 is swept daily.", "The barn of berth 9 is swept weekly.");
    expect(both("今日は東の空の天気がいい。", "今日は東の空の天気がとてもいい。", "明日は東の空の天気がいい。").text).toBe("明日は東の空の天気がとてもいい。");
  });

  it("has one side's words over the whole stretch from the first changed word to the last", () => {
    const [base, theirs, now] = ["The loft is swept weekly by the crew of the boat.", "The barn is swept daily by the crew of the quay.", "The shed is swept weekly by the crew of the boat."];
    expect(both(base, theirs, now)).toEqual({
      text: "The shed is swept weekly by the crew of the quay.",
      clashes: [{ base: "loft is swept weekly", theirs: "barn is swept daily", now: "shed is swept weekly", stands: "now" }],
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
