// The habits of a country in what a formula reads out of words and writes into them.
import { expect, test } from "vitest";
import { inUnitedStates, regionFor, textIn, writtenIn, type Region } from "./region.ts";

const of = (country: string): Region => {
  const r = regionFor(country);
  if (r == null) throw new Error(country);
  return r;
};

test("a text reads by the country's order, signs and names, and not at all where that is not settled", () => {
  const read = (country: string, ...texts: string[]): (string | null)[] => texts.map((t) => inUnitedStates(t, of(country), 2027));
  expect(read("DE", "03.04.2027", "3.4.", "3. April 2027", "3-Mär-27", "2027-04-03", "13/4/2027 14:30", "4/13/2027", "3 May 2027")).toEqual([
    "4/3/2027", "4/3/2027", "4/3/2027", "3/3/27", "4/3/2027", "4/13/2027 14:30", null, null,
  ]);
  expect(read("DE", "1.234,50", "1.234", "1,5", "1.5", "-12,5 %", "1.234,50 €", "(7,25)", "12.34,5", "1e3")).toEqual([
    "1234.50", "1234", "1.5", "5/1/2027", "-12.5%", "1234.50", "-7.25", null, "1e3",
  ]);
  expect(read("FR", "1 234,5", "1\u202f234,5", "3/4/2027", "3 avril 2027", "3.4.2027")).toEqual(["1234.5", "1234.5", "4/3/2027", "4/3/2027", null]);
  expect(read("GB", "£1,234.50", "3/4/2027", "3 Apr 27", "1.5")).toEqual(["1234.50", "4/3/2027", "4/3/27", "1.5"]);
  expect(read("CH", "1'234.50", "CHF 5.00", "3.4.2027")).toEqual(["1234.50", "5.00", "4/3/2027"]);
});

test("TEXT writes by the country's letters and signs, and a number into a text with its decimal sign", () => {
  const day = 46480.604166666664; // 2027-04-03 14:30, a Saturday
  const de = (n: number, code: string): string | null => textIn(n, code, of("DE"), false);
  expect(["TT.MM.JJJJ", "T.M.JJ hh:mm", "TTTT, T. MMMM JJJJ", "MMM", "dd.mm.yyyy", "TT/MM/JJJJ"].map((c) => de(day, c))).toEqual([
    "03.04.2027", "3.4.27 14:30", "Samstag, 3. April 2027", null, null, null,
  ]);
  expect(["#.##0,00", "0,0", "0", "0%", '0,00 "kg"', "Standard"].map((c) => de(1234.56, c))).toEqual(["1.234,56", "1234,6", "1235", "123456%", "1234,56 kg", null]);
  expect(textIn(day, "jj/mm/aaaa", of("FR"), false)).toBe("03/04/2027");
  expect(textIn(day, "dd-mm-jjjj uu:mm", of("NL"), false)).toBe("03-04-2027 14:30");
  expect([writtenIn(1234.5, of("DE")), writtenIn(0.1 + 0.2, of("FR")), writtenIn(1e-9, of("DE"))]).toEqual(["1234,5", "0,3", null]);
});

test("a country is named by its two letters or by one of its languages", () => {
  expect(regionFor("US")).toBeNull();
  expect(regionFor("fr-CH")?.months.get("avril")).toBe(4);
  expect(regionFor("CH")?.months.get("mai")).toBe(5);
  expect(["ZZ", "Germany", "", "D"].map(regionFor)).toEqual([undefined, undefined, undefined, undefined]);
});
