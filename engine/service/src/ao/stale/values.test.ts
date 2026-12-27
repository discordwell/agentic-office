// The dates, figures and names a text gives in whatever form, and a new value written in the form of the old one.
import { describe, expect, it } from "vitest";
import { changesOf } from "./changed.ts";
import { dateLike, datesIn, sameDate, type DateIn } from "./dates.ts";
import { figureLike, figuresIn, sameFigure } from "./figures.ts";
import { holdsName, namesIn } from "./names.ts";
import type { Place } from "./places.ts";

const day = (text: string): DateIn => {
  const [d] = datesIn(text);
  if (d === undefined) throw new Error(`no date in ${text}`);
  return d;
};
const figures = (text: string): string[] => figuresIn(text).map((f) => `${f.n} ${f.unit ?? "-"}`);

describe("a date", () => {
  it.each([
    ["on 14 May 2027", "28 May 2027"],
    ["the 14th of May", "28th of May"],
    ["May 14th, 2027", "May 28th, 2027"],
    ["bis 14. Mai 2027", "28. Mai 2027"],
    ["14.05.2027", "28.05.2027"],
    ["14/05/2027", "28/05/2027"],
    ["05/14/2027", "05/28/2027"],
    ["14/5/27", "28/5/27"],
    ["2027-05-14", "2027-05-28"],
    ["le 14 mai 2027", "28 mai 2027"],
    ["14 de mayo de 2027", "28 de mayo de 2027"],
  ])("is read in %s and written like it", (text, like) => {
    const [was, now] = [day("14 May 2027"), day("28 May 2027")];
    expect(sameDate(day(text), was)).toBe(true);
    expect(dateLike(now, day(text), was)).toBe(like);
  });

  it("takes another month's name in the language and length of the old one", () => {
    const [was, now] = [day("14 May 2027"), day("2 March 2028")];
    expect(dateLike(day("2. März 2028"), day("14. MAI 2027"), day("14. Mai 2027"))).toBe("2. MÄRZ 2028");
    expect(dateLike(day("2 mars 2028"), day("14 mai"), day("14 mai 2028"))).toBe("2 mars");
    expect(dateLike(now, day("05/14/2027"), was)).toBe("03/02/2028");
    // The year is not written there, and it is another one now.
    expect(dateLike(now, day("the 14th of May"), was)).toBeNull();
  });

  it("is none in a version, an amount, a time or a word", () => {
    expect(datesIn("version 3.1.12, 1.250 kg, 14:05, we may 14 of them, room 14/200, 7 out of 12, 3 set lunches")).toEqual([]);
    expect(sameDate(day("14 May 2027"), day("14 May 2028"))).toBe(false);
  });
});

describe("a figure", () => {
  it("is one amount in its forms, and its unit is part of it", () => {
    expect(figures("£1,250.00, 1.250 €, 14 375,20 € and 6.1%")).toEqual(["1250 GBP", "1250 EUR", "14375.2 EUR", "6.1 %"]);
    const [pounds, euros, bare] = ["£1,250.00", "1.250 €", "1250"].map((t) => figuresIn(t)[0]);
    if (pounds === undefined || euros === undefined || bare === undefined) throw new Error("no figure");
    expect(sameFigure(pounds, euros)).toBe(false);
    expect(sameFigure(pounds, bare)).toBe(true);
  });

  it("of so many is one with them, a small one too", () => {
    const [a, b, c, d] = ["7 of 12 kilns", "only 7 out of 12", "7 of 15 kilns", "7 pots"].map((t) => figuresIn(t)[0]);
    if (a === undefined || b === undefined || c === undefined || d === undefined) throw new Error("no figure");
    expect([sameFigure(a, b), sameFigure(a, c), sameFigure(a, d)]).toEqual([true, false, false]);
  });

  it("in thousands or millions is one amount in the forms of that, and no other", () => {
    expect(figures("£1.5m of £2 million, $40k, 1,5 Mio. € and £1.234m")).toEqual(["1.5 GBP m", "2 GBP m", "40 USD k", "1.5 EUR m", "1.234 GBP m"]);
    expect(figures("5 m of rope, £40 kits and 12 mm")).toEqual(["5 -", "40 GBP", "12 -"]);
    const [short, whole, long] = ["£1.5m", "£1.5", "£1.50 million"].map((t) => figuresIn(t)[0]);
    if (short === undefined || whole === undefined || long === undefined) throw new Error("no figure");
    expect([sameFigure(short, long), sameFigure(short, whole)]).toEqual([true, false]);
  });

  it("is no date, year, time, phone number, address or reference", () => {
    expect(figures("On 14 May 2027 at 14.30 or 3 pm, in 2026, call 01632 960 417, write to a12@quay.example, quote Q-2041")).toEqual([]);
  });

  it("is written in the form of the old one", () => {
    const like = (to: string, form: string): string => {
      const [a, b] = [figuresIn(to)[0], figuresIn(form)[0]];
      if (a === undefined || b === undefined) throw new Error("no figure");
      return figureLike(a, b);
    };
    expect(like("15.374,80 €", "14 375,20 €")).toBe("15 374,80 €");
    expect(like("£1,310", "1250")).toBe("1310");
    expect(like("1310.5", "£1,250.00")).toBe("£1,310.50");
  });
});

describe("a name", () => {
  it("is one that another took the place of, but not where a sentence written anew begins there", () => {
    const place = (text: string): Place => ({ id: "title 4", at: "slide 4", kind: "head", text });
    const changed = (was: string, now: string): string[] => changesOf([place(was)], [place(now)]).map((c) => `${c.was.text} to ${c.now.text}`);
    expect(changed("Quillan Yard depot today", "Averill Yard depot today")).toEqual(["Quillan to Averill"]);
    expect(changed("Quillan Yard depot today", "Averill depot today")).toEqual(["Quillan Yard to Averill"]);
    expect(changed("Quillan Yard depot today", "Why we started this work")).toEqual([]);
    expect(changed("Summary of what we found", "Quillan Yard depot today")).toEqual([]);
  });

  it("is read with its particles and marks, and found in capitals", () => {
    expect(namesIn("Ask Ulvar Brisk at Fenn & Wickett about it.").map((n) => n.text)).toEqual(
      expect.arrayContaining([expect.stringContaining("Ulvar Brisk"), "Fenn & Wickett"]),
    );
    expect(holdsName("FENN AND WICKETT LTD", "Fenn & Wickett", "Wickett Marine")).toMatchObject({ at: 0 });
    // The new name holds the old one's word, an address its letters.
    expect(holdsName("Wickett Marine", "Wickett", "Wickett Marine")).toBeNull();
    expect(holdsName("mail@brisk.example", "Brisk", "Fenn")).toBeNull();
  });
});
