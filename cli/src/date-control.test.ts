// A date picker is filled as Word fills one. The save writes the date the control stores, w:fullDate, and the text in
// the control's own format, with its placeholder look gone; README says the format; a date written another way is
// refused with the text the control would show.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const PLACEHOLDER = "Click or tap to enter a date.";
const picker = (tag: string, format: string, id: number): string =>
  `<w:sdt><w:sdtPr><w:alias w:val="${tag}"/><w:tag w:val="${tag}"/><w:id w:val="${id}"/><w:showingPlcHdr/><w:date><w:dateFormat w:val="${format}"/><w:lid w:val="en-GB"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date></w:sdtPr><w:sdtContent><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t>${PLACEHOLDER}</w:t></w:r></w:sdtContent></w:sdt>`;
const textControl = `<w:sdt><w:sdtPr><w:tag w:val="venue"/><w:id w:val="42"/><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t>Click or tap here to enter text.</w:t></w:r></w:sdtContent></w:sdt>`;
const words = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

/** A booking form: a date picker in dd/MM/yyyy and a text field on one line, and one in d MMMM yyyy on another. */
const form = (): string =>
  wordFile(
    "Booking.docx",
    [
      `<w:p>${words("Arrival ")}${picker("arrival", "dd/MM/yyyy", 41)}${words(" at ")}${textControl}</w:p>`,
      `<w:p>${words("Signed ")}${picker("signed", "d MMMM yyyy", 43)}</w:p>`,
    ].join(""),
  );

const shown = (text: string): string => `⟦control "${text}"⟧`;
/** Each date placeholder in turn written as the next of `dates`, and the text field as `venue`. */
const filled =
  (dates: readonly string[], venue = "Hall B") =>
  (lines: string[]): string[] => {
    let k = 0;
    return lines.map((l) => {
      let now = l.replace(shown("Click or tap here to enter text."), shown(venue));
      while (now.includes(shown(PLACEHOLDER)) && k < dates.length)
        now = now.replace(shown(PLACEHOLDER), shown(dates[k++] ?? ""));
      return now;
    });
  };

/** Each date control's sdt, in order. */
const pickers = (file: string): string[] =>
  mainXml(file).match(/<w:sdt>(?:(?!<\/w:sdt>).)*?<w:date[ >](?:(?!<\/w:sdt>).)*<\/w:sdt>/gsu) ??
  [];

describe("a date picker", () => {
  it("is filled with its date and its text in its format, its placeholder look gone, as Word fills one", async () => {
    const file = form();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const readme = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
    editBody(file, filled(["25/03/2027", "2 April 2027"]));
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toMatch(/Not written|Not saved/u);
    expect(saved.exit).toBe(0);
    const [arrival = "", signed = ""] = pickers(file);
    expect(arrival).toContain('w:fullDate="2027-03-25T00:00:00Z"');
    expect(signed).toContain('w:fullDate="2027-04-02T00:00:00Z"');
    for (const p of [arrival, signed]) {
      expect(p).not.toContain("showingPlcHdr");
      expect(p).not.toContain("PlaceholderText");
      expect(p).not.toContain(PLACEHOLDER);
    }
    const again = (await reopenedLines(file)).join("\n");
    expect(again).toContain(`Arrival ${shown("25/03/2027")} at ${shown("Hall B")}`);
    expect(again).toContain(`Signed ${shown("2 April 2027")}`);
    expect(readme).toContain(
      'A date field takes its date written as the field shows it: dd/MM/yyyy for "arrival"; d MMMM yyyy for "signed".',
    );
  });

  it("is written tracked when changes are tracked", async () => {
    const file = form();
    await runAo(["open", file, "--track"], {});
    editBody(file, filled(["25/03/2027"]));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const [arrival = ""] = pickers(file);
    expect(arrival).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*25\/03\/2027/su);
    expect(arrival).toMatch(/<w:del [^>]*>(?:(?!<\/w:del>).)*Click or tap to enter a date\./su);
    expect(arrival).toContain('w:fullDate="2027-03-25T00:00:00Z"');
  });

  it("refuses a date in another form with the text the field shows, and words that are no date with its format, each on its own line", async () => {
    const file = form();
    await runAo(["open", file], {});
    editBody(file, filled(["25 March 2027", "next spring"]));
    const saved = await runAo(["save", file], {});
    const [, first = "", second = ""] = saved.text.split(/^- body\.md line \d+: /mu);
    expect(first).toContain('"25/03/2027"');
    expect(first).not.toContain("next spring");
    expect(second).toContain("next spring");
    expect(second).toContain("d MMMM yyyy");
    expect(pickers(file).filter((p) => p.includes("fullDate"))).toEqual([]);
  });

  it("writes a date it reads while another line's words are refused", async () => {
    const file = form();
    await runAo(["open", file], {});
    editBody(file, filled(["25/03/2027", "next spring"]));
    expect((await runAo(["save", file], {})).exit).toBe(1);
    const [arrival = "", signed = ""] = pickers(file);
    expect(arrival).toContain('w:fullDate="2027-03-25T00:00:00Z"');
    expect(signed).toContain(PLACEHOLDER);
  });
});
