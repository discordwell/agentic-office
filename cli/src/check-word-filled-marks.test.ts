// ao check on places of a Word file that were filled in and still wear the yellow, or the red, of a place to fill in.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const YELLOW = '<w:highlight w:val="yellow"/>';
const RED = '<w:color w:val="FF0000"/>';
const run = (words: string, look = ""): string => `<w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve">${words}</w:t></w:r>`;
/** A letting of a boat, with who takes it, which one, and from when. */
const letting = (who: string, boat: string, day: string, more = ""): string =>
  wordFile("Letting.docx", `<w:p>${run("The boat is let to ")}${who}${run(" for the season, and no one else may take it out.")}</w:p><w:p>${run("The boat is number ")}${boat}${run(", with its oars.")}</w:p><w:p>${run("It is let from ")}${day}${run(" on, until the leaves are down.")}</w:p>${more}`);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("places to fill in"));
}

const old = (): string => letting(run("[Name of the hirer]", YELLOW), run("[number]", YELLOW), run("[day]", RED));

it("names what was filled in and is still marked as a place to fill in", async () => {
  expect(await findings(letting(run("Heron Rowers", YELLOW), run("14", YELLOW), run("1 May", RED)), old())).toEqual([
    '- the text: "Heron Rowers" and "14" are still highlighted yellow, as the places to fill in were. Take the highlight off them (python-docx: run.font.highlight_color = None), unless it is to show what was filled in.',
    '- the text: "1 May" is still in the colour FF0000, as the places to fill in were. Give it the colour of the text round it, unless it is to show what was filled in.',
  ]);
});

it("says nothing where the marks went, what is still open keeps them, or other words had them too", async () => {
  expect(await findings(letting(run("Heron Rowers"), run("14"), run("1 May")), old())).toEqual([]);
  expect(await findings(letting(run("Heron Rowers"), run("number to be agreed", YELLOW), run("[day]", RED)), old())).toEqual([]);
  const rule = `<w:p>${run("No fires on board.", YELLOW)}${run(" Mind the lock gates.", RED)}</w:p>`;
  const with_ = (who: string, boat: string, day: string): string => letting(run(who, YELLOW), run(boat, YELLOW), run(day, RED), rule);
  expect(await findings(with_("Heron Rowers", "14", "1 May"), with_("[Name of the hirer]", "[number]", "[day]"))).toEqual([]);
});

it("names one that is a paragraph of its own, and not new words elsewhere in the colour that one place had", async () => {
  const label = (day: string): string => letting(run("Heron Rowers"), run("14"), run("1 May"), `<w:p>${run("Signed on")}</w:p><w:p>${day}</w:p><w:p>${run("at the boathouse.")}</w:p>`);
  expect(await findings(label(run("4 April", RED)), label(run("[day]", RED)))).toEqual([expect.stringContaining('"4 April" is still in the colour FF0000')]);
  const club = letting(run("Heron Rowers"), run("14"), run("1 May"), `<w:p>${run("HERON ROWING CLUB, BOATHOUSE", RED)}</w:p>`);
  expect(await findings(club, letting(run("Heron Rowers"), run("14"), run("[day]", RED)))).toEqual([]);
});
