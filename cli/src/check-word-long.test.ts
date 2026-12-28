// ao check on Word files of some hundred pages, a handbook to which as much was added as it held: what it looks for in
// each new paragraph it works out once for the whole text.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/lists.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const GEAR = ["oars", "ropes", "fenders", "hooks", "lamps", "sails", "chocks", "winches", "cleats", "buckets"];
const [HEADING, BULLET] = ['<w:pStyle w:val="Heading1"/>', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'];
const DOES = ["is checked", "is oiled", "is dried", "is counted", "is hung up", "is mended"];
/** The chapters `from` to `to` of a handbook, one for each boat: a heading, a list with the count of it before, and what is done with each. */
const chapters = (from: number, to: number): string =>
  Array.from({ length: to - from }, (_, k) => {
    const n = from + k;
    const gear = GEAR.map((g, j) => `${g} of berth ${n * 10 + j}`);
    return [
      para(`Heron ${n}`, HEADING),
      para(`The boat Heron ${n} is kept in shed ${n % 40} and goes out with these five things:`),
      ...gear.slice(0, 5).map((g) => para(g, BULLET)),
      ...gear.map((g, j) => para(`Each of the ${g} ${DOES[(n + j) % DOES.length] ?? ""} by the keeper of shed ${(n * 7 + j) % 40} before the boat leaves the slip.`)),
    ].join("");
  }).join("");

it("ends soon where as many pages were added to a long text as it had", async () => {
  const [was, now] = [wordFile("Handbook.docx", chapters(0, 150)), wordFile("Handbook.docx", chapters(0, 300))];
  const begun = Date.now();
  await runAo(["check", now, "--against", was], { PATH: "" });
  expect(Date.now() - begun).toBeLessThan(30_000);
});
