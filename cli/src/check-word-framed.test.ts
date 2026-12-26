// ao check on a line in the middle of a block that has its own place on the page: without the frame that the block's
// other lines share it parts the block, and Word draws the rest of it as another one.
import { afterEach, expect, it } from "vitest";
import { isSure } from "./check/turn-end.ts";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const at = (y: number): string => `<w:framePr w:w="9000" w:hSpace="180" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="1440" w:y="${y}"/>`;
const framed = (t: string, y = 11000): string => `<w:p><w:pPr>${at(y)}</w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`;
const file = (...body: string[]): string => wordFile("Ferry rules.docx", [para("Dogs travel on deck."), ...body, para("The last word of the rules.")].join(""));

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("frame"));
}

const [NOTICE, SEEN, SIGNED] = ["Notice of the keeper", "The ferry was seen in May 2019.", "Signed at the pier"] as const;
const old = (): string => file(framed(NOTICE), framed(SEEN), framed(SIGNED));

it("names a new line, or a rewritten one, that parts the block", async () => {
  const says = (rest: string): string[] => [`- the paragraph "${rest}. Copy the w:framePr of the line above into its w:pPr, after w:pStyle.`];
  const one = "stands between two lines of a block that has its own place on the page, without that block's frame, so the block is in two parts now and this line is in the running text";
  expect(await findings(file(framed(NOTICE), framed(SEEN), para("It was seen again in June."), framed(SIGNED)), old())).toEqual(says(`It was seen again in June.": ${one}`));
  expect(await findings(file(framed(NOTICE), para("The ferry was seen in May 2020."), framed(SIGNED)), old())).toEqual(says(`The ferry was seen in May 2020.": ${one}`));
  expect(await findings(file(framed(NOTICE), framed(SEEN), para("It was seen again in June."), para("It was well."), framed(SIGNED)), old())).toEqual([
    '- the paragraph "It was seen again in June." and 1 more beside it: stand between two lines of a block that has its own place on the page, without that block\'s frame, so the block is in two parts now and these lines are in the running text. Copy the w:framePr of the line above into each one\'s w:pPr, after w:pStyle.',
  ]);
});

it("says nothing where the block is whole, the line stands beside it, or the file was so before", async () => {
  const whole = file(framed(NOTICE), framed(SEEN), framed("It was seen again in June."), framed(SIGNED));
  expect(await findings(whole, old())).toEqual([]);
  expect(await findings(file(para("Cats travel below."), framed(NOTICE), framed(SEEN), framed(SIGNED), para("Bicycles travel free.")), old())).toEqual([]);
  const parted = file(framed(NOTICE), para("It was seen again in June."), framed(SIGNED));
  expect(await findings(parted, parted)).toEqual([]);
  expect(await findings(parted)).toEqual([]);
  // Two blocks, each at a place of its own.
  const two = file(framed(NOTICE), framed(SIGNED, 3000));
  expect(await findings(file(framed(NOTICE), para("It was seen again in June."), framed(SIGNED, 3000)), two)).toEqual([]);
});

it("holds every model's turn", () => {
  expect(isSure({ key: "parted frame a|b", rank: 1 })).toBe(true);
});
