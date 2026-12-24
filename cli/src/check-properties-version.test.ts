// A document that calls itself by a new version since a change, while its title still gives the old one: ao check names
// it for each kind of file, and says nothing where the text never gave the title's version or no line shows another.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const BODY = para("Everyone who enters the pump room signs the book at the door.");

/** A Word file with this line in its header, this title among its properties, and these lines after its text. */
const file = (head: string, title: string, ...more: string[]): string => wordFile("Pump room.docx", BODY + more.map(para).join(""), para(head), title);

async function said(old: string, now: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("File, Info"));
}

it("names the title of a file whose header gives another version now", async () => {
  expect(await said(file("Pump room policy · Revision P2", "Pump room policy P2"), file("Pump room policy · Revision P3", "Pump room policy P2"))).toEqual([
    '- the file: its title (File, Info) still says "P2", where its text now says "Revision P3". Write P3 there too (python-docx: `doc.core_properties.title = "Pump room policy P3"`, then save).',
  ]);
  // The day beside the version is another with it, and an older one stays in the text's own record of them.
  expect(await said(file("Version 6, 4 May 2031", "Pump room policy v6", "Version 6"), file("Version 7, 9 June 2031", "Pump room policy v6", "Version 6"))).toEqual([
    expect.stringContaining('still says "v6", where its text now says "Version 7". Write 7 there too'),
  ]);
});

it("says nothing of a title that gives the new version, that never went with the text's, or that no changed line speaks of", async () => {
  const [old, now] = ["Pump room policy · Revision P2", "Pump room policy · Revision P3"];
  expect(await said(file(old, "Pump room policy P2"), file(now, "Pump room policy P3"))).toEqual([]);
  expect(await said(file(old, "Pump room policy P1"), file(now, "Pump room policy P1"))).toEqual([]);
  expect(await said(file(old, "Pump room policy P2"), file(old, "Pump room policy P2", "The next is Revision P3."))).toEqual([]);
  expect(await said(file(old, "Pump room policy P2", "Form for keys, Revision P2"), file(old, "Pump room policy P2", "Form for keys, Revision P3"))).toEqual([]);
  expect(await said(file(old, "Valve P2 and its room", "Valve P2 opens to the left."), file(old, "Valve P2 and its room", "Valve P3 opens to the left."))).toEqual([]);
});
