// The pages a save speaks of, once a look of the same work had the program a person opens the file in draw it: that
// program's, named, with the file as it was opened laid out by it too; LibreOffice's where no look asked for it, and
// from the first time it does not answer. Stand-ins play both programs.
import { afterEach, describe, expect, it } from "vitest";
import { diskHost, useHost } from "@agentic-office/host/host";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { para, run, textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
  useHost(diskHost);
});

const NETS = ["Nets are dried on the rail.", "Corks are strung in winter.", "Lead is cast in the shed.", "Twine is waxed by hand."];
const HULLS = ["Hulls are scraped in March.", "Pitch is heated outdoors.", "Oars hang from the beams.", "Sails are mended upstairs."];
const NEW = "The slip is closed at low water.";
const LATER = "The winch is oiled on Mondays.";
const report = (): string =>
  wordFile(
    "Slipway.docx",
    [
      ...NETS.map((t) => para(t)),
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:keepNext w:val="0"/></w:pPr>${run("Care of the hulls")}</w:p>`,
      ...HULLS.map((t) => para(t)),
    ].join(""),
  );
const withNew = [...NETS.slice(0, 1), NEW, ...NETS.slice(1)];
/** The heading over its text, and left at the first page's foot. */
const SOUND = [withNew, ["Care of the hulls", ...HULLS]];
const LEFT = [[...withNew, "Care of the hulls"], HULLS];
const OPENED = [NETS, ["Care of the hulls", ...HULLS]];
const OPENED_LEFT = [[...NETS, "Care of the hulls"], HULLS];

/** Word on this machine: it answers with `layouts` in turn, null where it does not answer. */
function word(...layouts: (string[][] | null)[]) {
  const asked: string[] = [];
  useHost({
    ...diskHost,
    program: () => ({
      name: "Microsoft Word",
      converter: {
        convert: (input, target) => {
          const pages = layouts[asked.length] ?? null;
          asked.push(input.name);
          return Promise.resolve(
            pages === null
              ? { ok: false, refusal: { code: "deadline", detail: "Microsoft Word had not opened it." } }
              : { ok: true, target, pdf: textPdf(pages) },
          );
        },
      },
    }),
  });
  return asked;
}
const HEAD = "New on its pages since ao open";
const heads = (text: string): string[] => text.split("\n").filter((l) => l.startsWith(HEAD));

/** The file opened, its pages drawn by LibreOffice, looked at in Word where `looked`, NEW put in and saved. */
async function saved(file: string, looked: boolean, libre: string[][][]) {
  const soffice = cannedSoffice([OPENED, ...libre].map((pages) => textPdf(pages)));
  await runAo(["open", file], soffice.env);
  if (looked) await runAo(["look", file, "--in", "office"], soffice.env);
  editBody(file, inserted(NETS[0] ?? "", NEW));
  const { text } = await runAo(["save", file], soffice.env);
  return { text, env: soffice.env, libre: () => soffice.sent().length };
}

describe("a save's pages", () => {
  it("are the person's own program's once it drew the file for a look, and named as its", async () => {
    const asked = word(OPENED, LEFT, OPENED);
    const said = await saved(report(), true, [SOUND]);
    expect(heads(said.text)).toEqual([`${HEAD}, as Microsoft Word lays the pages out:`]);
    expect(said.text).toContain('page 1: its last line is the heading');
    expect({ word: asked.length, libre: said.libre() }).toEqual({ word: 3, libre: 1 });
  });

  it("are held against the pages that program gives the file as it was opened", async () => {
    word(OPENED_LEFT, LEFT, OPENED_LEFT);
    expect(heads((await saved(report(), true, [LEFT])).text)).toEqual([]);
  });

  it("are LibreOffice's where no look had that program draw the file, which is not asked", async () => {
    const asked = word(SOUND);
    const said = await saved(report(), false, [LEFT]);
    expect(heads(said.text)).toEqual([
      `${HEAD}, as LibreOffice lays the pages out (Word can end a page a line or two elsewhere):`,
    ]);
    expect(asked).toEqual([]);
  });

  it("are LibreOffice's from the first time that program does not answer", async () => {
    const asked = word(OPENED, null, SOUND);
    const file = report();
    const said = await saved(file, true, [LEFT]);
    expect(heads(said.text)).toEqual([
      `${HEAD}, as LibreOffice lays the pages out (Word can end a page a line or two elsewhere):`,
    ]);
    editBody(file, inserted(HULLS[1] ?? "", LATER));
    await runAo(["save", file], said.env);
    expect(asked).toHaveLength(2);
  });
});
