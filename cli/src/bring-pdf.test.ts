// ao bring on a PDF: the notes another copy of it holds come into it as they are, each with its author, dates, colour,
// place, look, popup and thread, once however often it is brought. A page that is not the file's own keeps its notes
// in its copy, named; so do a signature, and what is no note.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { aoServer } from "./mcp.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes } from "./testing/pdf-written.ts";
import { lineY, notedPdf, notesOn, objectsIn, sticky, type NotedPage } from "./testing/noted-pdf.ts";

afterEach(removeCopies);

const ONE: NotedPage = {
  lines: ["The towpath floods at the third lockgate.", "Two bollards are missing."],
};
const TWO: NotedPage = { lines: ["Painting starts in the spring."] };
const BLUE = "/C [0.45 0.75 1]";
const WHEN = "/M (D:20260914090500+02'00') /CreationDate (D:20260913080000+02'00')";

const mark = (kind: string, y: number, text: string, more = ""): string =>
  `/Subtype /${kind} /Rect [72 ${y - 3} 170 ${y + 11}] /QuadPoints [72 ${y + 11} 170 ${y + 11} 72 ${y - 3} 170 ${y - 3}] /Contents (${text}) /T (Nettie Voss) ${WHEN} /F 4 ${more}`;

const bring = async (file: string, ...args: string[]): Promise<{ exit: number; head: string[] }> => {
  const said = await runAo(["bring", file, ...args], {});
  const lines = said.text.split("\n");
  const end = lines.indexOf("");
  return { exit: said.exit, head: end < 0 ? lines : lines.slice(0, end) };
};

describe("ao bring on a PDF", () => {
  it("brings another copy's notes with their author, dates, colour, subject, place and look", async () => {
    const mine = written("Towpath.pdf", notedPdf([ONE, TWO]));
    const theirs = written(
      "Towpath (Nettie).pdf",
      notedPdf(
        [
          {
            ...ONE,
            notes: [
              sticky({ y: 390, by: "Nettie Voss", text: "Since which winter?", more: `${BLUE} ${WHEN} /Subj (Sticky Note) /NM (n-1)` }),
              mark("Highlight", lineY(0), "Which side?", "/C [0.4 0.9 0.5] /NM (n-2) /AP << /N {l0} >> /Popup {a2}"),
              "/Subtype /Popup /Rect [612 600 812 700] /Parent {a1} /F 28",
            ],
          },
          { ...TWO, notes: [mark("Squiggly", lineY(0), "Not in the frost.", "/C [0.6 0.2 0.8]")] },
        ],
        ["0.4 0.9 0.5 rg 0 0 98 14 re f"],
      ),
    );
    const before = readFileSync(mine);
    const said = await bring(mine, theirs);
    expect(said.exit).toBe(0);
    expect(said.head.slice(0, 3)).toEqual([
      "Brought into Towpath.pdf from 1 copy:",
      "- Towpath (Nettie).pdf: Nettie Voss 1 sticky note, 1 highlight and 1 squiggly underline on pages 1 and 2",
      "Towpath.pdf now holds 3 notes (Nettie Voss 3).",
    ]);
    // What was there stands byte for byte before what came.
    expect(readFileSync(mine).subarray(0, before.length).equals(before)).toBe(true);
    const [note, high, popup] = notesOn(mine, 1);
    expect(["T", "Contents", "C", "M", "CreationDate", "Subj", "Rect", "NM"].map((k) => note?.key(k))).toEqual([
      "(Nettie Voss)",
      "(Since which winter?)",
      "[0.45 0.75 1]",
      "(D:20260914090500+02'00')",
      "(D:20260913080000+02'00')",
      "(Sticky Note)",
      "[540 390 560 410]",
      "(n-1)",
    ]);
    // The page a note names is the file's own page, and its popup the one that came with it.
    const kids = /\/Kids \[(\d+) 0 R/u.exec(objectsIn(mine).get(2) ?? "")?.[1];
    expect(note?.key("P")).toBe(`${kids} 0 R`);
    expect(high?.key("Popup")).toBe(`${popup?.num} 0 R`);
    expect(popup?.key("Parent")).toBe(`${high?.num} 0 R`);
    const look = /\/N (\d+) 0 R/u.exec(high?.body ?? "")?.[1];
    expect(objectsIn(mine).get(Number(look))).toContain("0.4 0.9 0.5 rg 0 0 98 14 re f");
    expect(notesOn(mine, 2).map((n) => [n.key("Subtype"), n.key("C")])).toEqual([["/Squiggly", "[0.6 0.2 0.8]"]]);
  });

  it("brings a note once, however often, and counts what is there already", async () => {
    const own = sticky({ y: 390, by: "Osk Ketteridge", text: "Ask the lengthsman.", more: "/NM (k-1)" });
    const bare = sticky({ y: 300, by: "Osk Ketteridge", text: "And the angling club." });
    const mine = written("Towpath.pdf", notedPdf([{ ...ONE, notes: [own, bare] }]));
    const theirs = written(
      "Towpath (Nettie).pdf",
      notedPdf([{ ...ONE, notes: [own, bare, sticky({ y: 200, by: "Nettie Voss", text: "Both, please." })] }]),
    );
    expect((await bring(mine, theirs)).head[1]).toBe(
      "- Towpath (Nettie).pdf: Nettie Voss 1 sticky note on page 1; 2 in Towpath.pdf already, not doubled",
    );
    const once = readFileSync(mine);
    const again = await bring(mine, theirs);
    expect(again.exit).toBe(0);
    expect(again.head).toEqual([
      "Nothing to bring into Towpath.pdf from 1 copy:",
      "- Towpath (Nettie).pdf: nothing new; 3 in Towpath.pdf already, not doubled",
      "Towpath.pdf now holds 3 notes (Osk Ketteridge 2, Nettie Voss 1).",
    ]);
    expect(readFileSync(mine).equals(once)).toBe(true);
  });

  it("puts a reply and a review state on the file's own note they answer", async () => {
    const asked = sticky({ y: 390, by: "Osk Ketteridge", text: "Which bollards?", more: "/NM (k-1)" });
    const mine = written("Towpath.pdf", notedPdf([{ ...ONE, notes: [sticky({ y: 500, by: "Osk Ketteridge", text: "First." }), asked] }]));
    const theirs = written(
      "Towpath (Nettie).pdf",
      notedPdf([
        {
          ...ONE,
          notes: [
            asked,
            sticky({ y: 370, by: "Nettie Voss", text: "The two by the bridge.", more: "/IRT {a0} /RT /R" }),
            sticky({ y: 390, by: "Nettie Voss", text: "Accepted", more: "/IRT {a0} /StateModel (Review) /State (Accepted)" }),
          ],
        },
      ]),
    );
    const said = await bring(mine, theirs);
    expect(said.head[1]).toBe(
      "- Towpath (Nettie).pdf: Nettie Voss 1 reply and 1 review state on page 1; 1 in Towpath.pdf already, not doubled",
    );
    const [, note, reply, state] = notesOn(mine, 1);
    expect(note?.key("Contents")).toBe("(Which bollards?)");
    expect([reply, state].map((n) => n?.key("IRT"))).toEqual([`${note?.num} 0 R`, `${note?.num} 0 R`]);
    expect(state?.key("State")).toBe("(Accepted)");
  });

  it("leaves the notes of a page that is not the file's, naming both readings and each note", async () => {
    const mine = written("Towpath.pdf", notedPdf([ONE, TWO, { scan: 10 }, { lines: ["End."] }]));
    const theirs = written(
      "Towpath (Nettie).pdf",
      notedPdf([
        { ...ONE, notes: [sticky({ y: 390, by: "Nettie Voss", text: "Yes." })] },
        { lines: ["Painting starts in the autumn."], notes: [sticky({ y: 390, by: "Nettie Voss", text: "Too late." })] },
        { scan: 30, notes: [sticky({ y: 390, by: "Nettie Voss", text: "Turn this one." })] },
        { lines: ["End."], width: 500, notes: [sticky({ y: 390, by: "Nettie Voss", text: "Cut off." })] },
        { lines: ["Annex."], notes: [sticky({ y: 390, by: "Nettie Voss", text: "New." })] },
      ]),
    );
    const said = await bring(mine, theirs);
    expect(said.exit).toBe(0);
    expect(said.head[1]).toBe("- Towpath (Nettie).pdf: Nettie Voss 1 sticky note on page 1");
    const left = said.head.filter((l) => l.startsWith("- Towpath (Nettie).pdf page "));
    expect(left).toHaveLength(4);
    expect(left[0]).toContain('"Painting starts in the autumn." there where Towpath.pdf reads "Painting starts in the spring."');
    expect(left[0]).toContain(`Nettie Voss's sticky note "Too late."`);
    expect(left[1]).toMatch(/page 3: .*no words to compare.*"Turn this one\."/u);
    expect(left[2]).toMatch(/page 4: .*500 × 792 pt there and Letter portrait in Towpath\.pdf.*"Cut off\."/u);
    expect(left[3]).toMatch(/page 5: Towpath\.pdf has no such page.*"New\."/u);
    expect([1, 2, 3, 4].map((n) => notesOn(mine, n).length)).toEqual([1, 0, 0, 0]);
  });

  it("brings one person's notes, or those of some words with their thread", async () => {
    const page: NotedPage = {
      ...ONE,
      notes: [
        sticky({ y: 390, by: "Nettie Voss", text: "Since which winter?" }),
        sticky({ y: 300, by: "Wilma Thrupp", text: "The bollards are ordered." }),
        sticky({ y: 280, by: "Nettie Voss", text: "By whom?", more: "/IRT {a1} /RT /R" }),
        sticky({ y: 260, by: "Wilma Thrupp", text: "Before the frost.", more: "/IRT {a0} /RT /R" }),
      ],
    };
    const theirs = written("Towpath (both).pdf", notedPdf([page]));
    const text = (file: string): string[] => notesOn(file, 1).map((n) => n.key("Contents"));

    const a = written("Towpath.pdf", notedPdf([ONE]));
    const whose = await bring(a, theirs, "--author", "nettie voss");
    // Her reply comes with the note it answers; another's reply to her note was not asked for, and is named.
    expect(text(a)).toEqual(["(Since which winter?)", "(The bollards are ordered.)", "(By whom?)"]);
    expect(whose.head.join("\n")).toContain(
      "- 1 reply by Wilma Thrupp to notes brought from Towpath (both).pdf: not asked for, not brought.",
    );

    const b = written("Towpath.pdf", notedPdf([ONE]));
    await bring(b, theirs, "--only", "ordered");
    expect(text(b)).toEqual(["(The bollards are ordered.)", "(By whom?)"]);

    const c = written("Towpath.pdf", notedPdf([ONE]));
    await bring(c, theirs, "--only", "Wilma");
    expect(text(c)).toEqual([
      "(Since which winter?)",
      "(The bollards are ordered.)",
      "(Before the frost.)",
    ]);

    const none = await bring(c, theirs, "--author", "Osk Ketteridge");
    expect(none.exit).toBe(0);
    expect(none.head).toContain(
      '- No note of the copies is by "Osk Ketteridge": their notes are by Nettie Voss and Wilma Thrupp.',
    );
  });

  it("knows a person by name where the exporter wrote the comment's date after it", async () => {
    const mine = written("Towpath.pdf", notedPdf([ONE]));
    const theirs = written(
      "Towpath (Nettie).pdf",
      notedPdf([
        {
          ...ONE,
          notes: [
            sticky({ y: 390, by: "Nettie Voss, 09/10/26, ", text: "Since which winter?" }),
            sticky({ y: 300, by: "Nettie Voss, 09/12/26, ", text: "And who pays?" }),
          ],
        },
      ]),
    );
    const said = await bring(mine, theirs, "--author", "Nettie Voss");
    expect(said.head.slice(1, 3)).toEqual([
      "- Towpath (Nettie).pdf: Nettie Voss 2 sticky notes on page 1",
      "Towpath.pdf now holds 2 notes (Nettie Voss 2).",
    ]);
    expect(notesOn(mine, 1).map((n) => n.key("T"))).toEqual(["(Nettie Voss, 09/10/26, )", "(Nettie Voss, 09/12/26, )"]);
  });

  it("keeps two copies' notes that a program gave one name", async () => {
    const mine = written("Towpath.pdf", notedPdf([ONE]));
    const one = sticky({ y: 390, by: "Nettie Voss", text: "Since which winter?", more: "/NM (note-1)" });
    const two = sticky({ y: 200, by: "Nettie Voss", text: "And who pays?", more: "/NM (note-1)" });
    const said = await bring(
      mine,
      written("first.pdf", notedPdf([{ ...ONE, notes: [one] }])),
      written("second.pdf", notedPdf([{ ...ONE, notes: [two] }])),
    );
    expect(said.head.slice(1, 3)).toEqual([
      "- first.pdf: Nettie Voss 1 sticky note on page 1",
      "- second.pdf: Nettie Voss 1 sticky note on page 1",
    ]);
    expect(notesOn(mine, 1).map((n) => n.key("Contents"))).toEqual(["(Since which winter?)", "(And who pays?)"]);
    expect(new Set(notesOn(mine, 1).map((n) => n.key("NM"))).size).toBe(2);
  });

  it("says of a note both copies have which words the file has", async () => {
    const at = { y: 390, by: "Nettie Voss", more: "/NM (n-1)" };
    const mine = written("Towpath.pdf", notedPdf([{ ...ONE, notes: [sticky({ ...at, text: "Three, I think." })] }]));
    const theirs = written("Towpath (Nettie).pdf", notedPdf([{ ...ONE, notes: [sticky({ ...at, text: "Four, I counted." })] }]));
    const said = await bring(mine, theirs);
    expect(said.head).toContain(
      `- Nettie Voss's sticky note "Four, I counted." on page 1 (Towpath (Nettie).pdf) is in Towpath.pdf already, where it reads "Three, I think.": left as Towpath.pdf has it.`,
    );
    expect(notesOn(mine, 1)).toHaveLength(1);
  });

  it("leaves a signature and a link in the copy, and says so", async () => {
    const mine = written("Towpath.pdf", notedPdf([ONE]));
    const theirs = written(
      "Towpath (Nettie).pdf",
      notedPdf([
        {
          ...ONE,
          notes: [
            "/Subtype /Stamp /Rect [300 100 420 140] /T (Nettie Voss) /Subj (Signature) /F 4",
            "/Subtype /Stamp /Rect [300 700 420 740] /T (Nettie Voss) /Contents (Signature needed) /Name /Draft /F 4",
            "/Subtype /Link /Rect [72 650 200 670] /A << /S /URI /URI (https://example.org) >>",
          ],
        },
      ]),
    );
    const said = await bring(mine, theirs);
    expect(notesOn(mine, 1).map((n) => [n.key("Subtype"), n.key("Name")])).toEqual([["/Stamp", "/Draft"]]);
    expect(said.head).toContain(
      "- Nettie Voss's stamp on page 1 (Towpath (Nettie).pdf) is a signature, which stands for the copy it was given on: not brought.",
    );
    expect(said.head).toContain(
      "- Towpath (Nettie).pdf has 1 link on page 1 that Towpath.pdf has not: ao bring carries notes only, not brought.",
    );
  });

  it("is refused while the folder holds edits, is taken back by ao undo, and keeps the notes' anchors", async () => {
    const own = sticky({ y: 390, by: "Osk Ketteridge", text: "Ask the lengthsman." });
    const mine = written("Towpath.pdf", notedPdf([{ ...ONE, notes: [own] }]));
    const theirs = written("Towpath (Nettie).pdf", notedPdf([{ ...ONE, notes: [sticky({ y: 200, by: "Nettie Voss", text: "Done." })] }]));
    const before = readFileSync(mine);
    await runAo(["open", mine], {});
    const line = (): string => readFileSync(`${mine}.ao/notes.md`, "utf8").split("\n").find((l) => l.includes("lengthsman")) ?? "";
    const anchor = /^\{\w{6}\}/u.exec(line())?.[0];
    expect(anchor).toBeDefined();
    const kept = readFileSync(`${mine}.ao/notes.md`, "utf8");
    addNotes(mine, ['on page 1 "Two bollards": Which two?']);
    const refused = await bring(mine, theirs);
    expect(refused.exit).toBe(1);
    expect(refused.head[0]).toMatch(/^Not brought: .*holds edits no save took: notes\.md\./u);
    expect(readFileSync(mine).equals(before)).toBe(true);
    writeFileSync(`${mine}.ao/notes.md`, kept);
    expect((await bring(mine, theirs)).exit).toBe(0);
    expect(line().startsWith(anchor ?? "none")).toBe(true);
    expect((await runAo(["undo", mine], {})).exit).toBe(0);
    expect(readFileSync(mine).equals(before)).toBe(true);
  });

  it("takes PDFs into a PDF alone, and is served over MCP", async () => {
    const mine = written("Towpath.pdf", notedPdf([ONE]));
    const word = written("Towpath.docx", new Uint8Array([80, 75]));
    expect(await bring(mine, word)).toEqual({
      exit: 2,
      head: [`ao bring: it brings notes from other copies of a PDF (.pdf), and ${word} is not one`],
    });
    const theirs = written("Towpath (Nettie).pdf", notedPdf([{ ...ONE, notes: [sticky({ y: 200, by: "Nettie Voss", text: "Done." })] }]));
    const s = aoServer({});
    const answer = await s.service.call("bring", { path: mine, copies: [theirs] });
    await s.close();
    expect(answer.text).toContain("- Towpath (Nettie).pdf: Nettie Voss 1 sticky note on page 1");
    expect(notesOn(mine, 1)).toHaveLength(1);
  });
});
