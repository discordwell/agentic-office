// A link in a Word text box shows in its line's quotes as [words](address), and its words and address change there, in
// each form the file holds the box in. A save makes no link there and takes none off, and says so. Word tracks no
// change of a link, so a tracked save says that the address is not.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { boxRun, groupRun, twoFormBoxRun, vmlBoxRun } from "./testing/text-boxes.ts";
import {
  addressesOf,
  bookmark,
  cell,
  decided,
  edited,
  link,
  linkedFile,
  linkField,
  linksIn,
  par,
  relationship,
  run,
  wordsOf,
} from "./testing/word-links.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const ROOMS = "https://thrush.example/rooms";
const FEES = "https://thrush.example/fees";
const STALLS = "https://thrush.example/stalls";
const URLS = { rIdA: ROOMS, rIdB: FEES };
const LINE = `"Book [a stall](${ROOMS}) or see [the fees](${FEES})."`;
const BOX = par(
  run("Book "),
  link("rIdA", "a stall"),
  run(" or see "),
  link("rIdB", "the fees"),
  run("."),
);

const flyer = (box: string, more = ""): string =>
  linkedFile("Tack room.docx", [par(box), par(run("Doors open at nine.")), more].join(""), URLS);

describe("a link in a text box", () => {
  it.each([
    ["DrawingML", boxRun(BOX), 1],
    ["VML", vmlBoxRun(BOX), 1],
    ["both forms", twoFormBoxRun(BOX, BOX), 2],
    ["a group", groupRun([par(run("Members only")), BOX]), 1],
  ])("shows with its address, which changes for it alone: %s", async (_, box, forms) => {
    const file = flyer(box);
    const saved = await edited(file, [[LINE, LINE.replace(ROOMS, STALLS)]]);
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)).toEqual(
      Array.from({ length: forms }, () => [
        ["a stall", STALLS],
        ["the fees", FEES],
      ]).flat(),
    );
    expect(addressesOf(file)).not.toContain(ROOMS);
    expect(saved.text).toContain(`now "Book [a stall](${STALLS}) or see [the fees](${FEES})."`);
    expect(bodyLines(file)[0]).toContain(LINE.replace(ROOMS, STALLS));
  });

  it("takes other words with its address, in it and beside it, in one save", async () => {
    const file = flyer(twoFormBoxRun(BOX, BOX));
    const now = `"Rent [your own stall](${STALLS}) today or see [the new fees list](${FEES})!"`;
    const saved = await edited(file, [[LINE, now]]);
    expect(saved.exit, saved.text).toBe(0);
    const links = [
      ["your own stall", STALLS],
      ["the new fees list", FEES],
    ];
    expect(linksIn(file)).toEqual([...links, ...links]);
    expect(bodyLines(file)[0]).toContain(now);
  });

  it("keeps its address where the words beside it change, one no program opens too", async () => {
    const file = linkedFile(
      "Tack room.docx",
      par(boxRun(par(run("Fill in "), link("rIdA", "the form"), run(" by May.")))),
      { rIdA: "forms/entry.docx" },
    );
    const saved = await edited(file, [["by May", "by June"]]);
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)).toEqual([["the form", "forms/entry.docx"]]);
    expect(wordsOf(mainXml(file))).toContain("Fill in the form by June.");
  });

  it("leaves the box's other words to change where only one of its two forms holds the link", async () => {
    const hours = par(run("Open till five."));
    const file = flyer(
      twoFormBoxRun(BOX + hours, par(run("Book a stall or see the fees.")) + hours),
    );
    const saved = await edited(file, [["till five", "till six"]]);
    expect(saved.exit, saved.text).toBe(0);
    expect(wordsOf(mainXml(file)).split("Open till six.")).toHaveLength(3);
  });

  it("changes by a field's code, and to a bookmark of the file", async () => {
    const field = par(run("See "), linkField(`HYPERLINK "${ROOMS}" \\o "Rooms"`, "the rooms"));
    const file = flyer(
      boxRun(field + par(link("rIdB", "Fees"))),
      par(bookmark(4, "prices", run("Prices"))),
    );
    const saved = await edited(file, [
      [ROOMS, STALLS],
      [FEES, "#prices"],
    ]);
    expect(saved.exit, saved.text).toBe(0);
    expect(mainXml(file)).toContain(`HYPERLINK "${STALLS}" \\o "Rooms"`);
    expect(linksIn(file)).toEqual([["Fees", "#prices"]]);
  });

  it("changes in a table's cell and in a header", async () => {
    const table = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(par(run("Slip")))}${cell(par(run("North"), boxRun(BOX)))}</w:tr></w:tbl>`;
    const file = flyer(boxRun(par(run("Welcome"))), table + par(run("End")));
    const saved = await edited(file, [[ROOMS, STALLS]]);
    expect(saved.exit, saved.text).toBe(0);
    expect(linksIn(file)[0]).toEqual(["a stall", STALLS]);

    const headed = wordFileWithParts(
      "Letter.docx",
      `${par(run("Dear member,"))}<w:sectPr><w:headerReference w:type="default" r:id="rId90"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
      [
        {
          id: "rId90",
          file: "header9.xml",
          kind: "header",
          blocks: par(boxRun(BOX)),
          rels: relationship("rIdA", ROOMS) + relationship("rIdB", FEES),
        },
      ],
    );
    expect((await runAo(["open", headed], {})).exit).toBe(0);
    const head = join(`${headed}.ao`, "header-footer.md");
    writeFileSync(head, readFileSync(head, "utf8").replace(ROOMS, STALLS));
    const said = await runAo(["save", headed], {});
    expect(said.exit, said.text).toBe(0);
    expect(linksIn(headed, "header9")).toEqual([
      ["a stall", STALLS],
      ["the fees", FEES],
    ]);
  });

  it("is said not to be tracked in a tracked save, whose words are", async () => {
    const file = flyer(boxRun(BOX));
    const saved = await edited(
      file,
      [
        [ROOMS, STALLS],
        ["Book", "Rent"],
      ],
      "--track",
      "--author",
      "Wrenna Orde",
    );
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("not tracked: Word records no change of a link");
    expect(wordsOf(decided(file, "reject"))).toContain("Book a stall or see the fees.");
    expect(wordsOf(decided(file, "accept"))).toContain("Rent a stall or see the fees.");
    expect(linksIn(file)[0]).toEqual(["a stall", STALLS]);
  });
});

describe("a text box with a link", () => {
  it("is copied with the header a section takes as its own", async () => {
    const break1 = `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId90"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>`;
    const letters = wordFileWithParts(
      "Letters.docx",
      `${par(run("Letter one."))}${break1}${par(run("Letter two."))}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
      [
        {
          id: "rId90",
          file: "header9.xml",
          kind: "header",
          blocks: par(boxRun(BOX)),
          rels: relationship("rIdA", ROOMS) + relationship("rIdB", FEES),
        },
      ],
    );
    const saved = await edited(letters, [["header as the section before", "own header"]]);
    expect(saved.exit, saved.text).toBe(0);
    const heads = readFileSync(join(`${letters}.ao`, "header-footer.md"), "utf8");
    expect(heads.split(LINE)).toHaveLength(3);
  });
});

describe("a link in a text box that a save cannot write", () => {
  it("is left as it was where its address is not whole, and the line's other words are written", async () => {
    const file = flyer(boxRun(BOX));
    const saved = await edited(file, [
      [ROOMS, "thrush.example/stalls"],
      ["the fees", "our fees"],
    ]);
    expect(saved.exit, saved.text).toBe(1);
    expect(saved.text).toContain('The link on "a stall" was not written');
    expect(linksIn(file)).toEqual([
      ["a stall", ROOMS],
      ["our fees", FEES],
    ]);
  });

  it.each([
    ["one more", "Book ", `[Book](${STALLS}) `, "makes no new one"],
    ["one taken off", `[the fees](${FEES})`, "the fees", "takes none off"],
    ["its address alone, not whole", ROOMS, "thrush.example/stalls", "is no whole address"],
    ["a bookmark the file lacks", ROOMS, "#stalls", 'the file has no bookmark "stalls"'],
  ])(
    "is refused with what to write, and the file stays as it was: %s",
    async (_, from, to, why) => {
      const file = flyer(boxRun(BOX));
      const was = mainXml(file);
      const saved = await edited(file, [[from, to]]);
      expect(saved.exit, saved.text).toBe(1);
      expect(saved.text).toContain(why);
      expect(mainXml(file)).toBe(was);
    },
  );
});
