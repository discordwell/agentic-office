// A save refuses to move a box a connector joins, or to size the connector, and its reason names the piece the line
// moved, what joins it and the box to write back: never a connector "attached to" a box the line did not move, nor a
// connector attached to itself. A new line of a shape the deck draws (a rounded rectangle) is refused with the guide's
// route to the deck's own, on a slide that stands and on a new slide: copying the file of a slide that holds one.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const title = (text: string) =>
  ({
    kind: "shape",
    name: "Title 1",
    ph: { type: "title", idx: 0 },
    body: { paras: [{ runs: [{ text }] }] },
  }) as const;

/** Slide 1: two rounded boxes of words joined by a connector; slide 2: a title alone. */
const steps = (): Uint8Array =>
  writePptx({
    title: "Saggar steps",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title Only",
        pieces: [
          title("Saggar steps"),
          {
            kind: "shape",
            name: "Dipper 2",
            geom: "roundRect",
            box: box(1, 2.3, 1.6, 0.8),
            body: { paras: [{ runs: [{ text: "pack the saggar", size: 12 }] }] },
          },
          {
            kind: "shape",
            name: "Wad 3",
            geom: "roundRect",
            box: box(4, 2.3, 1.6, 0.8),
            body: { paras: [{ runs: [{ text: "seal the lid", size: 12 }] }] },
          },
          {
            kind: "connector",
            name: "Arrow 4",
            box: box(2.6, 2.7, 1.4, 0),
            from: "Dipper 2",
            to: "Wad 3",
          },
        ],
      },
      { layout: "Title Only", pieces: [title("Saggar notes")] },
    ],
    charts: [],
    media: [],
  });

async function opened(): Promise<string> {
  const file = written("Saggar steps.pptx", steps());
  if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
  return file;
}

const anchorOf = (file: string, find: RegExp): string => {
  const line = readFileSync(slidePath(file, 1), "utf8")
    .split("\n")
    .find((l) => find.test(l));
  return /^\{([a-z0-9]+)\}/u.exec(line ?? "")?.[1] ?? "";
};

it("names the joined box a line moved and the box to write back", async () => {
  const file = await opened();
  const moved = anchorOf(file, /seal the lid/u);
  const connector = anchorOf(file, /^\{[a-z0-9]+\} connector · /u);
  edit(file, 1, /seal the lid/u, (l) => l.replace("y 2.30", "y 3.30"));
  const out = (await ao("save", file)).text;
  const refusal = out.split("\n").find((l) => l.includes(`{${moved}} moved to x 4.00 y 3.30`)) ?? "";
  expect(refusal).toContain(`Not written: {${moved}} is joined `);
  expect(refusal).toContain("write `x 4.00 y 2.30` back on its line");
  expect(refusal).not.toContain("attached to");
  // The connector's own line sized: the reason names it as a connector, once.
  edit(file, 1, /seal the lid/u, (l) => l.replace("y 3.30", "y 2.30"));
  edit(file, 1, /^\{[a-z0-9]+\} connector · /u, (l) => l.replace("w 1.40", "w 2.40"));
  const sized = (await ao("save", file)).text;
  const line = sized.split("\n").find((l) => l.includes(`{${connector}} sized to`)) ?? "";
  expect(line).toContain(`Not written: {${connector}} is a connector`);
  expect(line).toContain("write `w 1.40 h 0.00` back on its line");
  expect(line).not.toContain(`attached to {${connector}}`);
});

it("points a new rounded rectangle at copying the file of a slide that holds the deck's own", async () => {
  const file = await opened();
  const path = slidePath(file, 2);
  const shape = "rounded rectangle · x 1.00 y 2.30 w 1.60 h 0.80 · text 12 pt: stack the bats";
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${shape}\n`);
  const out = (await ao("save", file)).text;
  const holding = slidePath(file, 1).replace(`${file}.ao/`, "");
  expect(out).toContain(
    `a slide with the deck's own rounded rectangle is a copy of a slide's file that holds one (${holding}): copy it to a new name and change its words`,
  );
  expect(out).toContain("for words in a box of their own write `text box · x 1.00 y 2.30");
  // On a new slide's file too.
  writeFileSync(path, readFileSync(path, "utf8").replace(`${shape}\n`, ""));
  const fresh = join(`${file}.ao`, "slides", "03.md");
  writeFileSync(fresh, `# slide · layout "Title Only"\ntitle: Saggar order\n${shape}\n`);
  const made = (await ao("save", file)).text;
  expect(made).toContain(
    `has no "rounded rectangle" placeholder, and a save adds no rounded rectangle by a new line: a slide with the deck's own rounded rectangle is a copy of a slide's file that holds one (${holding})`,
  );
});
