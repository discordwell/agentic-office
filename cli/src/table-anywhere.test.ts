// A new table goes anywhere a line does: as the body's first line, before the body's first table too, as its last,
// directly after a heading, and in place of lines the same save moves into it, directly and tracked. Beside a table it
// gets the empty paragraph Word keeps between two tables.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const TABLE = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p("Tent")}</w:tc><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p("Field")}</w:tc></w:tr></w:tbl>`;
const ROWS = ["| Kettle | Hut |", "| Torch | Bag |"];

/** The body's blocks in order: "T" and a table's first row's words, "P" and a paragraph's words. */
function blocks(file: string): string[] {
  const body = /<w:body>([\s\S]*)<\/w:body>/u.exec(mainXml(file))?.[1] ?? "";
  const words = (x: string): string =>
    [...x.matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join(" ");
  return [...body.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>|<w:p(?:\/>|[ >][\s\S]*?<\/w:p>)/gu)].map((m) =>
    m[0].startsWith("<w:tbl>")
      ? `T ${words(/<w:tr\b[\s\S]*?<\/w:tr>/u.exec(m[0])?.[0] ?? "")}`
      : `P ${words(m[0])}`,
  );
}

async function saved(
  body: string,
  edit: (ls: string[]) => string[],
  track: boolean,
): Promise<string[]> {
  const file = wordFile("Camp list.docx", body);
  await runAo(["open", file, ...(track ? ["--track"] : [])], {});
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  expect(out.text).not.toMatch(/Not saved|Not written/u);
  expect(out.exit).toBe(0);
  return blocks(file);
}

describe("a new table anywhere in the body", () => {
  for (const track of [false, true]) {
    const how = track ? ", tracked" : "";
    it(`as the first line, before the body's first table${how}`, async () => {
      const got = await saved(
        `${TABLE}${p("Pack the night before.")}`,
        (ls) => [...ROWS, ...ls],
        track,
      );
      expect(got).toEqual(["T Kettle Hut", "P ", "T Tent Field", "P Pack the night before."]);
    });

    it(`as the first line, before a paragraph${how}`, async () => {
      const got = await saved(p("Pack the night before."), (ls) => [...ROWS, ...ls], track);
      expect(got.slice(0, 2)).toEqual(["T Kettle Hut", "P Pack the night before."]);
    });

    it(`directly after a heading${how}`, async () => {
      const body = `${p("Kit", "Heading1")}${p("Pack the night before.")}`;
      const got = await saved(body, (ls) => [ls[0] ?? "", ...ROWS, ...ls.slice(1)], track);
      expect(got.slice(0, 3)).toEqual(["P Kit", "T Kettle Hut", "P Pack the night before."]);
    });

    it(`as the last line${how}`, async () => {
      const got = await saved(
        p("Pack the night before."),
        (ls) => {
          const end = ls.findIndex((l) => l.includes("⟦end of the document⟧"));
          return [...ls.slice(0, end), ...ROWS, ...ls.slice(end)];
        },
        track,
      );
      expect(got.slice(0, 2)).toEqual(["P Pack the night before.", "T Kettle Hut"]);
      expect(got.at(-1)).toBe("P ");
    });
  }

  it("written in place of lines the same save deletes, above the body's table", async () => {
    const body = `${p("Kit", "Heading1")}${p("Pack the night before.")}${TABLE}${p("Last.")}`;
    const got = await saved(
      body,
      (ls) => [...ROWS, ...ls.filter((l) => !l.includes("Kit") && !l.includes("Pack the night"))],
      false,
    );
    expect(got).toEqual(["T Kettle Hut", "P ", "T Tent Field", "P Last."]);
  });
});
