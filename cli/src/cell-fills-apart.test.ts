// The fills a save gives the cells of one Word table are each their own row's: a row the save holds back keeps no
// other row's fill from being written.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, copied, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.map(cell).join("")}</w:tr>`;
const ROOMS = `<w:p><w:r><w:t>Rooms this week</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("Room", "Use")}${row("Hall", "Choir")}${row("Kitchen", "Supper")}${row("Porch", "Boots")}</w:tbl><w:p/>`;

const saveAs = async (
  file: string,
  author: string,
  flags: readonly string[],
  ...swaps: (readonly [string, string])[]
): Promise<string> => {
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.map((l) => swaps.reduce((s, [from, to]) => s.replace(from, to), l)));
  return (await runAo(["save", file, "--author", author, ...flags], {})).text;
};

it("a row whose words another author's pending change holds keeps no other row's fill from being saved", async () => {
  const tracked = wordFile("Rooms.docx", ROOMS);
  await saveAs(tracked, "First reader", ["--track"], ["Choir", "Band"]);
  // A folder of its own, whose saves are direct.
  const file = copied(tracked, "Rooms.docx");
  const said = await saveAs(
    file,
    "Second reader",
    [],
    ["| Band |", "| [shaded FCE5CD] Dance |"],
    ["| Supper |", "| [shaded D9EAD3] Lunch |"],
  );
  expect(said).toContain("Not written, and left in your files as you wrote them");
  expect(bodyLines(file).find((l) => l.includes("Kitchen"))).toContain("| [shaded D9EAD3] Lunch |");
  expect(mainXml(file)).toContain('w:fill="D9EAD3"');
  expect(mainXml(file)).not.toContain('w:fill="FCE5CD"');
});
