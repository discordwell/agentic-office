// A Word table whose cells' colours go with their words, each Red, Amber and Green in a fill of its own: a cell given
// another word, a row typed again and a new row take the look that word has in the table, tracked as untracked. A
// look the line gives itself, stripes and a table whose colours go with no words stay as they are.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, copied, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const WHITE = '<w:color w:val="FFFFFF"/>';
/** A state's fill, and its words' own look. */
const LOOKS: Readonly<Record<string, readonly [string, string]>> = {
  Red: ["C0392B", `<w:b/>${WHITE}`],
  Amber: ["F6B26B", ""],
  Green: ["6AA84F", WHITE],
};

const cell = (text: string, fill = "", rPr = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${fill === "" ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`}</w:tcPr><w:p><w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}<w:t>${text}</w:t></w:r></w:p></w:tc>`;
const table = (rows: readonly string[]): string =>
  `<w:p><w:r><w:t>Works this month</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join("")}</w:tbl><w:p/>`;
const HEAD = cell("Job") + cell("State") + cell("Next");
const JOBS = [
  ["Drain", "Red"],
  ["Gutter", "Amber"],
  ["Porch", "Red"],
  ["Fence", "Amber"],
  ["Shed", "Green"],
] as const;
const stated = (job: string, state: string): string =>
  cell(job) + cell(state, ...(LOOKS[state] ?? [])) + cell("Order parts");
const jobs = (): string =>
  wordFile("Works.docx", table([HEAD, ...JOBS.map(([job, state]) => stated(job, state))]));

const RED = "[shaded C0392B] [**Red**]{colour FFFFFF}";
/** The file opened, its body through `edit` and saved with `flags`: what the save says. */
async function savedWith(
  file: string,
  edit: (lines: string[]) => string[],
  flags: readonly string[],
): Promise<string> {
  await runAo(["open", file], {});
  editBody(file, edit);
  return (await runAo(["save", file, ...flags], {})).text;
}
const lineOf = (lines: readonly string[], job: string): string =>
  lines.find((l) => new RegExp(`\\| (?:\\[[^\\]]*\\] )?${job} \\|`, "u").test(l)) ?? "";
const stateOf = (lines: readonly string[], job: string): string =>
  lineOf(lines, job).split(" | ")[2] ?? "";
const change = (job: string, from: string, to: string) => (lines: string[]) =>
  lines.map((l) => (l === lineOf(lines, job) ? l.replace(from, to) : l));
const below = (job: string, ...rows: string[]) => (lines: string[]) =>
  lines.flatMap((l) => (l === lineOf(lines, job) ? [l, ...rows] : [l]));
const rowXml = (file: string, job: string): string =>
  mainXml(file)
    .split("</w:tr>")
    .find((r) => r.includes(`>${job}<`)) ?? "";

describe.each(SAVES)("a table whose colours go with its states, $how", ({ flags }) => {
  it("a state typed over takes the fill and the look its new word has", async () => {
    const file = jobs();
    const said = await savedWith(file, change("Gutter", "Amber", "Red"), flags);
    const lines = await reopenedLines(file);
    expect(stateOf(lines, "Gutter")).toBe(RED);
    expect(stateOf(lines, "Fence")).toBe("[shaded F6B26B] Amber");
    expect(said).toContain('"Red" is shaded C0392B, as the row of "Drain" is');
  });

  it("the receipt names a row that says the state after the save too", async () => {
    const file = jobs();
    const edit = (lines: string[]) => change("Shed", "Green", "Amber")(change("Gutter", "Amber", "Red")(lines));
    expect(await savedWith(file, edit, flags)).toContain(
      '"Amber" is shaded F6B26B, as the row of "Fence" is',
    );
  });

  it("a state typed over a bold white one takes the plain words its new word has", async () => {
    const file = jobs();
    await savedWith(file, change("Porch", RED, "[shaded C0392B] [**Amber**]{colour FFFFFF}"), flags);
    expect(stateOf(await reopenedLines(file), "Porch")).toBe("[shaded F6B26B] Amber");
  });

  it("a row typed again under another keeps its state's colour", async () => {
    const file = jobs();
    await savedWith(
      file,
      (lines) =>
        below("Shed", "| Drain | Red | Order parts |")(
          lines.filter((l) => !l.includes("| Drain |")),
        ),
      flags,
    );
    const lines = await reopenedLines(file);
    expect(stateOf(lines, "Drain")).toBe(RED);
    expect(lines.findIndex((l) => l.includes("| Drain |"))).toBeGreaterThan(
      lines.findIndex((l) => l.includes("| Shed |")),
    );
  });

  it("a new row takes its state's colour, and none where no row has its state", async () => {
    const file = jobs();
    const said = await savedWith(
      file,
      below("Shed", "| Paint | Amber | Order parts |", "| Roof | Paused | Order parts |"),
      flags,
    );
    const lines = await reopenedLines(file);
    expect(stateOf(lines, "Paint")).toBe("[shaded F6B26B] Amber");
    expect(stateOf(lines, "Roof")).toBe("Paused");
    expect(said).toContain('"Paused" has no fill, since no other row of the table says it');
  });

  it("the words of a row typed with a state's fill take that state's look, not the row above's", async () => {
    const file = jobs();
    const rows = below("Shed", "| Paint | [shaded C0392B] Red | Order parts |", "| Roof | [shaded F6B26B] Paused | Order parts |");
    await savedWith(file, (lines) => change("Gutter", "[shaded F6B26B] Amber", "[shaded C0392B] Red")(rows(lines)), flags);
    const lines = await reopenedLines(file);
    expect(["Gutter", "Paint", "Roof"].map((job) => stateOf(lines, job))).toEqual([RED, RED, "[shaded F6B26B] Paused"]);
  });

  it("a fill the line gives a state stays the line's own", async () => {
    const file = jobs();
    const said = await savedWith(
      file,
      change("Gutter", "[shaded F6B26B] Amber", "[shaded 999999] Red"),
      flags,
    );
    expect(stateOf(await reopenedLines(file), "Gutter")).toContain("[shaded 999999]");
    expect(said).not.toContain("as the row of");
  });
});

it("a state typed over in a tracked save is Word's own cell change, the fill it had in it", async () => {
  const file = jobs();
  await savedWith(file, change("Gutter", "Amber", "Red"), ["--track"]);
  const props = /<w:tcPr>.*?<\/w:tcPr>(?=<w:p\b)/gu;
  const state = [...rowXml(file, "Gutter").matchAll(props)][1]?.[0] ?? "";
  expect(state).toMatch(
    /<w:shd [^>]*w:fill="C0392B"\/><w:tcPrChange [^>]*><w:tcPr>.*<w:shd [^>]*w:fill="F6B26B"\/><\/w:tcPr><\/w:tcPrChange>/u,
  );
});

it("a row that another author's pending change holds back takes no other row's colour with it", async () => {
  const tracked = jobs();
  await savedWith(tracked, change("Fence", "Amber", "Red"), ["--track", "--author", "First reader"]);
  // A folder of its own, whose saves are direct.
  const file = copied(tracked, "Works.docx");
  const edit = (lines: string[]) =>
    change("Gutter", "Amber", "Red")(change("Fence", "[**Red**]{colour FFFFFF}", "Green")(lines));
  const said = await savedWith(file, edit, ["--author", "Second reader"]);
  expect(said).toContain("Not written, and left in your files as you wrote them");
  expect(stateOf(bodyLines(file), "Gutter")).toBe(RED);
  expect(said).not.toContain('"Green" is shaded');
});

it("a state typed over another author's pending cell change keeps the cell's fill and says so", async () => {
  const file = jobs();
  await savedWith(file, change("Fence", "Amber", "Red"), ["--track", "--author", "First reader"]);
  const said = await savedWith(file, change("Fence", "[**Red**]{colour FFFFFF}", "Green"), [
    "--track",
    "--author",
    "Second reader",
  ]);
  expect(stateOf(bodyLines(file), "Fence")).toBe("[shaded C0392B] Green");
  expect(said).toContain(
    '"Green" keeps the fill its cell had, since First reader\'s change of it is pending',
  );
});

it("rows wholly in their state's colour take it in every cell", async () => {
  const wide = (job: string, state: string): string => {
    const fill = LOOKS[state]?.[0] ?? "";
    return cell(job, fill) + cell(state, fill) + cell("Order parts", fill);
  };
  const file = wordFile("Works.docx", table([HEAD, ...JOBS.map(([job, state]) => wide(job, state))]));
  await savedWith(file, change("Gutter", "Amber", "Green"), []);
  const line = lineOf(await reopenedLines(file), "Gutter");
  expect(line.match(/\[shaded 6AA84F\]/gu)).toHaveLength(3);
});

describe("a table whose colours go with no words", () => {
  it.each([
    ["stripes", (k: number) => (k % 2 === 0 ? "EEEEEE" : "")],
    ["one word in two fills", (k: number) => ["C0392B", "F6B26B", "3D85C6", "F6B26B", "6AA84F"][k] ?? ""],
  ])("%s stay as they are", async (_, fill) => {
    const rows = JOBS.map(([job, state], k) => [job, state, "Order parts"].map((t) => cell(t, fill(k))).join(""));
    const file = wordFile("Works.docx", table([HEAD, ...rows]));
    await runAo(["open", file], {});
    const was = lineOf(bodyLines(file), "Gutter");
    const said = await savedWith(file, change("Gutter", "Amber", "Red"), []);
    expect(lineOf(await reopenedLines(file), "Gutter").replace(/^\{\w+\}/u, "")).toBe(
      was.replace(/^\{\w+\}/u, "").replace("Amber", "Red"),
    );
    expect(said).not.toContain("as the row of");
  });
});
