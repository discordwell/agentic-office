// Words typed at the edge of a span, beside a run whose look no line shows, such as capitals or letter spacing: they
// take the look of the side the line writes them in, and the space beside them stays as it was.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BOLD = "<w:b/>";
const UNDER = '<w:u w:val="single"/>';
const CAPS = "<w:caps/>";
const WIDE = '<w:spacing w:val="40"/>';
const YELLOW = '<w:highlight w:val="yellow"/>';
type Run = readonly [text: string, props: string];

const run = ([text, props]: Run): string =>
  `<w:r>${props === "" ? "" : `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (runs: readonly Run[]): string => `<w:p>${runs.map(run).join("")}</w:p>`;
const table = (cell: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${[
    cell,
    para([["Left as it is.", ""]]),
  ]
    .map((c) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${c}</w:tc>`)
    .join("")}</w:tr></w:tbl>`;

/** The runs of the paragraph that starts with "alder" once every change is accepted, those of one look as one. */
function runsOf(file: string): Run[] {
  const xml = mainXml(file).replace(/<w:del .*?<\/w:del>|<w:rPrChange.*?<\/w:rPrChange>/gsu, "");
  const p = xml.split("</w:p>").find((x) => x.includes("alder")) ?? "";
  const out: [string, string][] = [];
  for (const [r] of p.matchAll(/<w:r>.*?<\/w:r>/gsu)) {
    const text = [...r.matchAll(/<w:t[^>]*>([^<]*)</gu)].map((m) => m[1]).join("");
    const props = (/<w:rPr>(.*?)<\/w:rPr>/u.exec(r)?.[1] ?? "").replace('<w:u w:val="none"/>', "");
    const last = out.at(-1);
    if (last !== undefined && last[1] === props) last[0] += text;
    else out.push([text, props]);
  }
  return out;
}

async function typed(blocks: string, was: string, now: string, args: readonly string[]) {
  const file = wordFile("Trees.docx", `${para([["Trees by the road.", ""]])}${blocks}`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) => {
    expect(lines.join("\n")).toContain(was);
    return lines.map((l) => l.replace(was, now));
  });
  const saved = await runAo(["save", file, ...args], {});
  expect(saved.exit, saved.text).toBe(0);
  return { runs: runsOf(file), text: saved.text };
}

const CASES: readonly (readonly [string, Run[], string, string, Run[]])[] = [
  [
    "at the end of a span",
    [
      ["alder birch", UNDER],
      [" cedar", CAPS],
    ],
    "<u>alder birch</u> cedar",
    "<u>alder birch elder</u> cedar",
    [
      ["alder birch elder", UNDER],
      [" cedar", CAPS],
    ],
  ],
  [
    "at the end of a span that is a list",
    [
      ["alder, birch", UNDER],
      [", cedar", WIDE],
    ],
    "<u>alder, birch</u>, cedar",
    "<u>alder, birch, elder</u>, cedar",
    [
      ["alder, birch, elder", UNDER],
      [", cedar", WIDE],
    ],
  ],
  [
    "right before a span",
    [
      ["alder birch", CAPS],
      [" cedar", UNDER],
    ],
    "alder birch<u> cedar</u>",
    "alder birch elder<u> cedar</u>",
    [
      ["alder birch elder", CAPS],
      [" cedar", UNDER],
    ],
  ],
  [
    "at the start of a span",
    [
      ["alder birch ", CAPS],
      ["cedar", WIDE + UNDER],
    ],
    "alder birch <u>cedar</u>",
    "alder birch <u>elder cedar</u>",
    [
      ["alder birch ", CAPS],
      ["elder cedar", WIDE + UNDER],
    ],
  ],
  [
    "on both sides of a span's end",
    [
      ["alder birch", UNDER],
      [" cedar", CAPS],
    ],
    "<u>alder birch</u> cedar",
    "<u>alder birch elder</u> fir cedar",
    [
      ["alder birch elder", UNDER],
      [" fir cedar", CAPS],
    ],
  ],
  [
    "before bold words whose run starts with the space",
    [
      ["alder birch", ""],
      [" cedar", BOLD],
    ],
    "alder birch **cedar**",
    "alder birch elder **cedar**",
    [
      ["alder birch elder", ""],
      [" cedar", BOLD],
    ],
  ],
  [
    "after bold words whose run ends with the space",
    [
      ["alder birch ", BOLD],
      ["cedar", WIDE],
    ],
    "**alder birch** cedar",
    "**alder birch** elder cedar",
    [
      ["alder birch ", BOLD],
      ["elder cedar", WIDE],
    ],
  ],
  [
    "at the end of highlighted words",
    [
      ["alder birch", YELLOW],
      [" cedar", CAPS],
    ],
    "[alder birch]{highlight yellow} cedar",
    "[alder birch elder]{highlight yellow} cedar",
    [
      ["alder birch elder", YELLOW],
      [" cedar", CAPS],
    ],
  ],
  [
    "at the start of highlighted words",
    [
      ["alder birch ", CAPS],
      ["cedar", WIDE + YELLOW],
    ],
    "alder birch [cedar]{highlight yellow}",
    "alder birch [elder cedar]{highlight yellow}",
    [
      ["alder birch ", CAPS],
      ["elder cedar", WIDE + YELLOW],
    ],
  ],
];

describe.each([
  ["direct", []],
  ["tracked", ["--track"]],
] as const)("words typed, %s,", (_, args) => {
  it.each(CASES)("%s take its look alone", async (_name, runs, was, now, want) => {
    const got = await typed(para(runs), was, now, args);
    expect(got.runs).toEqual(want);
    expect(got.text).not.toMatch(/^- .* made /mu);
  });

  it("at the end of a span in a table's cell take its look alone", async () => {
    const [, runs = [], was = "", now = "", want] = CASES[0] ?? [];
    const got = await typed(table(para(runs)), was, now, args);
    expect(got.runs).toEqual(want);
  });
});
