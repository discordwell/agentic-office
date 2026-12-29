import { noted } from "@agentic-office/calls/pdf/testing/calls";
import { pdf, type Page } from "@agentic-office/calls/pdf/testing/pdf";
import { expect, test } from "vitest";
import { fill, opened, saved, type Folder } from "./testing/folder.ts";

const HIGH = 842;
const ruled = (...ls: (readonly [number, number, number, number])[]): string => ls.map(([a, b, c, d]) => `${a} ${HIGH - b} m ${c} ${HIGH - d} l S`).join(" ");
const boxed = (x: number, y: number, w: number, h: number): string => `${x} ${HIGH - y - h} ${w} ${h} re S`;
const at = (x: number, y: number, words: string, size = 10): NonNullable<Page["text"]>[number] => ({ at: [x, y], words, size });

/** A page that asks with no fields: two boxes in rows, six for a letter each, a column of a table, two squares and a high box under its words. */
const PAPER: Page = {
  drawn: `0 G 0.75 w ${ruled([72, 118, 432, 118], [72, 142, 432, 142], [72, 166, 432, 166], [72, 118, 72, 166], [172, 118, 172, 166], [432, 118, 432, 166])}
${ruled([72, 186, 292, 186], [72, 202, 292, 202], ...[72, 172, 192, 212, 232, 252, 272, 292].map((x) => [x, 186, x, 202] as const))}
${ruled(...[238, 254, 270, 286].map((y) => [72, y, 232, y] as const), ...[72, 172, 232].map((x) => [x, 238, x, 286] as const))}
${boxed(150, 313, 9, 9)} ${boxed(200, 313, 9, 9)} ${boxed(72, 360, 220, 60)}`,
  text: [at(76, 134, "Surname", 8), at(76, 158, "Street"), at(76, 198, "Code"), at(76, 250, "Item"), at(176, 250, "Rank"), at(76, 266, "Apples"), at(76, 282, "Pears"), at(76, 320, "Member?"), at(163, 320, "Yes"), at(213, 320, "No"), at(72, 355, "Other notes"), at(72, 460, "Kindly hand this in at the desk by the end of May.")],
};
interface Answer { readonly text: string; readonly box: readonly number[]; readonly size: number; readonly runs: readonly { readonly x: number; readonly y: number; readonly s: string }[] }
/** The answers a file has written into its pages, with places from the page's top. */
const answers = ({ bytes }: Folder): Answer[] =>
  [...Buffer.from(bytes).toString("latin1").matchAll(/\/AOAnswer <<([^>]*)>> BDC\n([\s\S]*?)\nEMC/gu)].map(([, props = "", drawn = ""]) => ({
    text: /\/ActualText \(([^)]*)\)/u.exec(props)?.[1] ?? "",
    box: (/\/BBox \[([^\]]*)\]/u.exec(props)?.[1] ?? "").split(" ").map(Number),
    size: Number(/([\d.]+) Tf/u.exec(drawn)?.[1]),
    runs: [...drawn.matchAll(/([\d.-]+) ([\d.-]+) Tm \(([^)]*)\) Tj/gu)].map((r) => ({ x: Number(r[1]), y: HIGH - Number(r[2]), s: r[3] ?? "" })),
  }));
const lines = (f: Folder): string[] => f.text("fields.md").split("\n").filter((l) => l.startsWith("{")).map((l) => l.replace(/^\{\w+\} /u, ""));

test("a page with no fields has a line for each place it prints for an answer, and a save writes the answer into the page, in the place, at the size of the page's words", async () => {
  const f = await opened(pdf([PAPER]));
  const s = await saved(f, { fields: fill({ Surname: "Thistle", Street: "12 Fern Lane, Upper Town", Code: "AB12CD", "Apples · Rank": "1", "Member? · Yes": "checked", "Other notes": "Mornings only." }) });
  expect(lines(f)).toEqual([
    "Surname [printed box]:",
    "Street [printed box]:",
    "Code [6 printed boxes, one character each]:",
    "Apples · Rank [printed box]:",
    "Pears · Rank [printed box]:",
    "Member? · Yes [printed square]: unchecked",
    "Member? · No [printed square]: unchecked",
    "Other notes [printed box]:",
  ]);
  const [name, street, code, rank, tick, other] = answers(s);
  expect([name, street, rank, other].map((a) => [a?.text, a?.size, a?.runs.length])).toEqual([["Thistle", 10, 1], ["12 Fern Lane, Upper Town", 10, 1], ["1", 10, 1], ["Mornings only.", 10, 1]]);
  // On the line of the words that ask, the answers of a column from one place on; the one asked for from above at the top of its box.
  expect([name, street, rank].map((a) => a?.runs[0]?.y)).toEqual([134, 158, 266]);
  expect([name?.runs[0]?.x, street?.runs[0]?.x, (other?.runs[0]?.y ?? 0) - 360]).toEqual([177, 177, expect.toSatisfy((down: number) => down > 7 && down < 20)]);
  expect(code?.runs.map((r) => [r.s, Math.floor((r.x - 172) / 20)])).toEqual([..."AB12CD"].map((c, k) => [c, k]));
  expect([tick?.text, tick?.runs[0]?.x]).toEqual(["X", expect.toSatisfy((x: number) => x > 150 && x < 159)]);
  expect([await noted(s.bytes), s.line("fields.md", "Surname"), s.line("fields.md", "Yes")]).toEqual([[], expect.stringMatching(/: Thistle$/u), expect.stringMatching(/: checked$/u)]);
});

test("an answer in the page is worded otherwise or taken out by its line, nothing of it stays in the file, and one longer than its place is refused", async () => {
  const first = await saved(await opened(pdf([PAPER])), { fields: fill({ Surname: "Vasterby", Street: "Brindlemoor" }) });
  const s = await saved(first, { fields: fill({ Surname: "Marrowfield", Street: "", Code: "ABCDEFGH", Pears: "2" }) });
  expect(answers(s).map((a) => a.text)).toEqual(["Marrowfield", "2"]);
  expect(["Vasterby", "Brindlemoor", "ABCDEFGH"].filter((w) => Buffer.from(s.bytes).includes(w))).toEqual([]);
  expect([s.said, s.line("fields.md", "Code")]).toEqual([expect.stringMatching(/Code: it takes at most 6 characters, and the value has 8/u), expect.stringMatching(/: ABCDEFGH$/u)]);
});

test("a long answer goes on in its box at a word's end, after a comma where that takes no line more", async () => {
  const asked = async (width: number, high: number, answer: string): Promise<string[]> => {
    const s = await saved(await opened(pdf([{ drawn: `0 G 0.75 w ${boxed(190, 200, width, high)}`, text: [at(72, 214, "Remarks")] }])), { fields: fill({ Remarks: answer }) });
    return answers(s)[0]?.runs.map((r) => r.s) ?? [];
  };
  expect((await asked(44, 60, "Noted: information, see p 4")).flatMap((l) => l.split(" "))).toEqual(["Noted:", "information,", "see", "p", "4"]);
  expect(await asked(150, 40, "14 Mill Row, Thornbury, by the old bridge")).toEqual(["14 Mill Row, Thornbury,", "by the old bridge"]);
});

test("where a signature allows no change to the pages the answer is typed on as a note, and the bytes that were signed stay in front", async () => {
  const signed = pdf([PAPER], {
    catalog: "/Perms << /UR3 {o0} >>",
    objects: ["<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Reference [<< /Type /SigRef /TransformMethod /UR3 /TransformParams << /Type /TransformParams /Annots [/Create /Delete /Modify] /V /2.2 >> >>] /ByteRange [0 10 20 10] /Contents <00> >>"],
  });
  const s = await saved(await opened(signed), { fields: fill({ Surname: "Vasterby" }) });
  expect([answers(s), await noted(s.bytes), Buffer.from(s.bytes).subarray(0, signed.length).equals(signed)]).toEqual([[], ["Vasterby"], true]);
  expect(s.said).toMatch(/Surname: "" → "Vasterby"; .*a note typed onto the page/u);
});

test("what a page draws is no place for an answer where nothing is asked in it: a bar beside a quoted line, a thick rule, a plan's walls and buildings, a box too low for a line", async () => {
  const cases: [string, string, Page["text"], string[]][] = [
    ["a bar beside a quoted line", "0.8 G 1.5 w 75 216 m 75 234 l S", [at(82, 620, "can you book the boathouse for the races?")], []],
    ["a thick rule under a heading", "0 G 6 w 540 690 m 72 690 l S", [at(72, 142, "Store", 14), at(72, 192, "Nine coils of rope and a spare anchor.")], []],
    ["a door and its swing, and two walls that meet", "0.8 w 200 500 m 230 500 l 230 516.6 216.6 530 200 530 c S 300 500 m 380 500 l 380 560 l S", [at(72, 242, "Level 2, landing stage")], []],
    ["a box too low for a line", `0.8 w ${boxed(160, 235, 140, 7)}`, [at(72, 242, "Marlinspike")], []],
    ["the buildings of a plan, though the box beside them that asks who checked it is one", `0.8 w ${boxed(40, 60, 530, 680)} ${boxed(80, 240, 150, 60)} ${boxed(300, 240, 110, 60)} ${boxed(330, 390, 160, 60)} ${boxed(80, 510, 50, 60)} ${boxed(400, 690, 60, 20)} ${boxed(460, 690, 90, 20)}`, [at(60, 85, "Block plan 1:500", 12), at(110, 230, "Chandlery, existing", 8), at(330, 230, "Net store", 8), at(360, 380, "Proposed slipway shed, 6.2 m", 8), at(100, 500, "Winch", 8), at(404, 704, "Checked", 8)], ["Checked [printed box]:"]],
    ["a box of thick rules and one with round corners are", "3 w 160 610 m 340 610 l S 340 610 m 340 640 l S 340 640 m 160 640 l S 160 640 m 160 610 l S 0.8 w 164 494 m 296 494 l 298.2 494 300 495.8 300 498 c 300 508 l 300 510.2 298.2 512 296 512 c 164 512 l 161.8 512 160 510.2 160 508 c 160 498 l 160 495.8 161.8 494 164 494 c h S", [at(72, 222, "Bosun"), at(72, 342, "Berth")], ["Bosun [printed box]:", "Berth [printed box]:"]],
  ];
  for (const [what, drawn, text, places] of cases) {
    expect([what, lines(await opened(pdf([{ drawn, ...(text === undefined ? {} : { text }) }])))]).toEqual([what, places]);
  }
});
