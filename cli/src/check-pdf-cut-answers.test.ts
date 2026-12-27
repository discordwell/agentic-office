// ao check on a filled form whose field cuts an answer off at its end: named with what its box has room for, several
// lines of the same letters where it is high enough, smaller letters where it holds one line, and more room or a page of
// its own where only letters too small to read would show it.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const LONG = "Moor at the north quay after four and ask for the harbour hand";
/** Shows whole on one line of 150 points in letters of 7. */
const SHORTER = "Moor at the north quay after four and ask";

interface Field {
  readonly name: string;
  readonly high: number;
  readonly answer: string;
  readonly several?: boolean;
  readonly wide?: number;
  /** How wide the box was that its look was drawn for, where that is another. */
  readonly drawn?: number;
  /** The size of its letters, where that is not 10 points. */
  readonly size?: number;
  /** How many cells it has, one for each character. */
  readonly cells?: number;
  /** How many characters it takes, with no cells for them. */
  readonly most?: number;
  /** The size it asks for, where its look is drawn in another. */
  readonly asks?: number;
  /** Whether a script gave it its value alone, with no look. */
  readonly bare?: boolean;
}

/** A form of these fields, 150 points wide or as each says, each with its answer drawn on one line in letters of 10 points. */
function form(...fields: readonly Field[]): string {
  return formOf("", fields);
}

function formOf(more: string, fields: readonly Field[]): string {
  const at = (i: number): string => `${6 + 2 * i} 0 R`;
  const all = fields.map((_, i) => at(i)).join(" ");
  return written(
    "Berth.pdf",
    pdfBytes([
      `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${all}] /DR << /Font << /F 5 0 R >> >>${more} >> >>`,
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [${all}] >>`,
      stream("", words(72, 60, "Berth form")),
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      ...fields.flatMap(({ name, high, answer, several = false, wide = 150, drawn = wide, size = 10, asks = size, cells, most = cells, bare = false }, i) => {
        const y = 600 - 100 * i;
        return [
          `<< /Sub#74ype /Widget /P 3 0 R /FT /Tx /T (${name}) /TU (${name}) /V (${answer}) /Ff ${several ? 4096 : cells === undefined ? 0 : 1 << 24}${most === undefined ? "" : ` /MaxLen ${most}`} /DA (/F ${asks} Tf 0 g) /Re#63t [200 ${y} ${200 + wide} ${y + high}] /F 4${bare ? "" : ` /AP << /N ${7 + 2 * i} 0 R >>`} >>`,
          stream(`/Type /XObject /Sub#74ype /Form /BBox [0 0 ${drawn} ${high}] /Resources << /Font << /F 5 0 R >> >>`, `/Tx BMC BT /F ${size} Tf 2 ${high - 12} Td (${answer}) Tj ET EMC`),
        ];
      }),
    ]),
  );
}

async function findings(file: string, old?: string): Promise<string[]> {
  return (await runAo(["check", file, ...(old === undefined ? [] : ["--against", old])], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
}

const CUT = `- the form: the end of "Moor at the north quay after fo…" is cut off in its field`;

it("lets a cut answer run on several lines at its size where the box is high enough", async () => {
  expect(await findings(form({ name: "Remarks", high: 52, answer: LONG }))).toEqual([
    `${CUT} "Remarks". Let it run on several lines in letters of this size, as its box is high enough (a field runs on several lines once its multiline flag is set, 4096 in /Ff).`,
  ]);
  const [set] = await findings(form({ name: "Remarks", high: 52, answer: LONG, several: true }));
  expect(set).not.toContain("flag");
});

it("names an answer with no look yet that has no room in its box, beside what it lacks", async () => {
  const day = (wide: number, asks = 10): Field => ({ name: "Day of the visit", high: 16, wide, answer: "04/08/2026", bare: true, asks });
  const unseen = `"Day of the visit" holds "04/08/2026" and shows nothing in many viewers`;
  const [first, second, ...more] = await findings(form(day(22)));
  expect(more).toEqual([]);
  expect([first, second].join("\n")).toContain(unseen);
  expect([first, second].join("\n")).toMatch(/the form: "04\/08\/2026" has no room in its field "Day of the visit" once it is drawn there\. Let it have a wider box/u);
  // In a box that holds it, and in one whose viewer is to choose the size.
  for (const f of [day(80), day(22, 0)]) expect(await findings(form(f))).toEqual([expect.stringContaining(unseen)]);
});

it("asks for smaller letters only where the box is one line high, or holds too few lines", async () => {
  expect(await findings(form({ name: "Remarks", high: 16, answer: SHORTER }))).toEqual([`${CUT} "Remarks". Let it stand in smaller letters, as its box is one line high.`]);
  const [few] = await findings(form({ name: "Remarks", high: 30, answer: `${LONG} or for the warden` }));
  expect(few).toContain("Let it run on several lines, in letters small enough for them (");
});

it("asks for the printed room or a page of its own where a text would show whole in letters under six points only", async () => {
  const page = "Let it have all the room printed for it, or carry it on on a page of its own and say so in the box: in this box only letters under 6 points show it whole. Set a box before its answer is written.";
  expect(await findings(form({ name: "Remarks", high: 16, answer: LONG }))).toEqual([`${CUT} "Remarks". ${page}`]);
  expect(await findings(form({ name: "Remarks", high: 30, answer: [LONG, LONG, LONG, LONG].join(" and ") }))).toEqual([`${CUT} "Remarks". ${page}`]);
});

it("tells the boxes of several cut answers apart, and says nothing of one that shows whole", async () => {
  const [said, ...more] = await findings(form({ name: "Remarks", high: 52, answer: LONG }, { name: "Skipper", high: 16, answer: SHORTER }, { name: "Boat", high: 16, answer: "Tern" }));
  expect(more).toEqual([]);
  expect(said).toContain('2 answers are cut off at the end of their fields ("Remarks" and "Skipper")');
  expect(said).toContain('Let "Remarks" run on several lines in letters of this size, as its box is high enough (a field runs on several lines once its multiline flag is set, 4096 in /Ff); "Skipper" stand in smaller letters, as its box is one line high.');
  expect(await findings(form({ name: "Boat", high: 16, answer: "Tern" }))).toEqual([]);
});

it("asks for a wider box where only letters that nobody reads would show the answer whole", async () => {
  expect(await findings(form({ name: "Day of the visit", high: 16, wide: 22, answer: "04/08/2026" }))).toEqual([
    '- the form: the end of "04/08/2026" is cut off in its field "Day of the visit". Let it have a wider box (/Re\u0063t), as far as the room printed for it goes: in this one only letters under 6 points show it whole. Set a box before its answer is written.',
  ]);
  const [both] = await findings(form({ name: "Day of the visit", high: 16, wide: 22, answer: "04/08/2026" }, { name: "Next visit", high: 16, wide: 22, answer: "11/08/2026" }));
  expect(both).toContain('Let "Day of the visit" and "Next visit" have wider boxes (/Re\u0063t), as far as the room printed for them goes: in these only letters under 6 points show them whole. Set a box before its answer is written.');
});

it("goes by what viewers draw where the form asks for its fields to be drawn anew", async () => {
  const anew = (field: Field): Promise<string[]> => findings(formOf(" /NeedAppearances true", [field]));
  const [several, short] = [{ name: "Remarks", high: 52, answer: LONG, several: true }, { name: "Remarks", high: 16, answer: SHORTER }];
  // A viewer runs the one on several lines, and makes the letters of the other as small as they must be.
  expect(await anew(several)).toEqual([]);
  expect(await anew({ ...short, asks: 0 })).toEqual([]);
  for (const f of [several, { ...short, asks: 0 }]) expect(await findings(form(f))).toHaveLength(1);
  // It cuts one whose field asks for larger letters than the look has.
  const small = "Let it stand in smaller letters, as its box is one line high (the size in /DA, by which viewers draw this form anew).";
  expect(await anew(short)).toEqual([`${CUT} "Remarks". ${small}`]);
  expect(await anew({ ...short, size: 7, asks: 10 })).toEqual([`${CUT} "Remarks". ${small}`]);
  expect(await findings(form({ ...short, size: 7, asks: 10 }))).toEqual([]);
});

it("names an answer whose look was drawn for a box of another shape, and not its end as cut off", async () => {
  const day = { name: "Day of the visit", high: 16, wide: 110, drawn: 22, answer: "04/08/2026" };
  const again = "Write the answer once more now that the box has its size, so that its look is drawn for it (pypdf: update_page_form_field_values, after the box is set).";
  expect(await findings(form(day))).toEqual([
    `- the form: the answer "04/08/2026" in "Day of the visit" is drawn stretched, its letters 5.0 times as wide as they should be: its look (/AP) was drawn for a box of another shape. ${again}`,
  ]);
  // Where the form asks to be drawn anew, only what shows the stored look stretches it.
  expect(await findings(formOf(" /NeedAppearances true", [day]))).toEqual([
    `- the form: the answer "04/08/2026" in "Day of the visit" is drawn stretched, in programs that show the look the file holds, as Ghostscript does, its letters 5.0 times as wide as they should be: its look (/AP) was drawn for a box of another shape. ${again}`,
  ]);
  const [both, ...more] = await findings(form(day, { ...day, name: "Next visit", answer: "11/08/2026" }));
  expect(more).toEqual([]);
  expect(both).toContain('2 answers ("Day of the visit" and "Next visit") are drawn stretched, the letters of "04/08/2026" 5.0 times as wide');
  expect(await findings(form({ ...day, drawn: 100 }))).toEqual([]);
});

it("names answers in letters too small to read where the form has larger ones, and those that its boxes hold at its own size", async () => {
  const boat = { name: "Boat", high: 16, answer: "Heron" };
  const place = { name: "Place", high: 16, answer: SHORTER };
  const [empty, tiny] = [
    [boat, place].map((f) => ({ ...f, answer: "" })),
    [boat, place].map((f) => ({ ...f, size: 5 })),
  ];
  const seen = "in letters of 5 pt, which hardly anybody reads, where the form has 10 pt. Set";
  expect(await findings(form(...tiny), form(...empty))).toEqual([
    `- the form: 2 answers are ${seen} "Boat" at 10 pt again, which its box holds; let "Place" have a wider box on the page, as far as the room printed for it goes, before its answer is written.`,
  ]);
  expect(await findings(form({ ...boat, size: 5 }), form({ ...boat, answer: "" }))).toEqual([`- the form: the answer in "Boat" is ${seen} it at 10 pt again, which its box holds.`]);
  // Letters that read, a form whose own are as small, an answer that stood so, and one that no larger size would show whole.
  expect(await findings(form({ ...boat, size: 7 }), form({ ...boat, answer: "" }))).toEqual([]);
  expect(await findings(form({ ...boat, size: 5 }), form({ ...boat, answer: "", size: 5 }))).toEqual([]);
  expect(await findings(form(boat, { ...place, size: 5 }), form({ ...boat, answer: "" }, { ...place, size: 5 }))).toEqual([]);
  expect(await findings(form({ ...place, size: 5 }), form({ ...place, answer: "" }))).toEqual([]);
});

it("names an answer with more characters than its field has cells, and one that fits without the signs in it", async () => {
  const sort = { name: "Sort code", high: 16, cells: 6, answer: "12-34-56" };
  const tag = { name: "Boat tag", high: 16, cells: 4, answer: "HERON" };
  const empty = form({ ...sort, answer: "" }, { ...tag, answer: "" });
  expect(await findings(form(sort, { ...tag, answer: "" }), empty)).toEqual([
    `- the form: "Sort code" has 6 cells, one for each character, and its answer "12-34-56" has 8: the last 2 ("56") have no cell. Write "123456", without the signs between.`,
  ]);
  expect(await findings(form({ ...sort, answer: "" }, tag), empty)).toEqual([
    `- the form: "Boat tag" has 4 cells, one for each character, and its answer "HERON" has 5: the last ("N") has no cell. Give one of at most 4 characters, or say in your reply that the form has no room for it.`,
  ]);
  expect(await findings(form(sort, tag), empty)).toEqual([
    `- the form: 2 answers have more characters than their fields have cells: "Sort code" has 6 cells, and its answer "12-34-56" has 8; "Boat tag" has 4 cells, and its answer "HERON" has 5. Write "123456", without the signs between; "Boat tag": give one of at most 4 characters, or say in your reply that the form has no room for it.`,
  ]);
  // One that fills its cells, one of a field without them, and one that stood so.
  expect(await findings(form({ ...sort, answer: "123456" }, { name: "Boat tag", high: 16, answer: "HERON" }), empty)).toEqual([]);
  expect(await findings(form(sort, tag), form(sort, tag))).toEqual([]);
});

it("names an answer longer than its field takes, and none that fits or that stood there", async () => {
  const initial = { name: "Middle initial", high: 16, most: 1, answer: "Odalys" };
  const empty = form({ ...initial, answer: "" });
  expect(await findings(form(initial), empty)).toEqual([
    `- the form: "Middle initial" takes 1 character at most, and its answer "Odalys" has 6. Give one that fits, as an initial for a name, or say in your reply that the form has no room for it.`,
  ]);
  expect(await findings(form({ ...initial, answer: "O" }), empty)).toEqual([]);
  expect(await findings(form({ ...initial, name: "Mooring", most: 12, answer: "At the north quay" }), empty)).toEqual([
    `- the form: "Mooring" takes 12 characters at most, and its answer "At the north quay" has 17. Give one that fits, or say in your reply that the form has no room for it.`,
  ]);
  expect(await findings(form(initial), form(initial, { name: "Berth", high: 16, answer: "4" }))).not.toContainEqual(expect.stringContaining("at most"));
});
