// ao check on a PDF's tick boxes and round buttons that a script filled: a tick the file holds and no box draws, and a
// group that shows another choice than the one it holds.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** What ao check says of `now`, against `old` where one is given, a line a finding. */
async function findings(now: Uint8Array, old: Uint8Array | null = null): Promise<string[]> {
  const against = old === null ? [] : ["--against", written("Yard hire, as it was.pdf", old)];
  const { text } = await runAo(["check", written("Yard hire.pdf", now), ...against], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const page = (words: string, boxes: string): string[] => [
  `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [${boxes}] >>`,
  stream("", words),
  "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
];
const line = (y: number, text: string): string => `BT /F1 11 Tf 100 ${y} Td (${text}) Tj ET`;
const BOX = "/Type /XObject /Sub#74ype /Form /BBox [0 0 12 12]";
/** 6 a box that is ticked, 7 one that is not. */
const LOOKS = [stream(BOX, "0 0 12 12 re S 2 2 m 10 10 l 2 10 m 10 2 l S"), stream(BOX, "0 0 12 12 re S")];

/** A form of two tick boxes, each with what is written of its value and its state. */
function ticks(tea: string, ferry: string, looks = "/AP << /N << /1 6 0 R /Off 7 0 R >> >>", blank?: string, tick = LOOKS[0] ?? ""): Uint8Array {
  const box = (name: string, y: number, set: string): string =>
    `<< /Type /Annot /Sub#74ype /Widget /P 3 0 R /FT /Btn /T (${name.toLowerCase()}) /F 4 /Re#63t [72 ${y - 2} 84 ${y + 10}] ${looks} ${set} >>`;
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [8 0 R 9 0 R] >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    ...page(`${line(700, "Tea at the yard")}\n${line(670, "Ferry back")}`, "8 0 R 9 0 R"),
    tick,
    blank === undefined ? (LOOKS[1] ?? "") : stream(BOX, blank),
    box("Tea", 700, tea),
    box("Ferry", 670, ferry),
  ]);
}
const OFF = "/V /Off /AS /Off";
const ON = "/V /1 /AS /1";

/** A group of two round buttons that holds `value`, with the state each button shows, and the /V a script gave each of its own. */
function days(value: string, sat: string, sun: string, form = "", own = ["", ""]): Uint8Array {
  const button = (name: string, y: number, state: string, more = ""): string =>
    `<< /Type /Annot /Sub#74ype /Widget /P 3 0 R /Parent 8 0 R /F 4 /Re#63t [72 ${y - 2} 84 ${y + 10}] /AP << /N << /${name} 6 0 R /Off 7 0 R >> >> /AS /${state} ${more} >>`;
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [8 0 R] FORM >> >>".replace("FORM", form),
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    ...page(`${line(700, "Saturday")}\n${line(670, "Sunday")}`, "9 0 R 10 0 R"),
    ...LOOKS,
    `<< /FT /Btn /Ff 49152 /T (day) /TU (Day) ${value} /Kids [9 0 R 10 0 R] >>`,
    button("sat", 700, sat, own[0]),
    button("sun", 670, sun, own[1]),
  ]);
}

describe("ao check on the ticks of a PDF's form", () => {
  it("names a tick the file holds and its box does not show, whatever name it was written by", async () => {
    const said = `- the form: "Tea at the yard" holds a tick, and its box shows none in many viewers. Set the value (/V) and the box's state (/AS) both to the name of the box's own drawing of a tick, here /1.`;
    for (const tea of ["/V /1 /AS /Off", "/V /1", "/V /Yes /AS /Yes", "/V (Yes) /AS /Off"]) {
      expect(await findings(ticks(tea, OFF), ticks(OFF, OFF))).toEqual([said]);
      expect(await findings(ticks(tea, OFF))).toEqual([said]);
    }
    expect(await findings(ticks("/V /Yes /AS /Yes", "/V /Yes"), ticks(OFF, OFF))).toEqual([
      `- the form: "Tea at the yard" and "Ferry back" hold a tick, and their boxes show none in many viewers. Set the value (/V) and the box's state (/AS) both to the name of the box's own drawing of a tick, here /1.`,
    ]);
    expect(await findings(ticks(ON, OFF, ""), ticks(OFF, OFF, ""))).toEqual([
      `- the form: "Tea at the yard" holds a tick, and its box shows none in many viewers. Give the box a drawing of its tick (/AP), and set its state (/AS) to that drawing's name.`,
    ]);
  });

  it("names a tick whose drawing writes a character that ZapfDingbats has no sign for, and none that writes a sign", async () => {
    const sign = (codes: string, more = ""): string =>
      stream(`${BOX} /Resources << /Font << /ZaDb << /Type /Font /Sub#74ype /Type1 /BaseFont /ZapfDingbats >> >> >>`, `/Tx BMC q BT 0 g /ZaDb 9 Tf 1 1.5 Td ${codes} Tj ET Q EMC ${more}`);
    const drawn = (tick: string): Uint8Array => ticks(ON, OFF, undefined, undefined, tick);
    expect(await findings(drawn(sign("<01>")), ticks(OFF, OFF))).toEqual([
      `- the form: the tick in "Tea at the yard" shows nothing in a viewer that draws the file's own looks, as Chrome does: its drawing writes a character that ZapfDingbats has no sign for. Put that drawing (/AP /N) back as the form had it, in the font the form had there, or write the sign by its code in ZapfDingbats, (4) for a tick and (8) for a cross.`,
    ]);
    for (const tick of [sign("(4)"), sign("<A8>"), sign("<01>", "2 2 m 10 10 l S")]) expect(await findings(drawn(tick), ticks(OFF, OFF))).toEqual([]);
    expect(await findings(drawn(sign("<01>")), drawn(sign("<01>")))).toEqual([]);
  });

  it("says nothing of ticks that show, of boxes left empty, and of what stood so before", async () => {
    expect(await findings(ticks(ON, OFF), ticks(OFF, OFF))).toEqual([]);
    expect(await findings(ticks(OFF, OFF), ticks(OFF, OFF))).toEqual([]);
    expect(await findings(ticks("/V (Off) /AS /Off", "/AS /1"))).toEqual([]);
    expect(await findings(ticks("/V /Yes /AS /Off", ON), ticks("/V /Yes /AS /Off", OFF))).toEqual([]);
  });

  it("names a group whose buttons show another choice than it holds", async () => {
    expect(await findings(days("/V /sun", "Off", "sun"), days("/V /sat", "sat", "Off"))).toEqual([]);
    expect(await findings(days("/V /sun", "sat", "Off"), days("/V /sat", "sat", "Off"))).toEqual([
      '- the form: "Day" holds the answer "Sunday" and shows "Saturday" ticked. Set the state (/AS) of the chosen button to its own name, and of each other one to /Off.',
    ]);
  });

  it("names a group that shows two choices ticked, as where every button is set to the answer's name", async () => {
    const was = days("/V /Off", "Off", "Off");
    expect(await findings(days("/V /sun", "sun", "sun"), was)).toEqual([
      '- the form: "Day" shows "Sunday" and "Saturday" ticked together in some viewers, those built on Poppler or MuPDF among them. Set the state (/AS) of each button that is not the answer to /Off: it has no drawing by the name it is set to now, /sun.',
    ]);
    expect(await findings(days("/V /sun", "sat", "sun"), was)).toEqual(['- the form: "Day" shows "Saturday" and "Sunday" ticked together. Set the state (/AS) of each button that is not the answer to /Off.']);
    expect(await findings(days("/V /sun", "sun", "sun"), days("/V /sun", "sun", "sun"))).toEqual([]);
  });

  it("names a box that is not ticked and is set to a name none of its drawings has, which some viewers draw ticked", async () => {
    expect(await findings(ticks(ON, "/V /No /AS /No"), ticks(OFF, OFF))).toEqual([
      '- the form: "Ferry back" shows a tick that the file does not hold in some viewers, those built on Poppler or MuPDF among them. Set the state (/AS) of each box that is not ticked to /Off: it has no drawing by the name it is set to now, /No.',
    ]);
    expect(await findings(ticks("/V /0 /AS /0", "/V /No /AS /No"), ticks(OFF, OFF))).toEqual([expect.stringMatching(/^- the form: "Tea at the yard" and "Ferry back" show a tick that the file does not hold in some viewers/u)]);
  });

  it("names a group whose answer is no name of a button, in a form that asks each viewer to draw it anew", async () => {
    const asks = "/NeedAppearances true";
    const empty = days("/V /Off", "Off", "Off", asks);
    const said = '- the form: the answer to "Day" shows no dot in some viewers, those built on Poppler among them. Set the value (/V) of the group to the name of its ticked button, here /sun, as a PDF name and not as a text string.';
    for (const value of ["/V (/sun)", "/V (sun)", ""]) {
      expect(await findings(days(value, "Off", "sun", asks), empty)).toEqual([said]);
      expect(await findings(days(value, "Off", "sun", asks))).toEqual([said]);
      expect(await findings(days(value, "Off", "sun"), empty)).toEqual([]);
    }
    expect(await findings(days("/V (/sun)", "Off", "sun", asks, ["/V /Off", "/V /sun"]), empty)).toEqual([said]);
    expect(await findings(days("/V /sun", "Off", "sun", asks, ["/V /Off", "/V /sun"]), empty)).toEqual([]);
    expect(await findings(days("/V (/sun)", "Off", "sun", asks), days("/V (/sun)", "Off", "sun", asks))).toEqual([]);
    expect(await findings(empty)).toEqual([]);
  });

  it("names every button that such groups have ticked, or says that the names are examples", async () => {
    const asked = (names: readonly string[]): Uint8Array => {
      const at = (k: number): number => 8 + 2 * k;
      return pdfBytes([
        `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${names.map((_, k) => `${at(k)} 0 R`).join(" ")}] /NeedAppearances true >> >>`,
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        ...page(line(700, "Which days suit you"), names.map((_, k) => `${at(k) + 1} 0 R`).join(" ")),
        ...LOOKS,
        ...names.flatMap((name, k) => [
          `<< /FT /Btn /Ff 49152 /T (week${k}) /TU (Week ${k + 1}) /V (${name}) /Kids [${at(k) + 1} 0 R] >>`,
          `<< /Sub#74ype /Widget /P 3 0 R /Parent ${at(k)} 0 R /F 4 /Re#63t [72 ${698 - 30 * k} 84 ${710 - 30 * k}] /AP << /N << /${name} 6 0 R /Off 7 0 R >> >> /AS /${name} >>`,
        ]),
      ]);
    };
    expect(await findings(asked(["sat", "sun", "none"]))).toEqual([expect.stringContaining("the name of its ticked button, here /sat or /sun or /none, as a PDF name")]);
    expect(await findings(asked(["sat", "sun", "mon", "tue", "none"]))).toEqual([expect.stringContaining("the name of its ticked button, as /sat or /sun, as a PDF name")]);
  });

  it("names a group whose answer is none of its buttons", async () => {
    expect(await findings(days("/V /mon", "Off", "Off"), days("/V /Off", "Off", "Off"))).toEqual([
      `- the form: "Day" holds a tick, and its box shows none in many viewers. Set the value (/V) and the box's state (/AS) both to the name of the box's own drawing of a tick, here /sat, /sun.`,
    ]);
  });
});

describe("ao check on a form whose boxes have a name for empty and one for ticked, and no Off", () => {
  const [empty, marked] = [["7 0 R", "6 0 R"], ["6 0 R", "6 0 R"]];
  const looks = ([no = "", yes = ""]: readonly string[]): string => `/AP << /N << /#E2#98#90 ${no} /#E2#98#92 ${yes} >> >>`;
  const as = (state: string): string => `/V /${state} /AS /${state}`;
  const bare = (tea: string, ferry: string, of: readonly string[]): Uint8Array => ticks(tea, ferry, looks(of), "0 0 m");
  const old = bare(OFF, OFF, empty);

  it("names a tick under the name of the empty box, as a script takes the first of the two", async () => {
    expect(await findings(bare(as("#E2#98#90"), OFF, marked), old)).toEqual([
      `- the form: "Tea at the yard" is ticked under the name /☐, which the form as it was gives its empty box, so where the answers are taken out of the file it reads as not ticked. Tick it under /☒, the form's own name for a ticked box: value (/V), state (/AS) and the drawing of that name (/AP /N) as it was.`,
    ]);
    expect(await findings(bare(as("#E2#98#92"), OFF, empty), old)).toEqual([]);
  });

  it("asks for the ticked box's name where a script drew its tick under the other one, took this one out, and set no state", async () => {
    const drawn = (tea: string): Uint8Array => ticks(tea, OFF, "/AP << /N << /#E2#98#90 6 0 R /Off 7 0 R >> >>", "0 0 m");
    for (const tea of ["/V /#E2#98#90 /AS /Off", "/V (Yes) /AS /Off"])
      expect(await findings(drawn(tea), old)).toEqual([
        `- the form: "Tea at the yard" holds a tick, and its box shows none in many viewers. Set the value (/V) and the box's state (/AS) both to /☒, the form's own name for a ticked box, and put the drawing of that name (/AP /N) back as it was.`,
      ]);
    expect(await findings(bare(as("#E2#98#92"), OFF, empty), old)).toEqual([]);
  });
});
