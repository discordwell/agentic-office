// ao check on ticks a PDF sets in a sign font under the encoding of a font of letters, which viewers built on Poppler
// leave out: named in a field's look and on the page itself, and not where the font keeps its own codes.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

interface Signs {
  /** The /Encoding of ZapfDingbats, as the file writes it. */
  readonly encoding?: string;
  readonly print?: string;
  readonly ticked?: boolean;
  readonly redrawn?: boolean;
  /** The form's own list of fonts: what it holds beside Helvetica, and whether it is an object apart. */
  readonly list?: { readonly more: string; readonly apart: boolean };
}
const WIN = "/WinAnsiEncoding";

/** A page with a tick box of a form, and what it prints beside it in the sign font G. */
function berth({ encoding = "", print = "", ticked = false, redrawn = false, list }: Signs): string {
  const fonts = "/Resources << /Font << /F 5 0 R /G 6 0 R >> >>";
  const own = `<< /F 5 0 R${list?.more ?? ""} >>`;
  const resources = list === undefined ? "" : ` /DR << /Font ${list.apart ? "10 0 R" : own} >>`;
  return written(
    "Berth.pdf",
    pdfBytes([
      `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [7 0 R]${redrawn ? " /NeedAppearances true" : ""}${resources} >> >>`,
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R ${fonts} /Annots [7 0 R] >>`,
      stream("", `${words(72, 100, "Shore power")}\n${print}`),
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      `<< /Type /Font /Sub#74ype /Type1 /BaseFont /ZapfDingbats${encoding === "" ? "" : ` /Encoding ${encoding}`} >>`,
      `<< /Type /Annot /Sub#74ype /Widget /P 3 0 R /FT /Btn /T (power) /TU (Shore power) /V /${ticked ? "Yes" : "Off"} /AS /${ticked ? "Yes" : "Off"} /Re#63t [160 686 174 700] /F 4 /AP << /N << /Yes 8 0 R /Off 9 0 R >> >> >>`,
      stream(`/Type /XObject /Sub#74ype /Form /BBox [0 0 14 14] ${fonts}`, "BT /G 12 Tf 2 3 Td (4) Tj ET"),
      stream(`/Type /XObject /Sub#74ype /Form /BBox [0 0 14 14] ${fonts}`, ""),
      own,
      `<< /Type /Font /Sub#74ype /Type1 /BaseFont /ZapfDingbats /Encoding ${WIN} >>`,
    ]),
  );
}

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const said = (where: string): string =>
  `- the file: the ticks or signs ${where} do not show in viewers built on Poppler, such as Evince and Okular: their font, /ZapfDingbats, is given the encoding of a font of letters. Once they are set, take /Encoding out of the dictionary of that font.`;
const TICK = "BT /G 12 Tf 200 689 Td (4) Tj ET";

it("names a tick in a box, and one printed on the page, whose font has the encoding of letters", async () => {
  expect(await findings(berth({ encoding: WIN, ticked: true }), berth({}))).toEqual([said('in the form\'s "Shore power"')]);
  expect(await findings(berth({ encoding: `<< /Type /Encoding /BaseEncoding ${WIN} >>`, print: TICK }))).toEqual([said("on page 1")]);
});

it("says nothing where the font keeps its own codes or names each sign, or no sign is set in it", async () => {
  expect(await findings(berth({ ticked: true, print: TICK }))).toEqual([]);
  expect(await findings(berth({ encoding: `<< /BaseEncoding ${WIN} /Differences [52 /a20] >>`, ticked: true }))).toEqual([]);
  expect(await findings(berth({ encoding: WIN }))).toEqual([]);
});

it("says nothing of a tick that such a viewer draws anew, or that stood so before", async () => {
  expect(await findings(berth({ encoding: WIN, ticked: true, redrawn: true }))).toEqual([]);
  expect(await findings(berth({ encoding: WIN, ticked: true, print: TICK }), berth({ encoding: WIN, ticked: true, print: TICK }))).toEqual([]);
});

it("names the ticks of a form drawn anew that has no font for them in a list of its own, or one encoded as letters", async () => {
  const form = (more: string, apart: boolean, ticked = true): string => berth({ ticked, redrawn: true, list: { more, apart } });
  const lost = `- the form: the tick in "Shore power" does not show in viewers built on Poppler, such as Evince and Okular: they draw this form anew (/NeedAppearances), and it`;
  const absent = `${lost} has no font for a tick, /ZaDb, among its fonts. Put ZapfDingbats among the form's fonts (/AcroForm /DR /Font) as /ZaDb, with no /Encoding, and leave the ticks' own drawings (/AP) as they are.`;
  const encoded = `${lost} gives its font for ticks, /ZaDb, the encoding of a font of letters. Take /Encoding out of /ZaDb among the form's fonts (/AcroForm /DR /Font).`;
  expect(await findings(form("", true), form("", true, false))).toEqual([absent]);
  expect(await findings(form(" /ZaDb 11 0 R", false), form("", false, false))).toEqual([encoded]);
  // Poppler adds the font to a list within /DR; one that holds it is right; a tick that was there is no one's work.
  for (const [more, apart] of [["", false], [" /ZaDb 6 0 R", true], [" /ZaDb 6 0 R", false]] as const) expect(await findings(form(more, apart), form("", true, false))).toEqual([]);
  expect(await findings(form("", true), form("", true))).toEqual([]);
});

interface Tide {
  readonly apart?: boolean;
  readonly redrawn?: boolean;
  readonly more?: string;
  readonly listed?: string;
  readonly typed?: boolean;
  readonly drawn?: boolean;
}

/** A form that is drawn anew, with a drop-down whose words are set in the font `of`, and a list of fonts in an object of its own or within /DR. */
function tide(chosen: string, of: string, { apart = true, redrawn = true, more = "", listed = "(Ebb) (Flood)", typed = false, drawn = true }: Tide = {}): string {
  const own = `<< /F 5 0 R${more} >>`;
  const look = "/Type /XObject /Sub#74ype /Form /BBox [0 0 90 14] /Resources << /Font << /F 5 0 R /Helv 5 0 R >> >>";
  return written(
    "Tide.pdf",
    pdfBytes([
      `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R]${redrawn ? " /NeedAppearances true" : ""} /DR << /Font ${apart ? "8 0 R" : own} >> >> >>`,
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [6 0 R] >>",
      stream("", words(72, 100, "Tide")),
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      `<< /Sub#74ype /Widget /P 3 0 R /FT /Ch /Ff ${typed ? 393216 : 131072} /Opt [${listed}] /T (tide) /TU (Tide) /V (${chosen}) /DA (/${of} 10 Tf 0 g) /Re#63t [160 686 250 700] /F 4${drawn ? " /AP << /N 7 0 R >>" : ""} >>`,
      stream(look, chosen === "" ? "" : `BT /${of} 10 Tf 2 3 Td (${chosen}) Tj ET`),
      own,
    ]),
  );
}

it("names the answers of a form drawn anew whose font is not in the form's own list", async () => {
  const blank = tide("", "F");
  const lost = `- the form: the answer in "Tide" does not show in viewers built on Poppler, such as Evince and Okular: they draw this form anew (/NeedAppearances), and /Helv, which its /DA names, is not among its fonts. Put that font among the form's fonts (/AcroForm /DR /Font) under that name, or name in /DA the one that stood there.`;
  expect(await findings(tide("Flood", "Helv"), blank)).toEqual([lost]);
  // In the form's own font, with that font listed, in a list Poppler adds to, in a form not drawn anew, or as it stood.
  for (const now of [tide("Flood", "F"), tide("Flood", "Helv", { more: " /Helv 5 0 R" }), tide("Flood", "Helv", { apart: false }), tide("Flood", "Helv", { redrawn: false })]) expect(await findings(now, blank)).toEqual([]);
  expect(await findings(tide("Flood", "Helv"), tide("Flood", "Helv"))).toEqual([]);
});

it("names a drop-down's answer that a form drawn anew finds among no choices, as its list holds it in other bytes", async () => {
  const utf16 = (t: string): string => `<FEFF${Buffer.from(t, "utf16le").swap16().toString("hex").toUpperCase()}>`;
  const listed = `${utf16("Ebb")} ${utf16("Flood")}`;
  const blank = tide("", "F", { listed });
  const lost = `- the form: the answer in "Tide" does not show in viewers built on Poppler, such as Evince and Okular: they draw this form anew (/NeedAppearances) and find it among no choices, as /Opt holds the same words in other bytes. Fill it as you did, which writes its look (/AP) too, and after that set its /V to the choice itself as /Opt holds it`;
  expect(await findings(tide("Flood", "F", { listed }), blank)).toEqual([`${lost} (pypdf: field[NameObject("/V")] = next(o for o in field["/Opt"] if o == answer)).`]);
  // A choice listed with the code it stands for is an array there, which that line of a script does not find.
  const coded = `[${utf16("F")} ${utf16("Flood")}]`;
  expect(await findings(tide("F", "F", { listed: coded }), tide("", "F", { listed: coded }))).toEqual([`${lost}.`]);
  // One that a script gave its value alone, with no look, is not told to be filled as it was.
  const bare = tide("Flood", "F", { listed, drawn: false });
  expect((await findings(bare, blank)).at(-1)).toContain("in other bytes. Write its look (/AP) too, and after that set its /V to the choice itself as /Opt holds it");
  // In the list's own bytes, in a form that is not drawn anew, or as it stood.
  for (const now of [tide("Flood", "F"), tide("Flood", "F", { listed, redrawn: false })]) expect(await findings(now, blank)).toEqual([]);
  expect(await findings(tide("Flood", "F", { listed }), tide("Flood", "F", { listed }))).toEqual([]);
});

it("names a drop-down's answer that is none of its choices", async () => {
  const plain = { redrawn: false };
  const blank = tide("", "F", plain);
  expect(await findings(tide("Slack water", "F", plain), blank)).toEqual([
    `- the form: "Tide" holds "Slack water", which is none of its choices ("Ebb" and "Flood"). Take the one that is meant, in the form's own words, or leave it empty and say in your reply that the form has none that fits.`,
  ]);
  const months = ["January", "February", "March", "April", "May", "June", "July"];
  const listed = months.map((m) => `(${m})`).join(" ");
  expect(await findings(tide("Spring", "F", { ...plain, listed }), tide("", "F", { ...plain, listed }))).toEqual([expect.stringContaining(`none of its 7 choices ("January", "February", "March" and 4 more)`)]);
  // One of them, one where any word may be typed, what a choice shows in place of its code, another case of letters, and one that stood so.
  for (const now of [tide("Flood", "F", plain), tide("Slack water", "F", { ...plain, typed: true }), tide("Flood", "F", { ...plain, listed: "[(E) (Ebb)] [(F) (Flood)]" }), tide("flood", "F", plain)]) expect(await findings(now, blank)).toEqual([]);
  expect(await findings(tide("Slack water", "F", plain), tide("Slack water", "F", plain))).toEqual([]);
});
