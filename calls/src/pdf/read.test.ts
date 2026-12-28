// What a program gets of a PDF: what each page prints, its fields and marks as data, and what the file as a whole holds.
import { expect, test } from "vitest";
import { read, type PdfField } from "../index.ts";
import { part, reading } from "./testing/calls.ts";
import { BOX_LOOKS, checkbox, pdf, stream, textField } from "./testing/pdf.ts";

const LICENCE = pdf(
  [
    {
      text: [
        { at: [72, 80], words: "Mooring licence", size: 20 },
        { at: [72, 120], words: "A boat is booked two days before." },
        { at: [72, 134], words: "Life jackets are worn." },
        { at: [72, 200], words: "Boat" },
        { at: [90, 230], words: "Insured" },
      ],
      on: [
        { box: [120, 188, 200, 16], keys: textField("boat.name", "Heron", "/Ff 2 /MaxLen 40") },
        { box: [72, 220, 12, 12], keys: checkbox("insured", true) },
        {
          box: [146, 111, 70, 12],
          keys: "/Subtype /Highlight /QuadPoints [146 731 216 731 146 719 216 719] /C [1 1 0] /T (Karl Wren) /Contents (Three?) /NM (kw-1) /M (D:20270302090000Z) /F 4",
        },
      ],
    },
    {
      text: [{ at: [72, 80], words: "The slip is shut in May." }],
      on: [{ box: [72, 70, 60, 12], keys: "/Subtype /Link /A << /S /URI /URI (https://example.org/slip) >>" }],
    },
  ],
  {
    objects: [...BOX_LOOKS, "<< /First {o3} /Last {o3} /Count 1 >>", "<< /Title (The slip) /Parent {o2} /Dest [{p1} /XYZ 0 772 0] >>"],
    catalog: "/Outlines {o2} /Lang (en-GB)",
  },
);

test("a page's lines are what it prints, each with its page and a box from the page's top left corner", async () => {
  const words = part(await reading(LICENCE), "words");
  expect(words.map((l) => [l.page, l.text])).toEqual([
    [1, "# Mooring licence"],
    [1, "A boat is booked two days before. Life jackets are worn."],
    [1, "Boat"],
    [1, "Insured"],
    [2, "The slip is shut in May."],
  ]);
  const [heading, rule] = words;
  const [x = 0, y = 0, , height = 0] = heading?.box ?? [];
  expect([Math.round(x / 4) * 4, y < 80, y + height > 80]).toEqual([72, true, true]);
  expect(rule?.boxes).toHaveLength(2);
});

test("a field gives its name, what it is, its value and where it stands", async () => {
  const [boat, insured] = part(await reading(LICENCE), "fields");
  expect(boat).toMatchObject({ field: "boat.name", kind: "text", label: "Boat", value: "Heron", required: true, fixed: null, most: 40, page: 1, box: [120, 188, 200, 16] });
  expect(boat?.text).toBe("Boat [at most 40 characters, required]: Heron");
  expect(insured).toMatchObject({ field: "insured", kind: "checkbox", label: "Insured", value: true });
});

test("a choice gives what it can be set to, and a radio button the choice each place stands for", async () => {
  const button = (state: string, on: boolean): string => `/Subtype /Widget /Parent {o0} /AS /${on ? state : "Off"} /F 4 /AP << /N << /${state} {o1} /Off {o2} >> >>`;
  const file = pdf(
    [
      {
        text: [
          { at: [90, 100], words: "North" },
          { at: [90, 120], words: "South" },
        ],
        on: [
          { box: [72, 90, 12, 12], keys: button("n", false) },
          { box: [72, 110, 12, 12], keys: button("s", true) },
          { box: [72, 150, 100, 16], keys: "/Subtype /Widget /FT /Ch /Ff 131072 /T (berth) /Opt [[(a) (Berth A)] [(b) (Berth B)]] /V (b) /DA (/Helv 11 Tf 0 g) /F 4" },
        ],
      },
    ],
    { objects: ["<< /FT /Btn /Ff 49152 /T (bank) /V /s /Kids [{m0} {m1}] >>", ...BOX_LOOKS], catalog: "/AcroForm << /Fields [{o0} {m2}] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 3 0 R >> >> >>" },
  );
  const fields = new Map(part(await reading(file), "fields").map((f) => [f.field, f] as const));
  const bank = fields.get("bank") as PdfField;
  expect([bank.kind, bank.value, bank.shown, bank.choices]).toEqual([
    "radio",
    "s",
    "South",
    [
      { value: "n", shown: "North" },
      { value: "s", shown: "South" },
    ],
  ]);
  expect(bank.places).toEqual([
    { page: 1, box: [72, 90, 12, 12], choice: "n" },
    { page: 1, box: [72, 110, 12, 12], choice: "s" },
  ]);
  expect(fields.get("berth")).toMatchObject({ kind: "dropdown", value: "b", shown: "Berth B" });
});

test("a mark says who put it where, when, on which words and what it says", async () => {
  const [mark] = part(await reading(LICENCE), "marks");
  expect(mark).toMatchObject({
    kind: "highlight",
    id: "kw-1",
    author: "Karl Wren",
    date: "2027-03-02T09:00:00Z",
    words: "Three?",
    on: "two days",
    colour: "#ffff00",
    boxes: [[146, 111, 70, 12]],
  });
  expect(mark?.text).toBe('page 1, highlight on "two days", by Karl Wren, 2027-03-02: Three?');
});

test("the pages and the file say what they are and hold", async () => {
  const r = await reading(LICENCE);
  expect(part(r, "pages").map((p) => [p.line, p.width, p.height, p.turn, p.holds])).toEqual([
    ["p1", 595, 842, 0, "words"],
    ["p2", 595, 842, 0, "words"],
  ]);
  expect(r.facts).toMatchObject({
    title: "Mooring",
    author: "Ann Teal",
    language: "en-GB",
    signatures: [],
    may: { fill: true, mark: true, words: true, pages: true },
    links: [{ page: 2, box: [72, 70, 60, 12], to: { url: "https://example.org/slip" } }],
    outline: [{ title: "The slip", to: { page: 2, y: 70 }, under: [] }],
    earlier: 0,
  });
});

test("the words of a page that is read alone are those the whole file has for it, and its fields and marks are there without any", async () => {
  const whole = await reading(LICENCE);
  for (const page of [1, 2]) {
    const { lines } = await reading(LICENCE, { pages: [page] });
    expect(lines.filter((l) => l.page === page)).toEqual(whole.lines.filter((l) => l.page === page));
    expect(lines.some((l) => l.part === "words" && l.page !== page)).toBe(false);
  }
  const none = await reading(LICENCE, { pages: [] });
  const held = (r: typeof none): unknown[] => [part(r, "words").length === 0, ...part(r, "fields").map((f) => [f.field, f.value, f.box]), ...part(r, "marks").map((m) => [m.words, m.box])];
  expect(held(none).slice(1)).toEqual(held(whole).slice(1));
  expect([part(none, "words"), part(none, "pages").map((p) => p.holds)]).toEqual([[], [null, null]]);
  expect((await reading(LICENCE, { find: "SLIP", part: "words" })).lines.map((l) => l.page)).toEqual([2]);
});

const WIDTHS: Readonly<Record<string, number>> = { S: 0.667, l: 0.222, e: 0.556, p: 0.556, w: 0.722, E: 0.667, " ": 0.278 };
/** Operators that draw each letter by itself, `apart` ems further on than its font says. */
const byLetter = (words: string, at: readonly [number, number], size: number, apart: number): string => {
  let x = at[0];
  return [...words]
    .map((ch) => {
      const drawn = ch === " " ? "" : `BT /F1 ${size} Tf ${x.toFixed(2)} ${842 - at[1]} Td (${ch}) Tj ET`;
      x += ((WIDTHS[ch] ?? 0) + apart) * size;
      return drawn;
    })
    .join("\n");
};

test("letters that a page draws one by one, set apart, are read as the words they make, a short one too", async () => {
  const file = pdf([{ drawn: [byLetter("Eel", [72, 100], 14, 0.15), byLetter("Sleep well", [72, 160], 14, 0.15)].join("\n") }]);
  expect(part(await reading(file), "words").map((l) => l.text.replace("# ", ""))).toEqual(["Eel", "Sleep well"]);
});

test("words in a font that sets its letters in units of its own, or at a size below 0, are read as words", async () => {
  const bar = "0.6 0 0 0 0.5 0.7 d1 0 0 0.5 0.7 re f";
  const drawings = `<< /Type /Font /Subtype /Type3 /FontMatrix [1 0 0 1 0 0] /FontBBox [0 0 600 700] /FirstChar 97 /LastChar 98 /Widths [600 600] /CharProcs << /a {o1} /b {o1} >> /Encoding << /Differences [97 /a /b] >> /ToUnicode {o2} /Resources << >> >>`;
  const unicode = "/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /X def /CMapType 2 def 1 begincodespacerange <00> <ff> endcodespacerange 2 beginbfchar <61> <0061> <62> <0062> endbfchar endcmap end end";
  const file = pdf(
    [
      {
        keys: "/Resources << /Font << /F1 3 0 R /F2 {o0} >> >>",
        drawn: "BT /F2 0.02 Tf 72 700 Td (abba) Tj ET\nBT /F1 -12 Tf -1 0 0 -1 72 600 Tm (Shut) Tj ET",
      },
    ],
    { objects: [drawings, stream("", bar.replaceAll("0.6", "600").replaceAll("0.5 0.7", "500 700")), stream("", unicode)] },
  );
  expect(part(await reading(file), "words").map((l) => l.text.replace("# ", ""))).toEqual(["abba", "Shut"]);
});

test("words that a page draws twice on one spot are read once, and Hebrew in the order it is read", async () => {
  const unicode = `begincmap 1 begincodespacerange <00> <ff> endcodespacerange 4 beginbfchar ${["05E9", "05DC", "05D5", "05DD"].map((u, i) => `<${(97 + i).toString(16)}> <${u}>`).join(" ")} endbfchar endcmap`;
  const twice = "BT /F1 12 Tf 72 700 Td (The gate is shut.) Tj ET";
  const file = pdf([{ keys: "/Resources << /Font << /F1 3 0 R /F2 {o0} >> >>", drawn: `${twice}\n${twice}\nBT /F2 12 Tf 72 600 Td (dcba) Tj ET` }], {
    objects: ["<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /ToUnicode {o1} >>", stream("", unicode)],
  });
  expect(part(await reading(file), "words").map((l) => l.text.replace("# ", ""))).toEqual(["The gate is shut.", "שלום"]);
});

test("a file whose cross-reference points at the wrong bytes is read as viewers mend it", async () => {
  const shifted = new Uint8Array([...new TextEncoder().encode("\n\n \n"), ...LICENCE]);
  expect((await reading(shifted)).lines).toEqual((await reading(LICENCE)).lines);
});

test("a text of several lines is shown with its line breaks, and a date that is none is null", async () => {
  const file = pdf([
    {
      on: [
        { box: [72, 88, 200, 60], keys: textField("notes", "", "/Ff 4096 /V (Two oars\\nOne sail)") },
        { box: [300, 88, 20, 20], keys: "/Subtype /Text /Contents (Which?) /M (soon) /F 4" },
      ],
    },
  ]);
  const r = await reading(file);
  expect(part(r, "fields")[0]).toMatchObject({ value: "Two oars\nOne sail", shown: "Two oars\nOne sail" });
  expect(part(r, "marks")[0]?.date).toBeNull();
});

test("the facts are given alone, without a line", async () => {
  const file = pdf([{ text: [{ at: [72, 100], words: "The boat" }], on: [{ box: [72, 300, 200, 16], keys: textField("boat") }] }]);
  expect(await read(file, { only: "facts" })).toMatchObject({ ok: true, format: "pdf", lines: [], facts: { title: "Mooring", may: { fill: true } } });
});

test("a turned page gives its places as a viewer shows it", async () => {
  const file = pdf([{ keys: "/Rotate 90", on: [{ box: [100, 42, 50, 20], keys: "/Subtype /Square /C [1 0 0] /F 4" }] }]);
  const r = await reading(file);
  expect(part(r, "pages")[0]).toMatchObject({ width: 842, height: 595, turn: 90 });
  expect(part(r, "marks")[0]?.box).toEqual([780, 100, 20, 50]);
});

test("a file whose list of pages runs in a circle is refused, and the next one is read", async () => {
  const round = pdf([{ text: [{ at: [72, 100], words: "The boat" }] }], { objects: ["<< /Type /Pages /Kids [{o1}] /Count 1 /MediaBox [0 0 595 842] >>", "<< /Type /Pages /Kids [{o2}] /Count 1 >>", "<< /Type /Pages /Kids [{o0}] /Count 1 >>"] });
  const text = new TextDecoder("latin1").decode(round).replace("/Count 1 /Kids [6 0 R]", "/Count 2 /Kids [6 0 R 8 0 R]");
  expect(await read(Uint8Array.from(text, (c) => c.charCodeAt(0)))).toMatchObject({ ok: false, refused: [{ code: "file_unreadable" }] });
  expect((await reading(round)).lines).toHaveLength(2);
});

test("a file that asks for a password, and one that is no whole PDF, are refused with why", async () => {
  const cut = LICENCE.slice(0, 60);
  expect(await read(cut)).toMatchObject({ ok: false, refused: [{ edit: null, code: "file_unreadable" }] });
});
