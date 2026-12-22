// ao new <file.docx> --from <file.pdf>: Hebrew and Arabic come out as they are read, letter by letter, the words of
// other letters and the numbers among them the right way round, in paragraphs that run right to left as Word sets
// them; a page of such words has its lines' starts, its tables' first column and its wider margin at the right. The
// pages are drawn by hand on Letter paper, 612 pt by 792, each letter to the left of the one before.
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, fromRight, inAny, rule, widthInAny } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterAll(removeCopies);
const MS = 120_000;

interface Paragraph {
  readonly text: string;
  /** What its own properties say of its direction: null for nothing. */
  readonly bidi: boolean | null;
  /** The words set to run left, and those that are not. */
  readonly left: string;
  readonly right: string;
}

const textIn = (xml: string): string => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join("");

const paragraphs = (xml: string): Paragraph[] =>
  [...xml.matchAll(/<w:p(?: [^>]*)?>[\s\S]*?<\/w:p>/gu)].map(([p]) => {
    const runs = [...p.matchAll(/<w:r>[\s\S]*?<\/w:r>/gu)].map((r) => r[0]);
    const said = /<w:bidi( w:val="0")?\/>/u.exec(p);
    return {
      text: textIn(p),
      bidi: said === null ? null : said[1] === undefined,
      left: runs.filter((r) => r.includes("<w:rtl/>")).map(textIn).join("|"),
      right: runs.filter((r) => !r.includes("<w:rtl/>")).map(textIn).join("|"),
    };
  });

/** What the pages drawn are made into, every word of theirs in it: the document's markup and the styles'. */
async function made(pages: readonly (readonly string[])[]): Promise<{ xml: string; styles: string }> {
  const pdf = written("drawn.pdf", drawnPdf(pages));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return { xml: mainXml(docx), styles: mainXml(docx, "word/styles.xml") };
}

it("a page of Hebrew is read from the right, its paragraphs, numbers, brackets and other words as printed", async () => {
  const { xml, styles } = await made([
    [
      fromRight(540, 90, ["הישיבה נפתחה בשעה ", "18:30", " באולם הקטן, ואחריה נשב לקפה עם כל מי"]),
      fromRight(540, 104, ["שירצה להישאר (עד ", "45", " איש)."]),
      fromRight(540, 132, ["את הטופס של ", "Quoit Club", " יש להביא לפני ", "14", " במאי ", "2031", "."]),
    ],
  ]);
  const [a, b] = paragraphs(xml);
  expect(a?.text).toBe("הישיבה נפתחה בשעה 18:30 באולם הקטן, ואחריה נשב לקפה עם כל מי שירצה להישאר (עד 45 איש).");
  expect(b?.text).toBe("את הטופס של Quoit Club יש להביא לפני 14 במאי 2031.");
  expect(b?.right).toBe("Quoit Club");
  expect(a?.right).toBe("");
  // The whole file runs right to left: its Normal style says it, for what is written next too, and no paragraph
  // says otherwise.
  const normal = /w:styleId="Normal">[\s\S]*?<\/w:style>/u.exec(styles)?.[0];
  expect(normal).toContain("<w:bidi/>");
  expect(normal).toContain("<w:rtl/>");
  expect([a?.bidi, b?.bidi]).not.toContain(false);
}, MS);

it("a full stop drawn in one piece with the blank before its word stands right at the word", async () => {
  const lines = ["השער", "הסירה", "המזח"].map((first, k) => {
    const [down, end, word] = [90 + 30 * k, 540 - widthInAny(`${first} `), widthInAny("נסגר היום")];
    // As LibreOffice writes a line whose font has no Hebrew: the stop, a step over the words, the blank, then the words.
    const both = `BT /U 11 Tf ${end - word - widthInAny(".")} ${792 - down} Td [<002e> ${(-word * 1000) / 11} <0020>] TJ ET`;
    return [both, fromRight(540, down, [first]), fromRight(end, down, ["נסגר היום"])];
  });
  const { xml } = await made([lines.flat()]);
  expect(paragraphs(xml).map((p) => p.text)).toEqual(["השער נסגר היום.", "הסירה נסגר היום.", "המזח נסגר היום."]);
});

it("a colon drawn apart, a note's number after a time and a Hebrew word in brackets in an English line are read as printed", async () => {
  const w = widthInAny;
  // As LibreOffice writes two words in one piece, from the left, with a step over what another font draws between them.
  const drawn = (word: string): string => `<${[...word].reverse().map((c) => c.charCodeAt(0).toString(16).padStart(4, "0")).join("")}>`;
  const signed = `BT /U 11 Tf ${540 - w("חתימה: דנה")} ${792 - 90} Td [${drawn("דנה")} -550 ${drawn("חתימה")}] TJ ET`;
  const { xml } = await made([
    [inAny(540 - w("חתימה:"), 90, ":"), signed],
    [fromRight(540, 90, ["נסגר בשעה ", "18:00", "."]), inAny(540 - w("נסגר בשעה 18:00.") - w("1", 7), 86, "1", 7)],
    [inAny(72, 90, "The gate ("), fromRight(72 + w("The gate (שער"), 90, ["שער"]), inAny(72 + w("The gate (שער"), 90, ") closes at six.")],
  ]);
  const said = paragraphs(xml).map((p) => p.text).join(" ");
  for (const text of ["חתימה: דנה", "נסגר בשעה 18:00.\u200f1", "The gate (שער) closes at six."]) expect(said).toContain(text);
});

it("a Hebrew word in an English line, and an Arabic paragraph on an English page, are each read in their own way", async () => {
  const before = "The word for peace is ";
  const { xml, styles } = await made([
    [
      inAny(72, 90, before),
      fromRight(72 + widthInAny(`${before}שלום`), 90, ["שלום"]),
      inAny(72 + widthInAny(`${before}שלום`), 90, " in one of them, said at the door, and"),
      inAny(72, 104, "again at the gate."),
      fromRight(540, 140, ["يبدأ الاجتماع الساعة ", "18:30", " في القاعة الصغيرة، ثم نشرب القهوة مع من يريد"]),
      fromRight(540, 154, ["البقاء (حتى ", "45", " شخصا)."]),
      inAny(72, 190, "Ask Odo Pelt for the rest of it."),
    ],
  ]);
  const [a, b, c] = paragraphs(xml);
  expect(a?.text).toBe("The word for peace is שלום in one of them, said at the door, and again at the gate.");
  expect([a?.bidi, a?.left]).toEqual([null, "שלום"]);
  expect(b?.text).toBe("يبدأ الاجتماع الساعة 18:30 في القاعة الصغيرة، ثم نشرب القهوة مع من يريد البقاء (حتى 45 شخصا).");
  expect([b?.bidi, b?.right]).toEqual([true, ""]);
  expect([c?.text, c?.bidi, c?.left]).toEqual(["Ask Odo Pelt for the rest of it.", null, ""]);
  expect(/w:styleId="Normal">[\s\S]*?<\/w:style>/u.exec(styles)?.[0]).not.toContain("<w:bidi/>");
}, MS);

it("a Hebrew table's first column is the one at the right, and its wide margin stays on its side", async () => {
  const rows: [string, string, string][] = [
    ["פריט", "כמות", "מחיר"],
    ["כיסא", "12", "480"],
    ["שולחן", "3", "1,250"],
    ["ספסל", "2", "95"],
  ];
  const { xml } = await made([
    [
      fromRight(440, 80, ["הרשימה של השנה הזאת מונה את כל מה שנקנה עד סוף החודש ומה שעוד יש לקנות"]),
      fromRight(440, 94, ["לפני שהעונה החדשה מתחילה, לפי הסדר שנקבע בישיבה האחרונה, עם המחיר של"]),
      fromRight(440, 108, ["כל אחד מהם ועם הכמות שלו, כפי שנרשמה ביומן הגדול שעל השולחן בכניסה, כדי"]),
      fromRight(440, 122, ["שכל אחד יוכל לבדוק."]),
      ...rows.flatMap((r, k) => r.map((c, j) => fromRight(434 - 90 * j, 160 + 20 * k, [c]))),
      ...[146, 166, 186, 206, 226].map((y) => rule(170, y, 440, y)),
      ...[170, 260, 350, 440].map((x) => rule(x, 146, x, 226)),
    ],
  ]);
  const cells = [...xml.matchAll(/<w:tr>[\s\S]*?<\/w:tr>/gu)].map((r) => [...r[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((c) => textIn(c[0])));
  expect(cells).toEqual(rows);
  expect(xml).toContain("<w:bidiVisual/>");
  const mar = /<w:pgMar [^>]*>/u.exec(xml)?.[0] ?? "";
  expect(Number(/w:right="(\d+)"/u.exec(mar)?.[1]) / 20).toBeGreaterThan(160);
  expect(Number(/w:left="(\d+)"/u.exec(mar)?.[1]) / 20).toBeLessThan(130);
}, MS);
