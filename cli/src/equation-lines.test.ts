// A line that holds an equation saves as the agent wrote it. Words written in an equation's place delete it whole, as
// leaving any ⟦…⟧ out of a line does: alone in its paragraph or among words, the line kept, replaced or deleted,
// directly or tracked. Words written around one keep it as it was, in its place. The other objects a line holds
// beside its words (a field, a picture, a footnote mark, a content control) are kept when the words around them
// change, and a control left out of a line is deleted.
import { readFileSync, writeFileSync } from "node:fs";
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  mainDocumentPart,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { heldCount } from "./testing/held-count.ts";
import { framedSquarePng } from "./testing/png.ts";
import { mainXml, wordFile, wordFileWithNotes } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (...parts: string[]): string => `<w:p>${parts.join("")}</w:p>`;
const mr = (t: string): string =>
  `<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t xml:space="preserve">${t}</m:t></m:r>`;
const frac = (num: string, den: string): string =>
  `<m:f><m:num>${mr(num)}</m:num><m:den>${mr(den)}</m:den></m:f>`;
/** An equation alone in its paragraph, as Word writes a display equation, and one among words. */
const DISPLAY = `<m:oMathPara><m:oMath>${mr("V = ")}${frac("40", "2")}${mr(" × 3 = 60")}</m:oMath></m:oMathPara>`;
const INLINE = `<m:oMath>${mr("Q = ")}${frac("V", "t")}</m:oMath>`;
/** Each equation's token, which shows its form. */
const SHOWN = "⟦equation V = (40)/(2) × 3 = 60⟧";
const INLINE_SHOWN = "⟦equation Q = (V)/(t)⟧";
const FLOW = `The flow is ${INLINE_SHOWN} litres a minute, near enough.`;
const cistern = (): string =>
  wordFile(
    "Cistern.docx",
    [
      para(run("The cistern holds 40 litres of rain.")),
      `<w:p><w:pPr><w:spacing w:before="60" w:after="120"/></w:pPr>${DISPLAY}</w:p>`,
      para(run("The pump lifts it in four minutes.")),
      para(run("The flow is "), INLINE, run(" litres a minute, near enough.")),
    ].join(""),
  );

/** A line's words, after its anchor. */
const words = (line: string): string => line.replace(/^\{[0-9a-z]{6}\} /u, "");
const isDisplay = (l: string): boolean => l.endsWith(SHOWN);
const IN_WORDS = "V = 40 / 2 × 3 = 60 litres.";

/** The words of the paragraph that holds the equation's markup as it was, the equation as its token; else null. */
function around(xml: string, equation: string): string | null {
  const at = xml.indexOf(equation);
  if (at < 0) return null;
  const paragraph = xml.slice(xml.lastIndexOf("<w:p>", at), xml.indexOf("</w:p>", at));
  return paragraph
    .replace(equation, equation === DISPLAY ? SHOWN : INLINE_SHOWN)
    .replace(/<[^>]+>/gu, "");
}

async function saved(file: string, edit: (lines: string[]) => string[], track = false) {
  await runAo(["open", file], {});
  editBody(file, edit);
  return runAo(track ? ["save", file, "--track"] : ["save", file], {});
}

describe("a save of a line that holds an equation", () => {
  it("deletes an equation alone in its paragraph that words replace, and keeps the other as it was", async () => {
    const file = cistern();
    const said = await saved(file, (ls) =>
      ls.map((l) =>
        isDisplay(l) ? l.replace(SHOWN, IN_WORDS) : l.replace("four minutes", "five minutes"),
      ),
    );
    expect(said.exit).toBe(0);
    const xml = mainXml(file);
    expect(xml).not.toContain("<m:oMathPara");
    expect(around(xml, INLINE)).toBe(FLOW);
    expect((await reopenedLines(file)).map(words)).toEqual(
      expect.arrayContaining([
        `[3 pt before · 6 pt after] ${IN_WORDS}`,
        "The pump lifts it in five minutes.",
        FLOW,
      ]),
    );
  });

  it("deletes an equation among words that words replace, and keeps the words around it", async () => {
    const file = cistern();
    const said = await saved(file, (ls) =>
      ls.map((l) => (l.includes("flow") ? l.replace(INLINE_SHOWN, "Q = V / t =") : l)),
    );
    expect(said.exit).toBe(0);
    const xml = mainXml(file);
    expect(around(xml, DISPLAY)).toBe(SHOWN);
    expect(xml.split("<m:oMath>").length - 1).toBe(1);
    expect((await reopenedLines(file)).map(words)).toContain(
      "The flow is Q = V / t = litres a minute, near enough.",
    );
  });

  it.each([
    ["deleted", (ls: string[]) => ls.filter((l) => !isDisplay(l))],
    ["written as a new line", (ls: string[]) => ls.map((l) => (isDisplay(l) ? IN_WORDS : l))],
  ])("deletes the paragraph of an equation whose line is %s", async (_how, edit) => {
    const file = cistern();
    expect((await saved(file, edit)).exit).toBe(0);
    const xml = mainXml(file);
    expect(xml).not.toContain("<m:oMathPara");
    expect(around(xml, INLINE)).toBe(FLOW);
    const lines = (await reopenedLines(file)).map(words);
    expect(lines.filter((l) => l.includes("⟦equation"))).toEqual([FLOW]);
  });

  it("with --track, puts the equation in a deletion that Reject brings back and Accept takes", async () => {
    for (const choice of ["reject", "accept"] as const) {
      const file = cistern();
      const said = await saved(
        file,
        (ls) => ls.map((l) => (isDisplay(l) ? l.replace(SHOWN, IN_WORDS) : l)),
        true,
      );
      expect(said.exit).toBe(0);
      expect(mainXml(file)).toMatch(/<w:del [^>]*><m:oMathPara>/u);
      const pending = (l: string): boolean => /↳ .*pending deletion/u.test(l) && l.includes(SHOWN);
      expect(bodyLines(file).some(pending)).toBe(true);
      editBody(file, (ls) => ls.map((l) => (/^\s*↳ /u.test(l) ? l.replace("pending", choice) : l)));
      expect((await runAo(["save", file], {})).exit).toBe(0);
      const xml = mainXml(file);
      expect([xml.includes("<w:del "), xml.includes("<w:ins ")]).toEqual([false, false]);
      expect(around(xml, DISPLAY)).toBe(choice === "reject" ? SHOWN : null);
      expect(xml.includes(IN_WORDS)).toBe(choice === "accept");
    }
  });

  it("with --track, counts the deleted equation as a change in the receipt's count of the file's tracked changes", async () => {
    const file = cistern();
    const said = await saved(
      file,
      (ls) => ls.map((l) => (isDisplay(l) ? l.replace(SHOWN, IN_WORDS) : l)),
      true,
    );
    expect(said.exit).toBe(0);
    expect(heldCount(said.text)).toBe(
      "2 tracked changes (1 insertion, 1 deletion)",
    );
  });

  it("keeps each equation as it was, in its place, when the words around it change", async () => {
    const file = cistern();
    const said = await saved(file, (ls) =>
      ls.map((l) =>
        isDisplay(l)
          ? l.replace(SHOWN, `Given: ${SHOWN} litres`)
          : l.replace("near enough", "or close to it"),
      ),
    );
    expect(said.exit).toBe(0);
    const xml = mainXml(file);
    expect(around(xml, DISPLAY)).toBe(`Given: ${SHOWN} litres`);
    expect(around(xml, INLINE)).toBe(FLOW.replace("near enough", "or close to it"));
    expect((await reopenedLines(file)).map(words)).toEqual(
      expect.arrayContaining([
        `[3 pt before · 6 pt after] Given: ${SHOWN} litres`,
        FLOW.replace("near enough", "or close to it"),
      ]),
    );
  });
});

const fld = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const PAGE = `${fld("begin")}<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>${fld("separate")}${run("1")}${fld("end")}`;
const PICTURE = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="457200" cy="457200"/><wp:docPr id="1" name="Picture 1" descr="A small map"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="map.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPic1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const NOTE_MARK = '<w:r><w:footnoteReference w:id="1"/></w:r>';
const CONTROL = `<w:sdt><w:sdtPr><w:alias w:val="Signer"/><w:tag w:val="signer"/><w:id w:val="7"/><w:text/></w:sdtPr><w:sdtContent>${run("the warden")}</w:sdtContent></w:sdt>`;
/** Each object among words, the words an edit changes around it, and the markup that shows it is kept. */
const OBJECTS: readonly (readonly [string, string, string, string, string])[] = [
  [
    "a field",
    para(run("Printed on page "), PAGE, run(" of the plan.")),
    "of the plan",
    "of the garden plan",
    " PAGE ",
  ],
  [
    "a picture",
    para(run("The map "), PICTURE, run(" shows the path.")),
    "shows the path",
    "shows the gravel path",
    '<a:blip r:embed="rIdPic1"/>',
  ],
  [
    "a footnote mark",
    para(run("Cleaned in spring"), NOTE_MARK, run(" and again in autumn.")),
    "again in autumn",
    "once more in autumn",
    NOTE_MARK,
  ],
  [
    "a content control",
    para(run("Signed for "), CONTROL, run(" at the gate.")),
    "at the gate",
    "at the side gate",
    CONTROL,
  ],
];

/** The objects' file, then `more`, with the picture part its drawings name, as Word stores one. */
function shed(more = ""): string {
  const file = wordFileWithNotes("Shed.docx", OBJECTS.map((o) => o[1]).join("") + more, [
    "Scrubbed by hand.",
  ]);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const doc = opened.doc;
  const text = (p: PartName): string => {
    const r = partXml(doc, p);
    return r?.ok === true ? r.xml.text : "";
  };
  const main = mainDocumentPart(doc);
  const dir = main.slice(0, main.lastIndexOf("/"));
  const rels = `${dir}/_rels/document.xml.rels` as PartName;
  const r = replaceParts(doc, [
    { part: `${dir}/media/map.png` as PartName, bytes: framedSquarePng(8, 2, 5) },
    {
      part: rels,
      text: text(rels).replace(
        "</Relationships>",
        '<Relationship Id="rIdPic1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/map.png"/></Relationships>',
      ),
    },
    {
      part: CONTENT_TYPES_PART,
      text: text(CONTENT_TYPES_PART).replace(
        "<Default ",
        '<Default Extension="png" ContentType="image/png"/><Default ',
      ),
    },
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

describe("a save of a line that holds another object", () => {
  it.each(OBJECTS)(
    "keeps %s when the words around it change",
    async (_kind, _p, from, to, kept) => {
      const file = shed();
      let wrote = "";
      const said = await saved(file, (ls) =>
        ls.map((l) => {
          if (!l.includes(from)) return l;
          wrote = words(l.replace(from, to));
          return l.replace(from, to);
        }),
      );
      expect(said.exit).toBe(0);
      expect(mainXml(file)).toContain(kept);
      expect(wrote).toMatch(/⟦|\[\^1\]/u);
      expect((await reopenedLines(file)).map(words)).toContain(wrote);
    },
  );

  it("with --track, counts a deleted picture as a change in the receipt's count", async () => {
    // Alone in its paragraph, so no word or space goes with it.
    const file = shed(para(PICTURE.replace('id="1" name="Picture 1"', 'id="2" name="Picture 2"')));
    const said = await saved(
      file,
      (ls) => ls.filter((l) => !l.includes('⟦picture "Picture 2"')),
      true,
    );
    expect(said.exit, said.text).toBe(0);
    expect(mainXml(file)).toMatch(/<w:del [^>]*><w:r><w:drawing>/u);
    expect(heldCount(said.text)).toBe(
      "1 tracked change (1 deletion)",
    );
  });

  it("deletes a content control left out of its line, its words left there as text", async () => {
    const file = shed();
    let held = "";
    const said = await saved(file, (ls) =>
      ls.map((l) =>
        l.replace(/⟦control "([^"]*)"⟧/u, (_, shown: string) => {
          held = shown;
          return shown;
        }),
      ),
    );
    expect(said.exit).toBe(0);
    expect(held).not.toBe("");
    expect(mainXml(file)).not.toContain("<w:sdt>");
    expect((await reopenedLines(file)).map(words)).toContain(`Signed for ${held} at the gate.`);
  });
});
