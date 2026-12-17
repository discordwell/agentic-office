// ao bring on copies as Word saves them: every paragraph with its paraId, textId and revision-save ids, runs split
// where an earlier edit was, the revision and comment ids numbered again from 0, a comment's reference run in Word's
// own style, its comment with an empty initials, an annotation mark and its own threads and ids parts, proofing marks,
// the bookmark Word leaves where the cursor was, a rendered page break, and the comment styles Word adds to a copy's
// styles part. None of it is a change: the bring gives what it gives on copies without it, on a file ao wrote and on
// one Word saved, and the comment styles a brought comment names come with it.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const ISOLDE = 'w:author="Isolde Varnham" w:date="2026-12-01T09:00:00Z"';
const TOBIN = 'w:author="Tobin Oakhurst" w:date="2026-12-02T10:30:00Z"';
const COSIMA = 'w:author="Cosima Treloar" w:date="2026-12-03T14:15:00Z"';

const r = (t: string, rsid = ""): string =>
  `<w:r${rsid === "" ? "" : ` w:rsidR="${rsid}"`}><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const del = (id: number, who: string, t: string): string =>
  `<w:del w:id="${id}" ${who}><w:r><w:delText xml:space="preserve">${t}</w:delText></w:r></w:del>`;
const ins = (id: number, who: string, t: string): string =>
  `<w:ins w:id="${id}" ${who}><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:ins>`;
/** A comment on `t` as Word writes it: its reference run in the comment reference style, at the text's size. */
const noted = (id: number, t: string): string =>
  `<w:commentRangeStart w:id="${id}"/>${r(t)}<w:commentRangeEnd w:id="${id}"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`;

const LINES = [
  "The Kittiwake Rowing Club meets on the first Monday of each month.",
  "Members pay the fee of forty pounds a year.",
  "The boathouse opens at seven and closes at dusk.",
  "Guests may row once a season with a member beside them.",
  "Every crew signs the river log before it launches.",
  "Oars are kept in the rack by the north wall.",
  "The committee answers to the members at the spring meeting.",
  "Lost property goes to the office by the slipway door.",
  "Juniors row only with a coach on the bank.",
];
const REWRITE = "Rowers may launch from seven until half an hour before dusk.";

/** Blocks as Word saves them: each paragraph with its paraId, a textId and its revision-save ids. */
function asWord(blocks: readonly string[], seed: number): string {
  return blocks
    .map((b, k) =>
      b.replace(
        /^<w:p>/u,
        `<w:p w14:paraId="${(0x10000000 + seed * 0x100 + k).toString(16).toUpperCase()}" w14:textId="77777777" w:rsidR="00DF575D" w:rsidRDefault="005D60EE">`,
      ),
    )
    .join("");
}

const PLAIN = LINES.map((t) => p(r(t)));
/** The copy's paragraphs: the file's, but those given. */
const copyOf = (at: Record<number, string>): string[] => PLAIN.map((b, k) => at[k] ?? b);

/** A part Word writes beside the comments part, added to the file on disk with its relationship and content type. */
function withPart(file: string, name: string, rel: string, type: string, xml: string): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const text = (part: PartName): string => {
    const read = partXml(opened.doc, part);
    return read?.ok === true ? read.xml.text : "";
  };
  const before = (s: string, add: string): string =>
    `${s.slice(0, s.lastIndexOf("</"))}${add}${s.slice(s.lastIndexOf("</"))}`;
  const rels = "/word/_rels/document.xml.rels" as PartName;
  const made = replaceParts(opened.doc, [
    {
      part: `/word/${name}.xml` as PartName,
      text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${xml}`,
    },
    {
      part: rels,
      text: before(
        text(rels),
        `<Relationship Id="rId${name}" Type="${rel}" Target="${name}.xml"/>`,
      ),
    },
    {
      part: CONTENT_TYPES_PART,
      text: before(
        text(CONTENT_TYPES_PART),
        `<Override PartName="/word/${name}.xml" ContentType="${type}"/>`,
      ),
    },
  ]);
  if (!made.ok) throw new Error(made.refusal.detail);
  writeFileSync(file, savePackage(made.doc));
}

const ML = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const W16CID = 'xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"';
const STYLES =
  '<w:style w:type="paragraph" w:styleId="CommentText"><w:name w:val="annotation text"/><w:basedOn w:val="Normal"/><w:link w:val="CommentTextChar"/><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>' +
  '<w:style w:type="character" w:customStyle="1" w:styleId="CommentTextChar"><w:name w:val="Comment Text Char"/><w:basedOn w:val="DefaultParagraphFont"/><w:link w:val="CommentText"/><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>' +
  '<w:style w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:style>';

/** A copy as Word saves one with a comment: Word's comment form, its threads and ids parts, and its comment styles. */
function wordCopy(
  name: string,
  blocks: readonly string[],
  seed: number,
  id: number,
  who: string,
  text: string,
): string {
  const file = wordFile(name, asWord(blocks, seed));
  const para = (0x2a000000 + seed).toString(16).toUpperCase();
  withComments(
    file,
    `<w:comment w:id="${id}" ${who} w:initials=""><w:p w14:paraId="${para}" w14:textId="77777777" w:rsidR="00DF575D" w:rsidRDefault="006A36EC"><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r><w:r w:rsidR="005D60EE"><w:t>${text}</w:t></w:r></w:p></w:comment>`,
  );
  withPart(
    file,
    "commentsExtended",
    "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
    `${ML}.commentsExtended+xml`,
    `<w15:commentsEx ${W15}><w15:commentEx w15:paraId="${para}" w15:done="0"/></w15:commentsEx>`,
  );
  withPart(
    file,
    "commentsIds",
    "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
    `${ML}.commentsIds+xml`,
    `<w16cid:commentsIds ${W16CID}><w16cid:commentId w16cid:paraId="${para}" w16cid:durableId="${(0x27c09d00 + seed).toString(16).toUpperCase()}"/></w16cid:commentsIds>`,
  );
  withStyles(file, STYLES);
  return file;
}

const copies = (): string[] => [
  wordCopy(
    "Rules (Isolde).docx",
    copyOf({
      0: p(
        r("The Kittiwake ", "00A1B2C3"),
        '<w:proofErr w:type="spellStart"/>',
        r("Rowing Club meets on the first Monday", "00D4E5F6"),
        '<w:proofErr w:type="spellEnd"/>',
        del(0, ISOLDE, " of each month"),
        r("."),
      ),
      1: p(r("Members pay the "), ins(1, ISOLDE, "annual "), r("fee of forty pounds a year.")),
      2: p(del(2, ISOLDE, LINES[2] ?? ""), ins(3, ISOLDE, REWRITE)),
      6: p(r("The committee answers to the members at the "), noted(4, "spring meeting"), r(".")),
    }),
    1,
    4,
    ISOLDE,
    "Should this be the autumn meeting?",
  ),
  wordCopy(
    "Rules (Tobin).docx",
    copyOf({
      3: p(r("Guests may row "), del(0, TOBIN, "once a season "), r("with a member beside them.")),
      4: p(
        r("Every crew signs the river log before it launches"),
        '<w:bookmarkStart w:id="0" w:name="_GoBack"/><w:bookmarkEnd w:id="0"/>',
        ins(1, TOBIN, " and after it lands"),
        r("."),
      ),
      5: p(
        r("Oars are kept in the rack by the "),
        del(2, TOBIN, "north wall"),
        ins(3, TOBIN, "boathouse door"),
        r("."),
      ),
      7: p(r("Lost property goes to the office by the "), noted(4, "slipway door"), r(".")),
      8: p(
        '<w:r><w:lastRenderedPageBreak/><w:t xml:space="preserve">Juniors row only with a coach on the bank.</w:t></w:r>',
      ),
    }),
    2,
    4,
    TOBIN,
    "Which door is this?",
  ),
  wordCopy(
    "Rules (Cosima).docx",
    copyOf({
      0: p(
        r("The Kittiwake Rowing Club "),
        ins(0, COSIMA, "always "),
        r("meets on the first Monday of each month."),
      ),
      6: p(
        r("The committee answers to "),
        del(1, COSIMA, "the members"),
        ins(2, COSIMA, "every member"),
        r(" at the spring meeting."),
      ),
      8: p(
        r("Juniors row only with a "),
        noted(4, "coach"),
        del(3, COSIMA, " on the bank"),
        r("."),
      ),
    }),
    3,
    4,
    COSIMA,
    "Name the coaches here.",
  ),
];

/** The w:ins and w:del elements of one author, each as kind and words. */
function marked(xml: string, who: string): string[] {
  const out: string[] = [];
  for (const m of xml.matchAll(/<w:(ins|del) w:id="\d+" ([^>]*)>([\s\S]*?)<\/w:\1>/gu))
    if (m[2] === who)
      out.push(
        `${m[1]} ${[...(m[3] ?? "").matchAll(/<w:(?:t|delText)[^>]*>([^<]*)</gu)].map((t) => t[1]).join("")}`,
      );
  return out;
}

/** A date field as Word writes it, its result as Word last worked it out. */
const dated = (shown: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DATE \\@ "d MMMM yyyy" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r(shown)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;

describe("ao bring, copies as Word saves them", () => {
  it("lines up a paragraph whose field Word worked out again in the copy, and keeps the file's result", async () => {
    const file = wordFile(
      "Rules.docx",
      p(r("Printed on "), dated("1 December 2026"), r(".")) + PLAIN.join(""),
    );
    const copy = wordFile(
      "Rules (Tobin).docx",
      p(r("Printed on "), dated("3 December 2026"), ins(0, TOBIN, " for members"), r(".")) +
        PLAIN.join(""),
    );
    const said = await runAo(["bring", file, copy], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain("Tobin Oakhurst 1 change, 0 comments");
    expect(said.text).not.toContain("Not brought as it stood");
    const xml = mainXml(file);
    expect(marked(xml, TOBIN)).toEqual(["ins  for members"]);
    expect(xml).toContain("1 December 2026");
    expect(xml).not.toContain("3 December 2026");
  });

  it("deletes a field whole where a copy's deletion takes it, the file's result with it", async () => {
    const file = wordFile(
      "Rules.docx",
      p(r("Printed on "), dated("1 December 2026"), r(".")) + PLAIN.join(""),
    );
    const gone = (t: string): string =>
      `<w:r><w:delText xml:space="preserve">${t}</w:delText></w:r>`;
    const copy = wordFile(
      "Rules (Tobin).docx",
      `<w:p><w:del w:id="0" ${TOBIN}>${gone("Printed on ")}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:delInstrText xml:space="preserve"> DATE \\@ "d MMMM yyyy" </w:delInstrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${gone("3 December 2026")}<w:r><w:fldChar w:fldCharType="end"/></w:r>${gone(".")}</w:del></w:p>` +
        PLAIN.join(""),
    );
    const said = await runAo(["bring", file, copy], {});
    expect(said.exit, said.text).toBe(0);
    const xml = mainXml(file);
    expect(xml).toMatch(/<w:delText xml:space="preserve">1 December 2026<\/w:delText>/u);
    expect(xml).not.toMatch(/<w:t xml:space="preserve">1 December 2026/u);
    expect(xml.match(new RegExp(`<w:del w:id="\\d+" ${TOBIN}>`, "gu"))).toHaveLength(1);
  });

  it.each([
    { base: "a file ao wrote", made: () => wordFile("Rules.docx", PLAIN.join("")) },
    { base: "a file Word saved", made: () => wordFile("Rules.docx", asWord(PLAIN, 0)) },
  ])("brings what it brings from plain copies, onto $base", async ({ made }) => {
    const file = made();
    expect(mainXml(file, "/word/styles.xml")).not.toContain('w:styleId="CommentReference"');
    const said = await runAo(["bring", file, ...copies()], {});
    expect(said.exit, said.text).toBe(0);
    for (const who of ["Isolde Varnham", "Tobin Oakhurst", "Cosima Treloar"])
      expect(said.text).toContain(`${who} 4 changes, 1 comment`);
    expect(said.text).not.toContain("Not brought as it stood");
    expect(said.text).toMatch(
      /Rules\.docx now holds 12 pending changes \([^)]*\) and 3 comments\./u,
    );
    const xml = mainXml(file);
    expect(marked(xml, ISOLDE)).toEqual([
      "del  of each month",
      "ins annual ",
      `del ${LINES[2]}`,
      `ins ${REWRITE}`,
    ]);
    expect(marked(xml, TOBIN)).toEqual([
      "del once a season ",
      "ins  and after it lands",
      "del north wall",
      "ins boathouse door",
    ]);
    expect(marked(xml, COSIMA)).toEqual([
      "ins always ",
      "del the members",
      "ins every member",
      "del  on the bank",
    ]);
    expect(xml).not.toContain("_GoBack");
    const paraIds = [
      ...`${xml}${mainXml(file, "/word/comments.xml")}`.matchAll(/w14:paraId="([0-9A-F]+)"/gu),
    ].map((m) => m[1]);
    expect(new Set(paraIds).size).toBe(paraIds.length);
    expect(mainXml(file, "/word/styles.xml")).toContain('w:styleId="CommentReference"');
    const lines = bodyLines(file);
    for (const said of [
      /↳ comment #\d by Isolde Varnham on "spring meeting": Should this be the autumn meeting\?$/u,
      /↳ comment #\d by Tobin Oakhurst on "slipway door": Which door is this\?$/u,
      /↳ comment #\d by Cosima Treloar on "coach": Name the coaches here\.$/u,
    ])
      expect(lines).toEqual(expect.arrayContaining([expect.stringMatching(said)]));
  });
});
