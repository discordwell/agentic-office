// A new Word file made like another keeps the parts that give its look, and nothing of the people who wrote and
// reviewed the other, of its dates or of what its body showed: the list of reviewers, a tracked change's author, the
// pictures, a link's address, the cover page's data, the preview picture and the template's place on a person's disk.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partBytes,
  partXml,
  replaceParts,
  savePackage,
  type PartEdit,
} from "@agentic-office/service/core";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships";
const PAGE =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const header = (id: string): string => `<w:headerReference w:type="default" r:id="${id}"/>`;
const p = (inner: string): string => `<w:p>${inner}</w:p>`;
const run = (words: string): string => `<w:r><w:t xml:space="preserve">${words}</w:t></w:r>`;
const BY = 'w:author="Sorrel Ackley" w:date="2021-05-06T10:00:00Z"';

const opened = (file: string): OpenDocument => {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!o.ok) throw new Error(o.refusal.detail);
  return o.doc;
};
const textOf = (doc: OpenDocument, part: string): string => {
  const x = partXml(doc, part);
  return x?.ok === true ? x.xml.text : "";
};

/** More parts of a test file, each with the part that names it (null: the package) and its relationship's type. */
interface Extra {
  readonly part: string;
  readonly text: string;
  readonly from: string | null;
  readonly rel: string;
  readonly type?: string;
}
const ITEM = "{4C1D7A90-12AB-4E5F-9C33-7B0A5D2E6F18}";
const EXTRA: readonly Extra[] = [
  {
    part: "/word/people.xml",
    text: '<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author="Tarn Loxley"/></w15:people>',
    from: "/word/document.xml",
    rel: "http://schemas.microsoft.com/office/2011/relationships/people",
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml",
  },
  {
    part: "/customXml/item1.xml",
    text: '<CoverPageProperties xmlns="http://schemas.microsoft.com/office/2006/coverPageProps"><PublishDate>2021-07-08T00:00:00</PublishDate></CoverPageProperties>',
    from: "/word/document.xml",
    rel: `${OFFICE}/customXml`,
  },
  {
    part: "/customXml/itemProps1.xml",
    text: `<ds:datastoreItem ds:itemID="${ITEM}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`,
    from: "/customXml/item1.xml",
    rel: `${OFFICE}/customXmlProps`,
    type: "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
  },
  {
    part: "/word/media/image1.svg",
    text: "<svg>a drawing of the ledge</svg>",
    from: "/word/document.xml",
    rel: `${OFFICE}/image`,
    type: "image/svg+xml",
  },
  {
    part: "/docProps/thumbnail.wmf",
    text: "a picture of the first page",
    from: null,
    rel: `${PACKAGE}/metadata/thumbnail`,
    type: "image/x-wmf",
  },
];

/** The other file: two sections, a cover and what it covers, the last's header with a tracked change and `more`, and the parts above. */
function other(more = ""): string {
  const file = wordFileWithParts(
    "Ledge survey.docx",
    [
      p(run("A survey of Fulmar Ledge.")),
      `<w:p><w:pPr><w:sectPr>${header("rIdA")}${PAGE}</w:sectPr></w:pPr></w:p>`,
      p(run("Two people counted the birds on each side of the ledge from the first boat in the morning to the last one at night, and wrote down every nest that held an egg or a chick.")),
      p(`<w:hyperlink r:id="rIdMail">${run("Write to us")}</w:hyperlink>`),
      `<w:sectPr>${header("rIdB")}${PAGE}</w:sectPr>`,
    ].join(""),
    [
      { id: "rIdA", file: "header1.xml", kind: "header", blocks: p(run("Cover of the survey")) },
      {
        id: "rIdB",
        file: "header2.xml",
        kind: "header",
        blocks: p(
          `${more}${run("Bird office, ")}<w:ins w:id="31" ${BY}>${run("north")}</w:ins><w:del w:id="32" ${BY}><w:r><w:delText>south</w:delText></w:r></w:del>`,
        ),
      },
    ],
  );
  const doc = opened(file);
  const before = (part: string, end: string, add: string): PartEdit => ({
    part: part as PartName,
    text: textOf(doc, part).replace(end, `${add}${end}`),
  });
  const rels = (from: string | null, more = ""): string =>
    EXTRA.flatMap((x, k) =>
      x.from === from ? [`<Relationship Id="rIdX${k}" Type="${x.rel}" Target="${x.part}"/>`] : [],
    ).join("") + more;
  const mail = `<Relationship Id="rIdMail" Type="${OFFICE}/hyperlink" Target="mailto:tarn@ledge.example" TargetMode="External"/>`;
  const r = replaceParts(doc, [
    ...EXTRA.map((x) => ({ part: x.part as PartName, text: x.text })),
    before("/word/_rels/document.xml.rels", "</Relationships>", rels("/word/document.xml", mail)),
    before("/_rels/.rels", "</Relationships>", rels(null)),
    {
      part: "/customXml/_rels/item1.xml.rels" as PartName,
      text: `<Relationships xmlns="${PACKAGE}">${rels("/customXml/item1.xml")}</Relationships>`,
    },
    before(
      CONTENT_TYPES_PART,
      "</Types>",
      EXTRA.map((x) =>
        x.type === undefined ? "" : `<Override PartName="${x.part}" ContentType="${x.type}"/>`,
      ).join(""),
    ),
    {
      part: "/word/settings.xml" as PartName,
      text: textOf(doc, "/word/settings.xml")
        .replace(
          "<w:defaultTabStop",
          `<w:attachedTemplate xmlns:r="${OFFICE}" r:id="rId1"/><w:defaultTabStop`,
        )
        .replace("</w:settings>", '<w:rsids><w:rsidRoot w:val="00AB12CD"/></w:rsids></w:settings>'),
    },
    {
      part: "/word/_rels/settings.xml.rels" as PartName,
      text: `<Relationships xmlns="${PACKAGE}"><Relationship Id="rId1" Type="${OFFICE}/attachedTemplate" Target="file:///C:\\Users\\ansel.rudge\\Survey.dotx" TargetMode="External"/></Relationships>`,
    },
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

const PLANTED =
  "Fulmar|Cover of the survey|Tarn Loxley|tarn@ledge.example|Sorrel Ackley|2021-05-06|south|2021-07-08|drawing of the ledge|picture of the first page|ansel.rudge|00AB12CD".split(
    "|",
  );
const heldIn = (doc: OpenDocument): string[] => {
  const all = packageParts(doc).map(({ name }) => {
    const b = partBytes(doc, name);
    return b?.ok === true ? new TextDecoder().decode(b.bytes) : "";
  });
  return PLANTED.filter((w) => all.some((text) => text.includes(w)));
};

it("a file made like another holds the parts of its look, and no person, date or content of it", async () => {
  const source = other();
  expect(heldIn(opened(source))).toEqual(PLANTED);
  const file = join(dirname(source), "Page.docx");
  const made = await runAo(["new", file, "--like", source], {});
  const now = opened(file);
  expect({ exit: made.exit, kept: heldIn(now) }).toEqual({ exit: 0, kept: [] });
  expect(packageParts(now).map((x) => x.name).sort()).toEqual(
    [
      "/[Content_Types].xml",
      "/_rels/.rels",
      "/word/_rels/document.xml.rels",
      "/word/_rels/settings.xml.rels",
      "/word/document.xml",
      "/word/header2.xml",
      "/word/numbering.xml",
      "/word/settings.xml",
      "/word/styles.xml",
    ].sort(),
  );
  expect(readFileSync(join(`${file}.ao`, "header-footer.md"), "utf8")).toMatch(
    /\[section 1 · header\] Bird office, north$/mu,
  );
});

it("the data a control of the header that stays shows goes along with the header", async () => {
  const control = `<w:sdt><w:sdtPr><w:dataBinding w:xpath="/ns0:CoverPageProperties[1]/ns0:PublishDate[1]" w:storeItemID="${ITEM}"/><w:date/></w:sdtPr><w:sdtContent>${run("July 2021")}</w:sdtContent></w:sdt>`;
  const source = other(control);
  const file = join(dirname(source), "Page.docx");
  expect((await runAo(["new", file, "--like", source], {})).exit).toBe(0);
  const now = opened(file);
  expect(textOf(now, "/customXml/item1.xml")).toBe(textOf(opened(source), "/customXml/item1.xml"));
  expect(heldIn(now)).toEqual(["2021-07-08"]);
});
