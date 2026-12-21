// A new Word file made like another takes that file's look, not its history: nothing of the other file's properties
// goes into it, whatever that file calls the parts that hold them and whatever prefixes it writes them under. A
// custom property its header's field shows stays, as Word prints an error in the field's place without it.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006";
const VT = `xmlns:vt="${OFFICE}/docPropsVTypes"`;

/** How a program names a file's property parts, and the prefixes it writes the core ones under ("" for none). */
interface Form {
  readonly core: string;
  readonly app: string;
  readonly custom: string;
  readonly cp: string;
  readonly dc: string;
  readonly terms: string;
}
const WORD: Form = {
  core: "docProps/core.xml",
  app: "docProps/app.xml",
  custom: "docProps/custom.xml",
  cp: "cp",
  dc: "dc",
  terms: "dcterms",
};
const DOTNET: Form = {
  ...WORD,
  core: "package/services/metadata/core-properties/5d0c7e1b92.psmdcp",
  cp: "",
};
const FORMS: readonly (readonly [string, Form])[] = [
  ["under Word's names", WORD],
  ["in the part .NET's packaging names", DOTNET],
  [
    "in parts with a number",
    {
      ...WORD,
      core: "docProps/core2.xml",
      app: "docProps/app2.xml",
      custom: "docProps/custom2.xml",
    },
  ],
  ["under prefixes of its own", { ...WORD, cp: "k", dc: "d", terms: "t" }],
];

function coreXml({ cp, dc, terms }: Form): string {
  const k = cp === "" ? "" : `${cp}:`;
  const bound = `xmlns${cp === "" ? "" : `:${cp}`}="${PACKAGE}/metadata/core-properties" xmlns:${dc}="http://purl.org/dc/elements/1.1/" xmlns:${terms}="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"`;
  const el = (name: string, text: string): string => `<${name}>${text}</${name}>`;
  const date = (name: string, day: string): string =>
    `<${terms}:${name} xsi:type="${terms}:W3CDTF">${day}T09:00:00Z</${terms}:${name}>`;
  const held = [
    el(`${dc}:title`, "Spring tidesheet"),
    el(`${dc}:subject`, "Tides at Marl"),
    el(`${dc}:creator`, "Ansel Rudge"),
    el(`${k}keywords`, "neap, ebb"),
    el(`${dc}:description`, "For the slipway office"),
    el(`${k}lastModifiedBy`, "Sorrel Ackley"),
    el(`${k}revision`, "731"),
    el(`${k}lastPrinted`, "2021-04-06T08:00:00Z"),
    date("created", "2020-03-02"),
    date("modified", "2020-03-05"),
    el(`${k}category`, "Slipway papers"),
    el(`${k}contentStatus`, "Approved"),
    el(`${dc}:identifier`, "TS-0457"),
    el(`${k}version`, "4.27"),
  ];
  return `<${k}coreProperties ${bound}>${held.join("")}</${k}coreProperties>`;
}
const APP = `<Properties xmlns="${OFFICE}/extended-properties" ${VT}><Template>Slipway.dotx</Template><TotalTime>4321</TotalTime><Pages>581</Pages><Words>8765</Words><Characters>45678</Characters><Application>Word</Application><Manager>Ivo Quarm</Manager><Company>Dunmarrow Boats</Company><AppVersion>16.0000</AppVersion></Properties>`;
const custom = (pid: number, name: string, value: string): string =>
  `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${pid}" name="${name}"><vt:lpwstr>${value}</vt:lpwstr></property>`;
const CUSTOM = `<Properties xmlns="${OFFICE}/custom-properties" ${VT}>${custom(2, "Client", "Orla Fenwray")}${custom(3, "Winch", "Q-88")}</Properties>`;
/** What those three parts say of the file. */
const PLANTED =
  "Spring tidesheet|Tides at Marl|Ansel Rudge|neap, ebb|slipway office|Sorrel Ackley|731|2021-04-06|2020-03-02|2020-03-05|Slipway papers|Approved|TS-0457|4.27|Slipway.dotx|4321|581|8765|45678|Ivo Quarm|Dunmarrow Boats|Client|Orla Fenwray|Winch|Q-88".split(
    "|",
  );

const opened = (file: string): OpenDocument => {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!o.ok) throw new Error(o.refusal.detail);
  return o.doc;
};
const textOf = (doc: OpenDocument, part: string): string => {
  const x = partXml(doc, part);
  return x?.ok === true ? x.xml.text : "";
};
/** The planted words any part of the file still holds. */
const heldIn = (file: string): string[] => {
  const all = packageParts(opened(file)).map((p) => p.xml?.text ?? "");
  return PLANTED.filter((w) => all.some((text) => text.includes(w)));
};

/** A file whose three property parts are named and written as this form has it, its header these blocks. */
function withProperties(form: Form, header?: string): string {
  const file = wordFile(
    "Tidesheet.docx",
    '<w:p><w:r><w:t xml:space="preserve">High water at noon.</w:t></w:r></w:p>',
    header,
  );
  const doc = opened(file);
  const rels = "/_rels/.rels" as PartName;
  const parts = [
    [form.core, coreXml(form), "package.core-properties", `${PACKAGE}/relationships/metadata/core-properties`],
    [form.app, APP, "officedocument.extended-properties", `${OFFICE}/relationships/extended-properties`],
    [form.custom, CUSTOM, "officedocument.custom-properties", `${OFFICE}/relationships/custom-properties`],
  ] as const;
  const before = (text: string, end: string, add: string): string => text.replace(end, `${add}${end}`);
  const r = replaceParts(doc, [
    ...parts.map(([name, text]) => ({ part: `/${name}` as PartName, text })),
    {
      part: CONTENT_TYPES_PART,
      text: before(
        textOf(doc, CONTENT_TYPES_PART),
        "</Types>",
        parts
          .map(([name, , type]) => `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-${type}+xml"/>`)
          .join(""),
      ),
    },
    {
      part: rels,
      text: before(
        textOf(doc, rels),
        "</Relationships>",
        parts.map(([name, , , type], k) => `<Relationship Id="rP${k}" Type="${type}" Target="/${name}"/>`).join(""),
      ),
    },
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

const lineOf = (file: string): string =>
  readFileSync(join(`${file}.ao`, "styles.md"), "utf8")
    .split("\n")
    .find((l) => l.startsWith("File properties: ")) ?? "";

describe.each(FORMS)("a file made like one that keeps its properties %s", (_how, form) => {
  it("holds none of them", async () => {
    const other = withProperties(form);
    expect(heldIn(other)).toEqual(PLANTED);
    const file = join(dirname(other), "Page.docx");
    const made = await runAo(["new", file, "--like", other], {});
    expect({ exit: made.exit, kept: heldIn(file) }).toEqual({ exit: 0, kept: [] });
  });
});

describe("a file whose properties part .NET's packaging named", () => {
  it("shows them on the folder's line, and a save writes a new one where the others are", async () => {
    const file = withProperties(DOTNET);
    await runAo(["open", file], {});
    const was = lineOf(file);
    for (const shown of [
      'title "Spring tidesheet"',
      'author "Ansel Rudge"',
      'last modified by "Sorrel Ackley"',
      'subject "Tides at Marl"',
    ])
      expect(was).toContain(shown);
    const path = join(`${file}.ao`, "styles.md");
    const now = was.replace('"Ansel Rudge"', '"Ivo Quarm"').replace('"Tides at Marl"', '""');
    writeFileSync(path, readFileSync(path, "utf8").replace(was, now));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    const core = textOf(opened(file), `/${DOTNET.core}`);
    expect(core).toContain("<dc:creator>Ivo Quarm</dc:creator>");
    expect(core).not.toContain("Tides at Marl");
    const parts = packageParts(opened(file)).map((p) => p.name);
    expect(parts).not.toContain("/docProps/core.xml");
  });
});

describe("a custom property of the other file", () => {
  it("stays where the header shows it through a field, and the others go", async () => {
    const run = (inner: string): string => `<w:r>${inner}</w:r>`;
    const field = [
      run('<w:fldChar w:fldCharType="begin"/>'),
      run('<w:instrText xml:space="preserve"> DOCPROPERTY  </w:instrText>'),
      run('<w:instrText xml:space="preserve">winch  \\* MERGEFORMAT </w:instrText>'),
      run('<w:fldChar w:fldCharType="separate"/>'),
      run("<w:t>Q-88</w:t>"),
      run('<w:fldChar w:fldCharType="end"/>'),
    ];
    const other = withProperties(WORD, `<w:p>${field.join("")}</w:p>`);
    const file = join(dirname(other), "Page.docx");
    expect((await runAo(["new", file, "--like", other], {})).exit).toBe(0);
    expect(textOf(opened(file), "/docProps/custom.xml")).toContain(custom(3, "Winch", "Q-88"));
    expect(heldIn(file)).toEqual(["Winch", "Q-88"]);
  });
});
