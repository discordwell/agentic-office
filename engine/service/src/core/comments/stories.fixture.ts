// Written by hand, so the core is not tested only on its own output.
import { strToU8, zipSync } from "fflate";
import type {
  ApplyContext,
  DocPolicy,
  DocState,
  ProjectedBlock,
  ProtectedPart,
  TextBlock,
  ViewContext,
} from "@agentic-office/contracts";
import type {
  AnchorId,
  DocOp,
  DraftRev,
  FileId,
  OpId,
  ProposalId,
  StoryScope,
  ToolActor,
  TurnStamp,
} from "@agentic-office/types";
import { entropy } from "../wml/seeded.fixture.ts";
import { mintInitialAnchors } from "../anchors/mint.ts";
import { DEFAULT_LIMITS, openPackage, packagePart, savePackage } from "../opc/index.ts";
import { applyNumbered } from "../ops/apply.ts";
import type { ApplyOutcome } from "@agentic-office/contracts";
import { project } from "../projection/project.ts";
import {
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
} from "@agentic-office/contracts";

const NS = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"',
  'xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"',
].join(" ");
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MS = "http://schemas.microsoft.com/office";
const ML = "application/vnd.openxmlformats-officedocument.wordprocessingml";

export const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
export const r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const mark = (kind: "footnote" | "endnote"): string =>
  `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>`;
const SEPARATORS = (kind: "footnote" | "endnote"): string =>
  `<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}>` +
  `<w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`;

/** Another author's thread on "Clinics shall report": a comment and a reply, the reply resolved or not. */
export const THREAD: {
  readonly body: string;
  readonly comments: string;
  readonly extended: string;
  readonly ids: string;
} = {
  body: p(
    '<w:commentRangeStart w:id="1"/><w:commentRangeStart w:id="2"/>',
    r("Clinics shall report"),
    '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>',
    '<w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r>',
    r(" within 24 hours."),
  ),
  comments:
    '<w:comment w:id="1" w:author="Legal" w:date="2026-11-02T10:00:00Z"><w:p w14:paraId="1A2B3C01"><w:r><w:annotationRef/></w:r><w:r><w:t>Check against rule 14-220.</w:t></w:r></w:p></w:comment>' +
    '<w:comment w:id="2" w:author="Jane Doe" w:date="2026-11-02T11:00:00Z"><w:p w14:paraId="1A2B3C02"><w:r><w:annotationRef/></w:r><w:r><w:t>Agreed, it says 48.</w:t></w:r></w:p></w:comment>',
  extended:
    '<w15:commentEx w15:paraId="1A2B3C01" w15:done="0"/><w15:commentEx w15:paraId="1A2B3C02" w15:paraIdParent="1A2B3C01" w15:done="0"/>',
  ids: '<w16cid:commentId w16cid:paraId="1A2B3C01" w16cid:durableId="0000AB01"/><w16cid:commentId w16cid:paraId="1A2B3C02" w16cid:durableId="0000AB02"/>',
};

export interface StoryParts {
  readonly body?: string;
  /** Another author's thread in the package's comment parts, with its markers in the body. */
  readonly thread?: boolean;
  /** A people part that names Legal. */
  readonly people?: boolean;
}

/** The body, a header, a footer, two footnotes (the second of two paragraphs) and an endnote. */
export function storiesDocx(parts: StoryParts = {}): Uint8Array {
  const body =
    (parts.body ?? p(r("The memo opens here."), '<w:r><w:footnoteReference w:id="1"/></w:r>')) +
    p(
      r("A second note"),
      '<w:r><w:footnoteReference w:id="2"/></w:r>',
      r(" and an endnote"),
      '<w:r><w:endnoteReference w:id="1"/></w:r>',
    ) +
    (parts.thread === true ? THREAD.body : "") +
    p(r("The last paragraph."));
  const sect =
    '<w:sectPr><w:headerReference w:type="default" r:id="rHdr"/><w:footerReference w:type="default" r:id="rFtr"/></w:sectPr>';
  const extra: [string, string, string, string, string][] = [
    [
      "header1.xml",
      `${REL}/header`,
      "header+xml",
      "w:hdr",
      p(r("Clinic reporting memo")) + p(r("Draft for review")),
    ],
    ["footer1.xml", `${REL}/footer`, "footer+xml", "w:ftr", p(r("Page footer text"))],
    [
      "footnotes.xml",
      `${REL}/footnotes`,
      "footnotes+xml",
      "w:footnotes",
      SEPARATORS("footnote") +
        `<w:footnote w:id="1">${p(mark("footnote"), r(" See rule 14-220."))}</w:footnote>` +
        `<w:footnote w:id="2">${p(mark("footnote"), r(" First part."))}${p(r("Second part."))}</w:footnote>`,
    ],
    [
      "endnotes.xml",
      `${REL}/endnotes`,
      "endnotes+xml",
      "w:endnotes",
      SEPARATORS("endnote") +
        `<w:endnote w:id="1">${p(mark("endnote"), r(" The endnote."))}</w:endnote>`,
    ],
  ];
  if (parts.thread === true)
    extra.push(
      ["comments.xml", `${REL}/comments`, "comments+xml", "w:comments", THREAD.comments],
      [
        "commentsExtended.xml",
        `${MS}/2011/relationships/commentsExtended`,
        "commentsExtended+xml",
        "w15:commentsEx",
        THREAD.extended,
      ],
      [
        "commentsIds.xml",
        `${MS}/2016/09/relationships/commentsIds`,
        "commentsIds+xml",
        "w16cid:commentsIds",
        THREAD.ids,
      ],
    );
  if (parts.people === true)
    extra.push([
      "people.xml",
      `${MS}/2011/relationships/people`,
      "people+xml",
      "w15:people",
      '<w15:person w15:author="Legal"><w15:presenceInfo w15:providerId="None" w15:userId="Legal"/></w15:person>',
    ]);
  const ids = ["rHdr", "rFtr", "rFn", "rEn", "rCm", "rCx", "rCi", "rPp"];
  const files: Record<string, Uint8Array> = {
    "[Content_Types].xml": strToU8(
      `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${ML}.document.main+xml"/>${extra.map(([f, , t]) => `<Override PartName="/word/${f}" ContentType="${ML}.${t}"/>`).join("")}</Types>`,
    ),
    "_rels/.rels": strToU8(
      `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
    ),
    "word/document.xml": strToU8(
      `${DECL}<w:document ${NS}><w:body>${body}${sect}</w:body></w:document>`,
    ),
    "word/_rels/document.xml.rels": strToU8(
      `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${extra.map(([f, type], i) => `<Relationship Id="${ids[i] ?? ""}" Type="${type}" Target="${f}"/>`).join("")}</Relationships>`,
    ),
  };
  for (const [file, , , root, inner] of extra)
    files[`word/${file}`] = strToU8(`${DECL}<${root} ${NS}>${inner}</${root}>`);
  return zipSync(files, { level: 6, mtime: new Date("2026-01-01T00:00:00Z") });
}

export const STAMP: TurnStamp = {
  author: "ao agent (Mara Holtby)",
  date: "2026-11-21T09:00:00Z",
};
export const ACTOR: ToolActor = { principal: "user-dana", kind: "agent", author: STAMP.author };

export function policy(parts: readonly ProtectedPart[]): DocPolicy {
  return {
    modeOf: () => "tracked",
    protectedParts: () => parts,
    docArm: () => CONTROL_SWITCHES,
    sheetView: () => CONTROL_SHEET_VIEW,
    sheetArm: () => CONTROL_SHEET_ARM,
    deckView: () => CONTROL_DECK_VIEW,
    deckArm: () => CONTROL_DECK_ARM,
    pdfView: () => CONTROL_PDF_VIEW,
    pdfArm: () => CONTROL_PDF_ARM,
    maxOpsPerTurn: 1000,
  };
}
export const DEFAULT_POLICY: DocPolicy = policy(["header", "footer"]);
export const OPEN_POLICY: DocPolicy = policy([]);

export function openStories(bytes: Uint8Array): DocState {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return { doc: opened.doc, anchors: mintInitialAnchors(opened.doc, entropy(7)) };
}

export function ctxOf(mode: "tracked" | "direct", pol: DocPolicy, firstOp = 1): ApplyContext {
  return {
    file: "memo" as FileId,
    actor: ACTOR,
    mode,
    stamp: STAMP,
    proposal: "proposal-u11" as ProposalId,
    firstOp: firstOp as OpId,
    policy: pol,
    displaced: [],
    draft: 1 as DraftRev,
  };
}

export function viewOfPolicy(pol: DocPolicy): ViewContext {
  return {
    file: "memo" as FileId,
    name: "memo.docx",
    draft: 0 as DraftRev,
    mode: "tracked",
    viewer: ACTOR,
    policy: pol,
    changedSinceBase: [],
  };
}

export function blocksOf(
  state: DocState,
  scope: StoryScope,
  pol: DocPolicy = OPEN_POLICY,
): ProjectedBlock[] {
  return [
    ...project(state, { scope, limit: 500, budgetChars: 1_000_000 }, viewOfPolicy(pol)).blocks,
  ];
}

export function textsOf(
  state: DocState,
  scope: StoryScope,
  pol: DocPolicy = OPEN_POLICY,
): TextBlock[] {
  return blocksOf(state, scope, pol).filter((b): b is TextBlock => "text" in b);
}

export function anchorIn(state: DocState, scope: StoryScope, text: string): AnchorId {
  const hit = textsOf(state, scope).find((b) => b.text.includes(text));
  if (hit === undefined) throw new Error(`no ${scope} block holds ${JSON.stringify(text)}`);
  return hit.anchor;
}

/** Applies ops numbered from firstOp, under a policy and mode. */
export function applyIn(
  state: DocState,
  ops: readonly DocOp[],
  mode: "tracked" | "direct" = "tracked",
  pol: DocPolicy = OPEN_POLICY,
  firstOp = 1,
): ApplyOutcome {
  const numbered = ops.map((op, k) => ({ op, id: (firstOp + k) as OpId }));
  return applyNumbered(state, numbered, ctxOf(mode, pol, firstOp)).outcome;
}

export function reopened(state: DocState): DocState {
  const opened = openPackage(savePackage(state.doc), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return { doc: opened.doc, anchors: state.anchors };
}

export function partText(state: DocState, name: string): string | undefined {
  return packagePart(state.doc, name)?.xml?.text;
}
