// The checks of reading revision shapes, as functions of how many shapes they run. Each returns what went wrong; an
// empty list is a pass.
import type { DraftRev, FileId } from "@agentic-office/types";
import type { RevisionShape, ViewContext } from "@agentic-office/contracts";
import { mintInitialAnchors } from "../../anchors/index.ts";
import { DEFAULT_LIMITS, openPackage, savePackage } from "../../opc/index.ts";
import { outline, project, search } from "../../projection/index.ts";
import { docx, p, r } from "../../wml/docx.fixture.ts";
import { entropy, pick, random } from "../../wml/seeded.fixture.ts";
import { unsafeShape } from "./index.ts";
import {
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
} from "@agentic-office/contracts";

const ENTROPY = entropy(2401);
const VIEW: ViewContext = {
  file: "f" as FileId,
  name: "shapes.docx",
  draft: 0 as DraftRev,
  mode: "tracked",
  viewer: { principal: "u", kind: "agent", author: "ao agent (Mara Holtby)" },
  policy: {
    modeOf: () => "tracked",
    protectedParts: () => [],
    docArm: () => CONTROL_SWITCHES,
    sheetView: () => CONTROL_SHEET_VIEW,
    sheetArm: () => CONTROL_SHEET_ARM,
    deckView: () => CONTROL_DECK_VIEW,
    deckArm: () => CONTROL_DECK_ARM,
    pdfView: () => CONTROL_PDF_VIEW,
    pdfArm: () => CONTROL_PDF_ARM,
    maxOpsPerTurn: 1000,
  },
  changedSinceBase: [],
};

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  return a.length === b.length && a.every((x, i) => x === b[i]);
}

/** One revision wrapper around the run, its attributes each well formed or not. */
interface Wrapper {
  readonly kind: "ins" | "del" | "moveTo";
  readonly author: "present" | "absent" | "blank";
  readonly id: "numeric" | "word" | "missing";
}
/** A run inside 0 to 4 wrappers, the outermost first, holding w:t or w:delText, perhaps with a format change. */
interface Shape {
  readonly wrappers: readonly Wrapper[];
  readonly text: "w:t" | "w:delText";
  readonly format: "none" | Wrapper["author"];
}

const AUTHORS = ["present", "absent", "blank"] as const;
const IDS = ["numeric", "word", "missing"] as const;
const MOSTLY = [8, 1, 1];

function drawShape(rand: () => number): Shape {
  const wrappers = Array.from({ length: Math.floor(rand() * 5) }, () => ({
    kind: pick(rand, ["ins", "del", "moveTo"] as const),
    author: pick(rand, AUTHORS, MOSTLY),
    id: pick(rand, IDS, MOSTLY),
  }));
  const deleted = wrappers.some((w) => w.kind === "del");
  const fits = rand() < 0.8;
  return {
    wrappers,
    text: deleted === fits ? "w:delText" : "w:t",
    format: rand() < 0.7 ? "none" : pick(rand, AUTHORS),
  };
}

/**
 * The shapes a reader must refuse, from the markup's rules and not from the reader: every revision names its author
 * and has a numeric w:id; deleted text is w:delText and only deleted text is; revisions nest at most two deep, and
 * the one nesting is a deletion inside an insertion or a move's new place; a move half has its other half and its
 * range.
 */
function expectedShapes(s: Shape): Set<RevisionShape> {
  const out = new Set<RevisionShape>();
  const ws = s.wrappers;
  if (ws.some((w) => w.author !== "present") || (s.format !== "none" && s.format !== "present"))
    out.add("revision_without_author");
  if (ws.some((w) => w.id !== "numeric")) out.add("malformed_markup");
  if (ws.length > 2) out.add("nested_too_deep");
  if (ws.slice(1).some((w, i) => !(ws[i]?.kind !== "del" && w.kind === "del")))
    out.add("malformed_markup");
  if (ws.some((w) => w.kind === "del") !== (s.text === "w:delText")) out.add("malformed_markup");
  // A move half outside a move range, with no other half, is a move the core cannot resolve.
  if (ws.some((w) => w.kind === "moveTo")) out.add("move_unpaired");
  return out;
}

function xmlOf(s: Shape, k: number): string {
  let n = 10 * k;
  const attrs = (author: Wrapper["author"], id: Wrapper["id"]): string => {
    n += 1;
    const i = id === "missing" ? "" : ` w:id="${id === "numeric" ? n : `r${n}`}"`;
    const a = author === "absent" ? "" : ` w:author="${author === "blank" ? " " : "Talia Ferro"}"`;
    return `${i}${a} w:date="2026-11-02T10:31:00Z"`;
  };
  const change =
    s.format === "none"
      ? ""
      : `<w:rPr><w:b/><w:rPrChange${attrs(s.format, "numeric")}><w:rPr/></w:rPrChange></w:rPr>`;
  let xml = `<w:r>${change}<${s.text} xml:space="preserve">fee ${k}</${s.text}></w:r>`;
  for (const w of [...s.wrappers].reverse())
    xml = `<w:${w.kind}${attrs(w.author, w.id)}>${xml}</w:${w.kind}>`;
  return xml;
}

const TURN = {
  draft: 0 as DraftRev,
  landed: 0,
  reverted: 0,
  displaced: [],
  openRefusals: [],
  unknownCalls: [],
};

/** One generated shape in a package: what reading it got wrong, or [] when it read and refused as it must. */
function caseProblems(xml: string, expected: ReadonlySet<RevisionShape>): string[] {
  const bytes = docx({
    body: `${p(r("Before "), xml, r(" after."))}${p(r("A plain paragraph."))}`,
  });
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return [`${xml}: refused as ${opened.refusal.reason}`];
  const state = { doc: opened.doc, anchors: mintInitialAnchors(opened.doc, ENTROPY) };
  const read = project(state, { scope: "body", limit: 60, budgetChars: 16_000 }, VIEW);
  outline(state, VIEW, TURN);
  search(state, { text: "after" }, { limit: 20 }, VIEW);
  const [first, second] = read.blocks;
  if (first === undefined || second === undefined) return [`${xml}: the blocks were not read`];
  const out: string[] = [];
  const refusal = unsafeShape(state, first.anchor);
  if (expected.size === 0 && refusal !== null) out.push(`${xml}: a sound shape was refused`);
  if (expected.size > 0 && (refusal === null || !expected.has(refusal.shape)))
    out.push(
      `${xml}: refused as ${JSON.stringify(refusal)}, not one of ${[...expected].join(", ")}`,
    );
  if (unsafeShape(state, second.anchor) !== null) out.push(`${xml}: the plain block was refused`);
  if (!sameBytes(savePackage(opened.doc), bytes))
    out.push(`${xml}: reading changed the saved bytes`);
  return out;
}

/**
 * `count` generated shapes: each malformed one gives a typed refusal, each sound one none, none throws. `seen`
 * names the shapes the draw expected at least once, and "sound", so a draw that missed one shows.
 */
export function shapeProblems(count: number): {
  readonly problems: string[];
  readonly seen: string[];
} {
  const rand = random(24);
  const problems: string[] = [];
  const seen = new Set<string>();
  for (let k = 0; k < count; k++) {
    const shape = drawShape(rand);
    const expected = expectedShapes(shape);
    for (const e of expected.size === 0 ? ["sound"] : expected) seen.add(e);
    problems.push(...caseProblems(xmlOf(shape, k), expected));
  }
  return { problems, seen: [...seen].sort() };
}

/** What a draw of shapes must reach: every shape the reader can find on its own, and sound ones. */
export const ALL_SEEN: readonly string[] = [
  "malformed_markup",
  "move_unpaired",
  "nested_too_deep",
  "revision_without_author",
  "sound",
];

const BROKEN = [
  '<w:ins w:id="1" w:author="A"><w:r><w:t>x</w:t></w:r>',
  '<w:ins w:id="1" w:author="A"><w:r><w:t>x</w:t></w:r></w:del>',
  '<w:del w:id="1" w:author="A" w:author="B"><w:r><w:delText>x</w:delText></w:r></w:del>',
  '<w:ins w:id="1" w:author="A"><w:r><x:t>x</x:t></w:r></w:ins>',
];

/** Broken revision markup in a package: each one is refused as malformed XML, with a reason. */
export function brokenProblems(): string[] {
  return BROKEN.flatMap((broken) => {
    const opened = openPackage(docx({ body: `<w:p>${broken}</w:p>` }), DEFAULT_LIMITS);
    return !opened.ok && opened.refusal.reason === "xml_malformed" && opened.refusal.detail !== ""
      ? []
      : [`${broken}: ${opened.ok ? "opened" : opened.refusal.reason}`];
  });
}
