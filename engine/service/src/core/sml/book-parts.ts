// The workbook-level parts the reader models or reads from: styles, shared strings, the theme, cell metadata, the
// people of threaded comments and docProps/app.xml. Each is found through the relationship that names its type.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { partXml, relationshipsOf, transitionalType, type Relationship } from "../opc/index.ts";
import { textContent } from "../xml/access.ts";
import type { WorkMeter } from "../xml/meter.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { paletteOf, themeColors } from "./colors.ts";
import { lastSegment } from "./kept-kinds.ts";
import { CM_IS_DYNAMIC, dynamicTest, type DynamicTest } from "./metadata.ts";
import type { SharedStrings } from "./model.ts";
import { readPersons } from "./notes.ts";
import { once } from "./once.ts";
import { NO_STRINGS, readSharedStrings } from "./strings.ts";
import { dxfFacts, readStyles, type DxfFacts, type StylesRead } from "./styles.ts";
import { kid } from "./xml.ts";

export interface BookParts {
  readonly styles: StylesRead;
  readonly dxfs: readonly DxfFacts[];
  readonly strings: SharedStrings;
  readonly dynamic: DynamicTest;
  readonly persons: ReadonlyMap<string, string>;
  readonly savedBy: { readonly app: string | null; readonly version: string | null };
  readonly themed: boolean;
  /** The parts read here that the model holds, so none is listed as kept. */
  readonly modeled: readonly PartName[];
}
type Read<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly refusal: PackageRefusal };

export function relOfType(
  rels: readonly Relationship[],
  segment: string,
): Relationship | undefined {
  return rels.find((r) => r.part !== null && lastSegment(transitionalType(r.type)) === segment);
}

/** A part's tokens; a part that is not well formed refuses the read, and a missing one gives null. */
export function tokensOf(
  doc: OpenDocument,
  part: PartName | null | undefined,
  meter: WorkMeter,
): Read<XmlTokens | null> {
  if (part === null || part === undefined) return { ok: true, value: null };
  const r = partXml(doc, part, meter);
  if (r === undefined) return { ok: true, value: null };
  return r.ok ? { ok: true, value: r.xml.tokens } : { ok: false, refusal: r.refusal };
}

/** A part the model does not depend on: one that is not well formed reads as absent. */
function optional(
  doc: OpenDocument,
  part: PartName | null | undefined,
  meter: WorkMeter,
): XmlTokens | null {
  const r = tokensOf(doc, part, meter);
  return r.ok ? r.value : null;
}

const EXT = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";

function savedByOf(doc: OpenDocument, meter: WorkMeter): BookParts["savedBy"] {
  const t = optional(
    doc,
    relOfType(relationshipsOf(doc, null), "extended-properties")?.part,
    meter,
  );
  if (t === null) return { app: null, version: null };
  const text = (name: string): string | null => {
    const e = kid(t, t.root, name, EXT);
    return e === undefined ? null : textContent(t, e);
  };
  return { app: text("Application"), version: text("AppVersion") };
}

const NOBODY: ReadonlyMap<string, string> = new Map();

/** Stands for the styles and the theme of a workbook that has neither, so that they are the same at each read. */
const NO_LOOKS = {};

function looksOf(styles: XmlTokens | null, theme: XmlTokens | null): Pick<BookParts, "styles" | "dxfs"> {
  const palette = paletteOf(styles, theme === null ? [] : themeColors(theme));
  return { styles: readStyles(styles, palette), dxfs: dxfFacts(styles, palette) };
}

export function readBookParts(
  doc: OpenDocument,
  main: PartName,
  meter: WorkMeter,
): Read<BookParts> {
  const rels = relationshipsOf(doc, main);
  const stylesPart = relOfType(rels, "styles")?.part ?? null;
  const stringsPart = relOfType(rels, "sharedStrings")?.part ?? null;
  const styles = tokensOf(doc, stylesPart, meter);
  if (!styles.ok) return styles;
  const strings = tokensOf(doc, stringsPart, meter);
  if (!strings.ok) return strings;
  const themePart = relOfType(rels, "theme")?.part ?? null;
  const theme = optional(doc, themePart, meter);
  const [t, sheet] = [strings.value, styles.value];
  const sst = t === null || stringsPart === null ? NO_STRINGS : once(t, "strings", [stringsPart], () => readSharedStrings(t, stringsPart));
  if (typeof sst === "string")
    return { ok: false, refusal: { reason: "xml_malformed", detail: sst } };
  const metadata = optional(doc, relOfType(rels, "sheetMetadata")?.part, meter);
  const persons = optional(doc, relOfType(rels, "person")?.part, meter);
  return {
    ok: true,
    value: {
      ...once(sheet ?? theme ?? NO_LOOKS, "looks", [theme], () => looksOf(sheet, theme)),
      strings: sst,
      dynamic: metadata === null ? CM_IS_DYNAMIC : once(metadata, "dynamic", [], () => dynamicTest(metadata)),
      persons: persons === null ? NOBODY : once(persons, "persons", [], () => readPersons(persons)),
      savedBy: savedByOf(doc, meter),
      themed: themePart !== null,
      modeled: [stylesPart, stringsPart].filter((p): p is PartName => p !== null),
    },
  };
}
