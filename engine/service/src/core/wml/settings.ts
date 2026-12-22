// The settings part's elements in schema order (ECMA-376 Part 1 17.15.1.78, CT_Settings), and one of them set.
import { appendToRoot } from "../opc/edits.ts";
import { elementRange, spliceXml, tagName } from "../xml/index.ts";
import { children, type Named } from "./names.ts";

const SETTINGS: readonly string[] = [
  "writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries",
  "displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData embedTrueTypeFonts",
  "embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader",
  "bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors hideGrammaticalErrors activeWritingStyle proofState",
  "formsDesign attachedTemplate linkStyles stylePaneFormatFilter stylePaneSortMethod documentType mailMerge",
  "revisionView trackRevisions doNotTrackMoves doNotTrackFormatting documentProtection autoFormatOverride",
  "styleLockTheme styleLockQFSet defaultTabStop autoHyphenation consecutiveHyphenLimit hyphenationZone",
  "doNotHyphenateCaps showEnvelope summaryLength clickAndTypeStyle defaultTableStyle evenAndOddHeaders",
  "bookFoldRevPrinting bookFoldPrinting bookFoldPrintingSheets drawingGridHorizontalSpacing",
  "drawingGridVerticalSpacing displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery",
  "doNotUseMarginsForDrawingGridOrigin drawingGridHorizontalOrigin drawingGridVerticalOrigin doNotShadeFormData",
  "noPunctuationKerning characterSpacingControl printTwoOnOne strictFirstAndLastChars noLineBreaksAfter",
  "noLineBreaksBefore savePreviewPicture doNotValidateAgainstSchema saveInvalidXml ignoreMixedContent",
  "alwaysShowPlaceholderText doNotDemarcateInvalidXml saveXmlDataOnly useXSLTWhenSaving saveThroughXslt",
  "showXMLTags alwaysMergeEmptyNamespace updateFields hdrShapeDefaults footnotePr endnotePr compat docVars rsids",
  "mathPr attachedSchema themeFontLang clrSchemeMapping doNotIncludeSubdocsInStats doNotAutoCompressPictures",
  "forceUpgrade captions readModeInkLockDown smartTagType schemaLibrary shapeDefaults doNotEmbedSmartTags",
  "decimalSymbol listSeparator",
].flatMap((x) => x.split(" "));

/**
 * The settings part's text with its element `local` as `xml` gives it, in the part's prefix `el` writes; "" takes it
 * out. An element of another namespace (w14:docId, w15:chartTrackingRefBased) follows every one of these.
 */
export function withSetting(n: Named, local: string, xml: (el: (local: string) => string) => string): string {
  const root = n.t.root;
  const prefix = /^([^:]+):/u.exec(tagName(n.t, root))?.[1] ?? "";
  const text = xml((x) => (prefix === "" ? x : `${prefix}:${x}`));
  const kids = children(n, root);
  const own = kids.find((c) => n.name[c] === `w:${local}`);
  if (own !== undefined) return spliceXml(n.t.source, [{ ...elementRange(n.t, own), text }]);
  const rank = SETTINGS.indexOf(local);
  const placeOf = (c: number): number => {
    const at = SETTINGS.indexOf((n.name[c] ?? "").replace(/^\w+:/u, ""));
    return at < 0 ? SETTINGS.length : at;
  };
  const next = kids.find((c) => placeOf(c) > rank);
  if (next === undefined) return spliceXml(n.t.source, [appendToRoot(n.t, text)]);
  const at = n.t.start[next] ?? 0;
  return spliceXml(n.t.source, [{ from: at, to: at, text }]);
}
