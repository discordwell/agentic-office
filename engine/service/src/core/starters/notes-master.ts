// The notes master of a deck that has none, as a web editor's export or a script's file: PowerPoint makes one the
// first time notes are typed, and a slide's notes page relates to it. Its page is in the deck's own faces and colours,
// a copy of its first master's theme; in the Office theme's where that theme draws with pictures, which a copy of its
// bytes would name without holding them. The presentation lists it after its slide masters, in place of a list whose
// master the file does not have.
import type { PartName } from "@agentic-office/types";
import { prefixFor } from "../deck-refs/run-rels.ts";
import { insertFirst, prefixed } from "../deck-refs/xml-edits.ts";
import { relType, type PartPlan } from "../deck-write/parts.ts";
import { nextPartName, partBytes, relationshipsOf, XML_DECLARATION } from "../opc/index.ts";
import type { DeckModel } from "../pml/index.ts";
import { kid, P, R } from "../pml/xml.ts";
import { elementRange } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { notesMasterXml } from "./pptx-master.ts";
import { OFFICE_THEME, themeXml } from "./theme.ts";

const NOTES_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml";
const THEME = "application/vnd.openxmlformats-officedocument.theme+xml";

function themeOf(plan: PartPlan, deck: DeckModel, name: PartName): void {
  const part = deck.masters[0]?.theme.part ?? null;
  const own = part === null || relationshipsOf(plan.doc, part).length > 0 ? undefined : partBytes(plan.doc, part);
  if (own?.ok === true) plan.copy(name, own.bytes, THEME);
  else plan.add(name, `${XML_DECLARATION}${themeXml(OFFICE_THEME, OFFICE_THEME.name)}`, THEME);
}

function listed(t: XmlTokens, rel: string): XmlSplice {
  const name = prefixed(t, t.root, "notesMasterIdLst");
  const id = `<${prefixed(t, t.root, "notesMasterId")} ${prefixFor(t, R) ?? "r"}:id="${rel}"/>`;
  const text = `<${name}>${id}</${name}>`;
  const old = kid(t, t.root, "notesMasterIdLst", P);
  if (old !== undefined) return { ...elementRange(t, old), text };
  const masters = kid(t, t.root, "sldMasterIdLst", P);
  if (masters === undefined) return insertFirst(t, t.root, text);
  const { to } = elementRange(t, masters);
  return { from: to, to, text };
}

/** Adds the notes master to the plan, and gives its part. */
export function addNotesMaster(plan: PartPlan, deck: DeckModel): PartName {
  const part = nextPartName(plan.doc, "/ppt/notesMasters/", "notesMaster", "xml", []);
  const theme = nextPartName(plan.doc, "/ppt/theme/", "theme", "xml", []);
  plan.add(part, `${XML_DECLARATION}${notesMasterXml()}`, NOTES_MASTER);
  themeOf(plan, deck, theme);
  plan.relate(part, relType("theme"), { part: theme });
  for (const r of relationshipsOf(plan.doc, deck.part))
    if (r.type.endsWith("/notesMaster")) plan.unrelate(deck.part, r.id);
  plan.splice(deck.part, listed(plan.tokens(deck.part), plan.relate(deck.part, relType("notesMaster"), { part })));
  return part;
}
