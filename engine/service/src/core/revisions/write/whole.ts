// Every tracked change of a file accepted or rejected, those of its styles, comments and lists too.
import type { DocState, OpenDocument } from "@agentic-office/contracts";
import { packageParts, replaceParts, type PartEdit } from "../../opc/index.ts";
import { nameElements, type Named } from "../../wml/names.ts";
import { elementRange, spliceXml, TOKEN, tokenizeXml, type XmlSplice } from "../../xml/index.ts";
import { counter } from "../../anchors/counter.ts";
import { mintInitialAnchors } from "../../anchors/index.ts";
import { revisionsOf } from "../registry/index.ts";
import { acceptRevisions, rejectRevisions } from "./review.ts";

export function decideWhole(doc: OpenDocument, choice: "accept" | "reject"): OpenDocument {
  const keys = revisionsOf(doc).entries.flatMap((e) => (e.shape === null ? [e.key] : []));
  const state: DocState = { doc, anchors: mintInitialAnchors(doc, counter()) };
  const decided = keys.length === 0 ? doc : (choice === "accept" ? acceptRevisions(state, keys) : rejectRevisions(state, keys)).doc;
  return swept(decided, choice);
}

const INTO = new Set(["w:ins", "w:moveTo"]);
const OUT_OF = new Set(["w:del", "w:moveFrom"]);
const RANGES = /^w:move(?:From|To)Range(?:Start|End)$/u;
/** What says how something was and nothing of what it is; a rejected one that is left would lose that. */
const WAS = new Set(["w:tblGridChange", "w:numberingChange"]);

/**
 * What the review of single changes leaves alone since its shape is not whole, as a move without its other half: the
 * words that a deletion or a move took stay out, or come back, and the marks go.
 */
function sweep(n: Named, choice: "accept" | "reject"): XmlSplice[] {
  const { t } = n;
  const out: XmlSplice[] = [];
  const cut = (i: number): void => void out.push({ from: t.start[i] ?? 0, to: t.start[i + 1] ?? t.source.length, text: "" });
  for (let i = 0; i < t.count; i++) {
    const name = n.name[i] ?? "";
    const stays = choice === "accept" ? INTO : OUT_OF;
    const goes = choice === "accept" ? OUT_OF : INTO;
    if (WAS.has(name) || RANGES.test(name) || (choice === "accept" && name.endsWith("PrChange")) || (goes.has(name) && t.kind[i] === TOKEN.start)) {
      out.push({ ...elementRange(t, i), text: "" });
      i = t.kind[i] === TOKEN.start ? (t.pair[i] ?? i) : i;
    } else if (stays.has(name) || goes.has(name)) {
      cut(i);
      if (t.kind[i] === TOKEN.start) cut(t.pair[i] ?? i);
    } else if (choice === "reject" && (name === "w:delText" || name === "w:delInstrText")) {
      const to = name === "w:delText" ? "t" : "instrText";
      const own = [i, ...(t.kind[i] === TOKEN.start ? [t.pair[i] ?? i] : [])];
      for (const at of own) out.push(renamed(n, at, to));
    }
  }
  return out;
}

function renamed({ t }: Named, at: number, to: string): XmlSplice {
  const end = t.nameEnd[at] ?? 0;
  const from = t.source.lastIndexOf("del", end);
  return { from, to: end, text: to };
}

const LEFT = /<\/?(?:[\w.-]+:)?(?:ins|del|moveFrom|moveTo|delText|delInstrText|\w+Change|move(?:From|To)Range\w+)\b/u;

function swept(doc: OpenDocument, choice: "accept" | "reject"): OpenDocument {
  const edits = packageParts(doc).flatMap(({ name, xml }): PartEdit[] => {
    if (xml === null || !name.startsWith("/word/") || !LEFT.test(xml.text)) return [];
    const read = tokenizeXml(xml.text);
    const splices = read.ok ? sweep(nameElements(read.tokens), choice) : [];
    return splices.length === 0 ? [] : [{ part: name, text: spliceXml(xml.text, splices) }];
  });
  if (edits.length === 0) return doc;
  const r = replaceParts(doc, edits);
  if (!r.ok) throw new Error(`the decided parts do not read: ${r.refusal.detail}`);
  return r.doc;
}
