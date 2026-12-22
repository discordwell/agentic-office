// A slide's p:timing: what animations name, which is all the writer needs to keep them true. Each effect node with
// its shape and paragraph targets and the shape that triggers its sequence; the media nodes; the interactive
// sequences by their trigger; the build list.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { childElements, localName, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { packageParts } from "../opc/index.ts";
import type { SlideModel, TimingModel, TimingTarget } from "./model.ts";
import { attr, descendants, int, isEl, kid, P, spanOf } from "./xml.ts";

function targetOf(t: XmlTokens, spTgt: number): TimingTarget | null {
  const spid = int(attr(t, spTgt, "spid"));
  if (spid === null) return null;
  const txEl = kid(t, spTgt, "txEl", P);
  const rg = txEl === undefined ? undefined : kid(t, txEl, "pRg", P);
  const st = rg === undefined ? null : int(attr(t, rg, "st"));
  const end = rg === undefined ? null : int(attr(t, rg, "end"));
  return { spid, paragraphs: st === null || end === null ? null : [st, end] };
}

function targets(t: XmlTokens, el: number): TimingTarget[] {
  const out: TimingTarget[] = [];
  const seen = new Set<string>();
  for (const s of descendants(t, el, "spTgt", P)) {
    const target = targetOf(t, s);
    const key = JSON.stringify(target);
    if (target !== null && !seen.has(key)) {
      seen.add(key);
      out.push(target);
    }
  }
  return out;
}

/** The first shape a node's start conditions name: an interactive sequence's trigger. */
function trigger(t: XmlTokens, cTn: number | undefined): number | null {
  const conds = cTn === undefined ? undefined : kid(t, cTn, "stCondLst", P);
  const spTgt = conds === undefined ? undefined : descendants(t, conds, "spTgt", P)[0];
  return spTgt === undefined ? null : int(attr(t, spTgt, "spid"));
}

/** The trigger of the interactive sequence that holds el, or null in the main sequence. */
function enclosingTrigger(t: XmlTokens, el: number): number | null {
  for (let p = t.parent[el] ?? -1; p !== -1; p = t.parent[p] ?? -1) {
    if (!isEl(t, p, "seq", P)) continue;
    const cTn = kid(t, p, "cTn", P);
    if (cTn !== undefined && attr(t, cTn, "nodeType") === "interactiveSeq") return trigger(t, cTn);
  }
  return null;
}

const BUILDS: ReadonlySet<string> = new Set(["bldP", "bldGraphic", "bldDgm", "bldOleChart"]);

function buildOf(t: XmlTokens, el: number): string {
  const kind = attr(t, el, "build") ?? attr(t, el, "bld");
  if (kind !== undefined) return kind;
  const sub = childElements(t, el)[0];
  return sub === undefined ? "whole" : localName(tagName(t, sub));
}

export function readTiming(t: XmlTokens, part: PartName, el: number): TimingModel {
  const effects = descendants(t, el, "par", P).flatMap((par) => {
    const cTn = kid(t, par, "cTn", P);
    if (cTn === undefined || attr(t, cTn, "presetClass") === undefined) return [];
    return [
      { node: spanOf(t, part, par), targets: targets(t, par), trigger: enclosingTrigger(t, par) },
    ];
  });
  const media = ["video", "audio"].flatMap((name) =>
    descendants(t, el, name, P).flatMap((node) => {
      const m = kid(t, node, "cMediaNode", P);
      const s = m === undefined ? undefined : descendants(t, m, "spTgt", P)[0];
      const spid = s === undefined ? null : int(attr(t, s, "spid"));
      return spid === null ? [] : [{ node: spanOf(t, part, node), spid }];
    }),
  );
  const interactive = descendants(t, el, "seq", P).flatMap((seq) => {
    const cTn = kid(t, seq, "cTn", P);
    const spid =
      cTn !== undefined && attr(t, cTn, "nodeType") === "interactiveSeq" ? trigger(t, cTn) : null;
    return spid === null ? [] : [{ node: spanOf(t, part, seq), trigger: spid }];
  });
  const list = kid(t, el, "bldLst", P);
  const builds = (list === undefined ? [] : childElements(t, list)).flatMap((b) => {
    const spid = int(attr(t, b, "spid"));
    const name = localName(tagName(t, b));
    return spid === null || !BUILDS.has(name) || !isEl(t, b, name, P)
      ? []
      : [{ spid, build: buildOf(t, b), src: spanOf(t, part, b) }];
  });
  return { effects, media, interactive, builds, src: spanOf(t, part, el) };
}

/** Whether a click, or the slide's own time, brings in or takes away a piece of the slide whole. */
export function comeByClicks(doc: OpenDocument, slide: SlideModel): boolean {
  const effects = slide.timing?.effects ?? [];
  if (effects.length === 0) return false;
  const text = packageParts(doc).find((p) => p.name === slide.part)?.xml?.text ?? "";
  return effects.some(
    (e) =>
      /\bpresetClass="(?:entr|exit)"/u.test(text.slice(e.node.from, e.node.to)) &&
      e.targets.some((t) => t.paragraphs === null),
  );
}
