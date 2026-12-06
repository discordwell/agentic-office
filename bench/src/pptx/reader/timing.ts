// A slide's p:timing (ECMA-376 Part 1): each effect (a p:cTn with a presetClass) with its p:spTgt targets and
// paragraph ranges, the build list, and every shape id timing names anywhere, media nodes and triggers included.
import { elements } from "../../reference/xml.ts";
import type { EffectRead, TimingRead, TimingTarget } from "./model.ts";
import { at, descendants, int, kid, NS, type XElement } from "./xml.ts";

const P = NS.p;

function target(t: XElement): TimingTarget {
  const rg = kid(kid(t, P, "txEl"), P, "pRg");
  const st = int(at(rg, "st"));
  const end = int(at(rg, "end"));
  return {
    spid: int(at(t, "spid")) ?? 0,
    paragraphs: st === undefined || end === undefined ? null : [st, end],
  };
}

function effect(ctn: XElement): EffectRead {
  return {
    presetClass: at(ctn, "presetClass") ?? null,
    presetId: int(at(ctn, "presetID")) ?? null,
    presetSubtype: int(at(ctn, "presetSubtype")) ?? null,
    nodeType: at(ctn, "nodeType") ?? null,
    targets: descendants(ctn, P, "spTgt").map(target),
  };
}

const BUILDS = new Set(["bldP", "bldGraphic", "bldOleChart", "bldDgm"]);

export function readTiming(root: XElement | undefined): TimingRead | null {
  const timing = kid(root, P, "timing");
  if (timing === undefined) return null;
  const ctns = descendants(timing, P, "cTn").filter((c) => at(c, "presetClass") !== undefined);
  const bldLst = kid(timing, P, "bldLst");
  const builds = (bldLst === undefined ? [] : elements(bldLst))
    .filter((b) => b.uri === P && BUILDS.has(b.local))
    .map((b) => ({ spid: int(at(b, "spid")) ?? 0, build: at(b, "build") ?? b.local }));
  const targets = descendants(timing, P, "spTgt").map(target);
  return {
    effects: ctns.map(effect),
    builds,
    spids: [...new Set([...targets.map((t) => t.spid), ...builds.map((b) => b.spid)])],
    ranges: targets.filter((t) => t.paragraphs !== null),
  };
}
