// The layers (optional content, ISO 32000-1 8.11) a file opens with switched off. What stands on one is in the file and
// neither shows nor prints, so PDFium's characters and objects leave here without it: no reader takes its words for the
// page's, marks them or carries them on. Each such layer is a hidden fact, with the words its marks hold. A layer is
// known by its name, as PDFium's marks give it; one that shares its name with a layer that is on stays with the page.
import type { EngineDoc, PdfHiddenFact } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import type { ObjectDoc, PdfValue } from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import type { EngineChar } from "./lines.ts";
import { arrayAt, at, catalogOf, dictAt, nameAt, textAt, textString } from "./values.ts";

/** What one switched-off layer holds on a page: how many characters, blanks aside, and the first words of them. */
export interface LayerWords {
  readonly layer: string;
  readonly chars: number;
  readonly text: string;
}

/** PDFium's document as a viewer shows it, and the words of each page's switched-off layers. */
export interface ShownDoc extends EngineDoc {
  readonly offLayers?: (page: number) => Promise<readonly LayerWords[]>;
}

/** The first words of a layer a fact quotes, in characters. */
const QUOTED = 60;

/** The groups that start off: the default configuration's /OFF list, or all not /ON under /BaseState /OFF. */
function groupsOff(doc: ObjectDoc): { readonly off: readonly ObjRef[]; readonly on: readonly ObjRef[] } {
  const props = dictAt(doc, catalogOf(doc), "OCProperties");
  if (props === null) return { off: [], on: [] };
  const value: PdfValue = { t: "dict", v: props };
  const d = at(doc, value, "D");
  const refs = (list: readonly PdfValue[]): ObjRef[] => list.flatMap((v) => (v.t === "ref" ? [v.v] : []));
  const all = refs(arrayAt(doc, value, "OCGs"));
  const on = new Set(refs(arrayAt(doc, d, "ON")));
  const off = new Set(
    nameAt(doc, d, "BaseState") === "OFF" ? all.filter((r) => !on.has(r)) : refs(arrayAt(doc, d, "OFF")),
  );
  return { off: [...off], on: all.filter((r) => !off.has(r)) };
}

/** A group's /Name, its bytes a character each, as PDFium's marks give it. */
function markName(doc: ObjectDoc, group: ObjRef): string | null {
  const name = at(doc, { t: "ref", v: group }, "Name");
  return name?.t === "str" ? Array.from(name.v, (b) => String.fromCharCode(b)).join("") : null;
}

/** The words of characters that stand apart where others are drawn between them, cut to what a fact quotes. */
export function quoted(chars: readonly EngineChar[], of: (c: EngineChar) => boolean): string {
  const text = chars.map((c) => (of(c) ? c.ch : " ")).join("").replace(/\s+/gu, " ").trim();
  if (text.length <= QUOTED) return text;
  const cut = text.slice(0, QUOTED + 1);
  return `${cut.slice(0, Math.max(cut.lastIndexOf(" "), QUOTED / 2)).trimEnd()}…`;
}

/** PDFium's document without what the file's switched-off layers hold: itself where it has none. */
export function withoutLayersOff(doc: ObjectDoc, engine: EngineDoc): ShownDoc {
  const groups = groupsOff(doc);
  const names = (refs: readonly ObjRef[]): string[] => refs.flatMap((r) => markName(doc, r) ?? []);
  const shown = new Set(names(groups.on));
  const off = new Set(names(groups.off).filter((n) => !shown.has(n)));
  if (off.size === 0) return engine;
  const layerOf = (x: { readonly layers?: readonly string[] }): string | undefined => x.layers?.find((n) => off.has(n));
  const words = new Map<number, readonly LayerWords[]>();
  const chars = async (page: number): Promise<readonly EngineChar[]> => {
    const all = await engine.chars(page);
    const layers = [...new Set(all.flatMap((c) => layerOf(c) ?? []))];
    words.set(
      page,
      layers.flatMap((layer) => {
        const held = (c: EngineChar): boolean => layerOf(c) === layer;
        const count = all.filter((c) => held(c) && c.ch.trim() !== "").length;
        return count === 0 ? [] : [{ layer: textString(latin1Bytes(layer)), chars: count, text: quoted(all, held) }];
      }),
    );
    return all.filter((c) => layerOf(c) === undefined);
  };
  return {
    pageCount: engine.pageCount,
    chars,
    objects: async (page) => (await engine.objects(page)).filter((o) => layerOf(o) === undefined),
    ahead: (pages) => engine.ahead?.(pages),
    ...(engine.apart === undefined ? {} : { apart: engine.apart }),
    ...(engine.leaves === undefined ? {} : { leaves: engine.leaves }),
    formFields: () => engine.formFields(),
    annots: (page) => engine.annots(page),
    render: (page, o) => engine.render(page, o),
    ...(engine.stillShown === undefined ? {} : { stillShown: engine.stillShown }),
    close: () => engine.close(),
    offLayers: async (page) => {
      if (!words.has(page)) await chars(page);
      return words.get(page) ?? [];
    },
  };
}

/** The names of the layers a file opens with switched off, and of all that it lists. One that shares its name with a layer that is on is none of the first. */
export function layerNames(doc: ObjectDoc): { readonly off: ReadonlySet<string>; readonly listed: ReadonlySet<string> } {
  const groups = groupsOff(doc);
  const names = (refs: readonly ObjRef[]): string[] => refs.flatMap((v) => textAt(doc, { t: "ref", v }, "Name") ?? []);
  const on = new Set(names(groups.on));
  const off = names(groups.off);
  return { off: new Set(off.filter((n) => !on.has(n))), listed: new Set([...on, ...off]) };
}

/** Each switched-off layer as a hidden fact, with its words on `pages`, in page order. */
export const layersOff = (doc: ObjectDoc, pages: readonly (readonly LayerWords[])[]): PdfHiddenFact[] =>
  [...new Set(groupsOff(doc).off.map((ref) => textAt(doc, { t: "ref", v: ref }, "Name") ?? ref))].map((layer) => ({
    fact: "layer_off" as const,
    layer,
    on: pages.flatMap((words, i) =>
      words.filter((w) => w.layer === layer).map(({ chars, text }) => ({ page: i + 1, chars, text })),
    ),
  }));
