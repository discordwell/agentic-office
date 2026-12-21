// The one SlideRenderer: the draft's bytes go to the converter through the service's officeConverter, the one client
// of its conversion route, and the asked pages of the PDF are drawn by PDFium's WebAssembly build in a worker of
// kernel/tools' worker host, at most 1,280 by 720 px, all under one deadline. The conversion draws only the slides a
// show would, so page n is the n-th slide not hidden. The fonts it substitutes come from the fonts the drawn pages'
// text uses, against the deck's names and the measured faces' names: the conversion route returns no fonts_missing
// report (inferred from its answer being the PDF).
import { widthsVary, type FontMetricsSource, type SlideRenderer } from "@agentic-office/contracts";
import type { OfficeConverter } from "@agentic-office/service";
import { strFromU8, unzipSync } from "fflate";
import { pdfiumHost, type PdfiumJob, type PdfiumReply } from "../pdf/pdfium.ts";
import type { WorkerHost } from "@agentic-office/tools/worker-host";

export const RENDER_BOX = { width: 1_280, height: 720 } as const;
/** Inferred: conversion and drawing together. */
export const RENDER_DEADLINE_MS = 20_000;

type RenderResult = Awaited<ReturnType<SlideRenderer["render"]>>;
type Substitution = Extract<RenderResult, { ok: true }>["substituted"][number];

export interface DeckRenderer extends SlideRenderer {
  /** Ends the drawing worker; a later render starts another. */
  close(): Promise<void>;
}

const MAIN_TYPES: Readonly<Record<string, string>> = {
  "presentation.main+xml": "pptx",
  "slideshow.main+xml": "ppsx",
  "template.main+xml": "potx",
  "slide.macroEnabled.main+xml": "pptm",
  "slideshow.macroEnabled.main+xml": "ppsm",
  "template.macroEnabled.main+xml": "potm",
};

interface Shown {
  readonly ext: string;
  readonly hidden: readonly boolean[];
  /** Each slide's part text, in p:sldIdLst order. */
  readonly slides: readonly string[];
  readonly themes: readonly string[];
}

function resolve(dir: string, target: string): string {
  const out: string[] = [];
  for (const p of (target.startsWith("/") ? target.slice(1) : `${dir}${target}`).split("/")) {
    if (p === "..") out.pop();
    else if (p !== ".") out.push(p);
  }
  return out.join("/");
}

function relTargets(rels: string, dir: string): Map<string, { type: string; target: string }> {
  const out = new Map<string, { type: string; target: string }>();
  for (const m of rels.matchAll(/<Relationship\b[^>]*>/gu)) {
    const id = /\bId="([^"]+)"/u.exec(m[0])?.[1];
    const target = /\bTarget="([^"]+)"/u.exec(m[0])?.[1];
    const type = /\bType="([^"]+)"/u.exec(m[0])?.[1] ?? "";
    if (id !== undefined && target !== undefined)
      out.set(id, { type, target: resolve(dir, target) });
  }
  return out;
}

/** The deck's slides in show order with their hidden flags, its slide and theme parts, and its extension. */
function readShown(pkg: Uint8Array): Shown | string {
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(pkg, { filter: (f) => /\.(xml|rels)$/u.test(f.name) });
  } catch (error) {
    return `the package is not a ZIP archive: ${String(error)}`;
  }
  const text = (name: string): string => {
    const bytes = files[name];
    return bytes === undefined ? "" : strFromU8(bytes);
  };
  const root = [...relTargets(text("_rels/.rels"), "").values()].find((r) =>
    r.type.endsWith("/officeDocument"),
  );
  const pres = root?.target ?? "";
  const presXml = text(pres);
  if (presXml === "") return "the package holds no presentation part";
  const cut = pres.lastIndexOf("/") + 1;
  const rels = relTargets(
    text(`${pres.slice(0, cut)}_rels/${pres.slice(cut)}.rels`),
    pres.slice(0, cut),
  );
  const types = text("[Content_Types].xml");
  const ext = Object.entries(MAIN_TYPES).find(([t]) => types.includes(`.${t}"`))?.[1] ?? "pptx";
  const list =
    /<(?:\w+:)?sldIdLst\b[^>]*>([\s\S]*?)<\/(?:\w+:)?sldIdLst>/u.exec(presXml)?.[1] ?? "";
  const slides = [...list.matchAll(/<(?:\w+:)?sldId\b[^>]*?\b\w+:id="([^"]+)"/gu)].map((m) =>
    text(rels.get(m[1] ?? "")?.target ?? ""),
  );
  return {
    ext,
    hidden: slides.map((s) => /<(?:\w+:)?sld\b[^>]*\bshow="(?:0|false)"/u.test(s)),
    slides,
    themes: Object.keys(files)
      .filter((n) => /theme\/theme\d+\.xml$/u.test(n))
      .map(text),
  };
}

const squash = (name: string): string => name.replace(/[\s-]+/gu, "").toLowerCase();

/** The faces the drawn pages draw with, subset tags removed: "BAAAAA+Carlito-Italic" is "Carlito-Italic". */
function drawnFonts(pages: readonly { readonly fonts: readonly string[] }[]): string[] {
  return [...new Set(pages.flatMap((p) => p.fonts).map((n) => n.replace(/^[A-Z]{6}\+/u, "")))];
}

const LATIN = /<(?:\w+:)?latin\b[^>]*\btypeface="([^"]+)"/gu;

/**
 * The faces the asked slides' text names: each run's own, and the theme's when a run names a theme font or none
 * (inferred: a run with no face of its own takes the theme's through its chain).
 */
function namedFaces(shown: Shown, slides: readonly number[]): string[] {
  const parts = slides.map((n) => shown.slides[n - 1] ?? "");
  const own = parts.flatMap((xml) => [...xml.matchAll(LATIN)].map((m) => m[1] ?? ""));
  const runs = parts.flatMap((xml) => [...xml.matchAll(/<(?:\w+:)?r>[\s\S]*?<\/(?:\w+:)?r>/gu)]);
  const themed =
    own.some((f) => f.startsWith("+")) || runs.some((r) => !/<(?:\w+:)?latin\b/u.test(r[0]));
  const theme = themed
    ? shown.themes.flatMap((xml) => [...xml.matchAll(LATIN)].map((m) => m[1] ?? ""))
    : [];
  return [...new Set([...own, ...theme].filter((f) => f !== "" && !f.startsWith("+")))];
}

const familyOf = (pdfName: string): string => squash(pdfName.split("-")[0] ?? pdfName);

/**
 * Each named face the PDF draws with another: the clone the font metrics name, where the PDF holds it, else the
 * PDF's faces that no named face accounts for. A face drawn as itself, or a clone the PDF never used, is not listed.
 */
function substitutions(
  named: readonly string[],
  drawn: readonly string[],
  fonts: FontMetricsSource,
): Substitution[] {
  const families = new Set(drawn.map(familyOf));
  const accounted = new Set<string>();
  const out: Substitution[] = [];
  const unmatched: string[] = [];
  for (const name of named) {
    const answer = fonts.face(name, false, false, null);
    const clone = squash(answer.drawnWith.replace(/\s+[\d.]+$/u, ""));
    if (families.has(squash(name))) accounted.add(squash(name));
    else if (answer.status !== "substitute") {
      if (!families.has(clone)) continue;
      accounted.add(clone);
      out.push({
        font: name,
        drawnWith: answer.drawnWith.replace(/\s+[\d.]+$/u, ""),
        widthsEqual: answer.widthsEqual && !widthsVary(answer.drawnWith),
      });
    } else unmatched.push(name);
  }
  const fallbacks = drawn.filter((d) => !accounted.has(familyOf(d)));
  const by = fallbacks.length === 0 ? "a fallback the PDF does not name" : fallbacks.join(" or ");
  return [...out, ...unmatched.map((font) => ({ font, drawnWith: by, widthsEqual: false }))];
}

const fail = (
  why: "deadline" | "load_failed" | "renderer_fault",
  detail: string,
): RenderResult => ({
  ok: false,
  why,
  detail,
});

/** `host`: the PDFium worker it draws in; a host may bound each call's deadline further. */
export function slideRenderer(deps: {
  readonly converter: OfficeConverter;
  readonly fonts: FontMetricsSource;
  readonly host?: WorkerHost<PdfiumJob, PdfiumReply>;
}): DeckRenderer {
  const host = deps.host ?? pdfiumHost();
  return {
    async render(pkg, slides, deadlineMs) {
      const started = performance.now();
      // Whole milliseconds: a timer such as AbortSignal.timeout refuses a fraction.
      const left = (): number =>
        Math.max(0, Math.floor(deadlineMs - (performance.now() - started)));
      const shown = readShown(pkg);
      if (typeof shown === "string") return fail("load_failed", shown);
      const pages: number[] = [];
      for (const n of slides) {
        if (!Number.isInteger(n) || n < 1 || n > shown.slides.length)
          return fail(
            "renderer_fault",
            `the deck has no slide ${n}: it has ${shown.slides.length}`,
          );
        if (shown.hidden[n - 1] === true)
          return fail(
            "renderer_fault",
            `slide ${n} is hidden, and the conversion draws only shown slides`,
          );
        pages.push(shown.hidden.slice(0, n - 1).filter((h) => !h).length);
      }
      const converted = await deps.converter.convert(
        { bytes: pkg, name: `deck.${shown.ext}` },
        "pdf",
        left(),
      );
      if (!converted.ok) {
        const code = converted.refusal.code;
        const why = code === "deadline" || code === "load_failed" ? code : "renderer_fault";
        return fail(why, `the conversion refused: ${code}, ${converted.refusal.detail}`);
      }
      const call = await host.call(
        {
          kind: "draw",
          pdf: converted.pdf,
          pages,
          maxWidth: RENDER_BOX.width,
          maxHeight: RENDER_BOX.height,
        },
        left(),
      );
      if (!call.ok)
        return call.why === "deadline"
          ? fail(
              "deadline",
              `the drawing passed the deadline of ${deadlineMs} ms and its worker was ended`,
            )
          : fail("renderer_fault", "PDFium's worker ended: a WebAssembly trap or its memory limit");
      if (call.value.kind !== "drawn")
        return fail("renderer_fault", `PDFium answered ${call.value.kind} to a drawing`);
      const drawn = call.value.reply;
      if (!drawn.ok) return fail("renderer_fault", drawn.detail);
      return {
        ok: true,
        images: drawn.pages.map((p, i) => ({ slide: slides[i] ?? 0, png: p.png })),
        substituted: substitutions(namedFaces(shown, slides), drawnFonts(drawn.pages), deps.fonts),
      };
    },
    close: () => host.close(),
  };
}
