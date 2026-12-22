// What a host that serves no deck, draws no slides, holds no other files or serves no workbook gives the session in
// place of the capability (DocSessionDeps).
import type { FontMetricsSource, SessionAttachments, SlideRenderer } from "./deck/seams.ts";
import type { Calculator } from "./sheet/calc.ts";

/** The fonts of a host that serves no deck: nothing is ever measured, so asking is a host's bug. */
export const NO_FONTS: FontMetricsSource = {
  table: "0".repeat(64) as FontMetricsSource["table"],
  face(name) {
    throw new Error(`this host serves no deck, so it measures no text: asked for ${name}`);
  },
};
/** The renderer of a host that draws no slides: every render fails, and says why. */
export const NO_RENDERER: SlideRenderer = {
  render: () =>
    Promise.resolve({ ok: false, why: "renderer_fault", detail: "this host draws no slides" }),
};
/** A session with no other files. */
export const NO_ATTACHMENTS: SessionAttachments = {
  list: () => [],
  find: () => ({ nearest: [] }),
  read: () => Promise.resolve(null),
};

/** The calculator of a host that serves no workbook: every evaluation fails, so no value is ever guessed. */
export const NO_CALCULATOR: Calculator = {
  engine: { name: "none", version: "0" },
  evaluate: () =>
    Promise.resolve({
      ok: false,
      why: "engine_fault",
      detail: "this host serves no workbook",
      ms: 0,
    }),
};
