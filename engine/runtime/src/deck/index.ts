// The deck's runtime side: the one SlideRenderer, which a host hands the session as DocSessionDeps.renderer. It
// draws through the one PDFium loader, ../pdf/pdfium.ts.
export { RENDER_BOX, RENDER_DEADLINE_MS, slideRenderer, type DeckRenderer } from "./render.ts";
