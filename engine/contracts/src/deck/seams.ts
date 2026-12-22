// The deck's three seams, which DocSessionDeps carries as `fonts`, `renderer` and `attachments`. None crosses a
// process.
import type { FileId, Sha256 } from "@agentic-office/types";
import type { DrawStatus } from "./fit.ts";

/** The Windows metrics, by which line heights are compared. */
export interface FaceMetrics {
  readonly unitsPerEm: number;
  readonly winAscent: number;
  readonly winDescent: number;
  /** null: not in the face. */
  advance(codePoint: number): number | null;
}
export interface FaceAnswer {
  readonly status: DrawStatus;
  /** "Carlito 1.103" */
  readonly drawnWith: string;
  /** The face's own, or the fallback's. */
  readonly metrics: FaceMetrics;
  /** Against the named face: true, true for a metric-compatible face such as Carlito; true, false for Gelasio. */
  readonly widthsEqual: boolean;
  readonly heightsEqual: boolean;
  /** The face is embedded in a deck saved with saveSubsetFonts. */
  readonly subsetEmbedded: boolean;
}
/** What draws a run, so the policy can change it without touching the core. */
export interface FontMetricsSource {
  /** The metrics table's hash, printed in every bundle. */
  readonly table: Sha256;
  /** Always answers: a class fallback at worst. */
  face(
    name: string,
    bold: boolean,
    italic: boolean,
    family: "sans" | "serif" | "mono" | null,
  ): FaceAnswer;
}
/** Slide images on request. slides are numbers in the draft the bytes are. */
export interface SlideRenderer {
  render(
    pkg: Uint8Array,
    slides: readonly number[],
    deadlineMs: number,
  ): Promise<
    | {
        readonly ok: true;
        readonly images: readonly { readonly slide: number; readonly png: Uint8Array }[];
        readonly substituted: readonly {
          readonly font: string;
          readonly drawnWith: string;
          readonly widthsEqual: boolean;
        }[];
      }
    | {
        readonly ok: false;
        readonly why: "deadline" | "load_failed" | "renderer_fault";
        readonly detail: string;
      }
  >;
}
/** One of the session's other files, by the name the deck header lists. */
export interface SessionAttachment {
  readonly name: string;
  readonly file: FileId;
}
/** The session's other files, each resolved through the session's door to a FileId: what deck.picture's `image` takes. */
export interface SessionAttachments {
  list(): readonly SessionAttachment[];
  /** The file `name` names, by a name of the list or by a path; where there is none, the nearest names there are. */
  find(name: string): SessionAttachment | { readonly nearest: readonly string[] };
  /** A found file's name and its head version's bytes; null: no such file. */
  read(file: FileId): Promise<{ readonly name: string; readonly bytes: Uint8Array } | null>;
}
