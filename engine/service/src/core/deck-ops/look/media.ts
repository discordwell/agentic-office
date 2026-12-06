// An image a picture op takes: one of the session's files, read as PNG, JPEG or GIF from its header, under 25 MB; an
// SVG is refused, as the writer makes no SVG part. Its part is a media part of the deck with the same SHA-256 when one
// exists, else /ppt/media/imageN.ext, N above every number in use there and in the proposal.
import type { RefusalReason } from "@agentic-office/contracts";
import { digest } from "@agentic-office/crypto/keyless";
import type { FileId, PartName } from "@agentic-office/types";
import { packageParts, partBytes } from "../../opc/index.ts";
import { nextPartName } from "../../opc/edits.ts";
import { pixelSize } from "../../pml/image-size.ts";
import type { LookWork, NewMedia } from "./work.ts";

/** The cap on an image's size (inferred). */
const MAX_BYTES = 25 * 1024 * 1024;

export interface Image {
  readonly part: PartName;
  readonly pixels: { readonly w: number; readonly h: number };
  readonly digest: string;
  /** The media part to add, or null when the deck holds these bytes already. */
  readonly fresh: NewMedia | null;
}

function formatOf(b: Uint8Array): { ext: string; type: string } | null {
  if (b[0] === 0x89 && b[1] === 0x50) return { ext: "png", type: "image/png" };
  if (b[0] === 0xff && b[1] === 0xd8) return { ext: "jpeg", type: "image/jpeg" };
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return { ext: "gif", type: "image/gif" };
  return null;
}

function isSvg(b: Uint8Array): boolean {
  const head = new TextDecoder().decode(b.subarray(0, 512)).trimStart().toLowerCase();
  return head.startsWith("<svg") || (head.startsWith("<?xml") && head.includes("<svg"));
}

const sha = (b: Uint8Array): string => digest("sha256", b).slice("sha256:".length);

function existing(w: LookWork, hash: string): PartName | null {
  for (const p of packageParts(w.state.doc)) {
    if (!p.name.startsWith("/ppt/media/")) continue;
    const bytes = partBytes(w.state.doc, p.name);
    if (bytes !== undefined && bytes.ok && sha(bytes.bytes) === hash) return p.name;
  }
  return w.media.find((m) => sha(m.bytes) === hash)?.part ?? null;
}

export function readImage(
  w: LookWork,
  file: FileId,
): { ok: true; image: Image } | { ok: false; reason: RefusalReason } {
  const files = [...w.ctx.images.values()].map((i) => i.name);
  const got = w.ctx.images.get(file);
  const refuse = (
    why: "not_found" | "format" | "too_large" | "svg",
  ): { ok: false; reason: RefusalReason } => ({
    ok: false,
    reason: { code: "image_unreadable", image: got?.name ?? file, why, files },
  });
  if (got === undefined) return refuse("not_found");
  if (got.bytes.length > MAX_BYTES) return refuse("too_large");
  if (isSvg(got.bytes)) return refuse("svg");
  const format = formatOf(got.bytes);
  const pixels = pixelSize(got.bytes);
  if (format === null || pixels === null || pixels.w === 0 || pixels.h === 0)
    return refuse("format");
  const hash = sha(got.bytes);
  const have = existing(w, hash);
  if (have !== null) return { ok: true, image: { part: have, pixels, digest: hash, fresh: null } };
  // N is above every number of the folder, whatever the extension: each name in use counts in this one too.
  const used = [
    ...w.ctx.usedParts,
    ...w.media.map((m) => m.part),
    ...packageParts(w.state.doc).map((p) => p.name),
  ].map((n) => n.replace(/\.[^./]+$/u, `.${format.ext}`));
  const part = nextPartName(w.state.doc, "/ppt/media/", "image", format.ext, used);
  const fresh: NewMedia = { part, bytes: got.bytes, ext: format.ext, contentType: format.type };
  w.media.push(fresh);
  return { ok: true, image: { part, pixels, digest: hash, fresh } };
}
