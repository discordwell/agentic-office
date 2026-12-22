// An image file of the session as a picture of a deck: PNG, JPEG and GIF read from the header, under 25 MB; the
// deck's media part with the same bytes reused, else /ppt/media/imageN.ext with N above every number in use there;
// and its p:pic at its own aspect. A slide's picture (picture-add.ts) and a master's (deck-ops/slides) are both
// written from here.
import { digest } from "@agentic-office/crypto/keyless";
import type { OpenDocument, RefusalReason } from "@agentic-office/contracts";
import type { Box, Emu, FileId, PartName } from "@agentic-office/types";
import { prefixFor } from "../deck-refs/run-rels.ts";
import { nextPartName } from "../opc/edits.ts";
import { packageParts, partBytes } from "../opc/index.ts";
import { isSvg, pixelSize } from "../pml/image-size.ts";
import type { Crop } from "../pml/model.ts";
import { A, P, R } from "../pml/xml.ts";
import { escapeAttribute } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { PartPlan } from "./parts.ts";
import type { DeckWriteContext } from "./work.ts";

const MAX_BYTES = 25 * 1024 * 1024;

export interface ImageFile {
  readonly name: string;
  readonly bytes: Uint8Array;
  readonly ext: string;
  readonly type: string;
  readonly px: NonNullable<ReturnType<typeof pixelSize>>;
}

function formatOf(b: Uint8Array): { ext: string; type: string } | null {
  if (b[0] === 0x89 && b[1] === 0x50) return { ext: "png", type: "image/png" };
  if (b[0] === 0xff && b[1] === 0xd8) return { ext: "jpeg", type: "image/jpeg" };
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return { ext: "gif", type: "image/gif" };
  return null;
}
const sha = (b: Uint8Array): string => digest("sha256", b);

/** The session file `file` read as an image, or why it cannot be. */
export function imageFile(
  images: DeckWriteContext["images"],
  file: FileId,
): ImageFile | RefusalReason {
  const files = [...(images?.values() ?? [])].map((i) => i.name);
  const got = images?.get(file);
  const refuse = (why: "not_found" | "format" | "too_large" | "svg"): RefusalReason => ({
    code: "image_unreadable",
    image: got?.name ?? file,
    why,
    files,
  });
  if (got === undefined) return refuse("not_found");
  if (got.bytes.length > MAX_BYTES) return refuse("too_large");
  if (isSvg(got.bytes)) return refuse("svg");
  const format = formatOf(got.bytes);
  const px = pixelSize(got.bytes);
  if (format === null || px === null || px.w === 0 || px.h === 0) return refuse("format");
  return { name: got.name, bytes: got.bytes, ...format, px };
}

/** The media part of the deck or of the plan that holds the image's bytes already, or a new one `plan` takes for them. */
export function mediaFor(
  doc: OpenDocument,
  plan: PartPlan,
  taken: Iterable<string>,
  img: ImageFile,
): PartName {
  const hash = sha(img.bytes);
  for (const p of packageParts(doc)) {
    if (!p.name.startsWith("/ppt/media/")) continue;
    const b = partBytes(doc, p.name);
    if (b !== undefined && b.ok && sha(b.bytes) === hash) return p.name;
  }
  const copied = plan.copied();
  const same = copied.find(([, bytes]) => sha(bytes) === hash);
  if (same !== undefined) return same[0];
  const names = [...taken, ...copied.map(([name]) => name), ...packageParts(doc).map((p) => p.name)];
  const used = names.map((n) => n.replace(/\.[^./]+$/u, `.${img.ext}`));
  const part = nextPartName(doc, "/ppt/media/", "image", img.ext, used);
  plan.copy(part, img.bytes, img.type);
  return part;
}

/** An image's box inside `box`: as large as fits at its aspect, centred. */
export function fitted(box: Box, px: { readonly w: number; readonly h: number }): Box {
  const ia = px.w / px.h;
  const wide = ia > box.w / box.h;
  const w = wide ? box.w : box.h * ia;
  const h = wide ? box.w / ia : box.h;
  return {
    x: Math.round(box.x + (box.w - w) / 2) as Emu,
    y: Math.round(box.y + (box.h - h) / 2) as Emu,
    w: Math.round(w) as Emu,
    h: Math.round(h) as Emu,
  };
}

/** The prefixes a part names a picture's elements by, or null where it declares none for one of them. */
export function picturePrefixes(t: XmlTokens): { p: string; a: string; r: string } | null {
  const [p, a, r] = [prefixFor(t, P), prefixFor(t, A), prefixFor(t, R)];
  return p === null || a === null || r === null ? null : { p, a, r };
}

/** An a:srcRect that cuts off what a crop names; `a`: its prefix with its colon. */
export function cropXml(a: string, c: Crop): string {
  const sides = (["l", "t", "r", "b"] as const).flatMap((k) => (c[k] === 0 ? [] : [` ${k}="${c[k]}"`]));
  return `<${a}srcRect${sides.join("")}/>`;
}

export interface PictureXml {
  readonly id: number;
  readonly name: string;
  readonly alt: string;
  /** The relationship to its media part. */
  readonly rel: string;
  readonly box: Box;
  /** What of the image is cut off; null: nothing. */
  readonly crop?: Crop | null;
  /** The placeholder it fills. */
  readonly ph: { readonly type: string; readonly idx: number } | null;
  /** On a master, where PowerPoint marks what a person drew beside the placeholders (CT_ApplicationNonVisualDrawingProps). */
  readonly userDrawn?: true;
  /** The own p:spPr of a picture placeholder it fills, as PowerPoint does. */
  readonly spPr?: string;
}

/** The name of an image file, by which its picture is told from the others, as a line of its own. */
export const nameOfFile = (path: string): string => path.split(/[\\/]/u).at(-1)?.replace(/\s+/gu, " ").trim() ?? path;

export function pictureXml(
  { p, a, r }: { readonly p: string; readonly a: string; readonly r: string },
  x: PictureXml,
): string {
  const { box, ph } = x;
  const phXml =
    ph === null ? "" : `<${p}:ph${ph.type === "obj" ? "" : ` type="${ph.type}"`} idx="${ph.idx}"/>`;
  const spPr =
    x.spPr ??
    `<${p}:spPr><${a}:xfrm><${a}:off x="${box.x}" y="${box.y}"/><${a}:ext cx="${box.w}" cy="${box.h}"/></${a}:xfrm>` +
      `<${a}:prstGeom prst="rect"><${a}:avLst/></${a}:prstGeom></${p}:spPr>`;
  return (
    `<${p}:pic><${p}:nvPicPr><${p}:cNvPr id="${x.id}" name="${escapeAttribute(x.name)}" descr="${escapeAttribute(x.alt)}"/>` +
    `<${p}:cNvPicPr><${a}:picLocks noChangeAspect="1"/></${p}:cNvPicPr><${p}:nvPr${x.userDrawn === true ? ' userDrawn="1"' : ""}>${phXml}</${p}:nvPr></${p}:nvPicPr>` +
    `<${p}:blipFill><${a}:blip ${r}:embed="${x.rel}"/>${x.crop == null ? "" : cropXml(`${a}:`, x.crop)}<${a}:stretch><${a}:fillRect/></${a}:stretch></${p}:blipFill>` +
    `${spPr}</${p}:pic>`
  );
}
