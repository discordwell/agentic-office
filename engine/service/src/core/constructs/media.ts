// The media parts a batch's pictures bring: a picture the file holds already, byte for byte, is not put in twice. Each is
// reached by a relationship of the part whose text shows it.
import { digest } from "@agentic-office/crypto/keyless";
import type { PartName } from "@agentic-office/types";
import { CONTENT_TYPES_PART } from "../opc/index.ts";
import { parseContentTypes } from "../opc/content-types.ts";
import { nextPartName } from "../opc/edits.ts";
import { mainDocumentPart, packagePart, packageParts, partBytes, relationshipsOf } from "../opc/index.ts";
import type { ConstructState } from "./host.ts";
import { REL_NS } from "./xml.ts";

export const IMAGE_REL: string = `${REL_NS}/image`;

export interface Media {
  readonly bytes: Uint8Array;
  readonly ext: string;
  readonly type: string;
}

/** The file's own media parts, by what they hold. */
function held(s: ConstructState, dir: string): Map<string, PartName> {
  const doc = s.host.state.doc;
  return new Map(
    packageParts(doc).flatMap((p) => {
      const read = p.name.startsWith(dir) ? partBytes(doc, p.name) : undefined;
      return read?.ok === true ? [[digest("sha256", read.bytes), p.name] as const] : [];
    }),
  );
}

/** The type the package gives every part of this extension. */
function defaultType(s: ConstructState, ext: string): string | undefined {
  const t = packagePart(s.host.state.doc, CONTENT_TYPES_PART)?.xml?.tokens;
  const read = t === undefined ? null : parseContentTypes(t);
  return read?.ok === true ? read.types.defaults.get(ext) : undefined;
}

/** The id by which `source` names the media part that holds these bytes. */
export function relateMedia(s: ConstructState, source: PartName, m: Media): string {
  const doc = s.host.state.doc;
  const main = mainDocumentPart(doc);
  const dir = `${main.slice(0, main.lastIndexOf("/") + 1)}media/`;
  s.media ??= held(s, dir);
  const hash = digest("sha256", m.bytes);
  let part = s.media.get(hash);
  if (part === undefined) {
    part = nextPartName(doc, dir, "image", m.ext, [...s.media.values()].map((n) => n.replace(/\.[^./]+$/u, `.${m.ext}`)));
    s.media.set(hash, part);
    s.fresh.push({ part, bytes: m.bytes });
    const id = s.rels.next(source);
    const type = defaultType(s, m.ext) === m.type ? null : m.type;
    s.registry.push({ source, fresh: [{ name: part, rel: IMAGE_REL, type, id }] });
    return id;
  }
  const had = relationshipsOf(doc, source).find((r) => r.part === part && r.type.endsWith("/image"));
  if (had !== undefined) return had.id;
  const id = s.rels.next(source);
  s.registry.push({ source, fresh: [], also: [{ type: IMAGE_REL, part, id }] });
  return id;
}
