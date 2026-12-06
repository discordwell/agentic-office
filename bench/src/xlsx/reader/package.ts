/// <reference types="node" />
// The archive and its relationships (ECMA-376 Part 2). The ZIP layer is reader/zip.ts, on yauzl, which keeps the raw
// central directory. Part names compare without regard to case. A relationship type is its last path segment, so
// transitional, Strict and Microsoft's own URIs of one kind agree.
import { crc32 } from "node:zlib";
import { readZip, type ZipEntry } from "../../reader/zip.ts";
import { sha256 } from "../../reference/ooxml.ts";
import { at, kids, NS, parsePart, ReadError, type Parsed } from "./xml.ts";

export interface Rel {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly external: boolean;
  /** The part an internal target resolves to, without a leading slash. Null for an external target. */
  readonly part: string | null;
}

export interface XlsxPackage {
  readonly entries: readonly ZipEntry[];
  bytes(name: string): Uint8Array | undefined;
  /** Parses a part once. Undefined when the archive has no such part. */
  xml(name: string): Parsed | undefined;
  rels(source: string): readonly Rel[];
  contentType(name: string): string | null;
  hash(name: string): string;
}

const CFB = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const ENCRYPTED_PACKAGE = new Uint8Array(
  "EncryptedPackage".split("").flatMap((ch) => [ch.charCodeAt(0), 0]),
);

function startsWith(data: Uint8Array, prefix: readonly number[]): boolean {
  return prefix.every((b, i) => data[i] === b);
}

function contains(data: Uint8Array, needle: Uint8Array): boolean {
  outer: for (let i = 0; i + needle.length <= data.length; i++) {
    for (let j = 0; j < needle.length; j++) if (data[i + j] !== needle[j]) continue outer;
    return true;
  }
  return false;
}

/** A compound file is encrypted OOXML when its directory names an EncryptedPackage stream (MS-OFFCRYPTO 2.3.4). */
function refuseNonZip(data: Uint8Array): void {
  if (startsWith(data, CFB)) {
    if (contains(data, ENCRYPTED_PACKAGE))
      throw new ReadError("encrypted", "a compound file with an EncryptedPackage stream");
    throw new ReadError("legacy_binary", "a compound file with no EncryptedPackage stream");
  }
  if (!startsWith(data, [0x50, 0x4b])) throw new ReadError("not_zip", "no ZIP signature");
}

export function relsName(source: string): string {
  if (source === "") return "_rels/.rels";
  const slash = source.lastIndexOf("/");
  return `${source.slice(0, slash + 1)}_rels/${source.slice(slash + 1)}.rels`;
}

export function resolveTarget(source: string, target: string): string {
  const base = target.startsWith("/") ? [] : source.split("/").slice(0, -1);
  for (const seg of decodeURI(target.replace(/^\//, "")).split("/")) {
    if (seg === "..") base.pop();
    else if (seg !== "." && seg !== "") base.push(seg);
  }
  return base.join("/");
}

export async function openXlsx(data: Uint8Array): Promise<XlsxPackage> {
  refuseNonZip(data);
  let entries: readonly ZipEntry[];
  try {
    entries = await readZip(data);
  } catch (error) {
    throw new ReadError("zip_corrupt", String(error).slice(0, 200));
  }
  // APPNOTE 4.4.7: each entry's CRC-32 is that of its data. reader/zip.ts checks sizes only.
  const bad = entries.find((e) => crc32(e.data) !== e.crc32);
  if (bad !== undefined)
    throw new ReadError("zip_corrupt", `${bad.name}: CRC-32 differs from its directory`);
  const byName = new Map<string, Uint8Array>();
  for (const e of entries) {
    const key = e.name.toLowerCase();
    if (!byName.has(key)) byName.set(key, e.data);
  }
  const bytes = (name: string): Uint8Array | undefined =>
    byName.get(name.replace(/^\//, "").toLowerCase());
  const parsed = new Map<string, Parsed | undefined>();
  const xml = (name: string): Parsed | undefined => {
    const key = name.replace(/^\//, "").toLowerCase();
    if (!parsed.has(key)) {
      const b = bytes(key);
      parsed.set(key, b === undefined ? undefined : parsePart(name, b));
    }
    return parsed.get(key);
  };
  const relsCache = new Map<string, readonly Rel[]>();
  const rels = (source: string): readonly Rel[] => {
    const hit = relsCache.get(source);
    if (hit !== undefined) return hit;
    const root = xml(relsName(source))?.doc.root;
    const out: Rel[] = (root === undefined ? [] : kids(root, NS.rels, "Relationship")).map((r) => {
      const target = at(r, "Target") ?? "";
      const external = at(r, "TargetMode") === "External";
      return {
        id: at(r, "Id") ?? "",
        type: (at(r, "Type") ?? "").split("/").pop() ?? "",
        target,
        external,
        part: external ? null : safeResolve(source, target),
      };
    });
    relsCache.set(source, out);
    return out;
  };
  let types: { defaults: Map<string, string>; overrides: Map<string, string> } | null = null;
  const contentType = (name: string): string | null => {
    if (types === null) {
      types = { defaults: new Map(), overrides: new Map() };
      const root = xml("[Content_Types].xml")?.doc.root;
      for (const t of root === undefined ? [] : kids(root, NS.types, "Default"))
        types.defaults.set((at(t, "Extension") ?? "").toLowerCase(), at(t, "ContentType") ?? "");
      for (const t of root === undefined ? [] : kids(root, NS.types, "Override"))
        types.overrides.set(
          (at(t, "PartName") ?? "").replace(/^\//, "").toLowerCase(),
          at(t, "ContentType") ?? "",
        );
    }
    const key = name.replace(/^\//, "").toLowerCase();
    return types.overrides.get(key) ?? types.defaults.get(key.split(".").pop() ?? "") ?? null;
  };
  return {
    entries,
    bytes,
    xml,
    rels,
    contentType,
    hash: (name) => sha256(bytes(name) ?? new Uint8Array()),
  };
}

/** A target with a bad percent-escape names no part, rather than failing the read. */
function safeResolve(source: string, target: string): string {
  try {
    return resolveTarget(source, target);
  } catch {
    return `\u0000${target}`;
  }
}
