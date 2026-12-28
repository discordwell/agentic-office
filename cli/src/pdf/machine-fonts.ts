// The fonts of this machine for new words on a PDF's page: the font files beside the PDF, then the user's and the
// system's folders, each file read for its fonts' names and style alone until one is asked for. A font whose licence
// lets no document hold a part of it is never given for words put into one. A drawing is made with any.
import { closeSync, openSync, readdirSync, readFileSync, readSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";
import {
  Bytes,
  fontStarts,
  glyphMap,
  namesOf,
  Sfnt,
  styleOf,
  tablesOf,
  type FaceStyle,
  type Tables,
} from "@agentic-office/service/core/pdf/face";
import { nameKey, type FaceAsk, type MachineFonts } from "@agentic-office/service/core/pdf/print";

/** One font of a file, as its names and style tell. */
interface Known {
  readonly path: string;
  readonly start: number;
  /** Its table of characters, read once it is asked for. */
  readonly cmap: { readonly at: number; readonly length: number };
  readonly family: string;
  readonly keys: ReadonlySet<string>;
  readonly style: FaceStyle;
  readonly outlines: boolean;
}

const FONT = /\.(?:ttf|otf|ttc|otc)$/iu;
const DEEP = 6;

/** The font files under a folder, its own first. */
function filesUnder(dir: string, deep = DEEP): string[] {
  try {
    const all = readdirSync(dir, { withFileTypes: true }).sort((a, b) => (a.name < b.name ? -1 : 1));
    return [
      ...all.filter((e) => FONT.test(e.name) && !e.isDirectory()).map((e) => join(dir, e.name)),
      ...(deep === 0 ? [] : all.filter((e) => e.isDirectory()).flatMap((e) => filesUnder(join(dir, e.name), deep - 1))),
    ];
  } catch {
    return [];
  }
}

/** Where this machine keeps its fonts, the user's before the system's. */
export function fontFolders(env: NodeJS.ProcessEnv, platform: NodeJS.Platform = process.platform): string[] {
  const home = env["HOME"] ?? homedir();
  if (platform === "darwin")
    return [join(home, "Library/Fonts"), "/Library/Fonts", "/System/Library/Fonts", "/System/Library/AssetsV2/com_apple_MobileAsset_Font7", "/System/Library/AssetsV2/com_apple_MobileAsset_Font8"];
  if (platform === "win32")
    return [
      join(env["LOCALAPPDATA"] ?? join(home, "AppData/Local"), "Microsoft/Windows/Fonts"),
      join(env["WINDIR"] ?? "C:/Windows", "Fonts"),
    ];
  const shared = (env["XDG_DATA_DIRS"] ?? "/usr/local/share:/usr/share").split(":").filter((d) => d !== "");
  return [join(env["XDG_DATA_HOME"] ?? join(home, ".local/share"), "fonts"), join(home, ".fonts"), ...shared.map((d) => join(d, "fonts"))];
}

/** Reads parts of a file without the whole of it. */
function partsOf<T>(path: string, read: (part: (at: number, length: number) => Bytes) => T): T | null {
  let fd: number;
  try {
    fd = openSync(path, "r");
  } catch {
    return null;
  }
  try {
    return read((at, length) => {
      const b = new Uint8Array(length);
      return new Bytes(b.subarray(0, readSync(fd, b, 0, length, at)));
    });
  } catch {
    return null;
  } finally {
    closeSync(fd);
  }
}

/** The fonts a file holds. */
function knownIn(path: string): Known[] {
  return (
    partsOf(path, (part) =>
      fontStarts(part(0, 512)).map((start): Known => {
        // A directory's offsets are the file's own: read from the font's start, its tables are listed as they stand.
        const tables: Tables = tablesOf(part(start, 12 + 16 * 64), 0);
        const table = (tag: string, most: number): Bytes => {
          const t = tables.get(tag);
          return t === undefined ? new Bytes(new Uint8Array()) : part(t.at, Math.min(t.length, most));
        };
        const names = namesOf(table("name", 1 << 16));
        return {
          path,
          start,
          family: names.family,
          cmap: tables.get("cmap") ?? { at: 0, length: 0 },
          keys: new Set(names.all.map(nameKey)),
          style: styleOf(table("OS/2", 100), table("post", 32)),
          outlines: tables.has("CFF ") || (tables.has("glyf") && tables.has("loca")),
        };
      }),
    ) ?? []
  );
}

/** How far a face's style is from the one asked for: its slant and serifs before its weight. */
function off(k: Known, ask: FaceAsk): number {
  const { bold, italic, serif, fixed } = ask.style;
  return (
    (k.style.italic === italic ? 0 : 1000) +
    (k.style.serif === serif ? 0 : 300) +
    (k.style.fixed === fixed ? 0 : 300) +
    Math.abs(k.style.weight - (bold ? 700 : 400))
  );
}

/** A face as it lies on the disk. */
export interface DiskFace {
  readonly path: string;
  readonly start: number;
  readonly family: string;
}
/** The machine's fonts, each with the file that holds it. */
export interface DiskFonts extends MachineFonts {
  /** The file of the face `face` gives for the same ask. */
  path(ask: FaceAsk): string | null;
  /** The face for a drawing that somebody looks at, which holds no part of the font: one of any licence. */
  toDraw(ask: FaceAsk): DiskFace | null;
  /** Whether any font here has the letter, as an outline or as a picture. */
  has(ch: string): boolean;
}

/**
 * The fonts beside the file in `beside`, null for none, then the machine's and those in the folders `more`; no folder is
 * read before the first ask.
 */
export function machineFonts(beside: string | null, env: NodeJS.ProcessEnv, more: readonly string[] = []): DiskFonts {
  let known: Known[] | null = null;
  const files = new Map<string, Uint8Array>();
  const faces = new Map<Known, Sfnt>();
  const faceOf = (k: Known): Sfnt => {
    const had = faces.get(k);
    if (had !== undefined) return had;
    const data = files.get(k.path) ?? new Uint8Array(readFileSync(k.path));
    files.set(k.path, data);
    const face = new Sfnt(data, k.start);
    faces.set(k, face);
    return face;
  };
  const maps = new Map<Known, (code: number) => number>();
  const mapOf = (k: Known): ((code: number) => number) => {
    const had = maps.get(k) ?? glyphMap(partsOf(k.path, (part) => part(k.cmap.at, k.cmap.length)) ?? new Bytes(new Uint8Array()));
    maps.set(k, had);
    return had;
  };
  const holds = (k: Known, text: string): boolean => [...text].every((ch) => mapOf(k)(ch.codePointAt(0) ?? 0) !== 0);
  const all = (): Known[] =>
    (known ??= [...(beside === null ? [] : filesUnder(beside, 0)), ...new Set([...fontFolders(env), ...more].flatMap((d) => filesUnder(d)))].flatMap(knownIn));
  const found = (ask: FaceAsk, takes: (k: Known) => boolean): Known | null => {
    const nearest = (list: readonly Known[]): Known | null =>
      [...list].sort((a, b) => off(a, ask) - off(b, ask)).find((x) => holds(x, ask.text)) ?? null;
    const outlined = all().filter((k) => k.outlines && takes(k));
    for (const family of ask.families) {
      const key = nameKey(family);
      const k = nearest(outlined.filter((x) => x.keys.has(key)));
      if (k !== null) return k;
    }
    return ask.families.length > 0 ? null : nearest(outlined);
  };
  const toEmbed = (k: Known): boolean => k.style.embeds;
  return {
    face(ask) {
      const k = found(ask, toEmbed);
      return k === null ? null : faceOf(k);
    },
    path: (ask) => found(ask, toEmbed)?.path ?? null,
    toDraw(ask) {
      const k = found(ask, () => true);
      return k === null ? null : { path: k.path, start: k.start, family: k.family };
    },
    has: (ch) => all().some((k) => holds(k, ch)),
  };
}
