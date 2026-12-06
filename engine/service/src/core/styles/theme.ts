// The theme's fonts (ECMA-376 Part 1 20.1.4.1.16 fontScheme) and the languages settings name for them. A run's theme
// font resolves to a typeface here, or stays unresolved: a font the package lacks is never guessed.
import { attr, child, children, type Named } from "../wml/names.ts";

/** One of the theme's two font collections: its Latin, East Asian and complex-script typefaces, and per-script ones. */
export interface ThemeFonts {
  /** null when the theme gives none, or gives "". */
  readonly latin: string | null;
  readonly ea: string | null;
  readonly cs: string | null;
  /** By ISO 15924 script code, such as "Jpan": a:font's typeface. */
  readonly scripts: ReadonlyMap<string, string>;
}
export interface ThemeFontScheme {
  readonly major: ThemeFonts;
  readonly minor: ThemeFonts;
}
/** settings' w:themeFontLang: the languages that pick a script's font where the theme's ea or cs is empty. */
export interface ThemeFontLang {
  readonly val: string | null;
  readonly eastAsia: string | null;
  readonly bidi: string | null;
}

export const NO_FONT_LANG: ThemeFontLang = { val: null, eastAsia: null, bidi: null };

function find(n: Named, at: number, name: string): number {
  if (n.name[at] === name) return at;
  for (const c of children(n, at)) {
    const deep = find(n, c, name);
    if (deep >= 0) return deep;
  }
  return -1;
}

function face(n: Named, el: number): string | null {
  if (el < 0) return null;
  const f = attr(n, el, "", "typeface") ?? "";
  return f === "" ? null : f;
}

function readFonts(n: Named, el: number): ThemeFonts {
  const scripts = new Map<string, string>();
  for (const c of children(n, el)) {
    if (n.name[c] !== "a:font") continue;
    const script = attr(n, c, "", "script");
    const f = face(n, c);
    if (script !== undefined && f !== null && !scripts.has(script)) scripts.set(script, f);
  }
  return {
    latin: face(n, child(n, el, "a:latin")),
    ea: face(n, child(n, el, "a:ea")),
    cs: face(n, child(n, el, "a:cs")),
    scripts,
  };
}

/** The theme part's font scheme, or null when the package has no theme or the theme has no font scheme. */
export function readTheme(n: Named | null): ThemeFontScheme | null {
  if (n === null || n.name[n.t.root] !== "a:theme") return null;
  const scheme = find(n, n.t.root, "a:fontScheme");
  if (scheme < 0) return null;
  const major = child(n, scheme, "a:majorFont");
  const minor = child(n, scheme, "a:minorFont");
  if (major < 0 || minor < 0) return null;
  return { major: readFonts(n, major), minor: readFonts(n, minor) };
}

/** A deck's theme: its name, its a:clrScheme slots as RRGGBB, and its font scheme. */
export interface DeckThemeRead {
  readonly name: string;
  /** dk1, lt1, accent1 and the others, as the scheme names them; a:sysClr gives its lastClr. */
  readonly colors: ReadonlyMap<string, string>;
  readonly fonts: ThemeFontScheme | null;
}

function slotColor(n: Named, slot: number): string | null {
  const c = children(n, slot)[0];
  if (c === undefined) return null;
  const v = n.name[c] === "a:sysClr" ? attr(n, c, "", "lastClr") : attr(n, c, "", "val");
  const hex = (v ?? "").trim().toUpperCase();
  return /^[0-9A-F]{6}$/u.test(hex) ? hex : null;
}

export function readDeckTheme(n: Named | null): DeckThemeRead | null {
  if (n === null || n.name[n.t.root] !== "a:theme") return null;
  const colors = new Map<string, string>();
  const elements = child(n, n.t.root, "a:themeElements");
  const scheme = elements < 0 ? -1 : child(n, elements, "a:clrScheme");
  for (const slot of scheme < 0 ? [] : children(n, scheme)) {
    const hex = slotColor(n, slot);
    const name = n.name[slot] ?? "";
    if (hex !== null && name.startsWith("a:")) colors.set(name.slice(2), hex);
  }
  return { name: attr(n, n.t.root, "", "name") ?? "", colors, fonts: readTheme(n) };
}

/** The settings part's w:themeFontLang, or none. */
export function readThemeFontLang(n: Named | null): ThemeFontLang {
  if (n === null || n.name[n.t.root] !== "w:settings") return NO_FONT_LANG;
  const el = child(n, n.t.root, "w:themeFontLang");
  if (el < 0) return NO_FONT_LANG;
  return {
    val: attr(n, el, "w", "val") ?? null,
    eastAsia: attr(n, el, "w", "eastAsia") ?? null,
    bidi: attr(n, el, "w", "bidi") ?? null,
  };
}

// The script a language is written in, as ISO 15924 codes the theme's a:font entries use. The languages are those whose
// script is not their language's default one in a:latin; a language not listed picks no script font.
const SCRIPTS: Readonly<Record<string, string>> = {
  ja: "Jpan",
  ko: "Hang",
  "zh-cn": "Hans",
  "zh-sg": "Hans",
  "zh-tw": "Hant",
  "zh-hk": "Hant",
  "zh-mo": "Hant",
  ar: "Arab",
  fa: "Arab",
  ur: "Arab",
  he: "Hebr",
  yi: "Hebr",
  th: "Thai",
  hi: "Deva",
  mr: "Deva",
  bn: "Beng",
  ta: "Taml",
  te: "Telu",
  am: "Ethi",
  km: "Khmr",
  lo: "Laoo",
  bo: "Tibt",
  dv: "Thaa",
};

function scriptOf(lang: string | null): string | null {
  if (lang === null) return null;
  const tag = lang.toLowerCase();
  return SCRIPTS[tag] ?? SCRIPTS[tag.split("-")[0] ?? ""] ?? null;
}

/**
 * A theme font name of ST_Theme as a typeface: majorAscii and majorHAnsi take a:latin, majorEastAsia a:ea and
 * majorBidi a:cs, and minor likewise. An empty a:ea or a:cs takes the a:font of the script themeFontLang's eastAsia
 * or bidi language is written in. null: the theme lacks it, so it stays unresolved.
 */
export function resolveThemeFont(
  scheme: ThemeFontScheme | null,
  lang: ThemeFontLang,
  name: string,
): string | null {
  const m = /^(major|minor)(Ascii|HAnsi|EastAsia|Bidi)$/u.exec(name);
  if (scheme === null || m === null) return null;
  const fonts = m[1] === "major" ? scheme.major : scheme.minor;
  const slot = m[2];
  if (slot === "Ascii" || slot === "HAnsi") return fonts.latin;
  if (slot === "EastAsia")
    return fonts.ea ?? fonts.scripts.get(scriptOf(lang.eastAsia) ?? "") ?? null;
  return fonts.cs ?? fonts.scripts.get(scriptOf(lang.bidi) ?? "") ?? null;
}
