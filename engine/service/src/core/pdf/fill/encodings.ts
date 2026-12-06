// The simple-font encodings a field's font may name (ISO 32000-2 Annex D, from memory): WinAnsiEncoding and
// StandardEncoding by glyph name, and the glyph names of the Adobe Glyph List for Latin text, which a /Differences
// array uses. A font whose encoding is MacRomanEncoding or a symbol font's own is read for printable ASCII only.

const ASCII_NAMES = [
  "space exclam quotedbl numbersign dollar percent ampersand quotesingle parenleft parenright asterisk plus comma",
  "hyphen period slash zero one two three four five six seven eight nine colon semicolon less equal greater question",
  "at A B C D E F G H I J K L M N O P Q R S T U V W X Y Z bracketleft backslash bracketright asciicircum underscore",
  "grave a b c d e f g h i j k l m n o p q r s t u v w x y z braceleft bar braceright asciitilde",
]
  .join(" ")
  .split(" ");
const LATIN1_NAMES = [
  "nbspace exclamdown cent sterling currency yen brokenbar section dieresis copyright ordfeminine guillemotleft",
  "logicalnot sfthyphen registered macron degree plusminus twosuperior threesuperior acute mu paragraph periodcentered",
  "cedilla onesuperior ordmasculine guillemotright onequarter onehalf threequarters questiondown Agrave Aacute",
  "Acircumflex Atilde Adieresis Aring AE Ccedilla Egrave Eacute Ecircumflex Edieresis Igrave Iacute Icircumflex",
  "Idieresis Eth Ntilde Ograve Oacute Ocircumflex Otilde Odieresis multiply Oslash Ugrave Uacute Ucircumflex",
  "Udieresis Yacute Thorn germandbls agrave aacute acircumflex atilde adieresis aring ae ccedilla egrave eacute",
  "ecircumflex edieresis igrave iacute icircumflex idieresis eth ntilde ograve oacute ocircumflex otilde odieresis",
  "divide oslash ugrave uacute ucircumflex udieresis yacute thorn ydieresis",
]
  .join(" ")
  .split(" ");
const EXTRA: readonly (readonly [string, number])[] = [
  ["Euro", 0x20ac],
  ["quotesinglbase", 0x201a],
  ["florin", 0x0192],
  ["quotedblbase", 0x201e],
  ["ellipsis", 0x2026],
  ["dagger", 0x2020],
  ["daggerdbl", 0x2021],
  ["circumflex", 0x02c6],
  ["perthousand", 0x2030],
  ["Scaron", 0x0160],
  ["guilsinglleft", 0x2039],
  ["OE", 0x0152],
  ["Zcaron", 0x017d],
  ["quoteleft", 0x2018],
  ["quoteright", 0x2019],
  ["quotedblleft", 0x201c],
  ["quotedblright", 0x201d],
  ["bullet", 0x2022],
  ["endash", 0x2013],
  ["emdash", 0x2014],
  ["tilde", 0x02dc],
  ["trademark", 0x2122],
  ["scaron", 0x0161],
  ["guilsinglright", 0x203a],
  ["oe", 0x0153],
  ["zcaron", 0x017e],
  ["Ydieresis", 0x0178],
  ["fi", 0xfb01],
  ["fl", 0xfb02],
  ["dotlessi", 0x0131],
  ["Lslash", 0x0141],
  ["lslash", 0x0142],
  ["breve", 0x02d8],
  ["dotaccent", 0x02d9],
  ["ring", 0x02da],
  ["hungarumlaut", 0x02dd],
  ["ogonek", 0x02db],
  ["caron", 0x02c7],
  ["fraction", 0x2044],
  ["minus", 0x2212],
];

/** Glyph name to its character, for the names above and the uniXXXX and uXXXX[XX] forms. */
const GLYPHS: ReadonlyMap<string, string> = new Map([
  ...ASCII_NAMES.map((n, i) => [n, String.fromCharCode(0x20 + i)] as const),
  ...LATIN1_NAMES.map((n, i) => [n, String.fromCharCode(0xa0 + i)] as const),
  ...EXTRA.map(([n, c]) => [n, String.fromCodePoint(c)] as const),
]);

export function glyphChar(name: string): string | null {
  const known = GLYPHS.get(name);
  if (known !== undefined) return known;
  const uni = /^uni([0-9A-F]{4})$/u.exec(name) ?? /^u([0-9A-F]{4,6})$/u.exec(name);
  return uni === null ? null : String.fromCodePoint(Number.parseInt(uni[1] ?? "0", 16));
}

const WIN_ANSI_HIGH = [
  "Euro",
  "",
  "quotesinglbase",
  "florin",
  "quotedblbase",
  "ellipsis",
  "dagger",
  "daggerdbl",
  "circumflex",
  "perthousand",
  "Scaron",
  "guilsinglleft",
  "OE",
  "",
  "Zcaron",
  "",
  "",
  "quoteleft",
  "quoteright",
  "quotedblleft",
  "quotedblright",
  "bullet",
  "endash",
  "emdash",
  "tilde",
  "trademark",
  "scaron",
  "guilsinglright",
  "oe",
  "",
  "zcaron",
  "Ydieresis",
];
const STANDARD_HIGH: Readonly<Record<number, string>> = {
  0xa1: "exclamdown",
  0xa2: "cent",
  0xa3: "sterling",
  0xa4: "fraction",
  0xa5: "yen",
  0xa6: "florin",
  0xa7: "section",
  0xa8: "currency",
  0xa9: "quotesingle",
  0xaa: "quotedblleft",
  0xab: "guillemotleft",
  0xac: "guilsinglleft",
  0xad: "guilsinglright",
  0xae: "fi",
  0xaf: "fl",
  0xb1: "endash",
  0xb2: "dagger",
  0xb3: "daggerdbl",
  0xb4: "periodcentered",
  0xb6: "paragraph",
  0xb7: "bullet",
  0xb8: "quotesinglbase",
  0xb9: "quotedblbase",
  0xba: "quotedblright",
  0xbb: "guillemotright",
  0xbc: "ellipsis",
  0xbd: "perthousand",
  0xbf: "questiondown",
  0xc1: "grave",
  0xc2: "acute",
  0xc3: "circumflex",
  0xc4: "tilde",
  0xc5: "macron",
  0xc6: "breve",
  0xc7: "dotaccent",
  0xc8: "dieresis",
  0xca: "ring",
  0xcb: "cedilla",
  0xcd: "hungarumlaut",
  0xce: "ogonek",
  0xcf: "caron",
  0xd0: "emdash",
  0xe1: "AE",
  0xe3: "ordfeminine",
  0xe8: "Lslash",
  0xe9: "Oslash",
  0xea: "OE",
  0xeb: "ordmasculine",
  0xf1: "ae",
  0xf5: "dotlessi",
  0xf8: "lslash",
  0xf9: "oslash",
  0xfa: "oe",
  0xfb: "germandbls",
};

export type BaseEncoding = "WinAnsiEncoding" | "StandardEncoding" | "ascii";

/** The glyph name each code of a base encoding names; "" for none. */
export function baseNames(encoding: BaseEncoding): string[] {
  const out: string[] = Array.from({ length: 256 }, () => "");
  ASCII_NAMES.forEach((n, i) => {
    out[0x20 + i] = n;
  });
  if (encoding === "StandardEncoding") {
    out[0x27] = "quoteright";
    out[0x60] = "quoteleft";
    for (const [code, name] of Object.entries(STANDARD_HIGH)) out[Number(code)] = name;
  } else if (encoding === "WinAnsiEncoding") {
    WIN_ANSI_HIGH.forEach((n, i) => {
      out[0x80 + i] = n;
    });
    LATIN1_NAMES.forEach((n, i) => {
      out[0xa0 + i] = i === 0 ? "space" : n;
    });
  }
  return out;
}

/** The base encoding a font's /Encoding name or /BaseEncoding names. */
export function baseOf(name: string | null, fallback: BaseEncoding): BaseEncoding {
  if (name === "WinAnsiEncoding" || name === "StandardEncoding") return name;
  return name === null ? fallback : "ascii";
}
