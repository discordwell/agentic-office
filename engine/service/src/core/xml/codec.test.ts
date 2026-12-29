import { describe, expect, test } from "vitest";
import { decodeUtf8, decodeXmlBytes, encodeUtf8, encodeXmlText } from "./codec.ts";
import { spliceXml } from "./patch.ts";

const bytes = (...xs: number[]): Uint8Array => Uint8Array.from(xs);
const ascii = (s: string): number[] => Array.from({ length: s.length }, (_, i) => s.charCodeAt(i));

describe("the XML codec", () => {
  test("every code point survives UTF-8 encoding and strict decoding", () => {
    const points = [
      0x0, 0x7f, 0x80, 0x7ff, 0x800, 0xd7ff, 0xe000, 0xfffd, 0xffff, 0x10000, 0x10ffff,
    ];
    for (let cp = 1; cp < 0x11000; cp += 7) if (cp < 0xd800 || cp > 0xdfff) points.push(cp);
    const text = String.fromCodePoint(...points);
    expect(decodeUtf8(encodeUtf8(text))).toBe(text);
  });

  const NO_UTF8 = [
    ["an overlong slash", [0xc0, 0xaf]],
    ["an overlong three-byte form", [0xe0, 0x80, 0xaf]],
    ["an encoded surrogate", [0xed, 0xa0, 0x80]],
    ["a code point above U+10FFFF", [0xf4, 0x90, 0x80, 0x80]],
    ["a cut sequence", [0x41, 0xe2, 0x82]],
    ["a lone continuation byte", [0x80]],
  ] as const;
  test("strict UTF-8 refuses what is none", () => {
    for (const [what, xs] of NO_UTF8) expect(decodeUtf8(bytes(...xs)), what).toBeNull();
  });

  test("a part's bytes come back from its text and encoding, byte order mark included", () => {
    const text = "<?xml version='1.0'?><a>é — \u{1F600}</a>";
    const forms = [
      encodeUtf8(text),
      bytes(0xef, 0xbb, 0xbf, ...encodeUtf8(text)),
      encodeXmlText(text, { form: "utf-16le", bom: true }),
      encodeXmlText(text, { form: "utf-16be", bom: true }),
    ];
    for (const b of forms) {
      const d = decodeXmlBytes(b);
      if (!d.ok) throw new Error(d.detail);
      expect(d.text).toBe(text);
      expect(encodeXmlText(d.text, d.encoding)).toEqual(b);
    }
  });

  const OTHER = [
    ["UTF-16 with no byte order mark", bytes(0x3c, 0, 0x61, 0)],
    [
      "a part that declares Latin-1 and holds other bytes",
      bytes(...ascii("<?xml version='1.0' encoding='ISO-8859-1'?><a>"), 0xe9, ...ascii("</a>")),
    ],
    [
      "a UTF-8 part that declares UTF-16",
      bytes(...ascii("<?xml version='1.0' encoding='UTF-16'?><a/>")),
    ],
    ["bytes that are not UTF-8", bytes(...ascii("<a>"), 0xff, ...ascii("</a>"))],
  ] as const;
  test("a part whose bytes are not what it declares is refused, but for one of plain letters under a name that agrees", () => {
    for (const [what, b] of OTHER) expect(decodeXmlBytes(b).ok, what).toBe(false);
    expect(
      decodeXmlBytes(bytes(...ascii("<?xml version='1.0' encoding='windows-1252'?><a/>"))).ok,
    ).toBe(true);
  });
});

describe("the splice writer", () => {
  test("copies every character outside the splices and keeps inserts at one offset in order", () => {
    const source = "<a>\r\n  <b  x = 'y'/>\t</a>";
    const out = spliceXml(source, [
      { from: 9, to: 9, text: "1" },
      { from: 3, to: 3, text: "<i/>" },
      { from: 9, to: 9, text: "2" },
    ]);
    expect(out).toBe("<a><i/>\r\n  <b12  x = 'y'/>\t</a>");
  });

  test("refuses splices that overlap", () => {
    expect(() =>
      spliceXml("<a>text</a>", [
        { from: 3, to: 6, text: "" },
        { from: 5, to: 7, text: "" },
      ]),
    ).toThrow(RangeError);
  });
});
