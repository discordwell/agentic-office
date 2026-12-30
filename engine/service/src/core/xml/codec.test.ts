import { expect, test } from "vitest";
import { decodeUtf8, decodeXmlBytes, encodeUtf8, encodeXmlText } from "./codec.ts";
import { spliceXml } from "./patch.ts";

const bytes = (...xs: (number | string)[]): Uint8Array => Uint8Array.from(xs.flatMap((x) => (typeof x === "number" ? [x] : [...Buffer.from(x, "latin1")])));

test("every code point survives UTF-8 and back, and what is no UTF-8 is refused", () => {
  const points = [0x0, 0x7f, 0x80, 0x7ff, 0x800, 0xd7ff, 0xe000, 0xfffd, 0xffff, 0x10000, 0x10ffff];
  for (let cp = 1; cp < 0x11000; cp += 7) if (cp < 0xd800 || cp > 0xdfff) points.push(cp);
  const text = String.fromCodePoint(...points);
  expect(decodeUtf8(encodeUtf8(text))).toBe(text);
  const none = { "an overlong slash": [0xc0, 0xaf], "an overlong form of three": [0xe0, 0x80, 0xaf], "a surrogate": [0xed, 0xa0, 0x80], "a point above U+10FFFF": [0xf4, 0x90, 0x80, 0x80], "a cut sequence": [0x41, 0xe2, 0x82], "a lone continuation": [0x80] };
  for (const [what, xs] of Object.entries(none)) expect(decodeUtf8(bytes(...xs)), what).toBeNull();
});

test("a part's bytes come back from its text and encoding, byte order mark included, and bytes that are not what the part declares are refused", () => {
  const text = "<?xml version='1.0'?><a>é — \u{1F600}</a>";
  const forms = [encodeUtf8(text), bytes(0xef, 0xbb, 0xbf, ...encodeUtf8(text)), encodeXmlText(text, { form: "utf-16le", bom: true }), encodeXmlText(text, { form: "utf-16be", bom: true })];
  for (const b of forms) {
    const d = decodeXmlBytes(b);
    if (!d.ok) throw new Error(d.detail);
    expect([d.text, encodeXmlText(d.text, d.encoding)]).toEqual([text, b]);
  }
  const declared = (encoding: string, ...body: (number | string)[]): Uint8Array => bytes(`<?xml version='1.0' encoding='${encoding}'?>`, ...body);
  const others = [bytes(0x3c, 0, 0x61, 0), declared("ISO-8859-1", "<a>", 0xe9, "</a>"), declared("UTF-16", "<a/>"), bytes("<a>", 0xff, "</a>")];
  expect([...others, declared("windows-1252", "<a/>")].map((b) => decodeXmlBytes(b).ok)).toEqual([false, false, false, false, true]);
});

test("a splice changes no character outside it, two at one place stand in their order, and two that overlap are refused", () => {
  const put = [{ from: 9, to: 9, text: "1" }, { from: 3, to: 3, text: "<i/>" }, { from: 9, to: 9, text: "2" }];
  expect(spliceXml("<a>\r\n  <b  x = 'y'/>\t</a>", put)).toBe("<a><i/>\r\n  <b12  x = 'y'/>\t</a>");
  expect(() => spliceXml("<a>text</a>", [{ from: 3, to: 6, text: "" }, { from: 5, to: 7, text: "" }])).toThrow(RangeError);
});
