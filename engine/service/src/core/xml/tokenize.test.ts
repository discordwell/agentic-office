import { describe, expect, test } from "vitest";
import { attributesOf, tagName, tokenText } from "./access.ts";
import { decodeAttribute, decodeText } from "./escape.ts";
import { TOKEN, tokenizeXml, type XmlTokens } from "./tokenize.ts";

// fast-check is not a dependency of this package, so the property draws its cases from a seeded generator.
function random(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

interface Piece {
  readonly raw: string;
  readonly value: string;
}

/** A well-formed document and the reading a namespace-aware parser must give: elements, attributes and text. */
function wellFormed(seed: number): { readonly xml: string; readonly reading: string } {
  const r = random(seed);
  const pick = <T>(xs: readonly T[]): T => xs[Math.floor(r() * xs.length)] as T;
  const chance = (p: number): boolean => r() < p;
  const space = (): string => pick([" ", "  ", "\n", "\t", "\r\n ", " \n\t"]);
  const eol = chance(0.3) ? "\r\n" : "\n";
  const URIS: Readonly<Record<string, string>> = {
    w: "urn:w",
    a: "urn:a",
    b: "urn:a",
    x14: "urn:x14",
  };
  const LOCALS = ["p", "r", "t", "tbl", "a-b", "x.y", "_u", "é", "名前", "\u{10000}x", "val"];
  const textPiece = (): Piece =>
    pick<Piece>([
      { raw: "plain words", value: "plain words" },
      { raw: "&amp;", value: "&" },
      { raw: "&lt;", value: "<" },
      { raw: "&gt;", value: ">" },
      { raw: ">", value: ">" },
      { raw: "&quot;&apos;", value: "\"'" },
      { raw: "\"'", value: "\"'" },
      { raw: "&#x41;&#66;", value: "AB" },
      { raw: "&#x1F600;", value: "\u{1F600}" },
      { raw: "\u{1F600}", value: "\u{1F600}" },
      { raw: "]]x", value: "]]x" },
      { raw: "\r\n", value: "\n" },
      { raw: "\r", value: "\n" },
      { raw: "\t", value: "\t" },
      { raw: "“curly” — dash", value: "“curly” — dash" },
      { raw: "&#13;", value: "\r" },
    ]);
  const valuePiece = (quote: string): Piece =>
    pick<Piece>([
      { raw: "v 1", value: "v 1" },
      { raw: "&amp;&lt;&gt;", value: "&<>" },
      { raw: ">", value: ">" },
      { raw: quote === '"' ? "'" : '"', value: quote === '"' ? "'" : '"' },
      { raw: quote === '"' ? "&quot;" : "&apos;", value: quote },
      { raw: "\t", value: " " },
      { raw: "\n", value: " " },
      { raw: "\r\n", value: " " },
      { raw: "&#10;&#9;", value: "\n\t" },
      { raw: "é名\u{10000}", value: "é名\u{10000}" },
    ]);
  const pieces = (n: number, make: () => Piece): Piece => {
    const ps = Array.from({ length: n }, make);
    return { raw: ps.map((p) => p.raw).join(""), value: ps.map((p) => p.value).join("") };
  };
  const misc = (): string =>
    pick(["", space(), `<!-- note - ${seed} -->`, `<?target some data?>`, `<?pi?>`, `<!---->`]);

  let reading = "";
  const element = (depth: number, scope: ReadonlyMap<string, string>): string => {
    const declare: string[] = [];
    const inner = new Map(scope);
    if (chance(0.4)) {
      const prefix = pick(Object.keys(URIS));
      declare.push(prefix);
      inner.set(prefix, URIS[prefix] ?? "");
    }
    const prefix = inner.size > 0 && chance(0.5) ? pick([...inner.keys()]) : "";
    const qname = `${prefix === "" ? "" : `${prefix}:`}${pick(LOCALS)}`;
    const attrs: { name: string; value: Piece; quote: string }[] = [];
    for (const prefix of declare)
      attrs.push({
        name: `xmlns:${prefix}`,
        value: { raw: URIS[prefix] ?? "", value: URIS[prefix] ?? "" },
        quote: '"',
      });
    if (chance(0.2))
      attrs.push({ name: "xmlns", value: { raw: "urn:d", value: "urn:d" }, quote: "'" });
    const expanded = new Set<string>();
    for (let k = Math.floor(r() * 4); k > 0; k--) {
      const prefix = chance(0.5) ? pick([...inner.keys(), "xml"]) : "";
      const attrLocal = pick(["val", "id", "space", "lang", "x"]);
      const attrName = prefix === "" ? attrLocal : `${prefix}:${attrLocal}`;
      const key =
        prefix === "" ? attrName : `${prefix === "xml" ? "xml" : inner.get(prefix)} ${attrLocal}`;
      if (expanded.has(key) || attrs.some((a) => a.name === attrName)) continue;
      expanded.add(key);
      const quote = chance(0.5) ? '"' : "'";
      attrs.push({
        name: attrName,
        value: pieces(Math.floor(r() * 4), () => valuePiece(quote)),
        quote,
      });
    }
    const open = `<${qname}${attrs
      .map(
        (a) => `${space()}${a.name}${chance(0.2) ? " = " : "="}${a.quote}${a.value.raw}${a.quote}`,
      )
      .join("")}${chance(0.3) ? space() : ""}`;
    reading += `<${qname}${attrs.map((a) => ` ${a.name}=${JSON.stringify(a.value.value)}`).join("")}>`;
    if (depth > 3 || chance(0.25)) {
      reading += `</${qname}>`;
      return chance(0.5) ? `${open}/>` : `${open}></${qname}>`;
    }
    let body = "";
    for (let k = Math.floor(r() * 5); k > 0; k--) {
      const kind = r();
      if (kind < 0.35) body += element(depth + 1, inner);
      else if (kind < 0.7) {
        const p = pieces(1 + Math.floor(r() * 3), textPiece);
        body += p.raw;
        reading += p.value;
      } else if (kind < 0.8) {
        body += `<![CDATA[ <&> ]] ]${eol}]]>`;
        reading += ` <&> ]] ]\n`;
      } else if (kind < 0.9) body += `<!-- c -${seed}- -->`;
      else body += `<?go x="1" ?>`;
    }
    reading += `</${qname}>`;
    return `${open}>${body}</${qname}${chance(0.3) ? space() : ""}>`;
  };
  const decl = chance(0.6)
    ? `<?xml version="1.0"${chance(0.5) ? ' encoding="UTF-8"' : ""}${chance(0.3) ? " standalone='yes'" : ""}${chance(0.3) ? " " : ""}?>`
    : "";
  const xml = `${decl}${misc()}${misc()}${element(0, new Map())}${misc()}${misc()}`;
  return { xml, reading };
}

/** The same reading, taken from the tokens through the public accessors. */
function readingOf(t: XmlTokens): string {
  let out = "";
  for (let i = 0; i < t.count; i++) {
    const kind = t.kind[i];
    if (kind === TOKEN.start || kind === TOKEN.empty) {
      out += `<${tagName(t, i)}${attributesOf(t, i)
        .map((a) => ` ${a.name}=${JSON.stringify(decodeAttribute(a.raw))}`)
        .join("")}>`;
      if (kind === TOKEN.empty) out += `</${tagName(t, i)}>`;
    } else if (kind === TOKEN.end) out += `</${tagName(t, i)}>`;
    else if (kind === TOKEN.text && t.parent[i] !== -1) out += decodeText(tokenText(t, i));
    else if (kind === TOKEN.cdata)
      out += decodeText(tokenText(t, i).slice(9, -3).replaceAll("&", "&amp;"));
  }
  return out;
}

describe("the XML tokenizer", () => {
  test("the tokens' source slices concatenate to the input, for any well-formed XML", () => {
    let nested = 0;
    for (let seed = 1; seed <= 300; seed++) {
      const { xml, reading } = wellFormed(seed);
      const r = tokenizeXml(xml);
      if (!r.ok) throw new Error(`seed ${seed} was refused: ${r.fault.detail}\n${xml}`);
      const t = r.tokens;
      const slices = Array.from({ length: t.count }, (_, i) => tokenText(t, i));
      expect(slices.join(""), `seed ${seed}`).toBe(xml);
      expect(
        slices.every((s) => s.length > 0),
        `seed ${seed}`,
      ).toBe(true);
      expect(readingOf(t), `seed ${seed}`).toBe(reading);
      if (t.pair[t.root] !== t.root && t.pair[t.root] !== t.root + 1) nested++;
    }
    expect(nested).toBeGreaterThan(120);
  });

  test("an element's start and end tags pair, and every token names the element that holds it", () => {
    const r = tokenizeXml('<a><b x="1"/>t<c>u</c></a>');
    if (!r.ok) throw new Error(r.fault.detail);
    const t = r.tokens;
    const names = Array.from(
      { length: t.count },
      (_, i) => `${t.kind[i]}:${t.parent[i]}:${t.pair[i]}`,
    );
    expect(names).toEqual([
      `${TOKEN.start}:-1:6`,
      `${TOKEN.empty}:0:1`,
      `${TOKEN.text}:0:-1`,
      `${TOKEN.start}:0:5`,
      `${TOKEN.text}:3:-1`,
      `${TOKEN.end}:0:3`,
      `${TOKEN.end}:-1:0`,
    ]);
  });

  const malformed: readonly (readonly [string, string])[] = [
    ["no root element", ""],
    ["an unclosed element", "<a>"],
    ["a mismatched end tag", "<a></b>"],
    ["a second root element", "<a/><b/>"],
    ["text before the root", "text<a/>"],
    ["text after the root", "<a/>text"],
    ["a repeated attribute", "<a x='1' x='2'/>"],
    ["an unquoted value", "<a x=1/>"],
    ["< in a value", "<a x='<'/>"],
    ["an undeclared entity", "<a>&foo;</a>"],
    ["a reference to NUL", "<a>&#0;</a>"],
    ["a reference to a surrogate", "<a>&#xD800;</a>"],
    ["a reference with no semicolon", "<a>&amp</a>"],
    ["]]> in text", "<a>]]></a>"],
    ["-- in a comment", "<a><!-- a -- b --></a>"],
    ["a control character", "<a>\u0001</a>"],
    ["a lone surrogate", "<a>\uD800</a>"],
    ["U+FFFF", "<a>￿</a>"],
    ["a declaration after white space", " <?xml version='1.0'?><a/>"],
    ["a declaration of version 2.0", "<?xml version='2.0'?><a/>"],
    ["a declaration with no version", "<?xml encoding='UTF-8'?><a/>"],
    ["a declaration inside the root", "<a><?xml version='1.0'?></a>"],
    ["CDATA outside the root", "<![CDATA[x]]><a/>"],
    ["an unbound element prefix", "<p:a/>"],
    ["an unbound attribute prefix", "<a p:x='1'/>"],
    ["a prefix bound to no namespace", "<a xmlns:p=''/>"],
    ["two attributes with one expanded name", "<a xmlns:p='u' xmlns:q='u' p:x='1' q:x='2'/>"],
    ["a name with two colons", "<a:b:c xmlns:a='u'/>"],
    ["a name that starts with a digit", "<1a/>"],
    ["attributes with no space between", "<a b='1'c='2'/>"],
    ["a cut tag", "<a><"],
    ["a markup declaration", "<!ELEMENT a ANY><a/>"],
    ["the xmlns prefix declared", "<a xmlns:xmlns='u'/>"],
    ["a tag again where its prefix is bound no longer", "<a><b xmlns:p='u'><p:c/><p:c/></b><p:c/></a>"],
    ["a tag again where two prefixes are one namespace", "<a xmlns:p='u' xmlns:q='v'><c p:x='1' q:x='1'/><b xmlns:q='u'><c p:x='1' q:x='1'/></b></a>"],
  ];
  const answers = (some: readonly (readonly [string, string])[]): string[][] => some.map(([what, xml]) => ((r) => [what, r.ok ? "accepted" : r.fault.reason])(tokenizeXml(xml)));
  test("what is not well-formed is refused", () => {
    expect(answers(malformed)).toEqual(malformed.map(([what]) => [what, "xml_malformed"]));
  });

  const doctypes: readonly (readonly [string, string])[] = [
    ["a plain declaration", "<!DOCTYPE a><a/>"],
    [
      "entity expansion",
      '<?xml version="1.0"?><!DOCTYPE lolz [<!ENTITY lol "lol"><!ENTITY lol2 "&lol;&lol;">]><lolz>&lol2;</lolz>',
    ],
    ["an external entity", '<!DOCTYPE a [<!ENTITY x SYSTEM "file:///etc/passwd">]><a>&x;</a>'],
  ];
  test("a document type declaration is refused, whatever it declares", () => {
    expect(answers(doctypes)).toEqual(doctypes.map(([what]) => [what, "doctype_present"]));
  });
});
