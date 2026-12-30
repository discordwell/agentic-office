import { expect, test } from "vitest";
import { attributesOf, tagName, tokenText } from "./access.ts";
import { decodeAttribute, decodeText } from "./escape.ts";
import { TOKEN, tokenizeXml, type XmlTokens } from "./tokenize.ts";

type Piece = readonly [raw: string, value: string];
const TEXT: readonly Piece[] = [["plain words", "plain words"], ["&amp;", "&"], ["&lt;", "<"], [">", ">"], ["&quot;&apos;", "\"'"], ["&#x41;&#66;", "AB"], ["&#x1F600;", "\u{1F600}"], ["\u{1F600}", "\u{1F600}"], ["]]x", "]]x"], ["\r\n", "\n"], ["\r", "\n"], ["&#13;", "\r"], ["<![CDATA[ <&> ]] ]\r\n]]>", " <&> ]] ]\n"], ["<!-- c - -->", ""], ['<?go x="1" ?>', ""]];
const VALUE: readonly Piece[] = [["v 1", "v 1"], ["&amp;&lt;&gt;", "&<>"], [">", ">"], ["\t", " "], ["\r\n", " "], ["&#10;&#9;", "\n\t"], ["&quot;", '"'], ["é名\u{10000}", "é名\u{10000}"]];
const URI: Readonly<Record<string, string>> = { w: "urn:w", a: "urn:a", b: "urn:a", x14: "urn:x14" };

/** A well-formed document, its draws from a seed, and the reading that a parser must give of it: elements, attributes and text. */
function wellFormed(seed: number): { readonly xml: string; readonly reading: string } {
  let state = seed;
  const below = (n: number): number => (state = (Math.imul(state, 1103515245) + 12345) >>> 0) % 65521 % n;
  const pick = <T>(xs: readonly T[]): T => xs[below(xs.length)] as T;
  const some = (xs: readonly Piece[], most: number): Piece => Array.from({ length: below(most + 1) }, () => pick(xs)).reduce(([a, b], [raw, value]) => [a + raw, b + value], ["", ""]);
  const space = (): string => pick([" ", "\n", "\t", "\r\n "]);
  let reading = "";
  const element = (depth: number, bound: readonly string[]): string => {
    const declared = below(3) === 0 ? [pick(Object.keys(URI))] : [];
    const inner = [...bound, ...declared];
    const name = `${pick(["", ...inner.map((prefix) => `${prefix}:`)])}${pick(["p", "tbl", "a-b", "x.y", "_u", "é", "名前", "\u{10000}x"])}`;
    const attributes: [string, Piece][] = [...declared.map((prefix): [string, Piece] => [`xmlns:${prefix}`, [URI[prefix] ?? "", URI[prefix] ?? ""]]), ["val", some(VALUE, 3)], ["xml:space", some(VALUE, 2)], ...inner.slice(0, 1).map((prefix): [string, Piece] => [`${prefix}:id`, some(VALUE, 1)])];
    const written = attributes.map(([key, [raw]]) => ((q) => `${space()}${key}${pick(["=", " = "])}${q}${raw}${q}`)(pick(['"', "'"]))).join("");
    reading += `<${name}${attributes.map(([key, [, value]]) => ` ${key}=${JSON.stringify(value)}`).join("")}>`;
    let body = "";
    for (let k = depth > 3 ? 0 : below(5); k > 0; k--) {
      const [raw, value] = some(TEXT, 3);
      body += raw;
      reading += value;
      if (below(2) === 0) body += element(depth + 1, inner);
    }
    reading += `</${name}>`;
    return body === "" && below(2) === 0 ? `<${name}${written}${pick(["", " "])}/>` : `<${name}${written}>${body}</${name}${pick(["", " "])}>`;
  };
  const beside = (): string => pick(["", space(), "<!-- note - -->", "<?target some data?>", "<!---->"]);
  const xml = `${pick(["", '<?xml version="1.0"?>', `<?xml version="1.0" encoding="UTF-8" standalone='yes' ?>`])}${beside()}${element(0, [])}${beside()}`;
  return { xml, reading };
}

/** The same reading, taken from the tokens. */
function readingOf(t: XmlTokens): string {
  let out = "";
  for (let i = 0; i < t.count; i++) {
    const kind = t.kind[i];
    if (kind === TOKEN.start || kind === TOKEN.empty) out += `<${tagName(t, i)}${attributesOf(t, i).map((a) => ` ${a.name}=${JSON.stringify(decodeAttribute(a.raw))}`).join("")}>`;
    if (kind === TOKEN.end || kind === TOKEN.empty) out += `</${tagName(t, i)}>`;
    if (kind === TOKEN.text && t.parent[i] !== -1) out += decodeText(tokenText(t, i));
    if (kind === TOKEN.cdata) out += decodeText(tokenText(t, i).slice(9, -3).replaceAll("&", "&amp;"));
  }
  return out;
}

test("the tokens of any well-formed XML, one after the other, are its text, and read as it does", () => {
  for (let seed = 1; seed <= 300; seed++) {
    const { xml, reading } = wellFormed(seed);
    const r = tokenizeXml(xml);
    if (!r.ok) throw new Error(`seed ${seed} was refused: ${r.fault.detail}\n${xml}`);
    const slices = Array.from({ length: r.tokens.count }, (_, i) => tokenText(r.tokens, i));
    expect([slices.join(""), slices.includes(""), readingOf(r.tokens)], `seed ${seed}`).toEqual([xml, false, reading]);
  }
});

test("an element's start and end tags pair, and every token names the element that holds it", () => {
  const r = tokenizeXml('<a><b x="1"/>t<c>u</c></a>');
  if (!r.ok) throw new Error(r.fault.detail);
  const { count, kind, parent, pair } = r.tokens;
  const { start, empty, text, end } = TOKEN;
  expect(Array.from({ length: count }, (_, i) => [kind[i], parent[i], pair[i]])).toEqual([[start, -1, 6], [empty, 0, 1], [text, 0, -1], [start, 0, 5], [text, 3, -1], [end, 0, 3], [end, -1, 0]]);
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
const doctypes: readonly (readonly [string, string])[] = [
  ["a plain declaration", "<!DOCTYPE a><a/>"],
  ["entity expansion", '<?xml version="1.0"?><!DOCTYPE lolz [<!ENTITY lol "lol"><!ENTITY lol2 "&lol;&lol;">]><lolz>&lol2;</lolz>'],
  ["an external entity", '<!DOCTYPE a [<!ENTITY x SYSTEM "file:///etc/passwd">]><a>&x;</a>'],
];
test("what is not well-formed is refused, and so is a document type, whatever it declares", () => {
  for (const [rows, reason] of [[malformed, "xml_malformed"], [doctypes, "doctype_present"]] as const)
    expect(rows.map(([what, xml]) => ((r) => [what, r.ok ? "accepted" : r.fault.reason])(tokenizeXml(xml)))).toEqual(rows.map(([what]) => [what, reason]));
});
