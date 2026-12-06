// Entity references and the escaping of new text. The tokenizer has already proven every reference in a
// well-formed source, so decoding here trusts its input.

const NAMED: Readonly<Record<string, string>> = {
  lt: "<",
  gt: ">",
  amp: "&",
  apos: "'",
  quot: '"',
};
const REFERENCE = /&(#x[0-9A-Fa-f]+|#[0-9]+|lt|gt|amp|apos|quot);/g;

function expand(raw: string): string {
  return raw.replace(REFERENCE, (_, ref: string) => {
    if (ref.charCodeAt(0) !== 0x23) return NAMED[ref] ?? "";
    const hex = ref.charCodeAt(1) === 0x78;
    return String.fromCodePoint(Number.parseInt(ref.slice(hex ? 2 : 1), hex ? 16 : 10));
  });
}

/** Character data as a reader sees it: line ends normalized to \n (XML 1.0 2.11), references expanded. */
export function decodeText(raw: string): string {
  const lines = raw.includes("\r") ? raw.replace(/\r\n?/g, "\n") : raw;
  return lines.includes("&") ? expand(lines) : lines;
}

/** An attribute value as a reader sees it: literal whitespace becomes a space (XML 1.0 3.3.3), references expanded. */
export function decodeAttribute(raw: string): string {
  const spaced = /[\t\n\r]/.test(raw) ? raw.replace(/\r\n|[\t\n\r]/g, " ") : raw;
  return spaced.includes("&") ? expand(spaced) : spaced;
}

/** Text that reads back as `s`. A carriage return is a reference, since a literal one reads as a line end. */
export function escapeText(s: string): string {
  return s.replace(/[&<>\r]/g, (c) =>
    c === "&" ? "&amp;" : c === "<" ? "&lt;" : c === ">" ? "&gt;" : "&#13;",
  );
}

/** An attribute value that reads back as `s` inside the given quote. */
export function escapeAttribute(s: string, quote: '"' | "'" = '"'): string {
  return s.replace(/[&<"'\t\n\r]/g, (c) => {
    switch (c) {
      case "&":
        return "&amp;";
      case "<":
        return "&lt;";
      case '"':
        return quote === '"' ? "&quot;" : c;
      case "'":
        return quote === "'" ? "&apos;" : c;
      default:
        return `&#${c.charCodeAt(0)};`;
    }
  });
}
