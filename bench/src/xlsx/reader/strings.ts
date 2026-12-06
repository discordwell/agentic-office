// Shared and inline strings (ECMA-376 Part 1). A string's text is its own `<t>` and its runs' `<t>`, never its
// `<rPh>` phonetic runs: 50299.xlsx in POI holds <rPh><t>ジッコウ</t></rPh> beside the cell text.
import type { XElement } from "../../reference/xml.ts";
import type { RichText, TextRun } from "./model.ts";
import { fontFacts } from "./styles.ts";
import { canon, elements, is, kid, kids, NS, textOf } from "./xml.ts";

/** ST_Xstring's escape: `_xHHHH_` is the character HHHH, so `_x000D_` is a carriage return. */
export function unescapeXstring(s: string): string {
  return s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) =>
    String.fromCharCode(Number.parseInt(hex, 16)),
  );
}

const tText = (t: XElement | undefined): string =>
  t === undefined ? "" : unescapeXstring(textOf(t));

/** An `<si>` or `<is>` element as Excel shows it. */
export function richText(el: XElement): RichText {
  let text = "";
  const runs: TextRun[] = [];
  let rich = false;
  for (const c of elements(el)) {
    if (is(c, NS.main, "t")) {
      const t = tText(c);
      text += t;
      runs.push({ text: t, font: "" });
    } else if (is(c, NS.main, "r")) {
      rich = true;
      const t = kids(c, NS.main, "t").map(tText).join("");
      text += t;
      const rPr = kid(c, NS.main, "rPr");
      runs.push({ text: t, font: rPr === undefined ? "" : canon(fontFacts(rPr)) });
    }
  }
  return { text, runs: rich ? runs : null, phonetic: kids(el, NS.main, "rPh").length > 0 };
}

export function readSharedStrings(root: XElement | undefined): readonly RichText[] {
  return root === undefined ? [] : kids(root, NS.main, "si").map(richText);
}
