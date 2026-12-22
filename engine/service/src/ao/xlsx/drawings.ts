// What a drawing that ao keeps as it is holds, in words for its `# kept as it is` line: pictures, charts, and
// shapes with their words. A line that says only "drawing on Cover" sends a reader into the file's zip to learn
// what it is.
import type { OpenDocument } from "@agentic-office/contracts";
import { packagePart, relationshipsOf } from "../../core/index.ts";
import { printedPart, printWords } from "../../core/pdf/pictures/index.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";

/** Shapes whose words are quoted; past this many the rest are counted. */
const QUOTED = 3;

const counted = (n: number, one: string, more = ""): string[] =>
  n === 0 ? [] : [`${n === 1 ? "a" : n} ${one}${n === 1 ? "" : "s"}${more}`];

const unescape = (s: string): string =>
  s
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&amp;", "&");

const PICTURE = /<xdr:pic[\s>][\s\S]*?<\/xdr:pic>/gu;

/** The pictures in print colours, by what is said of them: "2 in print colours (CMYK)", or "in …" where there is one picture. */
function inPrint(pictures: readonly string[], colours: (id: string) => string | null): string[] {
  const said = pictures.flatMap((xml) => colours(/\br:embed="([^"]*)"/u.exec(xml)?.[1] ?? "") ?? []);
  return [...new Set(said)].map((words) => `${pictures.length === 1 ? "" : `${said.filter((x) => x === words).length} `}in ${words}`);
}

/**
 * "a picture, a shape reading "Draft"": what a drawing part's anchors hold; null when it holds none of them.
 * `colours`: what is said of the print colours of the picture a relationship leads to, null for screen colours.
 */
export function drawingWords(xml: string, colours: (id: string) => string | null = () => null): string | null {
  const drawn = [...xml.matchAll(PICTURE)].map((m) => m[0]);
  const pictures = (xml.match(/<xdr:pic>|<xdr:pic\s/gu) ?? []).length;
  const charts = (xml.match(/<c:chart\s/gu) ?? []).length;
  const shapes = [...xml.matchAll(/<xdr:sp[\s>][\s\S]*?<\/xdr:sp>/gu)].map((m) =>
    [...m[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)]
      .map((t) => unescape(t[1] ?? ""))
      .join("")
      .trim(),
  );
  const worded = shapes.filter((t) => t !== "");
  const quoted = worded
    .slice(0, QUOTED)
    .map((t) => `"${t.length > 60 ? `${t.slice(0, 57)}…` : t}"`);
  const words = [
    ...counted(pictures, "picture"),
    ...inPrint(drawn, colours),
    ...counted(charts, "chart", ", in charts.md"),
    ...(worded.length === 0
      ? []
      : [
          `${worded.length === 1 ? "a shape" : `${worded.length} shapes`} reading ${quoted.join(", ")}${worded.length > QUOTED ? " and more" : ""}`,
        ]),
    ...counted(shapes.length - worded.length, "shape", " with no words"),
  ];
  return words.length === 0 ? null : words.join(", ");
}

/** Each kept drawing part's words, by its part name. */
export function drawingsOf(doc: OpenDocument, model: WorkbookModel): ReadonlyMap<string, string> {
  const out = new Map<string, string>();
  for (const k of model.kept) {
    if (k.kind !== "drawing") continue;
    const text = packagePart(doc, k.part)?.xml?.text;
    const rels = relationshipsOf(doc, k.part);
    const colours = (id: string): string | null => {
      const file = rels.find((r) => r.id === id)?.part ?? null;
      const inks = file === null ? null : printedPart(doc, file);
      return inks === null ? null : printWords(inks);
    };
    const words = text === undefined ? null : drawingWords(text, colours);
    if (words !== null) out.set(String(k.part), words);
  }
  return out;
}
