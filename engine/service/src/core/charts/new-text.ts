// The texts of a new chart part (ECMA-376 Part 1): in greys of the text colour, plain and in the body face, or as a
// chart the file holds states its own (taken-look.ts), a part it leaves unsaid left unsaid here too.
import { facesXml, type Faces, type Paint } from "./paint.ts";
import type { TextLook } from "./taken-look.ts";
import { lineRuns } from "./title-words.ts";

/** A text look as the attributes and the children of a run's properties, "" where it states none. */
interface Stated {
  readonly attrs: string;
  readonly kids: string;
}

/** What `look` states, in prefix `a`; East Asian letters in the face the file draws them in. */
function statedXml(look: TextLook, faces: Faces, a = "a:"): Stated {
  const flag = (name: string, on: boolean | null): string => (on === null ? "" : ` ${name}="${on ? 1 : 0}"`);
  const fill = look.colour === null ? "" : `<${a}solidFill>${look.colour.replace(/<(\/?)a:/gu, `<$1${a}`)}</${a}solidFill>`;
  return {
    attrs: `${look.sz === null ? "" : ` sz="${look.sz}"`}${flag("b", look.bold)}${flag("i", look.italic)}`,
    kids: `${fill}${facesXml(false, a, { face: look.face ?? undefined, eastAsia: faces.eastAsia })}`,
  };
}

const defRPr = ({ attrs, kids }: Stated, a = "a:"): string =>
  kids === "" ? `<${a}defRPr${attrs}/>` : `<${a}defRPr${attrs}>${kids}</${a}defRPr>`;
const says = (s: Stated): boolean => s.attrs !== "" || s.kids !== "";

/** A c:txPr in prefix `p` whose text is as `s` states, "" where that is nothing. */
export const textPrXml = (s: Stated, p = "c:", a = "a:"): string =>
  says(s)
    ? `<${p}txPr><${a}bodyPr/><${a}lstStyle/><${a}p><${a}pPr>${defRPr(s, a)}</${a}pPr><${a}endParaRPr lang="en-US"/></${a}p></${p}txPr>`
    : "";

/** Text in the body face, plain, at `sz` hundredths of a point in a 65% grey. */
export const plainText = (paint: Paint, sz: number): Stated => ({ attrs: ` sz="${sz}" b="0"`, kids: `${paint.text(65_000)}${paint.face}` });

/** A text of a new chart: as a chart the file holds states it, `look`, else plain at `sz`. */
export const textXml = (paint: Paint, sz: number, look: TextLook | null | undefined, faces: Faces = {}): string =>
  textPrXml(look == null ? plainText(paint, sz) : statedXml(look, faces));

/** The c:txPr, in prefix `p`, a look states; "" where it states nothing. */
export const lookXml = (look: TextLook, faces: Faces, p: string, a: string): string => textPrXml(statedXml(look, faces, a), p, a);

/** A title of `text`, its words as `s` states. */
function titled(text: string, s: Stated, body = "<a:bodyPr/>"): string {
  const ppr = says(s) ? `<a:pPr>${defRPr(s)}</a:pPr>` : "";
  const runs = lineRuns(text, "a:", (line) => `<a:r><a:rPr lang="en-US"${s.attrs}/><a:t>${line}</a:t></a:r>`);
  return `<c:title><c:tx><c:rich>${body}<a:lstStyle/><a:p>${ppr}${runs}</a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
}

/** A chart's title in the fill and face `kids` gives, at `sz` hundredths of a point, not bold. */
export const chartTitleXml = (text: string, kids: string, sz: number): string => titled(text, { attrs: ` sz="${sz}" b="0"`, kids });

/** The title as a chart the file holds states its own. */
export const takenTitleXml = (text: string, look: TextLook, faces: Faces): string => titled(text, statedXml(look, faces));

/** An axis's title, turned to read upward on an axis at the left; as `look` states it, else plain at `sz`. */
export function axisTitleXml(text: string, paint: Paint, sz: number, left: boolean, look: TextLook | null = null, faces: Faces = {}): string {
  const body = left ? `<a:bodyPr rot="-5400000" vert="horz"/>` : `<a:bodyPr/>`;
  return titled(text, look === null ? plainText(paint, sz) : statedXml(look, faces), body);
}
