// A picture typed into a line as Markdown writes one, ![The quay](quay.jpg). A save puts no new picture in a Word file,
// and the form read as words and a link would leave "!The quay" in the text. So it is read as an object the line holds,
// which every line, cell and note refuses where it is typed (problems.ts), and the rest of what the save writes goes on.
import type { InlineToken } from "@agentic-office/contracts";
import { tokensMatchText } from "@agentic-office/contracts/marks";

const IMAGE = String.raw`\.(?:png|jpe?g|jfif|gif|svg|webp|bmp|tiff?|emf|wmf|heic|avif)`;
const LEADS = new RegExp(`${IMAGE}(?:[?#].*)?$`, "iu");
/** One no link was read in, as its words are empty or its file's name holds a blank. */
const WHOLE = new RegExp(String.raw`!\[[^\]⟦⟧]*\]\([^()⟦⟧]*${IMAGE}(?:[?#][^()⟦⟧]*)?>?(?: +"[^"⟦⟧]*")?\)`, "giu");
const MARK = "⟦new picture ";

const tokenOf = (typed: string): InlineToken => ({ t: "atom", atom: "picture", token: `${MARK}${typed}⟧` });

/** The Markdown an object's token stands for; null for any other token. */
export const pictureTyped = (token: string): string | null =>
  token.startsWith(MARK) ? token.slice(MARK.length, -1) : null;

/** The text token's words, each picture in them as its object; `had`: the words the line had before. */
function inWords(t: Extract<InlineToken, { t: "text" }>, had: string): InlineToken[] {
  const out: InlineToken[] = [];
  let at = 0;
  for (const m of t.text.matchAll(WHOLE)) {
    if (had.includes(m[0])) continue;
    if (m.index > at) out.push({ ...t, text: t.text.slice(at, m.index) });
    out.push(tokenOf(m[0]));
    at = m.index + m[0].length;
  }
  if (at === 0) return [t];
  return at < t.text.length ? [...out, { ...t, text: t.text.slice(at) }] : out;
}

/** A line's words with each picture typed in them as an object; one that stood in `was` stays what it was. */
export function picturesRead(tokens: readonly InlineToken[], was: readonly InlineToken[]): readonly InlineToken[] {
  const had = tokensMatchText(was);
  const links = new Set(was.flatMap((t) => (t.t === "link" ? [t.target] : [])));
  const out: InlineToken[] = [];
  for (const t of tokens) {
    const before = out.at(-1);
    if (t.t === "link" && before?.t === "text" && before.text.endsWith("!") && LEADS.test(t.target) && !links.has(t.target)) {
      out.pop();
      if (before.text !== "!") out.push({ ...before, text: before.text.slice(0, -1) });
      out.push(tokenOf(`![${tokensMatchText(t.children).replace(/[⟦⟧]/gu, "")}](${t.target})`));
    } else if (t.t === "text") out.push(...inWords(t, had));
    else out.push(t);
  }
  return out;
}
