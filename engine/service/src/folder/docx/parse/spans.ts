// A look span opened on one line and closed on a later one, as "[First of it." then "Second of it.]{colour 808080}":
// the words between its brackets are several paragraphs, so each of their lines is read as holding a span of its own.
// A cell's paragraphs need none of this, being read as one text (line.ts cellOf).
import { atomEnd, ESCAPABLE, readFace } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { blockLead, lineForm, readContent } from "./line.ts";

/** Brackets of a line that none of its own answers: the last [ left open, and the first ] with a look after it. */
interface Loose {
  readonly open: number | null;
  readonly look: string | null;
}

/** The look in the { } at `from`, its braces too, or null where no braces of face words stand there. */
function lookAt(text: string, from: number): string | null {
  const m = /^\{([^{}]*)\}/u.exec(text.slice(from));
  return m === null || readFace(m[1] ?? "") === null ? null : m[0];
}

function looseIn(text: string): Loose {
  const opened: number[] = [];
  let look: string | null = null;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === "\\" && ESCAPABLE.has(text[i + 1] ?? "")) i++;
    else if (ch === "⟦") i = Math.max(i, atomEnd(text, i) - 1);
    else if (ch === "[") opened.push(i);
    else if (ch === "]" && opened.pop() === undefined) look ??= lookAt(text, i + 1);
  }
  return { open: opened.at(-1) ?? null, look };
}

/** Where a line's words start in it: null for a row's, a table's or a break's, "skip" for one that holds no words. */
function wordsFrom(raw: string, issued: ReadonlySet<AnchorId>): number | "skip" | null {
  const { form } = lineForm(raw, issued);
  if (form?.k === "blank" || form?.k === "attach") return "skip";
  if (form?.k === "more") return raw.length - form.rest.length;
  if (form?.k !== "line" || readContent(form.content, form.anchor !== "new").content?.k !== "block")
    return null;
  return raw.length - blockLead(form.content).rest.length;
}

/** A line whose span opens at `open`, closed at its end; a marker typed after the [ goes before it, as in "[- One". */
function opening(raw: string, open: number, words: number): string {
  const inside = raw.slice(open + 1).trimEnd();
  const lead = open === words ? inside.length - blockLead(inside).rest.length : 0;
  return `${raw.slice(0, open)}${inside.slice(0, lead)}[${inside.slice(lead)}]`;
}

/** The lines above line `k` that hold the start of the span it closes, each written with its own; null where none opens. */
function above(
  lines: readonly string[],
  k: number,
  issued: ReadonlySet<AnchorId>,
): ReadonlyMap<number, string> | null {
  const out = new Map<number, string>();
  for (let i = k - 1; i >= 0; i--) {
    const raw = lines[i] ?? "";
    const from = wordsFrom(raw, issued);
    if (from === "skip") continue;
    const { open, look } = looseIn(raw);
    if (from === null || (open === null && look !== null)) return null;
    if (open !== null) return out.set(i, opening(raw, open, from));
    out.set(i, `${raw.slice(0, from)}[${raw.slice(from).trimEnd()}]`);
  }
  return null;
}

/** The text with each span that runs over several lines written as one on each of them; its lines stay in number. */
export function spansJoined(text: string, issued: ReadonlySet<AnchorId>): string {
  const lines = text.split("\n");
  lines.forEach((last, k) => {
    const look = last.includes("]{") ? looseIn(last).look : null;
    const from = look === null ? null : wordsFrom(last, issued);
    const spans = from === null || from === "skip" ? null : above(lines, k, issued);
    if (look === null || typeof from !== "number" || spans === null) return;
    for (const [i, line] of spans) lines[i] = `${line}${look}`;
    lines[k] = `${last.slice(0, from)}[${last.slice(from)}`;
  });
  return lines.join("\n");
}
