// A PDF's turn for its folder: the PDF session of the typed tools (typed.ts) over the file's door and side store,
// reached by its doors and not by the tools' texts. One command is one turn: the folder reads the projection whole,
// and a save sends the fills and notes the typed tools take, then closes the turn, which writes.
import type { PdfProjection, PdfReadInput } from "@agentic-office/contracts";
import { personOf } from "@agentic-office/service/core/comments";
import type { Ports } from "../ports.ts";
import { aoHost } from "@agentic-office/host/host";
import { AO_AUTHOR } from "@agentic-office/host/session";
import type { HostRecord, Paths } from "@agentic-office/host/state";
import { openTypedTurn, typedTools, type TypedTurn } from "../typed.ts";

export type PdfSession = ReturnType<ReturnType<typeof typedTools>["pdfSession"]>;
export type PdfTurn = TypedTurn<PdfSession>;

/**
 * The name a PDF's new notes carry: the person the host's actor names (on disk, the one `--author` named), else none.
 * The agent's own word ("Agent") on a note is one a person must take off before sending the file.
 */
export function noteAuthor(host: HostRecord): string {
  const author = aoHost().actor(host.author).author;
  return author === AO_AUTHOR ? "" : personOf(author).trim();
}

/** Reads past this many windows mean the projection does not end. */
const WINDOWS = 400;

export const openPdfTurn = (p: Paths, host: HostRecord, ports: Ports): PdfTurn =>
  openTypedTurn(p, host, ports, "pdf", (tools, session, turn, actor) =>
    tools.pdfSession(session, turn, { ...actor, author: noteAuthor(host) }),
  );

/** A file the PDF session refuses to read, with the refusal's reason. */
export class PdfUnreadable extends Error {}

async function window(t: PdfTurn, input: PdfReadInput): Promise<PdfProjection> {
  const out = await t.s.read(input, t.call(), t.render);
  if ("outcome" in out) throw new PdfUnreadable(JSON.stringify(out.reason));
  return out.projection;
}

/** The projection whole: every window of the read, from its start through each window's next. */
export async function wholeProjection(t: PdfTurn): Promise<PdfProjection> {
  const first = await window(t, {});
  const rest: PdfProjection[] = [];
  let next = first.footer.next;
  while (next !== null && rest.length < WINDOWS) {
    const w = await window(t, next);
    rest.push(w);
    next = w.footer.next;
  }
  if (next !== null) throw new Error(`the read of ${first.facts.doc} does not end`);
  return rest.reduce(joined, first);
}

type Section = NonNullable<PdfProjection["form"]>["sections"][number];

/** A window's form, pages and notes after those read before: a section, a page or a unit read twice is kept once. */
function joined(a: PdfProjection, b: PdfProjection): PdfProjection {
  const seen = new Set((a.form?.sections ?? []).flatMap((s) => s.fields.map((f) => f.anchor)));
  const sections: Section[] = [...(a.form?.sections ?? [])];
  for (const s of b.form?.sections ?? []) {
    const fields = s.fields.filter((f) => !seen.has(f.anchor));
    const last = sections.at(-1);
    if (last !== undefined && last.page === s.page && last.title === s.title)
      sections[sections.length - 1] = { ...last, fields: [...last.fields, ...fields] };
    else if (fields.length > 0) sections.push({ ...s, fields });
  }
  const pages = [...a.pages];
  for (const page of b.pages) {
    const k = pages.findIndex((x) => x.page === page.page);
    const had = pages[k];
    if (had === undefined) pages.push(page);
    else {
      const blocks = new Set(had.blocks.map((x) => x.anchor));
      pages[k] = {
        ...had,
        blocks: [...had.blocks, ...page.blocks.filter((x) => !blocks.has(x.anchor))],
      };
    }
  }
  const notes = new Set(a.notes.map((n) => n.anchor));
  const form = a.form ?? b.form;
  return {
    ...a,
    form: form === null ? null : { sections, complete: b.form?.complete ?? form.complete },
    pages: pages.sort((x, y) => x.page - y.page),
    notes: [...a.notes, ...b.notes.filter((n) => !notes.has(n.anchor))],
    footer: b.footer,
  };
}
