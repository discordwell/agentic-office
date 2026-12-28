// A NotePlan written: the reference run right after the words, and the note last in its part, with an id above every
// note id there, which the batch then puts in reference order (ops/apply.ts). A package without the part gains one
// with Word's separators, its relationship and content type, and the settings' note properties that name them.
// In tracked mode the reference, the note's runs and its paragraph marks but the last are the turn's insertion:
// Word cannot reject an inserted mark that ends a story (revisions/write/blocks.ts), and rejecting the reference
// removes the note (revisions/write/notes.ts). A link in a note is related from the note part.
import { ownStamp } from "@agentic-office/types";
import { mintForOp } from "../anchors/mint.ts";
import {
  appendToRoot,
  freeName,
  mainDocumentPart,
  relationshipsOf,
  XML_DECLARATION,
} from "../opc/index.ts";
import { closeRevision, markRevision, openRevision, runContent } from "../revisions/write/xml.ts";
import {
  attr,
  namedPart,
  NOTE_PARTS,
  noteIdsIn,
  related,
  settingsWithNotes,
  type NotePartKind,
} from "../wml/index.ts";
import { escapeAttribute } from "../xml/index.ts";
import type { ConstructState, NotesWork } from "./host.ts";
import { lookOfNotes } from "./note-look.ts";
import type { NotePlan } from "./note.ts";
import { linkedRuns } from "./write-runs.ts";
import { markupAt, REL_NS, styledProps, W_NS, type Markup } from "./xml.ts";

/** Ranks a note reference after every wrapper's end at the same place. */
export const REFERENCE_RANK = 1_000_000;

function notesWork(s: ConstructState, kind: "fn" | "en"): NotesWork {
  const had = s.notes.get(kind);
  if (had !== undefined) return had;
  const k = NOTE_PARTS[kind];
  const main = mainDocumentPart(s.host.state.doc);
  const existing = related(relationshipsOf(s.host.state.doc, main), k.rel);
  const story =
    existing === null ? undefined : s.host.wdoc.stories.find((x) => x.part === existing);
  const ids = story === undefined ? [] : noteIdsIn(story.named, k);
  const dir = main.slice(0, main.lastIndexOf("/") + 1);
  const part =
    story !== undefined && existing !== null
      ? existing
      : freeName(s.host.state.doc, dir, k.file, false, s.made);
  s.made.add(part.toLowerCase());
  const work: NotesWork = {
    kind: k,
    part,
    exists: story !== undefined,
    next: Math.max(0, ...ids) + 1,
    like: story === undefined ? null : lookOfNotes(story.named, k),
    xml: [],
  };
  s.notes.set(kind, work);
  return work;
}

function noteXml(
  s: ConstructState,
  plan: NotePlan,
  work: NotesWork,
  id: number,
  m: Markup,
): string {
  const { ids, ctx } = s.host;
  const el = (local: string): string => m.w.el(local);
  const styles = plan.look;
  const linkPr = styledProps(m, styles.link, null);
  const { like } = work;
  const paras = plan.blocks.map((b, k) => {
    const last = k === plan.blocks.length - 1;
    const style = like?.paragraph ?? (styles.text === null ? "" : m.tag("pStyle", [["w:val", styles.text]], true));
    const mark = last
      ? ""
      : `<${el("rPr")}>${markRevision(m.w, "ins", ids, ctx.stamp)}</${el("rPr")}>`;
    const pPr = style === "" && mark === "" ? "" : `<${el("pPr")}>${style}${mark}</${el("pPr")}>`;
    const between = like?.gap ?? " ";
    const gap = between === "" ? "" : `<${el("r")}>${like?.words ?? ""}${runContent(m.w, between)}</${el("r")}>`;
    const own =
      k === 0
        ? `${openRevision(m.w, "ins", ids, ctx.stamp)}<${el("r")}>${like?.mark ?? styledProps(m, styles.reference, "superscript")}<${el(work.kind.mark)}/></${el("r")}>${gap}${closeRevision(m.w, "ins")}`
        : "";
    const runs = linkedRuns(s, m, work.part, like?.words ?? "", linkPr, b.text, plan.links[k] ?? []);
    return `<${el("p")}>${pPr}${own}${runs}</${el("p")}>`;
  });
  return `${m.tag(work.kind.note, [["w:id", String(id)]])}${paras.join("")}</${el(work.kind.note)}>`;
}

/** The markup a new notes part starts with: its root and Word's two separators. */
function freshNotesXml(k: NotePartKind, notes: string): string {
  const sep = (type: string, id: number, child: string): string =>
    `<w:${k.note} w:type="${type}" w:id="${id}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:${child}/></w:r></w:p></w:${k.note}>`;
  return `${XML_DECLARATION}<w:${k.root} xmlns:w="${W_NS}" xmlns:r="${REL_NS}">${sep("separator", -1, "separator")}${sep("continuationSeparator", 0, "continuationSeparator")}${notes}</w:${k.root}>`;
}

export function writeNote(s: ConstructState, plan: NotePlan): void {
  const w = plan.words;
  const body = w.target.story.story.part;
  const { ids, ctx } = s.host;
  const work = notesWork(s, plan.kind);
  const id = work.next++;
  s.laidOut(body, w.layout);
  const m = markupAt(w.n, w.para.at);
  const run = `<${m.w.el("r")}>${styledProps(m, plan.look.reference, "superscript")}${m.tag(work.kind.reference, [["w:id", String(id)]], true)}</${m.w.el("r")}>`;
  const parent = plan.at.parent;
  const within = w.n.name[parent] === "w:ins" ? { author: attr(w.n, parent, "w", "author") ?? "", date: attr(w.n, parent, "w", "date") ?? "" } : null;
  const own = `${openRevision(m.w, "ins", ids, ctx.stamp)}${run}${closeRevision(m.w, "ins")}`;
  // In what somebody else has pending the mark is no words of theirs: their insertion ends before it and goes on after it.
  const ref =
    within === null
      ? own
      : ownStamp(ctx.stamp, within.author, within.date)
        ? run
        : `${closeRevision(m.w, "ins")}${own}<${m.w.el("ins")}${m.w.revision(ids.unrecorded(), within)}>`;
  s.place(body, plan.at, ref, REFERENCE_RANK + plan.index);
  const notesN = work.exists ? s.host.part(work.part).n : null;
  const nm = notesN === null ? freshMarkup() : markupAt(notesN, notesN.t.root);
  work.xml.push(noteXml(s, plan, work, id, nm));
  const blocks = plan.blocks.map((b, k) => {
    const anchor = mintForOp(ctx.proposal, plan.op, k, s.host.issued);
    s.host.issued.add(anchor);
    return { anchor, text: b.text };
  });
  // The token names the note as the guard keys it (anchors/note-names.ts): its id moves when the ids go in order.
  const token = `⟦${plan.kind} @${blocks[0]?.anchor ?? id}⟧`;
  s.region(w.target.anchor, plan.op, w.layout.text, {
    from: w.span.to,
    to: w.span.to,
    text: token,
  });
  blocks.forEach((b, k) => {
    const text = k === 0 ? `${token}${work.like?.gap ?? " "}${b.text}` : b.text;
    s.host.effect.inserted.push({
      op: plan.op,
      anchor: b.anchor,
      afterAnchor: null,
      text,
      into: plan.kind,
    });
  });
  s.declare({
    op: plan.op,
    kind: "note",
    on: w.target.anchor,
    key: plan.kind,
    before: null,
    after: String(id),
  });
}

const q = (v: string): string => `"${escapeAttribute(v, '"')}"`;

/** Markup for a new notes part, which binds w and r on its root. */
function freshMarkup(): Markup {
  const el = (local: string): string => `w:${local}`;
  const attrs = (values: Readonly<Record<string, string>>): string =>
    Object.entries(values)
      .map(([k, v]) => ` w:${k}=${q(v)}`)
      .join("");
  return {
    w: {
      el,
      attrs,
      revision: (id, stamp) => attrs({ id: `${id}`, author: stamp.author, date: stamp.date }),
    },
    tag: (local, attrs, empty = false) =>
      `<w:${local}${attrs.map(([name, value]) => ` ${name}=${q(value)}`).join("")}${empty ? "/>" : ">"}`,
  };
}

/**
 * The notes parts' edits: appended to a part the package has, or a new part with its relationship, and the settings'
 * note properties naming its separators, as Word writes them.
 */
export function finishNotes(s: ConstructState): void {
  const doc = s.host.state.doc;
  const main = mainDocumentPart(doc);
  const made: NotePartKind[] = [];
  for (const work of s.notes.values()) {
    const notes = work.xml.join("");
    if (work.exists) {
      s.host.part(work.part).splices.push(appendToRoot(s.host.part(work.part).n.t, notes));
      continue;
    }
    made.push(work.kind);
    s.fresh.push({ part: work.part, text: freshNotesXml(work.kind, notes) });
    s.registry.push({
      source: main,
      fresh: [{ name: work.part, rel: work.kind.relType, type: work.kind.contentType }],
    });
  }
  const settings = related(relationshipsOf(doc, main), "settings");
  const n = made.length === 0 ? null : namedPart(doc, settings);
  const text = n === null ? null : settingsWithNotes(n, made);
  if (settings !== null && text !== null) s.fresh.push({ part: settings, text });
}
