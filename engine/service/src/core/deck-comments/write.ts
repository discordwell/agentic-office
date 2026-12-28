// Comments put on a slide or a shape, answered, resolved, opened again and taken out, in the kind the slide or the deck
// has, else the one PowerPoint writes now. Each touches the parts of the comments and their authors, and the slide's own
// where its first modern comment comes or its last one goes.
import { digest } from "@agentic-office/crypto/keyless";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  CONTENT_TYPES_PART,
  mainDocumentPart,
  nextPartName,
  packagePart,
  partKey,
  registryEdits,
  RelationshipIds,
  relationshipsOf,
  relationshipsPartOf,
  replaceParts,
  withoutParts,
  XML_DECLARATION,
  type PartEdit,
} from "../opc/index.ts";
import type { DeckModel, PieceModel, SlideModel } from "../pml/index.ts";
import { A, attr, descendants, isEl, kid, kids, P14 } from "../pml/xml.ts";
import { attributesOf, childElements, elementRange, localName, prefixOf, resolvePrefix, tagName } from "../xml/access.ts";
import { escapeAttribute, escapeText } from "../xml/escape.ts";
import { lastChild, spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { A16, AC, COMMENT_REL, CREATION, P, P15, P188, PARTS, PC, R, THREADING, type CommentKind } from "./names.ts";
import { authorsOf, authorsPart, commentParts, deckThreads, tokensOf, type DeckThread } from "./read.ts";

export type DeckCommentOp =
  /** On the shape with this id on the slide, or on the slide itself. */
  | { readonly op: "comment"; readonly slide: SlideModel["key"]; readonly shape: number | null; readonly text: string }
  | { readonly op: "answer"; readonly id: string; readonly text: string }
  | { readonly op: "settle" | "reopen" | "remove"; readonly id: string };
export interface CommentBy {
  readonly author: string;
  readonly now: Date;
}
export type DeckCommentWritten =
  /** `id`: of the comment or answer it made. */
  | { readonly ok: true; readonly doc: OpenDocument; readonly id: string | null }
  | { readonly ok: false; readonly why: "unknown" | "older_kind" | "unwritten"; readonly detail: string };

const Q = (value: string): string => `"${escapeAttribute(value, '"')}"`;
const stamp = (now: Date): string => now.toISOString().replace(/Z$/u, "");
const hexOf = (seed: string): string => digest("sha256", new TextEncoder().encode(seed)).slice("sha256:".length).toUpperCase();
/** An id in braces for `seed`, that the text of a part does not hold yet. */
function guid(seed: string, text: string): string {
  for (let n = 0; ; n++) {
    const h = hexOf(`${seed} ${n}`);
    const id = `{${h.slice(0, 8)}-${h.slice(8, 12)}-4${h.slice(13, 16)}-8${h.slice(17, 20)}-${h.slice(20, 32)}}`;
    if (!text.includes(id)) return id;
  }
}

/** The declarations of the prefixes that the element at `at` does not bind so. */
const declared = (t: XmlTokens | null, at: number, names: Readonly<Record<string, string>>): string =>
  Object.entries(names)
    .filter(([pfx, uri]) => t === null || resolvePrefix(t, at, pfx) !== uri)
    .map(([pfx, uri]) => ` xmlns:${pfx}="${uri}"`)
    .join("");

/** An attribute of an element set, or taken off for null. */
function attrSplice(t: XmlTokens, el: number, name: string, value: string | null): XmlSplice[] {
  const has = attributesOf(t, el).find((a) => a.name === name);
  if (has === undefined) return value === null ? [] : [{ from: t.nameEnd[el] ?? 0, to: t.nameEnd[el] ?? 0, text: ` ${name}=${Q(value)}` }];
  if (value !== null) return [{ from: has.valueStart, to: has.valueEnd, text: escapeAttribute(value, '"') }];
  const from = t.source.lastIndexOf(name, has.valueStart);
  return [{ from: from - 1, to: has.valueEnd + 1, text: "" }];
}

const body = (text: string): string =>
  `<p188:txBody><a:bodyPr/><a:lstStyle/>${text
    .split("\n")
    .map((l) => (l === "" ? "<a:p/>" : `<a:p><a:r><a:rPr lang="en-US"/><a:t>${escapeText(l)}</a:t></a:r></a:p>`))
    .join("")}</p188:txBody>`;

const initials = (name: string): string => (name.match(/(?<![\p{L}\p{N}])[\p{L}\p{N}]/gu) ?? []).join("").toUpperCase().slice(0, 3);

/** The parts to write, new ones with what reaches them, and those to take out. */
interface Change {
  readonly edits: PartEdit[];
  readonly fresh: { source: PartName; name: PartName; rel: string; type: string; id?: string }[];
  readonly gone: PartName[];
}
const nothing = (): Change => ({ edits: [], fresh: [], gone: [] });

function made(doc: OpenDocument, c: Change, id: string | null): DeckCommentWritten {
  const reg = registryEdits(doc, c.fresh.map((f) => ({ source: f.source, fresh: [{ name: f.name, rel: f.rel, type: f.type, ...(f.id === undefined ? {} : { id: f.id }) }] })));
  const all = new Map<string, PartEdit>([...reg.edits, ...c.edits].map((e) => [e.part, e] as const));
  const next = replaceParts(doc, [...all.values()]);
  const left = next.ok && c.gone.length > 0 ? withoutParts(next.doc, c.gone) : next;
  return left.ok ? { ok: true, doc: left.doc, id } : { ok: false, why: "unwritten", detail: left.refusal.detail };
}

/** The author's id among those of a kind, who is put there where nobody of the name is; `last`: the number of their last older comment. */
function authorIn(doc: OpenDocument, threads: readonly DeckThread[], c: Change, kind: CommentKind, { author }: CommentBy): { readonly id: string; readonly last: number } {
  const all = authorsOf(doc, kind);
  const part = authorsPart(doc, kind);
  const t = part === null ? null : tokensOf(doc, part);
  const known = [...all].find(([, a]) => a.name === author);
  if (known !== undefined && t !== null && part !== null) {
    const [id, { el }] = known;
    // A program may leave out how far it has counted, or count too low.
    const used = threads.flatMap((x) => [x, ...x.answers].flatMap((r) => (r.id.startsWith(`${id}.`) ? [Number(r.id.slice(id.length + 1)) || 0] : [])));
    const last = kind === "modern" ? 0 : Math.max(Number(attr(t, el, "lastIdx") ?? 0) || 0, ...used) + 1;
    if (kind === "legacy") c.edits.push({ part, text: spliceXml(t.source, attrSplice(t, el, "lastIdx", String(last))) });
    return { id, last };
  }
  const id = kind === "modern" ? guid(`author ${author}`, t?.source ?? "") : String(Math.max(-1, ...[...all.keys()].map(Number).filter(Number.isInteger)) + 1);
  const child =
    kind === "modern"
      ? (at: string): string => `<p188:author${at} id="${id}" name=${Q(author)} initials=${Q(initials(author))} userId=${Q(author)} providerId="None"/>`
      : (at: string): string => `<p:cmAuthor${at} id="${id}" name=${Q(author)} initials=${Q(initials(author))} lastIdx="1" clrIdx="${all.size % 10}"/>`;
  const own = kind === "modern" ? { p188: P188 } : { p: P };
  if (t !== null && part !== null) c.edits.push({ part, text: spliceXml(t.source, [lastChild(t, t.root, child(declared(t, t.root, own)))]) });
  else {
    const name = PARTS[kind].authorsPart as PartName;
    const root = kind === "modern" ? "p188:authorLst" : "p:cmAuthorLst";
    c.edits.push({ part: name, text: `${XML_DECLARATION}<${root} xmlns:a="${A}" xmlns:r="${R}"${declared(null, 0, own)}>${child("")}</${root}>` });
    c.fresh.push({ source: mainDocumentPart(doc), name, rel: PARTS[kind].authors, type: PARTS[kind].authorsType });
  }
  return { id, last: 1 };
}

/** A shape's moniker, by what it is and its creation id where it has one. */
function moniker(t: XmlTokens, p: PieceModel): string {
  const el = p.src.token;
  const kinds: Readonly<Record<string, string>> = { sp: "spMk", pic: "picMk", graphicFrame: "graphicFrameMk", cxnSp: "cxnSpMk", grpSp: "grpSpMk" };
  const nv = childElements(t, el)[0];
  const own = nv === undefined ? undefined : descendants(t, nv, "creationId", A16)[0];
  const id = own === undefined ? "{00000000-0000-0000-0000-000000000000}" : (attr(t, own, "id") ?? "");
  return `<ac:${kinds[localName(tagName(t, el))] ?? "spMk"} id="${p.fileId}" creationId="${id}"/>`;
}

/** The shape with this id behind the groups that hold it; none where the slide has none of it. */
function withShape(pieces: readonly PieceModel[], id: number): PieceModel[] {
  for (const p of pieces) {
    if (p.fileId === id) return [p];
    const inner = withShape(p.children, id);
    if (inner.length > 0) return [p, ...inner];
  }
  return [];
}

/** Puts `xml` in the extension list of the element at `el`, which gets one where it has none. */
function extended(t: XmlTokens, el: number, uri: string, xml: string): XmlSplice {
  const pfx = prefixOf(tagName(t, t.root));
  const q = pfx === "" ? "" : `${pfx}:`;
  const list = kid(t, el, "extLst", P);
  const ext = `<${q}ext uri="${uri}">${xml}</${q}ext>`;
  return list === undefined ? lastChild(t, el, `<${q}extLst>${ext}</${q}extLst>`) : lastChild(t, list, ext);
}

function modernComment(doc: OpenDocument, threads: readonly DeckThread[], slide: SlideModel, on: readonly PieceModel[], text: string, by: CommentBy): DeckCommentWritten {
  const st = tokensOf(doc, slide.part);
  if (st === null) return { ok: false, why: "unwritten", detail: "the slide does not read" };
  const c = nothing();
  const { id: author } = authorIn(doc, threads, c, "modern", by);
  const had = descendants(st, st.root, "creationId", P14)[0];
  const cId = had === undefined ? Number.parseInt(hexOf(`${slide.key} ${st.source.length}`).slice(0, 8), 16) : Number(attr(st, had, "val") ?? 0);
  const splices: XmlSplice[] = [];
  const cSld = kid(st, st.root, "cSld", P);
  if (had === undefined && cSld !== undefined) splices.push(extended(st, cSld, CREATION, `<p14:creationId xmlns:p14="${P14}" val="${cId}"/>`));
  const names = `<pc:docMk/><pc:sldMk cId="${cId}" sldId="${slide.key}"/>`;
  const anchor =
    on.length === 0
      ? `<pc:sldMkLst xmlns:pc="${PC}">${names}</pc:sldMkLst>`
      : `<ac:deMkLst xmlns:ac="${AC}" xmlns:pc="${PC}">${names}${on.map((p) => moniker(st, p)).join("")}</ac:deMkLst>`;
  const part = commentParts(doc, slide.part, "modern")[0];
  const t = part === undefined ? null : tokensOf(doc, part);
  const id = guid(`comment ${slide.key} ${on.at(-1)?.fileId ?? ""} ${by.author} ${stamp(by.now)} ${text}`, t?.source ?? "");
  const cm = (at: string): string => `<p188:cm${at} id="${id}" authorId="${author}" created="${stamp(by.now)}">${anchor}${body(text)}</p188:cm>`;
  if (part !== undefined && t !== null) c.edits.push({ part, text: spliceXml(t.source, [lastChild(t, t.root, cm(declared(t, t.root, { p188: P188, a: A })))]) });
  else {
    const hex = (n: number): string => n.toString(16).toUpperCase();
    const first = `/ppt/comments/modernComment_${hex(Number(slide.key))}_${hex(cId)}`;
    let name = `${first}.xml` as PartName;
    for (let n = 1; packagePart(doc, name) !== undefined; n++) name = `${first}_${n}.xml` as PartName;
    const rel = new RelationshipIds(doc).next(slide.part);
    c.edits.push({ part: name, text: `${XML_DECLARATION}<p188:cmLst xmlns:a="${A}" xmlns:r="${R}" xmlns:p188="${P188}">${cm("")}</p188:cmLst>` });
    c.fresh.push({ source: slide.part, name, rel: PARTS.modern.comments, type: PARTS.modern.commentsType, id: rel });
    splices.push(extended(st, st.root, COMMENT_REL, `<p188:commentRel xmlns:p188="${P188}" xmlns:r="${R}" r:id="${rel}"/>`));
  }
  if (splices.length > 0) c.edits.push({ part: slide.part, text: spliceXml(st.source, splices) });
  return made(doc, c, id);
}

/** The points of an older comment's place: 576 to an inch. */
const EMU_IN_PLACE = 914_400 / 576;

function legacyComment(doc: OpenDocument, threads: readonly DeckThread[], slide: SlideModel, at: { readonly x: number; readonly y: number }, text: string, by: CommentBy, to: DeckThread | null): DeckCommentWritten {
  const c = nothing();
  const { id: author, last } = authorIn(doc, threads, c, "legacy", by);
  const part = commentParts(doc, slide.part, "legacy")[0];
  const t = part === undefined ? null : tokensOf(doc, part);
  const [who = "", idx = ""] = to?.id.split(".") ?? [];
  const parent = to === null ? "/>" : `><p15:parentCm authorId="${who}" idx="${idx}"/></p15:threadingInfo>`;
  const pos = to === null || t === null ? undefined : kid(t, to.el, "pos", P);
  const [x, y] = pos === undefined || t === null ? [Math.round(at.x / EMU_IN_PLACE), Math.round(at.y / EMU_IN_PLACE)] : [attr(t, pos, "x") ?? "0", attr(t, pos, "y") ?? "0"];
  const cm = (decl: string): string =>
    `<p:cm${decl} authorId="${author}" dt="${stamp(by.now)}" idx="${last}"><p:pos x="${x}" y="${y}"/><p:text>${escapeText(text)}</p:text>` +
    `<p:extLst><p:ext uri="${THREADING}"><p15:threadingInfo xmlns:p15="${P15}" timeZoneBias="0"${parent}</p:ext></p:extLst></p:cm>`;
  if (part !== undefined && t !== null) c.edits.push({ part, text: spliceXml(t.source, [lastChild(t, t.root, cm(declared(t, t.root, { p: P })))]) });
  else {
    const name = nextPartName(doc, "/ppt/comments/", "comment", "xml");
    c.edits.push({ part: name, text: `${XML_DECLARATION}<p:cmLst xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}">${cm("")}</p:cmLst>` });
    c.fresh.push({ source: slide.part, name, rel: PARTS.legacy.comments, type: PARTS.legacy.commentsType });
  }
  return made(doc, c, `${author}.${last}`);
}

function answered(doc: OpenDocument, threads: readonly DeckThread[], slide: SlideModel, to: DeckThread, text: string, by: CommentBy): DeckCommentWritten {
  if (to.kind === "legacy") return legacyComment(doc, threads, slide, { x: 0, y: 0 }, text, by, to);
  const t = tokensOf(doc, to.part);
  if (t === null) return { ok: false, why: "unwritten", detail: "the comments do not read" };
  const c = nothing();
  const { id: author } = authorIn(doc, threads, c, "modern", by);
  const id = guid(`answer ${to.id} ${by.author} ${stamp(by.now)} ${text}`, t.source);
  const decl = declared(t, to.el, { p188: P188, a: A });
  const reply = (at: string): string => `<p188:reply${at} id="${id}" authorId="${author}" created="${stamp(by.now)}">${body(text)}</p188:reply>`;
  const list = kid(t, to.el, "replyLst", P188);
  const words = kid(t, to.el, "txBody", P188);
  const at = words === undefined ? undefined : t.start[words];
  const splice = list !== undefined ? lastChild(t, list, reply(decl)) : at === undefined ? lastChild(t, to.el, `<p188:replyLst${decl}>${reply("")}</p188:replyLst>`) : { from: at, to: at, text: `<p188:replyLst${decl}>${reply("")}</p188:replyLst>` };
  c.edits.push({ part: to.part, text: spliceXml(t.source, [splice]) });
  return made(doc, c, id);
}

/** Takes a comment out with its answers, or an answer alone, and the part of a slide's last one with what names it. */
function removed(doc: OpenDocument, slides: readonly SlideModel[], thread: DeckThread, id: string): DeckCommentWritten {
  const t = tokensOf(doc, thread.part);
  if (t === null) return { ok: false, why: "unwritten", detail: "the comments do not read" };
  const c = nothing();
  const isWhole = thread.id === id;
  const els = isWhole ? [thread.el, ...(thread.kind === "legacy" ? thread.answers.map((a) => a.el) : [])] : thread.answers.filter((a) => a.id === id).map((a) => a.el);
  const left = childElements(t, t.root).filter((el) => localName(tagName(t, el)) === "cm" && !els.includes(el));
  if (left.length > 0 || !isWhole) {
    const list = !isWhole && thread.kind === "modern" && thread.answers.length === 1 ? kid(t, thread.el, "replyLst", P188) : undefined;
    c.edits.push({ part: thread.part, text: spliceXml(t.source, (list === undefined ? els : [list]).map((el) => ({ ...elementRange(t, el), text: "" }))) });
    return made(doc, c, null);
  }
  const without = (part: PartName, names: (x: XmlTokens, el: number) => boolean): void => {
    const x = tokensOf(doc, part);
    const el = x === null ? undefined : childElements(x, x.root).find((k) => names(x, k));
    if (x !== null && el !== undefined) c.edits.push({ part, text: spliceXml(x.source, [{ ...elementRange(x, el), text: "" }]) });
  };
  // Every slide that names the part, as a copy made by another program may, lets go of it.
  for (const slide of slides) {
    const rel = relationshipsOf(doc, slide.part).find((r) => r.part !== null && partKey(r.part) === partKey(thread.part))?.id;
    if (rel === undefined) continue;
    without(relationshipsPartOf(slide.part), (x, el) => attr(x, el, "Id") === rel);
    const st = tokensOf(doc, slide.part);
    const named = st === null ? undefined : descendants(st, st.root, "commentRel", P188)[0];
    if (st === null || named === undefined) continue;
    const ext = st.parent[named] ?? named;
    const list = st.parent[ext] ?? ext;
    const isOnly = isEl(st, list, "extLst", P) && kids(st, list, "ext", P).length === 1;
    c.edits.push({ part: slide.part, text: spliceXml(st.source, [{ ...elementRange(st, isOnly ? list : ext), text: "" }]) });
  }
  without(CONTENT_TYPES_PART, (x, el) => attr(x, el, "PartName")?.toLowerCase() === thread.part.toLowerCase());
  c.gone.push(thread.part);
  return made(doc, c, null);
}

export function writeDeckComment(doc: OpenDocument, deck: Pick<DeckModel, "slides">, op: DeckCommentOp, by: CommentBy): DeckCommentWritten {
  const threads = deckThreads(doc, deck);
  const slideOf = (key: SlideModel["key"]): SlideModel | undefined => deck.slides.find((s) => s.key === key);
  if (op.op === "comment") {
    const slide = slideOf(op.slide);
    if (slide === undefined) return { ok: false, why: "unknown", detail: `slide ${op.slide}` };
    const kind = threads.find((x) => x.slide === op.slide)?.kind ?? threads[0]?.kind ?? "modern";
    const on = op.shape === null ? [] : withShape(slide.pieces, op.shape);
    return kind === "modern" ? modernComment(doc, threads, slide, on, op.text, by) : legacyComment(doc, threads, slide, on.at(-1)?.box ?? { x: 0, y: 0 }, op.text, by, null);
  }
  const thread = threads.find((x) => x.id === op.id || x.answers.some((a) => a.id === op.id));
  const slide = thread === undefined ? undefined : slideOf(thread.slide);
  if (thread === undefined || slide === undefined) return { ok: false, why: "unknown", detail: `comment ${op.id}` };
  if (op.op === "answer") return answered(doc, threads, slide, thread, op.text, by);
  if (op.op === "remove") return removed(doc, deck.slides, thread, op.id);
  if (thread.kind === "legacy") return { ok: false, why: "older_kind", detail: thread.id };
  const t = tokensOf(doc, thread.part);
  if (t === null) return { ok: false, why: "unwritten", detail: "the comments do not read" };
  const text = spliceXml(t.source, attrSplice(t, thread.el, "status", op.op === "settle" ? "resolved" : null));
  return made(doc, { ...nothing(), edits: [{ part: thread.part, text }] }, null);
}
