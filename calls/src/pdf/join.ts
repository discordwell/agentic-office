// join, of three states of a PDF: what somebody did to it put onto another state, field by field, mark by mark, line by
// line and page by page, as edits of the file it goes onto. Where both changed one thing, each its own way, one stands.
import { hundredfold, marksOf, printedDigits } from "@agentic-office/service/core/pdf/fill";
import { blackAreas, lookSays, Telling, userBox, wordsUnder } from "@agentic-office/service/core/pdf/black";
import { pageTree } from "@agentic-office/service/core/pdf/read";
import { joinedWords } from "@agentic-office/service/core/pdf/words";
import { unknownIds } from "../change-id.ts";
import type { JoinOptions, Note, Refusal, Refused, Versions } from "../types.ts";
import { between, comparePdf, isAnother, statesOf, type State } from "./between.ts";
import { changePdf } from "./change.ts";
import { markName } from "./lines.ts";
import type { Pair } from "./compare.ts";
import { wordsLost } from "./counted.ts";
import { refuse } from "./said.ts";
import type { PagesPaired } from "./same-pages.ts";
import type { PageAsked, PdfChange, PdfClash, PdfEdit, PdfField, PdfJoined, PdfLine, PdfMark, PdfPage, PdfRunning, PdfWords } from "./types.ts";

type Side = "now" | "theirs";
interface Did {
  readonly change: PdfChange;
  readonly was: PdfLine | null;
  readonly is: PdfLine | null;
}
/** An edit, with what `theirs` did that it does here. */
interface Doing {
  readonly edit: PdfEdit;
  /** Another way to do it, where the file does not take that one. */
  readonly else?: PdfEdit;
  readonly did: PdfChange;
}
type Clashed = Omit<PdfClash, "line" | "page" | "field"> & { readonly at: PdfLine | null };

const refused = (code: string, said: string): Refused => ({ ok: false, refused: [refuse(null, code, said)] });

export async function joinPdf(files: Versions, options: JoinOptions): Promise<PdfJoined | Refused> {
  const { author, prefer = "now", only, date = new Date(), never } = (options ?? {}) as JoinOptions;
  if (typeof author !== "string") return refused("author_missing", "`author` is the name that new marks carry, or \"\" for none");
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return refused("date_unread", "`date` is a Date");
  if (only !== undefined && !(Array.isArray(only) && only.every((id) => typeof id === "string"))) return refused("only_unread", "`only` is a list of the ids of changes");
  const banned: unknown = never?.words ?? [];
  if (!(Array.isArray(banned) && banned.every((w) => typeof w === "string"))) return refused("never_unread", "`never.words` is a list of words");
  const r = await statesOf([files.base, files.theirs, files.now]);
  if (!r.ok) return { ok: false, refused: r.refused.map((x): Refusal => ({ ...x, said: `\`${["base", "theirs", "now"][r.file] ?? ""}\`: ${x.said}` })) };
  const [base, theirs, now] = r.states as [State, State, State];
  const [did, mine] = [between(base, theirs), between(base, now)];
  const unknown = (only ?? []).filter((id) => !did.found.some((f) => f.change.id === id));
  const chosen = did.found.filter((f) => only?.includes(f.change.id) ?? true).map(({ change, pair: [was, is] }): Did => ({ change, was, is }));
  const onto = new Onto({ theirs, now }, files.theirs, did.pages, mine.pages, mine.pairs, prefer);
  const other = isAnother(base, theirs, did.pages) ? "theirs" : isAnother(base, now, mine.pages) ? "now" : null;
  const barred = new Telling([...banned, ...(other === null ? await blackedOutOf({ base, theirs, now }, did.pages, mine.pages) : [])]);
  const kept: Did[] = [];
  if (other !== null) {
    // What somebody wrote on the paper is told; that another paper has other words is told once.
    if (other === "now") onto.left.push(...chosen.map((d) => ({ did: d.change, said: "`now` is another paper than `base`" })));
  } else {
    const says = await sayer(theirs, chosen, barred);
    onto.put(chosen.filter((d) => !says(d)));
    kept.push(...chosen.filter(says));
  }
  const make = (edits: readonly PdfEdit[]): ReturnType<typeof changePdf> => changePdf(files.now, edits, { author, now: date, allOrNothing: false });
  const first = await make(onto.doing.map((d) => d.edit));
  if (!first.ok) return first;
  const unmade = new Set(first.refused.map((x) => x.edit));
  const again = onto.doing.some((d, k) => unmade.has(k) && d.else !== undefined);
  const made = again ? await make(onto.doing.map((d, k) => (unmade.has(k) ? (d.else ?? d.edit) : d.edit))) : first;
  if (!made.ok) return made;
  const differs = await comparePdf(files.theirs, made.file);
  if (!differs.ok) return differs;
  const not = [...made.refused.map((x) => ({ did: onto.doing[x.edit ?? -1]?.did ?? null, said: x.said })), ...onto.left];
  const told = [...onto.clashes.map((c) => c.theirs), ...not.map((n) => n.did?.now ?? null), ...kept.map((d) => d.change.now)];
  const lost = other !== null ? [] : wordsLost(chosen.map((d) => d.change).filter((c) => !onto.follow.has(c)), mine.found.map((f) => f.change), made.changes, told);
  if (lost.length > 0) return refused("words_lost", `The file made would not have ${lost.slice(0, 5).map((w) => `"${w}"`).join(", ")}, which \`theirs\` wrote, and nothing would say so: a fault of ao and not of the files`);
  // Whoever reads the answer is often the one who is not to see the words that were kept out: no text of it has them.
  const bare = (text: string | null): string | null => (text === null ? null : barred.without(text));
  const quiet = (c: PdfChange): PdfChange => ({ ...c, was: bare(c.was), now: bare(c.now), field: c.now === null ? bare(c.field) : c.field });
  return {
    ok: true,
    format: "pdf",
    file: made.file,
    changes: made.changes.map(({ edit: _, followed: __, ...c }) => quiet(c)),
    clashes: onto.clashes.map(({ at, ...c }) => ({ ...c, base: bare(c.base), theirs: bare(c.theirs), now: bare(c.now), line: at?.line ?? null, page: at?.page ?? null, field: at?.field ?? null })),
    differs: differs.changes.map(quiet),
    notes: [
      ...(other === null ? [] : [{ code: "another_paper", line: null, said: `\`${other}\` is another paper than \`base\`, so that nothing of \`theirs\` came over.` }]),
      ...unknownIds(unknown),
      ...kept.map(({ change }): Note => ({ code: "kept_out", line: null, said: `${change.part === "pages" ? `Page ${change.page}` : `${KEPT[change.part]} on page ${change.page}`} of \`theirs\` did not come over: it says words that \`never\` names or that are blacked out in \`now\`.` })),
      ...[
        ...not.map((n): Note => ({ code: "not_joined", line: null, said: `${n.did === null ? "A change" : `"${(bare(n.did.now ?? n.did.was) ?? "").slice(0, 80)}" (${n.did.kind})`} of \`theirs\` did not come over. ${n.said}` })),
        ...made.notes.filter((n) => n.code !== "nothing_to_change"),
      ].map((n) => ({ ...n, said: barred.without(n.said) })),
    ],
  };
}

const KEPT = { words: "A printed line", fields: "The value of a field", marks: "A mark", running: "A line that runs over pages" } as const;

/** The words that stood under the black of `now`, as the other two files still have them: whole lines of a few words, and names in longer ones. */
async function blackedOutOf({ base, theirs, now }: Readonly<Record<"base" | "theirs" | "now", State>>, did: PagesPaired, mine: PagesPaired): Promise<string[]> {
  const nodes = pageTree(now.read.doc);
  const ofBase = new Map(nodes.flatMap((node, j) => {
    const [i, page] = [mine.was[j] ?? null, now.read.model.pages[j]];
    // Black that another program drew is known by what it took the place of.
    const drawn = page === undefined ? [] : (mine.black?.get(j) ?? []).map(([x, y, w, h]) => userBox(page, { x0: x, top: y, x1: x + w, bottom: y + h }));
    const black = [...blackAreas(now.read.doc, node), ...drawn];
    return i === null || black.length === 0 ? [] : [[i, black] as const];
  }));
  if (ofBase.size === 0) return [];
  const ofTheirs = new Map(did.was.flatMap((i, t) => (i !== null && ofBase.has(i) ? [[t, ofBase.get(i) ?? []] as const] : [])));
  const runs = [...(await wordsUnder(base.read.doc, base.read.engine, ofBase)), ...(await wordsUnder(theirs.read.doc, theirs.read.engine, ofTheirs))];
  const still = new Telling(runs);
  const here = now.lines.flatMap((l) => (l.part === "words" ? [l.text] : [])).join("\n");
  return (still.all(here) ? runs.filter((r) => !new Telling([r]).all(here)) : runs).flatMap((run) => (run.trim().split(/\s+/u).length < 5 ? [run] : [...run.matchAll(/[\p{Lu}\p{N}][\p{L}\p{N}]*(?:[\s.,'\u2019-]+[\p{Lu}\p{N}][\p{L}\p{N}]*)+/gu)].map((m) => m[0])));
}

/** Whether something that `theirs` did says words that are barred: in its line, or anywhere on a page that it brings in. */
async function sayer({ read }: State, all: readonly Did[], barred: Telling): Promise<(d: Did) => boolean> {
  const come = new Set(all.flatMap((d) => (d.change.part === "pages" && d.was === null && d.is !== null ? [d.is.page - 1] : [])));
  const pages = new Set<number>();
  const doc = come.size === 0 || !barred.any ? null : await read.engine.open(read.doc.plain, 20_000);
  if (doc !== null && !("refused" in doc)) {
    for (const p of come) if (barred.by((await doc.chars(p)).map((c) => c.ch).join(""))) pages.add(p);
    doc.close();
  }
  const text = (l: PdfLine | null): string => (l === null ? "" : l.part === "fields" ? `${l.text} ${JSON.stringify(l.value)}` : l.part === "marks" ? `${l.words} ${l.author ?? ""}` : l.text);
  // A stamp says what it shows, which may stand in its drawing alone.
  const looks = (l: PdfLine | null): string => read.model.notes.flatMap((n) => (l?.part === "marks" && markName(n.ref) === l.line ? [lookSays(read.doc, { t: "ref", v: n.ref })] : [])).join(" ");
  return (d) => (d.change.part === "pages" ? d.is !== null && pages.has(d.is.page - 1) : barred.by(text(d.is)) || barred.drawn(looks(d.is)));
}

/** What `theirs` did, as edits of `now`. */
class Onto {
  readonly doing: Doing[] = [];
  readonly clashes: Clashed[] = [];
  /** Sums that the form works out by itself, from what comes over. */
  readonly follow: Set<PdfChange> = new Set();
  /** What does not come over, and why. */
  readonly left: { readonly did: PdfChange; readonly said: string }[] = [];
  private readonly theirs: State;
  private readonly now: State;
  private readonly bytes: Uint8Array;
  private readonly did: PagesPaired;
  private readonly mine: PagesPaired;
  /** Each line of `base` with what it is in `now`; null for one that is gone there. */
  private readonly here: ReadonlyMap<PdfLine, PdfLine | null>;
  private readonly all: readonly Pair[];
  private readonly prefer: Side;
  constructor(states: { readonly theirs: State; readonly now: State }, bytes: Uint8Array, did: PagesPaired, mine: PagesPaired, all: readonly Pair[], prefer: Side) {
    [this.theirs, this.now, this.bytes, this.did, this.mine, this.all, this.prefer] = [states.theirs, states.now, bytes, did, mine, all, prefer];
    this.here = new Map(all.flatMap(([w, n]) => (w === null ? [] : [[w, n] as const])));
  }

  put(all: readonly Did[]): void {
    const pages = all.filter((d) => d.change.part === "pages");
    // A page that is out here comes back with what was written on it there, and a clash tells of it.
    const back = new Map<number, Did>();
    for (const d of all) {
      const on = d.is === null || d.change.part === "pages" || d.change.kind === "moved" || d.change.kind === "format" ? null : d.is.page;
      const from = on === null ? null : (this.did.was[on - 1] ?? null);
      if (on === null || from === null || this.mine.was.includes(from) || d.change.part === "running") continue;
      if (!back.has(on)) back.set(on, d);
      this.clash(d, null, "theirs");
    }
    // What stands on a page that comes or goes does so with it.
    const come = new Set([...back.keys(), ...pages.flatMap((d) => (d.was === null && d.is !== null ? [d.is.page] : []))]);
    const gone = new Set(pages.flatMap((d) => (d.is === null && d.was !== null ? [d.was.page] : [])));
    for (const d of all) {
      if (d.change.part === "pages" || ((d.was === null || back.has(d.is?.page ?? 0)) && come.has(d.is?.page ?? 0)) || (d.is === null && gone.has(d.was?.page ?? 0))) continue;
      const line = d.is ?? d.was;
      if (line?.part === "fields") this.field(d);
      else if (line?.part === "marks") this.mark(d);
      else if (line?.part === "running") this.running(d);
      else if (line?.part === "words") this.words(d);
    }
    if (pages.length + back.size > 0) this.pages(pages, back);
  }

  private do(did: Did, edit: PdfEdit, other?: PdfEdit): void {
    this.doing.push({ edit, did: did.change, ...(other === undefined ? {} : { else: other }) });
  }
  private clash(d: Did, here: PdfLine | null, stands: Side): Side {
    this.clashes.push({ id: d.change.id, part: d.change.part, base: d.was?.text ?? null, theirs: d.is?.text ?? null, now: here?.text ?? null, stands, at: here ?? d.is });
    return stands;
  }

  private field(d: Did): void {
    const [was, is] = [d.was as PdfField | null, d.is as PdfField | null];
    // What the form works out of other fields follows from them.
    const calc = this.now.read.model.form?.fields.find((x) => x.fullName === is?.field)?.calc?.kind;
    if (calc === "simple" || calc === "expression") return void this.follow.add(d.change);
    if (was === null || is === null) return void this.left.push({ did: d.change, said: is === null ? "The field is gone there, and stays here" : "The field is new there: a form's fields are not carried from one file to another" });
    const here = this.here.get(was) as PdfField | null | undefined;
    if (here == null) return void this.clash(d, null, "now");
    const same = (a: PdfField, b: PdfField): boolean => JSON.stringify(a.value) === JSON.stringify(b.value);
    if (same(was, is) || same(here, is)) return;
    if (!same(here, was)) {
      const [a, b, c] = [was.value, is.value, here.value];
      const both = typeof a === "string" && typeof b === "string" && typeof c === "string" && was.multiline ? joinedWords(a, b, c, this.prefer) : null;
      const stands = both?.stands === null ? null : this.clash(d, here, both?.stands ?? this.prefer);
      if (both !== null) return both.text === c ? undefined : this.do(d, { field: is.field, value: both.text });
      if (stands === "now") return;
    }
    this.do(d, { field: is.field, value: this.valueOf(is) });
  }

  /** A field's value as `change` reads it one way. */
  private valueOf(f: PdfField): PdfField["value"] | number {
    const model = this.theirs.read.model.form?.fields.find((x) => x.fullName === f.field);
    if (typeof f.value !== "string" || model?.format == null) return f.value;
    if (model.format.f === "number") {
      const plain = f.value.replace(marksOf(model.format.separators).point, ".");
      return Number.isFinite(Number(plain)) ? Number(plain) : f.value;
    }
    const share = model.format.f === "percent" ? printedDigits(f.value) : null;
    if (share === null) return f.value;
    const { negative, whole, fraction } = hundredfold(share);
    return `${negative ? "-" : ""}${whole}${fraction === "" ? "" : `.${fraction}`}%`;
  }

  private mark(d: Did): void {
    const [was, is] = [d.was as PdfMark | null, d.is as PdfMark | null];
    if (is !== null && was === null) return this.do(d, { back: is.line, from: this.bytes });
    if (was === null) return;
    const here = this.here.get(was) as PdfMark | null | undefined;
    const says = (m: PdfMark): string => JSON.stringify([m.words, m.colour]);
    const stands = (m: PdfMark, pages: PagesPaired): string => JSON.stringify([pages.was[m.page - 1] ?? null, m.box.map(Math.round)]);
    const first = JSON.stringify([was.page - 1, was.box.map(Math.round)]);
    if (is === null) {
      if (here == null) return;
      // What one side took off and the other wrote in stands.
      if (says(here) !== says(was) || stands(here, this.mine) !== first) return void this.clash(d, here, "now");
      return this.do(d, { remove: here.line });
    }
    if (here == null) {
      this.clash(d, null, "theirs");
      return this.do(d, { back: is.line, from: this.bytes });
    }
    const [reworded, moved] = [says(is) !== says(was), stands(is, this.did) !== first];
    const [mineReworded, mineMoved] = [says(here) !== says(was), stands(here, this.mine) !== first];
    if (!mineReworded && !mineMoved) return this.do(d, { back: is.line, from: this.bytes });
    // One side moved it and the other worded it otherwise: both stand. Where both did the same, one does.
    const both = (reworded && mineReworded && says(is) !== says(here)) || (moved && mineMoved && stands(is, this.did) !== stands(here, this.mine));
    const mayAll = both ? this.clash(d, here, this.prefer) === "theirs" : true;
    const page = this.pageHere(is.page);
    const edit = {
      ...(reworded && (mayAll || !mineReworded) && is.words !== here.words ? { words: is.words } : {}),
      ...(reworded && (mayAll || !mineReworded) && is.colour !== null && is.colour !== here.colour ? { colour: is.colour } : {}),
      ...(moved && (mayAll || !mineMoved) ? { box: is.box, ...(page === null || page === here.page ? {} : { page }) } : {}),
    };
    if (Object.keys(edit).length > 0) this.do(d, { line: here.line, ...edit });
  }

  /** The page of `now` that a page of `theirs` is, both from 1. */
  private pageHere(page: number): number | null {
    const from = this.did.was[page - 1] ?? null;
    const at = from === null ? -1 : this.mine.was.indexOf(from);
    return at < 0 ? null : at + 1;
  }

  private running(d: Did): void {
    const [was, is] = [d.was as PdfRunning | null, d.is as PdfRunning | null];
    const pages = (is?.pages ?? []).flatMap((p) => this.pageHere(p) ?? []);
    const lines = this.now.lines.filter((l) => l.part === "running");
    if (is !== null && lines.some((l) => l.words === is.words && l.at === is.at && l.pages.join() === pages.join())) return;
    const put = (): void => (is === null || pages.length === 0 ? undefined : this.do(d, { running: is.words, pages, at: is.at, numbered: is.numbered, size: is.size }));
    if (was === null) return put();
    const here = this.here.get(was) as PdfRunning | null | undefined;
    if (here == null) {
      if (is === null) return;
      this.clash(d, null, "theirs");
      return put();
    }
    if (here.words !== was.words && this.clash(d, here, is === null ? "now" : this.prefer) === "now") return;
    this.do(d, { remove: here.line });
    put();
  }

  private words(d: Did): void {
    const [was, is] = [d.was as PdfWords | null, d.is as PdfWords | null];
    const here = was === null ? undefined : (this.here.get(was) as PdfWords | null | undefined);
    if (is === null) {
      if (here == null) return;
      if (here.text !== was?.text) return void this.clash(d, here, "now");
      return this.do(d, { remove: here.line });
    }
    if (was !== null && here != null) {
      if (is.text === was.text || is.text === here.text) return;
      if (here.text === was.text) return this.do(d, { line: here.line, text: is.text });
      const { text, stands } = joinedWords(was.text, is.text, here.text, this.prefer);
      if (stands !== null) this.clash(d, here, stands);
      return text === here.text ? undefined : this.do(d, { line: here.line, text });
    }
    if (was !== null && is.text === was.text) return;
    if (was !== null) this.clash(d, null, "theirs");
    const page = this.pageHere(is.page);
    if (page === null) return void this.left.push({ did: d.change, said: "The page it stands on is not in `now`" });
    if (this.now.lines.some((l) => l.part === "words" && l.page === page && l.text === is.text && !this.all.some(([w, n]) => n === l && w !== null))) return;
    // Where it stood, as large as it was; or else under the line it stood under.
    const after = this.over(is, page);
    this.do(d, { after, text: `${this.placeOf(is)}${is.text}` }, { after, text: is.text });
  }

  /** Where a printed line of `theirs` stands and how large it is, as a new line says it. */
  private placeOf(line: PdfWords): string {
    const page = this.theirs.lines.find((l) => l.part === "pages" && l.page === line.page);
    const [x, y] = line.box;
    const span = this.theirs.read.model.pages[line.page - 1]?.lines.find((l) => Math.abs(l.rect.x0 - x) < 0.1 && Math.abs(l.rect.top - y) < 0.1)?.spans[0];
    if (page?.part !== "pages" || span === undefined) return "";
    const share = (n: number, of: number): string => String(Math.round((10_000 * n) / of) / 100);
    return `{${share(y, page.height)}% down, ${share(x, page.width)}% across, ${Math.round(span.size * 10) / 10} pt, ${span.bold ? "bold" : "regular"}, ${span.color}} `;
  }

  /** The line of `now` that a new one of `theirs` goes under: what the nearest one over it there is here, or the page. */
  private over(line: PdfWords, page: number): string {
    const there = this.theirs.lines.filter((l) => l.part === "words" && l.page === line.page);
    const here = this.now.lines.filter((l) => l.part === "words" && l.page === page);
    for (const l of there.slice(0, there.indexOf(line)).reverse()) {
      const at = here.find((h) => h.text === l.text) ?? here.find((h) => l.part === "words" && h.part === "words" && Math.abs(h.box[1] - l.box[1]) < 1 && Math.abs(h.box[0] - l.box[0]) < 1);
      if (at !== undefined) return at.line;
    }
    return `p${page}`;
  }

  /** `back`: pages of `theirs`, from 1, that come back whole, each with the first thing that was written on it. */
  private pages(all: readonly Did[], back: ReadonlyMap<number, Did>): void {
    const count = this.now.lines.filter((l) => l.part === "pages").length;
    const list: { own: number | null; asked: PageAsked }[] = Array.from({ length: count }, (_, i) => ({ own: i + 1, asked: i + 1 }));
    const find = (page: number | null): number => (page === null ? -1 : list.findIndex((x) => x.own === page));
    /** Puts an entry after the page that stands before it in `theirs`. */
    const putAt = (page: number, entry: (typeof list)[number]): void => {
      for (let p = page - 1; p >= 1; p--) {
        const at = placed.get(p) ?? find(this.pageHere(p));
        const k = typeof at === "number" ? at : list.indexOf(at);
        if (k >= 0) return void list.splice(k + 1, 0, entry);
      }
      list.unshift(entry);
    };
    const placed = new Map<number, (typeof list)[number]>();
    const changed = new Set(this.all.flatMap(([w, n]) => (w !== null && w.part !== "pages" && (n === null || n.text !== w.text) ? [w.page] : [])));
    for (const d of all) {
      const [was, is] = [d.was as PdfPage | null, d.is as PdfPage | null];
      const here = was === null ? null : ((this.here.get(was) as PdfPage | null | undefined) ?? null);
      if (is === null) {
        if (here === null || was === null) continue;
        if (changed.has(was.page)) this.clash(d, here, "now");
        else list.splice(find(here.page), 1);
        continue;
      }
      if (was === null) {
        const entry = { own: null, asked: { from: this.bytes, page: is.page } };
        putAt(is.page, entry);
        placed.set(is.page, entry);
        continue;
      }
      if (here === null) {
        this.left.push({ did: d.change, said: "The page is not in `now` any more" });
        continue;
      }
      const turned = (is.turn - was.turn + 360) % 360;
      const mine = (here.turn - was.turn + 360) % 360;
      if (turned !== 0 && turned !== mine && (mine === 0 || this.clash(d, here, this.prefer) === "theirs")) {
        const turn = ((turned - mine + 360) % 360) as 90 | 180 | 270;
        const at = find(here.page);
        list[at] = { own: here.page, asked: { page: here.page, turn } };
      }
      if (this.did.moved.has(is.page - 1)) {
        if (this.mine.moved.has(here.page - 1) && this.clash(d, here, this.prefer) === "now") continue;
        const [entry] = list.splice(find(here.page), 1);
        if (entry !== undefined) putAt(is.page, entry);
      }
    }
    for (const page of back.keys()) {
      const entry = { own: null, asked: { from: this.bytes, page } };
      putAt(page, entry);
      placed.set(page, entry);
    }
    const [first] = [...all, ...back.values()];
    if (first !== undefined && list.length > 0) this.do(first, { pages: list.map((x) => x.asked) });
  }
}
