// What `theirs` did to a PDF, as edits of `now`: field by field, mark by mark, line by line and page by page. Where both
// sides changed one thing, each its own way, one stands and a clash tells of it.
import { hundredfold, marksOf, printedDigits } from "@agentic-office/service/core/pdf/fill";
import { joinedWords } from "@agentic-office/service/core/pdf/words";
import { aboutOf } from "./about.ts";
import type { Barred } from "./barred.ts";
import type { State } from "./between.ts";
import { bare as letters, over, partsOf, type Pair } from "./compare.ts";
import type { PagesPaired } from "./same-pages.ts";
import { besideBlack, harmless, spread } from "./stretches.ts";
import type { PageAsked, PdfChange, PdfClash, PdfEdit, PdfField, PdfLine, PdfMark, PdfPage, PdfRunning, PdfWords } from "./types.ts";

type Side = "now" | "theirs";
export interface Did {
  readonly change: PdfChange;
  readonly was: PdfLine | null;
  readonly is: PdfLine | null;
}
/** An edit, with what `theirs` did that it does here. */
export interface Doing {
  readonly edit: PdfEdit;
  /** Another way to do it, where the file does not take that one. */
  readonly else?: PdfEdit;
  readonly did: PdfChange;
}
export type Clashed = Omit<PdfClash, "line" | "page" | "field"> & { readonly at: PdfLine | null };

/** What `theirs` did, as edits of `now`. */
export class Onto {
  readonly doing: Doing[] = [];
  readonly clashes: Clashed[] = [];
  /** Sums that the form works out by itself, from what comes over. */
  readonly follow: Set<PdfChange> = new Set();
  /** Printed lines that are to stay out, and those of which only a stretch is. */
  readonly kept: PdfChange[] = [];
  readonly cut: Set<PdfChange> = new Set();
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
  private readonly barred: Barred;
  private readonly marked = new Set<Did>();
  constructor(states: { readonly theirs: State; readonly now: State }, bytes: Uint8Array, did: PagesPaired, mine: PagesPaired, all: readonly Pair[], prefer: Side, barred: Barred) {
    [this.theirs, this.now, this.bytes, this.did, this.mine, this.all, this.prefer, this.barred] = [states.theirs, states.now, bytes, did, mine, all, prefer, barred];
    this.here = new Map(all.flatMap(([w, n]) => (w === null ? [] : (w.part === "words" ? partsOf(w) : [w]).map((p) => [p, n] as const))));
  }

  /** What is not to be done after all; it is no clash then either. */
  drop(out: (d: Doing, k: number) => boolean): PdfChange[] {
    const gone = this.doing.filter(out).map((d) => d.did);
    this.doing.splice(0, this.doing.length, ...this.doing.filter((d) => !gone.includes(d.did)));
    this.clashes.splice(0, this.clashes.length, ...this.clashes.filter((c) => !gone.some((d) => d.id === c.id)));
    return gone;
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
      else if (line?.part === "marks") this.mark(d, all);
      else if (line?.part === "running") this.running(d);
      else if (line?.part === "words") this.words(d);
      else if (d.change.part === "file" && !this.alike(d.change)) this.left.push({ did: d.change, said: "What a file says of itself beside its pages stays as `now` has it" });
    }
    if (pages.length + back.size > 0) this.pages(pages, back);
  }

  /** Whether `now` says of itself already what `theirs` does. */
  private alike({ was, now }: PdfChange): boolean {
    const about = aboutOf(this.now.read);
    return now === null ? was === null || !about.includes(was) : about.includes(now);
  }

  private do(did: Did, edit: PdfEdit, other?: PdfEdit): void {
    this.doing.push({ edit, did: did.change, ...(other === undefined ? {} : { else: other }) });
  }
  private clash(d: Did, here: PdfLine | null, stands: Side): Side {
    this.clashes.push({ id: d.change.id, part: d.change.part === "file" ? null : d.change.part, base: d.was?.text ?? null, theirs: d.is?.text ?? null, now: here?.text ?? null, stands, at: here ?? d.is });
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

  private mark(d: Did, all: readonly Did[]): void {
    if (this.marked.has(d)) return;
    this.marked.add(d);
    const [was, is] = [d.was as PdfMark | null, d.is as PdfMark | null];
    if (is !== null && was === null) {
      // An answer is put to a mark that is there; each of the others is a change of its own.
      const first = is.answers === null ? undefined : all.find((x) => x.is?.line === is.answers);
      if (first !== undefined) this.mark(first, all);
      return this.do(d, { back: is.line, from: this.bytes, alone: true });
    }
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
      // Its answers went with it, and come with it, but for words that are to stay out.
      return this.do(d, { back: is.line, from: this.bytes, alone: this.answersTo(is).some((a) => this.barred.line(null, a)) });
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

  /** The marks of `theirs` that answer one of them, and those that answer these. */
  private answersTo(mark: PdfMark): PdfMark[] {
    const all = [mark];
    for (const m of all) all.push(...this.theirs.lines.filter((l): l is PdfMark => l.part === "marks" && l.answers === m.line && !all.includes(l)));
    return all.slice(1);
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
    const lines = was === null ? [] : this.standing(was);
    const [first] = lines;
    if (was !== null && first !== undefined) {
      const mine = lines.map((l) => l.text).join(" ");
      const here = { ...first, text: mine };
      if (is === null) {
        if (mine !== was.text) return void this.clash(d, here, "now");
        for (const l of lines) this.do(d, { remove: l.line });
        return;
      }
      const onto = (theirs: string): ReturnType<typeof joinedWords> => {
        if (mine === was.text) return { text: theirs, stands: null };
        const beside = this.barred.cuts(was) ? besideBlack(was.text, theirs, mine) : null;
        return beside === null ? joinedWords(was.text, theirs, mine, this.prefer) : { text: beside.text, stands: beside.met ? "now" : null };
      };
      const theirs = harmless(was.text, is.text, (t) => this.barred.adds(onto(t).text, mine));
      if (theirs !== is.text) this.kept.push(d.change);
      if (theirs !== is.text && theirs !== was.text) this.cut.add(d.change);
      if (theirs === was.text || theirs === mine) return;
      const { text, stands } = onto(theirs);
      if (stands !== null) this.clash(d, here, stands);
      for (const [i, t] of spread(lines.map((l) => l.text), text).entries()) {
        const line = lines[i]?.line ?? "";
        if (t !== lines[i]?.text) this.do(d, t === "" ? { remove: line } : { line, text: t });
      }
      return;
    }
    if (is === null || (was !== null && is.text === was.text)) return;
    if (was !== null && this.barred.line(was, is)) return void this.kept.push(d.change);
    if (was !== null) this.clash(d, null, "theirs");
    const page = this.pageHere(is.page);
    if (page === null) return void this.left.push({ did: d.change, said: "The page it stands on is not in `now`" });
    if (this.now.lines.some((l) => l.part === "words" && l.page === page && l.text === is.text && !this.all.some(([w, n]) => n === l && w !== null))) return;
    // Where it stood, as large as it was; or else under the line it stood under.
    const after = this.over(is, page);
    this.do(d, { after, text: `${this.placeOf(is)}${is.text}` }, { after, text: is.text });
  }

  /** The lines of `now` that a printed line of `base` is there; none where it is gone. */
  private standing(was: PdfWords): PdfWords[] {
    return [...new Set(partsOf(was).flatMap((p) => {
      const n = this.here.get(p);
      if (n !== undefined) return n?.part === "words" ? partsOf(n) : [];
      // It is read together with others there, or as several.
      const page = this.pageHere(p.page);
      const on = this.now.lines.filter((l): l is PdfWords => l.part === "words" && l.page === page && over(l.box, p.box) >= 0.5);
      return letters(on.map((l) => l.text).join("")).includes(letters(p.text)) ? on : [];
    }))];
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
