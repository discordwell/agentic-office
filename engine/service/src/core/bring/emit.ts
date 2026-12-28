// A merged paragraph group written back as XML: each run of atoms that share a run and its wrappers is one w:r with
// that run's properties, each wrapper is written around the atoms it holds, and an inserted paragraph mark ends a
// paragraph. A wrapper the bring makes (a change brought from a copy) gets a new w:id; one of the file's own written
// twice, as a copy's atom splits it, keeps its id on the first and takes a new one on the second.
import { escapeAttribute, escapeText } from "../xml/index.ts";
import type { Atom, Para, Run, Wrap } from "./atoms.ts";

/** Hands out the w:ids of the revision elements the bring writes, and records whose each is. */
export interface Ids {
  /** A new id for a wrapper of `owner` (a copy's index), or of the file's own (null). */
  next(owner: number | null, wrap: Wrap): number;
}

const q = (s: string): string => `"${escapeAttribute(s, '"')}"`;
const nameOf = (tag: string): string => /^<([^\s/>]+)/u.exec(tag)?.[1] ?? "w:p";
const opened = (tag: string): string => tag.replace(/\s*\/>$/u, ">");

/** A wrapper the bring makes: open is "" until it is written, with the id the writer gives it. */
export const newWrap = (owner: number, from: Wrap): Wrap => ({
  name: from.name,
  open: "",
  close: `</${from.name}>`,
  key: `${owner}|${from.key}`,
  rev: from.rev,
});

/** The owner of a wrapper the bring made, from its key; null for the file's own. */
const ownerOf = (w: Wrap): number | null => {
  const m = /^(\d+)\|/u.exec(w.key);
  return m === null ? null : Number(m[1]);
};

export class Writer {
  private readonly ids: Ids;
  private readonly seen = new Set<string>();

  constructor(ids: Ids) {
    this.ids = ids;
  }

  private openOf(w: Wrap): string {
    if (w.open === "" && w.rev !== null) {
      const r = w.rev;
      return `<${w.name} w:id="${this.ids.next(ownerOf(w), w)}" w:author=${q(r.author)} w:date=${q(r.date)}>`;
    }
    if (!this.seen.has(w.key)) {
      this.seen.add(w.key);
      return w.open;
    }
    return w.rev === null
      ? w.open
      : w.open.replace(/(\sw:id=)(["'])[^"']*\2/u, `$1"${this.ids.next(null, w)}"`);
  }

  private run(atoms: readonly Atom[], run: Run): string {
    // Deleted text is w:delText; text a move takes from its place stays w:t, as Word writes it.
    const deleted = atoms[0]?.chain.findLast((w) => w.rev !== null);
    const struck = deleted?.rev?.kind === "del";
    const out: string[] = [];
    let text = "";
    let code = false;
    const flush = (): void => {
      if (text === "") return;
      const el = code ? (struck ? "w:delInstrText" : "w:instrText") : struck ? "w:delText" : "w:t";
      out.push(`<${el} xml:space="preserve">${escapeText(text)}</${el}>`);
      text = "";
    };
    for (const a of atoms) {
      if (a.k === "char") {
        if (text !== "" && a.code !== code) flush();
        code = a.code;
        text += a.ch;
      } else {
        flush();
        if (a.k === "item" || a.k === "mark") out.push(a.xml);
      }
    }
    flush();
    return `${opened(run.open)}${run.rPr}${out.join("")}</${nameOf(run.open)}>`;
  }

  /** Atoms at one depth of wrappers, each deeper group inside its wrapper. */
  content(atoms: readonly Atom[], depth = 0): string {
    const out: string[] = [];
    for (let i = 0; i < atoms.length;) {
      const a = atoms[i] as Atom;
      const w = a.chain[depth];
      let j = i + 1;
      if (w !== undefined) {
        while (j < atoms.length && atoms[j]?.chain[depth]?.key === w.key) j++;
        out.push(this.openOf(w), this.content(atoms.slice(i, j), depth + 1), w.close);
      } else if (a.k !== "split" && a.run !== null) {
        const key = a.run.key;
        // A field begins in a run of its own, by which readers know it.
        while (j < atoms.length) {
          const b = atoms[j] as Atom;
          if (b.chain.length !== depth || b.k === "split" || b.run?.key !== key || (b.k === "item" && b.key === "⟦field begin⟧")) break;
          j++;
        }
        out.push(this.run(atoms.slice(i, j), a.run));
      } else if (a.k === "mark" || a.k === "item") out.push(a.xml);
      i = j;
    }
    return out.join("");
  }

  /** A group's paragraphs: each split ends the paragraph it names; `last` is the group's last paragraph. */
  paragraphs(atoms: readonly Atom[], last: Para): string {
    const out: string[] = [];
    let from = 0;
    atoms.forEach((a, k) => {
      if (a.k !== "split") return;
      out.push(this.paragraph(a.p, atoms.slice(from, k)));
      from = k + 1;
    });
    out.push(this.paragraph(last, atoms.slice(from)));
    return out.join("");
  }

  /** A paragraph, with the move range marks that stand outside it written before and after it. */
  private paragraph(p: Para, atoms: readonly Atom[]): string {
    const out = (side: "before" | "after"): string =>
      atoms.map((a) => (a.k === "mark" && a.outside === side ? a.xml : "")).join("");
    const inside = atoms.filter((a) => a.k !== "mark" || a.outside === undefined);
    return `${out("before")}${opened(p.open)}${p.pPr}${this.content(inside)}</${nameOf(p.open)}>${out("after")}`;
  }
}
