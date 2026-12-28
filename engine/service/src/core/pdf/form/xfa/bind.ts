// The one SOM walk of a template, and each field's datasets node as XFA's merge binds it (XFA 3.3 "Data binding", from
// memory). A field's SOM name is its AcroForm full name on a hybrid form: each subform, area, page set, page area,
// exclusion group and field adds "name[n]", or "#class[n]" when unnamed; a subform set adds nothing. n counts, before
// it in document order in its SOM scope, the containers of that name, or for "#class" every container of the class,
// named or not. The scope is the nearest page set, or named subform, exclusion group or page area; an area and an
// unnamed container open none, so the count runs on through them. So Designer names the USCIS forms:
// `form1[0].#subform[1].#subform[2].Pt2Line11_City[0]` and `...#subform[16].Global_ANumber[0].Line1_AlienNumber[14]`
// on N-600, and I-131's first unnamed page `#subform[7]` after seven named ones. Data scopes: a named subform opens
// the n-th data group of its name in the scope; any other container and a subform whose <bind match="none"> add no
// level. A field binds: `normal`, the n-th node of its name in the scope; `global`, a node of its name in the scope,
// else anywhere in the data, so several fields share it; `data_ref`, a plain `$`, `$record` or `$data` path;
// match="none", no node by design. An exclusion group binds as one field; its buttons share its node. Anything else is
// unresolved, and so is a binding by name of an unnamed field and a normal binding on a master page, whose page area
// repeats per page (inference: these rules do not read it).
import {
  attribute,
  childElements,
  localName,
  tagName,
  type XmlTokens,
} from "../../../xml/index.ts";
import type { XfaPacket } from "./packets.ts";

export type XfaBindingRead =
  | {
      readonly kind: "bound";
      readonly rule: "normal" | "global" | "data_ref";
      /** "data/topmostSubform/f1_01"; an occurrence after the first is "name[1]". */
      readonly path: string;
      readonly exists: boolean;
      /** The node's element in the datasets' tokens, when it exists. */
      readonly node: number | null;
    }
  | { readonly kind: "none" }
  | { readonly kind: "unresolved"; readonly why: string };

/** A template field or exclusion group, or a button of one, under its SOM name. */
export interface XfaTemplateField {
  readonly som: string;
  /** Its element in the template's tokens. */
  readonly element: number;
  readonly kind: "field" | "exclGroup";
  /** Template order. */
  readonly order: number;
  readonly binding: XfaBindingRead;
}

interface Scope {
  readonly el: number | null;
  readonly path: string;
}

/**
 * Where the walk is: the SOM name so far, the data scope or why it cannot be read, whether on a master page, and the
 * SOM scope's count of each label so far.
 */
interface At {
  readonly som: string;
  readonly scope: Scope | string;
  readonly master: boolean;
  readonly counts: Map<string, number>;
}

const CONTAINERS = new Set([
  "subform",
  "subformSet",
  "area",
  "pageSet",
  "pageArea",
  "exclGroup",
  "field",
]);

interface Bind {
  readonly match: string;
  readonly ref: string | null;
}

const unresolved = (why: string): XfaBindingRead => ({ kind: "unresolved", why });

class Binder {
  readonly out = new Map<string, XfaTemplateField>();
  readonly counters = new Map<string, number>();
  readonly t: XmlTokens;
  readonly data: XmlTokens | null;
  readonly root: Scope;
  /** The name of the form's own subform, which is the record's. */
  readonly form: string | null;
  /** Where the data will have the global fields that it lacks, by name: the first of a name makes the node, and the rest find it. */
  readonly lacking = new Map<string, string>();
  constructor(t: XmlTokens, data: XmlTokens | null, root: Scope, form: string | null) {
    this.t = t;
    this.data = data;
    this.root = root;
    this.form = form;
  }

  bindOf(el: number): Bind {
    const b = childElements(this.t, el).find((c) => localName(tagName(this.t, c)) === "bind");
    return {
      match: b === undefined ? "once" : (attribute(this.t, b, "match") ?? "once"),
      ref: b === undefined ? null : (attribute(this.t, b, "ref") ?? null),
    };
  }

  /** The n-th child element of `scope` named `name`, counting from 0 per scope and name. */
  nth(scope: Scope, name: string): Scope & { readonly n: number } {
    const key = `${scope.path}|${name}`;
    const n = this.counters.get(key) ?? 0;
    this.counters.set(key, n + 1);
    const path = `${scope.path}/${name}${n > 0 ? `[${n}]` : ""}`;
    return { el: this.childNamed(scope.el, name, n), path, n };
  }

  childNamed(el: number | null, name: string, n: number): number | null {
    if (el === null || this.data === null) return null;
    const hits = childElements(this.data, el).filter(
      (c) => localName(tagName(this.data as XmlTokens, c)) === name,
    );
    return hits[n] ?? null;
  }

  /** A node of `name` in the scope, else the first anywhere under the data root, in document order. */
  global(scope: Scope, name: string): XfaBindingRead {
    const here = this.childNamed(scope.el, name, 0);
    const found =
      here !== null ? { el: here, path: `${scope.path}/${name}` } : this.anywhere(this.root, name);
    const path = found?.path ?? this.lacking.get(name) ?? `${scope.path}/${name}`;
    if (found === null) this.lacking.set(name, path);
    return {
      kind: "bound",
      rule: "global",
      path,
      exists: found !== null,
      node: found?.el ?? null,
    };
  }

  anywhere(scope: Scope, name: string, depth = 0): Scope | null {
    if (scope.el === null || this.data === null || depth > 32) return null;
    const seen = new Map<string, number>();
    for (const c of childElements(this.data, scope.el)) {
      const local = localName(tagName(this.data, c));
      const n = seen.get(local) ?? 0;
      seen.set(local, n + 1);
      const at = { el: c, path: `${scope.path}/${local}${n > 0 ? `[${n}]` : ""}` };
      if (local === name) return at;
      const deeper = this.anywhere(at, name, depth + 1);
      if (deeper !== null) return deeper;
    }
    return null;
  }

  /** A plain `$.a.b`, `$record.a`, `$data.a` path with optional [n] indexes; null for any other expression. */
  dataRef(scope: Scope, ref: string): Scope | null {
    const m = /^\$(record|data)?((?:\.[A-Za-z_][\w-]*(?:\[\d+\])?)*)$/u.exec(ref.trim());
    if (m === null) return null;
    let at: Scope = m[1] === "data" ? this.root : m[1] === "record" ? this.record() : scope;
    for (const step of (m[2] ?? "").split(".").filter((s) => s !== "")) {
      const [, name = "", index = "0"] = /^([^[]+)(?:\[(\d+)\])?$/u.exec(step) ?? [];
      const n = Number(index);
      at = {
        el: this.childNamed(at.el, name, n),
        path: `${at.path}/${name}${n > 0 ? `[${n}]` : ""}`,
      };
    }
    return at;
  }

  /** The record: the data root's first data group; in data with nothing in it yet, the one that the form will make. */
  record(): Scope {
    const first =
      this.root.el === null || this.data === null
        ? undefined
        : childElements(this.data, this.root.el)[0];
    if (first === undefined && this.form !== null) return { el: null, path: `${this.root.path}/${this.form}` };
    return first === undefined || this.data === null
      ? this.root
      : { el: first, path: `${this.root.path}/${localName(tagName(this.data, first))}` };
  }

  bindField(el: number, name: string | null, at: At): XfaBindingRead {
    const b = this.bindOf(el);
    if (b.match === "none") return { kind: "none" };
    if (typeof at.scope === "string") return unresolved(at.scope);
    const scope = at.scope;
    if (b.match === "dataRef") {
      const to = b.ref === null ? null : this.dataRef(scope, b.ref);
      return to === null
        ? unresolved(`a bind ref these rules do not read: ${b.ref ?? "none"}`)
        : { kind: "bound", rule: "data_ref", path: to.path, exists: to.el !== null, node: to.el };
    }
    if (b.match !== "once" && b.match !== "global") return unresolved(`bind match="${b.match}"`);
    if (name === null) return unresolved("an unnamed field, which no data node names");
    if (b.match === "global") return this.global(scope, name);
    if (at.master) return unresolved("a master page's field, whose normal binding is not read");
    const node = this.nth(scope, name);
    return {
      kind: "bound",
      rule: "normal",
      path: node.path,
      exists: node.el !== null,
      node: node.el,
    };
  }

  /** A subform's data scope for its children. */
  scopeOf(el: number, name: string | null, scope: Scope): Scope | string {
    if (name === null) return scope;
    const b = this.bindOf(el);
    if (b.match === "none") return scope;
    if (b.match === "dataRef")
      return (
        (b.ref === null ? null : this.dataRef(scope, b.ref)) ??
        `a subform's bind ref ${b.ref ?? ""}`
      );
    if (b.match !== "once") return `a subform's bind match="${b.match}"`;
    return this.nth(scope, name);
  }

  add(som: string, element: number, kind: XfaTemplateField["kind"], binding: XfaBindingRead): void {
    this.out.set(som, { som, element, kind, order: this.out.size, binding });
  }

  /** The containers under `el`, in document order; a subform set is walked through. */
  walk(el: number, at: At, depth: number): void {
    if (depth > 64) return;
    for (const c of childElements(this.t, el)) this.visit(c, at, depth);
  }

  /** One container under its SOM name, and what it holds. */
  visit(c: number, at: At, depth: number): void {
    const kind = localName(tagName(this.t, c));
    if (!CONTAINERS.has(kind)) return;
    if (kind === "subformSet") {
      this.walk(c, at, depth + 1);
      return;
    }
    const name = attribute(this.t, c, "name") ?? null;
    const som = this.named(at, name, kind);
    const opens = kind === "pageSet" || (name !== null && kind !== "area" && kind !== "field");
    const counts = opens ? new Map<string, number>() : at.counts;
    if (kind === "field" || kind === "exclGroup") {
      const b = this.bindField(c, name, at);
      this.add(som, c, kind, b);
      if (kind === "exclGroup") this.buttons(c, { ...at, som, counts }, b);
      return;
    }
    const scope =
      kind === "subform" && typeof at.scope !== "string"
        ? this.scopeOf(c, name, at.scope)
        : at.scope;
    this.walk(c, { som, scope, master: at.master || kind === "pageSet", counts }, depth + 1);
  }

  /**
   * The next container's SOM name in the walk's SOM scope, counted by its name and by its class; a dot in a name is
   * escaped (I-485's `Pt8Line42\.a_YesNo[0]`).
   */
  named(at: At, name: string | null, kind: string): string {
    const next = (label: string): number => {
      const n = at.counts.get(label) ?? 0;
      at.counts.set(label, n + 1);
      return n;
    };
    const byClass = next(`#${kind}`);
    const label = name === null ? `#${kind}` : name.replaceAll(".", "\\.");
    return `${at.som === "" ? "" : `${at.som}.`}${label}[${name === null ? byClass : next(label)}]`;
  }

  /** An exclusion group's buttons share its node, under their own SOM names too. */
  buttons(group: number, at: At, b: XfaBindingRead): void {
    for (const c of childElements(this.t, group))
      if (localName(tagName(this.t, c)) === "field")
        this.add(this.named(at, attribute(this.t, c, "name") ?? null, "field"), c, "field", b);
  }
}

/** Every template field, exclusion group and button by its SOM name, in template order, with its binding. */
export function bindTemplate(
  template: XfaPacket,
  datasets: XfaPacket | null,
): ReadonlyMap<string, XfaTemplateField> {
  const data =
    datasets === null
      ? null
      : (childElements(datasets.tokens, datasets.element).find(
          (c) => localName(tagName(datasets.tokens, c)) === "data",
        ) ?? null);
  const root = { el: data, path: "data" };
  const form = childElements(template.tokens, template.element).find((c) => localName(tagName(template.tokens, c)) === "subform");
  const binder = new Binder(
    template.tokens,
    data === null ? null : (datasets?.tokens ?? null),
    root,
    form === undefined ? null : (attribute(template.tokens, form, "name") ?? null),
  );
  binder.walk(template.element, { som: "", scope: root, master: false, counts: new Map() }, 0);
  return binder.out;
}
