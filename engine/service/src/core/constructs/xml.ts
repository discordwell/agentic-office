// New markup for the constructs, in the prefixes the part binds where it goes (revisions/write/xml.ts's rule): a
// link's and a control's tags, a note's reference run and its note, and a fill's run.
import type { LinkTarget } from "@agentic-office/types";
import { wAt, type W } from "../revisions/write/xml.ts";
import type { Named } from "../wml/index.ts";
import { escapeAttribute } from "../xml/index.ts";

export const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const HYPERLINK_REL: string = `${REL_NS}/hyperlink`;

const q = (v: string): string => `"${escapeAttribute(v, '"')}"`;

export interface Markup {
  readonly w: W;
  /**
   * A start tag (or an empty one) of a WordprocessingML element. Attribute names are "w:local" or "r:id"; each
   * takes the prefix the part binds there, and an element declares the prefix the part lacks, once.
   */
  tag(local: string, attrs: readonly (readonly [string, string])[], empty?: boolean): string;
}

/** The builder for markup beside element `at` of the part. */
export function markupAt(n: Named, at: number): Markup {
  const w = wAt(n.t, at);
  const el = w.el("p");
  const colon = el.indexOf(":");
  const wp = colon < 0 ? null : el.slice(0, colon);
  const scope = n.scope[at] ?? new Map<string, string>();
  const rp = [...scope].find(([p, c]) => c === "r" && p !== "")?.[0] ?? null;
  return {
    w,
    tag: (local, attrs, empty = false) => {
      let decl = "";
      const parts = attrs.map(([name, value]) => {
        const [ns, bare] = name.split(":") as [string, string];
        let prefix = ns === "r" ? rp : wp;
        if (prefix === null) {
          prefix = ns === "r" ? "r" : "wa";
          const d = ` xmlns:${prefix}="${ns === "r" ? REL_NS : W_NS}"`;
          if (!decl.includes(d)) decl += d;
        }
        return ` ${prefix}:${bare}=${q(value)}`;
      });
      return `<${w.el(local)}${decl}${parts.join("")}${empty ? "/>" : ">"}`;
    },
  };
}

/** A hyperlink's start tag: to a relationship's address, or to a bookmark. */
export function linkOpen(m: Markup, target: LinkTarget, relId: string | null): string {
  const to: [string, string] =
    "url" in target ? ["r:id", relId ?? ""] : ["w:anchor", target.bookmark];
  return m.tag("hyperlink", [to, ["w:history", "1"]]);
}

export function linkClose(m: Markup): string {
  return `</${m.w.el("hyperlink")}>`;
}

/** The w:sdtPr children a control's tag and title take, alias first (ECMA-376 17.5.2.38's order). */
export function controlNames(m: Markup, tag: string, title: string | null): string {
  const alias = title === null ? "" : m.tag("alias", [["w:val", title]], true);
  return `${alias}${m.tag("tag", [["w:val", tag]], true)}`;
}

/** A rich-text inline control's start: its properties, then its content's start tag. */
export function controlOpen(m: Markup, tag: string, title: string | null, id: number): string {
  const el = (local: string): string => m.w.el(local);
  const pr = `${controlNames(m, tag, title)}${m.tag("id", [["w:val", String(id)]], true)}`;
  return `<${el("sdt")}><${el("sdtPr")}>${pr}</${el("sdtPr")}><${el("sdtContent")}>`;
}

export function controlClose(m: Markup): string {
  return `</${m.w.el("sdtContent")}></${m.w.el("sdt")}>`;
}

/** A run's properties naming a character style, or superscript when the sheet has no such style. */
export function styledProps(
  m: Markup,
  style: string | null,
  fallback: "superscript" | null,
): string {
  const el = (local: string): string => m.w.el(local);
  const inner =
    style !== null
      ? m.tag("rStyle", [["w:val", style]], true)
      : fallback === null
        ? ""
        : m.tag("vertAlign", [["w:val", fallback]], true);
  return inner === "" ? "" : `<${el("rPr")}>${inner}</${el("rPr")}>`;
}
