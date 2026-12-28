// make_style resolved: a paragraph style of the document's own, based on another, which the batch's definitions write
// (styles/define.ts). One of Word's built-in styles that the document lacks is defined with it as the save that first
// uses it would define it.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { MakeStyle, OpId } from "@agentic-office/types";
import { withStyle } from "../ops/first-use.ts";
import { parasOf } from "../ops/first-look.ts";
import { lackedStyle } from "../ops/fresh-styles.ts";
import { found, refuse, type Context, type Found } from "../ops/targets.ts";
import type { Definition } from "../styles/define.ts";
import { displayName, findStyle, nextStyle, type StyleSheet } from "../styles/index.ts";
import type { WDoc } from "../wml/index.ts";
import { escapeAttribute } from "../xml/index.ts";
import { issue } from "./words.ts";

export interface StylePlan {
  readonly k: "style";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly defines: readonly Definition[];
}

const q = (v: string): string => `"${escapeAttribute(v, '"')}"`;

/** An id Word would make of a name: its letters and figures, unlike every other style's. */
function idOf(name: string, taken: ReadonlySet<string>): string {
  const plain = name.replace(/[^\p{L}\p{N}]/gu, "") || "Style";
  let id = plain;
  for (let k = 1; taken.has(id.toLowerCase()); k++) id = `${plain}${k}`;
  return id;
}

/** A paragraph style of this name like `like`, and that one too where the file lacks it. `wdoc`: the lines it leaves alone. */
function made(wdoc: WDoc, sheet: StyleSheet, name: string, like: string): { readonly id: string; readonly defines: readonly (Definition & { readonly k: "style" })[] } | null {
  const own = findStyle(sheet, like, "paragraph");
  const built = own.ok ? null : lackedStyle(sheet, like);
  const base = own.ok ? own.style.id : built?.id;
  if (base === undefined) return null;
  const next = own.ok ? nextStyle(sheet, base) : sheet.defaultParagraph;
  // A line may name a style that the file does not define, and would take the look of a new one of that id.
  const named = parasOf(wdoc).flatMap((p) => p.styleId ?? []);
  const id = idOf(name, new Set([...sheet.byId.keys(), ...named].map((x) => x.toLowerCase())));
  const follows = next === null ? "" : `<w:next w:val=${q(next)}/>`;
  const xml = `<w:style w:type="paragraph" w:customStyle="1" w:styleId=${q(id)}><w:name w:val=${q(name)}/><w:basedOn w:val=${q(base)}/>${follows}<w:qFormat/></w:style>`;
  return { id, defines: [...(built === null ? [] : [{ k: "style" as const, id: built.id, xml: built.xml }]), { k: "style", id, xml }] };
}

/** The sheet with a new style in it as make_style writes it, for the next edit of a run of them. */
export const sheetWithNew = (wdoc: WDoc, sheet: StyleSheet, name: string, like: string): StyleSheet =>
  (made(wdoc, sheet, name.trim(), like)?.defines ?? []).reduce((all, d) => withStyle(all, d.id, d.xml), sheet);

export function resolveNewStyle(c: Context, op: MakeStyle, index: number, id: OpId): Found<StylePlan> {
  const { sheet } = c.wdoc;
  const name = op.name.trim();
  const same = [...sheet.byId.keys()].find((x) => displayName(sheet, x, x).toLowerCase() === name.toLowerCase());
  if (name === "" || same !== undefined || lackedStyle(sheet, name) !== null)
    return refuse(issue(`ops[${index}].name`, `"${name}" is the name of a style already`, "a name no style has"));
  const style = made(c.wdoc, sheet, name, op.like);
  if (style !== null) return found({ k: "style", index, op: id, notes: [{ note: "definition_added", what: "style", name }], defines: style.defines });
  const own = findStyle(sheet, op.like, "paragraph");
  return refuse({ code: "style_not_found", style: op.like, type: "paragraph", latent: own.ok ? false : own.latent, candidates: own.ok ? [] : own.candidates });
}
