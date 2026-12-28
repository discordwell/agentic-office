// make_style resolved: a paragraph style of the document's own, based on another, which the batch's definitions write
// (styles/define.ts). One of Word's built-in styles that the document lacks is defined with it as the save that first
// uses it would define it.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { MakeStyle, OpId } from "@agentic-office/types";
import { lackedStyle } from "../ops/fresh-styles.ts";
import { found, refuse, type Context, type Found } from "../ops/targets.ts";
import type { Definition } from "../styles/define.ts";
import { displayName, findStyle, nextStyle } from "../styles/index.ts";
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

export function resolveNewStyle(c: Context, op: MakeStyle, index: number, id: OpId): Found<StylePlan> {
  const { sheet } = c.wdoc;
  const name = op.name.trim();
  const same = [...sheet.byId.keys()].find((x) => displayName(sheet, x, x).toLowerCase() === name.toLowerCase());
  if (name === "" || same !== undefined || lackedStyle(sheet, name) !== null)
    return refuse(issue(`ops[${index}].name`, `"${name}" is the name of a style already`, "a name no style has"));
  const own = findStyle(sheet, op.like, "paragraph");
  const built = own.ok ? null : lackedStyle(sheet, op.like);
  if (!own.ok && built === null)
    return refuse({ code: "style_not_found", style: op.like, type: "paragraph", latent: own.latent, candidates: own.candidates });
  const like = own.ok ? own.style.id : (built?.id ?? "");
  const next = own.ok ? nextStyle(sheet, like) : sheet.defaultParagraph;
  const made = idOf(name, new Set([...sheet.byId.keys()].map((x) => x.toLowerCase())));
  const follows = next === null ? "" : `<w:next w:val=${q(next)}/>`;
  const xml = `<w:style w:type="paragraph" w:customStyle="1" w:styleId=${q(made)}><w:name w:val=${q(name)}/><w:basedOn w:val=${q(like)}/>${follows}<w:qFormat/></w:style>`;
  const defines: Definition[] = [
    ...(built === null ? [] : [{ k: "style" as const, id: built.id, xml: built.xml }]),
    { k: "style", id: made, xml },
  ];
  return found({ k: "style", index, op: id, notes: [{ note: "definition_added", what: "style", name }], defines });
}
