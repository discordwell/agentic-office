// The form fields new text types by their tokens (contracts marks/form-new.ts), each a new content control in the
// paragraph (constructs/new-control.ts). A token that a control of the part shows, typed with no kind of its own, makes
// a field of that control's kind, as a copy and paste in Word does: its list, its date's format, its box's signs.
import type { RefusalReason } from "@agentic-office/contracts";
import { newField, type NewField } from "@agentic-office/contracts/marks";
import { HexIds } from "../comments/ids.ts";
import { dateProblem } from "../constructs/fill.ts";
import { wordsBefore } from "../constructs/form-facts.ts";
import {
  boxControl,
  controlLike,
  controlXml,
  dateIn,
  runWith,
  typedControl,
  type Control,
  type Write,
} from "../constructs/new-control.ts";
import { markupAt } from "../constructs/xml.ts";
import { present } from "../projection/present.ts";
import { builtinStyle, builtinXml } from "../styles/builtins.ts";
import type { Definition } from "../styles/define.ts";
import { allPieces, attr, styleNamed, type Story, type WDoc } from "../wml/index.ts";
import type { EquationSpot } from "./equation-copy.ts";

/** Where new text lands, and the words of the cell before each text's own in its row, which name a field alone there. */
export interface FormSpot extends EquationSpot {
  readonly before?: readonly string[];
}

export interface NewForm {
  readonly xml: (write: Write) => string;
  /** The Placeholder Text style, where the field shows a prompt and the file defines none. */
  readonly defines: readonly Definition[];
}

const PROMPT = ["placeholder text", "PlaceholderText"] as const;
/** The most words before a field that name it: more are a sentence it stands in. */
const NAME = 5;

const hex = (id: number): string => (id >>> 0).toString(16).toUpperCase().padStart(8, "0");

/** The ids of the document's controls, which a new one's is none of (17.5.2.18). */
function idsOf(wdoc: WDoc): Set<string> {
  const out = new Set<string>();
  for (const { named: n } of wdoc.stories)
    for (let i = 0; i < n.t.count; i++)
      if (n.name[i] === "w:id" && n.name[n.t.parent[i] ?? -1] === "w:sdtPr")
        out.add(hex(Number(attr(n, i, "w", "val"))));
  return out;
}

/**
 * The words before a field on its line, else in the cell before its own: its name in Word. null where fields of this
 * token stand after different ones, or a sentence.
 */
function nameOf(token: string, { texts, before }: FormSpot): string | null {
  const names = new Set<string>();
  for (const [k, t] of texts.entries())
    for (let at = t.indexOf(token); at >= 0; at = t.indexOf(token, at + token.length)) {
      const own = t.slice(0, at).trim();
      names.add(wordsBefore(own === "" ? (before?.[k] ?? "") : own).join(" "));
    }
  const [name = ""] = names;
  return names.size !== 1 || name === "" || name.split(" ").length > NAME ? null : name;
}

/** The control whose kind the typed field takes: the one that shows its token, and for a box any box. */
function likeOf(story: Story, wdoc: WDoc, token: string, field: NewField): Control | undefined {
  if (field.k !== "box" && field.k !== "text") return undefined;
  for (const p of allPieces(story.blocks)) {
    if (p.k !== "control" || p.revs.length > 0 || (p.props.box !== null) !== (field.k === "box")) continue;
    if (field.k === "box" || present([p], wdoc).text === token) return p;
  }
  return undefined;
}

/** The refusal of a new date whose words its format writes otherwise, with those it writes (constructs/fill.ts). */
export function datesProblem(
  tokens: readonly string[],
  lang: string | undefined,
  path: string,
): RefusalReason | null {
  for (const field of tokens.map(newField)) {
    if (field?.k !== "date") continue;
    const { value, ...date } = dateIn(field, lang);
    if (value !== null && value.shown !== field.words) return dateProblem(date, field.words, path);
  }
  return null;
}

/** Makes the new fields of one operation's texts, each with an id of its own; null for a token that types none. */
export function formMaker(wdoc: WDoc, story: Story, spot: FormSpot): (token: string) => NewForm | null {
  const n = story.named;
  const m = markupAt(n, spot.at);
  let ids: HexIds | null = null;
  const nextId = (token: string): number =>
    Number.parseInt(
      (ids ??= new HexIds(idsOf(wdoc), 0x7fffffff)).next(`${spot.at}|${spot.texts.join("|")}|${token}`),
      16,
    );
  const own = styleNamed(wdoc.sheet, PROMPT, "character");
  const built = own === null ? builtinStyle(wdoc.sheet, PROMPT[1], "character") : null;
  const style = m.tag("rStyle", [["w:val", own ?? PROMPT[1]]], true);
  const defines: Definition[] =
    built === null ? [] : [{ k: "style", id: built.id, xml: builtinXml(wdoc.sheet, built) }];

  return (token) => {
    const field = newField(token);
    if (field === null) return null;
    const like = likeOf(story, wdoc, token, field);
    if (field.k === "box") {
      const box = boxControl(m, n, field.checked, like);
      const props = { look: "", kept: "", kind: box.kind, prompt: false };
      return { defines: [], xml: (write) => controlXml(m, props, null, nextId(token), box.run(write)) };
    }
    const made =
      like === undefined ? typedControl(m, field, wdoc.sheet.defaults.lang) : controlLike(n, like, field.words);
    const name = nameOf(token, spot);
    return {
      defines: made.prompt ? defines : [],
      xml: (write) => {
        const run = made.prompt ? runWith(write(made.shown), style, "rStyle") : write(made.shown);
        return controlXml(m, made, name, nextId(token), run);
      },
    };
  };
}
