// A content control's properties (ECMA-376 Part 1): its tag and title, its kind from the one type element sdtPr may
// hold (none means rich text), its lock, a list's items, whether it shows its placeholder, and whether its content
// is bound to a custom XML part, which Word refills on open (inference).
import { attr, child, children, wVal, type Named } from "./names.ts";

export type ControlKind =
  | "rich_text"
  | "plain_text"
  | "combo_box"
  | "drop_down"
  | "date"
  | "checkbox"
  | "picture"
  | "repeating_section"
  | "other";

export interface ControlProps {
  readonly tag: string | null;
  readonly title: string | null;
  readonly kind: ControlKind;
  /** w:lock: the control may not be deleted (sdt), its content may not be edited (content), or both. */
  readonly lock: "none" | "sdt" | "content" | "both";
  readonly items: readonly { readonly display: string; readonly value: string }[];
  /** w:showingPlcHdr: the content is the placeholder, not a value. */
  readonly placeholder: boolean;
  /** w:placeholder: the control names a prompt of its own, which it shows again when emptied. */
  readonly prompt: boolean;
  /** w:dataBinding: Word fills the content from a custom XML part. */
  readonly bound: boolean;
  /** The file property a binding to the core properties names, such as "title"; null for none or another part. */
  readonly property: string | null;
  /** Token of w:sdtPr, of w:showingPlcHdr and of w:sdtContent, each -1 when absent. */
  readonly pr: number;
  readonly showing: number;
  readonly content: number;
  /** A check box's state, w14:checked, and the character each state shows; null for any other kind. */
  readonly box: CheckBox | null;
  /** A date picker's w:date; null for any other kind. */
  readonly date: DateControl | null;
}

/** A date picker: its w:date token, its display format and language, and the date it stores. */
export interface DateControl {
  readonly at: number;
  /** w:dateFormat, null when the control names none. */
  readonly format: string | null;
  readonly lid: string | null;
  /** w:fullDate, as written. */
  readonly full: string | null;
}

function dateOf(n: Named, pr: number): DateControl | null {
  const at = pr < 0 ? -1 : child(n, pr, "w:date");
  if (at < 0) return null;
  const val = (name: string): string | null => {
    const el = child(n, at, name);
    return el < 0 ? null : (wVal(n, el) ?? null);
  };
  return {
    at,
    format: val("w:dateFormat"),
    lid: val("w:lid"),
    full: attr(n, at, "w", "fullDate") ?? null,
  };
}

/** A check box control's state and the glyph of each state (w14:checkedState, w14:uncheckedState). */
export interface CheckBox {
  readonly checked: boolean;
  /** Token of w14:checked, or -1 when the control has none (unticked). */
  readonly at: number;
  readonly on: string;
  readonly off: string;
}

/** A w14 state's character, from its hex code; Word's own ☒ and ☐ when it names none. */
function stateChar(n: Named, el: number, fallback: string): string {
  const hex = el < 0 ? undefined : attr(n, el, "w14", "val");
  const code = hex === undefined ? Number.NaN : Number.parseInt(hex, 16);
  return Number.isFinite(code) && code > 0 ? String.fromCodePoint(code) : fallback;
}

function boxOf(n: Named, pr: number): CheckBox | null {
  const box = pr < 0 ? -1 : child(n, pr, "w14:checkbox");
  if (box < 0) return null;
  const at = child(n, box, "w14:checked");
  const v = at < 0 ? "0" : (attr(n, at, "w14", "val") ?? "1");
  return {
    checked: v === "1" || v === "true" || v === "on",
    at,
    on: stateChar(n, child(n, box, "w14:checkedState"), "☒"),
    off: stateChar(n, child(n, box, "w14:uncheckedState"), "☐"),
  };
}

const KINDS: Readonly<Record<string, ControlKind>> = {
  "w:richText": "rich_text",
  "w:text": "plain_text",
  "w:comboBox": "combo_box",
  "w:dropDownList": "drop_down",
  "w:date": "date",
  "w14:checkbox": "checkbox",
  "w:picture": "picture",
  "w15:repeatingSection": "repeating_section",
  "w15:repeatingSectionItem": "repeating_section",
  "w:docPartObj": "other",
  "w:docPartList": "other",
  "w:group": "other",
  "w:equation": "other",
  "w:citation": "other",
  "w:bibliography": "other",
};

const LOCKS: Readonly<Record<string, ControlProps["lock"]>> = {
  sdtLocked: "sdt",
  contentLocked: "content",
  sdtContentLocked: "both",
};

function kindOf(n: Named, pr: number): ControlKind {
  if (pr < 0) return "rich_text";
  for (const c of children(n, pr)) {
    const k = KINDS[n.name[c] ?? ""];
    if (k !== undefined) return k;
  }
  return "rich_text";
}

function itemsOf(n: Named, pr: number): ControlProps["items"] {
  const list =
    pr < 0 ? -1 : [child(n, pr, "w:dropDownList"), child(n, pr, "w:comboBox")].find((x) => x >= 0);
  if (list === undefined || list < 0) return [];
  return children(n, list)
    .filter((c) => n.name[c] === "w:listItem")
    .map((c) => {
      const value = attr(n, c, "w", "value") ?? "";
      return { display: attr(n, c, "w", "displayText") ?? value, value };
    });
}

const CORE_PROPERTIES = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";

/**
 * The core property a w:dataBinding names, "title" of "/ns0:coreProperties[1]/ns1:title[1]", when its prefix
 * mappings name the core properties' namespace; Word fills such a control from docProps/core.xml when it opens.
 */
function propertyOf(n: Named, binding: number): string | null {
  if (binding < 0) return null;
  const xpath = attr(n, binding, "w", "xpath") ?? "";
  const maps = attr(n, binding, "w", "prefixMappings") ?? "";
  if (
    !maps.includes(CORE_PROPERTIES) ||
    !/^\/[\w]+:coreProperties\[1\]\/[\w]+:\w+\[1\]$/u.test(xpath)
  )
    return null;
  return /:(\w+)\[1\]$/u.exec(xpath)?.[1] ?? null;
}

/** The properties of the w:sdt at token `sdt`. */
export function controlProps(n: Named, sdt: number): ControlProps {
  const pr = child(n, sdt, "w:sdtPr");
  const val = (name: string): string | null => {
    const el = pr < 0 ? -1 : child(n, pr, name);
    return el < 0 ? null : (wVal(n, el) ?? null);
  };
  const lockEl = pr < 0 ? -1 : child(n, pr, "w:lock");
  const showing = pr < 0 ? -1 : child(n, pr, "w:showingPlcHdr");
  return {
    tag: val("w:tag"),
    title: val("w:alias"),
    kind: kindOf(n, pr),
    lock: lockEl < 0 ? "none" : (LOCKS[wVal(n, lockEl) ?? ""] ?? "none"),
    items: itemsOf(n, pr),
    placeholder: showing >= 0,
    prompt: pr >= 0 && child(n, pr, "w:placeholder") >= 0,
    bound: pr >= 0 && child(n, pr, "w:dataBinding") >= 0,
    property: propertyOf(n, pr < 0 ? -1 : child(n, pr, "w:dataBinding")),
    pr,
    showing,
    content: child(n, sdt, "w:sdtContent"),
    box: boxOf(n, pr),
    date: dateOf(n, pr),
  };
}
