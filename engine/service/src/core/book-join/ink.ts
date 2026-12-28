// How a cell of another workbook looks in this one: the entry of its styles that looks the same, or a new one.
import type { XfIndex } from "@agentic-office/types";
import type { HolderBook } from "../refs/index.ts";
import { lookOf } from "../book-pairs/index.ts";
import { StyleWriter } from "../sheet-write/index.ts";
import { el, withAttr, type El } from "../sheet-write/elements.ts";
import { applyTint } from "../sml/colors.ts";

export class Looks {
  readonly writer: StyleWriter;
  readonly #from: StyleWriter;
  readonly #theirs: HolderBook["model"]["styles"];
  readonly #inked: (color: El) => El;
  readonly #byLook = new Map<string, XfIndex>();
  readonly #made = new Map<XfIndex, XfIndex>();

  constructor(theirs: HolderBook, now: HolderBook) {
    this.writer = new StyleWriter(now.doc, now.model);
    this.#from = new StyleWriter(theirs.doc, theirs.model);
    this.#theirs = theirs.model.styles;
    const { styles } = now.model;
    for (const x of styles.xfs) {
      const look = lookOf(styles, x.index);
      if (!this.#byLook.has(look)) this.#byLook.set(look, x.index);
    }
    const { theme } = theirs.model.styles;
    const isOneTheme = theme.every((c, k) => c === styles.theme[k]);
    // A colour of the other's theme is written as what it is there, where this one's theme has another in its place.
    this.#inked = (color) => {
      const at = color.attrs.get("theme");
      const rgb = at === undefined || isOneTheme ? null : (theme[Number(at)] ?? null);
      return rgb === null ? color : withAttr(el(color.name), "rgb", `FF${applyTint(rgb, Number(color.attrs.get("tint") ?? "0"))}`);
    };
  }

  /** The entry equal to `cell` of this workbook with the properties `parts` that `xf` has in the other. */
  onto(cell: XfIndex, xf: XfIndex, parts: readonly string[]): XfIndex {
    return parts.length === 0 ? cell : this.writer.importedParts(cell, this.#from, xf, parts, this.#inked);
  }

  /** The index here of a colour rule's look of the other. */
  rule(dxf: number): number | null {
    return this.writer.importedDxf(this.#from, dxf, this.#inked);
  }

  /** The entry of this workbook for the look `xf` is in the other. */
  of(xf: XfIndex): XfIndex {
    const had = this.#made.get(xf) ?? this.#byLook.get(lookOf(this.#theirs, xf));
    const made = had ?? this.writer.imported(this.#from, xf, this.#inked);
    this.#made.set(xf, made);
    return made;
  }
}
