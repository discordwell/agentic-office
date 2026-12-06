// Latent styles (ECMA-376 Part 1 17.7.4.5 latentStyles): the built-in styles an application knows and the file lists
// without defining, with the defaults every exception overrides. A latent name is no style of the document until a
// format adds it (builtins.ts); style_not_found says when a name it refuses is latent.
import { attr, children, intAttr, type Named } from "../wml/names.ts";

export interface LatentBehavior {
  readonly locked: boolean;
  readonly uiPriority: number | null;
  readonly semiHidden: boolean;
  readonly unhideWhenUsed: boolean;
  readonly qFormat: boolean;
}
export interface LatentException extends LatentBehavior {
  /** As the file writes it, such as "heading 1". */
  readonly name: string;
}
export interface LatentStyles {
  readonly defaults: LatentBehavior;
  /** Keyed by the name in lower case. */
  readonly exceptions: ReadonlyMap<string, LatentException>;
}

export const NO_LATENT: LatentStyles = {
  defaults: {
    locked: false,
    uiPriority: null,
    semiHidden: false,
    unhideWhenUsed: false,
    qFormat: false,
  },
  exceptions: new Map(),
};

/** An ST_OnOff attribute, or `fallback` when absent. */
function onOff(n: Named, el: number, local: string, fallback: boolean): boolean {
  const v = attr(n, el, "w", local);
  if (v === undefined) return fallback;
  return !(v === "0" || v === "false" || v === "off");
}

/** The w:latentStyles element of w:styles, read; NO_LATENT when -1. */
export function readLatentStyles(n: Named, el: number): LatentStyles {
  if (el < 0) return NO_LATENT;
  const defaults: LatentBehavior = {
    locked: onOff(n, el, "defLockedState", false),
    uiPriority: intAttr(n, el, "w", "defUIPriority"),
    semiHidden: onOff(n, el, "defSemiHidden", false),
    unhideWhenUsed: onOff(n, el, "defUnhideWhenUsed", false),
    qFormat: onOff(n, el, "defQFormat", false),
  };
  const exceptions = new Map<string, LatentException>();
  for (const c of children(n, el)) {
    if (n.name[c] !== "w:lsdException") continue;
    const name = attr(n, c, "w", "name");
    if (name === undefined || exceptions.has(name.toLowerCase())) continue;
    exceptions.set(name.toLowerCase(), {
      name,
      locked: onOff(n, c, "locked", defaults.locked),
      uiPriority: intAttr(n, c, "w", "uiPriority") ?? defaults.uiPriority,
      semiHidden: onOff(n, c, "semiHidden", defaults.semiHidden),
      unhideWhenUsed: onOff(n, c, "unhideWhenUsed", defaults.unhideWhenUsed),
      qFormat: onOff(n, c, "qFormat", defaults.qFormat),
    });
  }
  return { defaults, exceptions };
}
