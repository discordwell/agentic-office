// A colour rule's look as a <dxf> of styles.xml, as Excel writes one (ECMA-376 Part 1, 18.8.14): only what the rule
// sets, and its fill by bgColor alone, where a cell's solid fill has fgColor.
import type { RuleLook } from "@agentic-office/types";
import { el, type El } from "./elements.ts";

export function dxfOf(look: RuleLook): El {
  const font = [
    ...(look.bold ? [el("b")] : []),
    ...(look.italic ? [el("i")] : []),
    ...(look.color === null ? [] : [el("color", { rgb: `FF${look.color}` })]),
  ];
  const fill =
    look.fill === null
      ? []
      : [el("fill", {}, [el("patternFill", {}, [el("bgColor", { rgb: `FF${look.fill}` })])])];
  return el("dxf", {}, [...(font.length === 0 ? [] : [el("font", {}, font)]), ...fill]);
}
