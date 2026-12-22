// What a new shape is: its preset geometry in the file, the words a receipt names it by, and the name PowerPoint gives
// one it inserts.
import type { NewShape } from "@agentic-office/types";
import { geometryWord } from "../../pieces/labels.ts";

export interface ShapeKind {
  readonly prst: string;
  readonly label: string;
  readonly name: string;
}

const KINDS: Readonly<Record<NewShape["geometry"], ShapeKind>> = {
  rect: { prst: "rect", label: "rectangle", name: "Rectangle" },
  roundRect: { prst: "roundRect", label: "rounded rectangle", name: "Rounded Rectangle" },
  ellipse: { prst: "ellipse", label: "ellipse", name: "Oval" },
  chevron: { prst: "chevron", label: "chevron", name: "Chevron" },
  line: { prst: "line", label: "line", name: "Straight Connector" },
  arrow: { prst: "straightConnector1", label: "arrow", name: "Straight Arrow Connector" },
};

export function shapeKind(s: Pick<NewShape, "geometry" | "preset">): ShapeKind {
  if (s.preset === undefined) return KINDS[s.geometry];
  const label = geometryWord(s.preset);
  return { prst: s.preset, label, name: label.replace(/\b[a-z]/gu, (l) => l.toUpperCase()) };
}
