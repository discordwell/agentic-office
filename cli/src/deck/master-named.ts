// master.md in one line of what ao open prints, where the masters draw something: its pieces are in no slide's file, and
// a read of the whole file is worth its words only when the request is about them.
import { masterOwn } from "@agentic-office/deck/held-master";
import type { MasterFacts } from "@agentic-office/deck/master-facts";
import { MASTER_MD } from "@agentic-office/deck/master-text";

const count = (n: number, one: string): string[] => (n === 0 ? [] : [`${n} ${one}${n === 1 ? "" : "s"}`]);

export function mastersNamed(f: MasterFacts): string[] {
  const pieces = masterOwn(f);
  const pictures = pieces.filter((p) => p.kind === "picture").length;
  const said = [...count(pictures, "picture"), ...count(pieces.length - pictures, "shape")];
  return said.length === 0
    ? []
    : ["", `${MASTER_MD}, to read when you need it: what the slide masters draw under the slides (${said.join(", ")}).`];
}
