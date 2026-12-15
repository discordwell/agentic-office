// A parsed linear form (contracts marks/equation-form.ts) written as Office Math (ECMA-376 Part 1 22.1), each text one
// run in the given look and each structure's properties ending in that look's control properties, as Word writes them;
// a function's name upright (m:sty p), as Word sets it. math.ts reads the result back as the same form.
import type { MathNode, MathSeq } from "@agentic-office/contracts/marks";
import { escapeAttribute, escapeText } from "../xml/index.ts";

export interface MathLook {
  /** An element's or an attribute's name in the part's math prefix. */
  readonly m: (local: string) => string;
  /** A run's properties: its m:rPr, then its w:rPr. */
  readonly run: string;
  /** A function name's run properties. */
  readonly name: string;
  /** The w:rPr a structure's control character takes (m:ctrlPr), or "". */
  readonly ctrl: string;
}

/** Group signs drawn above their part, which Word sets at the top with the part below them. */
const ABOVE = new Set([..."⏞⏜⎴"]);

class Writer {
  private readonly look: MathLook;

  constructor(look: MathLook) {
    this.look = look;
  }

  private el(local: string, inner: string): string {
    const name = this.look.m(local);
    return `<${name}>${inner}</${name}>`;
  }

  private val(local: string, value: string): string {
    return `<${this.look.m(local)} ${this.look.m("val")}="${escapeAttribute(value, '"')}"/>`;
  }

  /** A structure's properties: `inner`, then its control character's look. */
  private pr(local: string, inner = ""): string {
    const ctrl = this.look.ctrl === "" ? "" : this.el("ctrlPr", this.look.ctrl);
    return inner === "" && ctrl === "" ? "" : this.el(local, `${inner}${ctrl}`);
  }

  run(text: string, props: string): string {
    const space = /^\s|\s$/u.test(text) ? ' xml:space="preserve"' : "";
    const t = this.look.m("t");
    return this.el("r", `${props}<${t}${space}>${escapeText(text)}</${t}>`);
  }

  seq(seq: MathSeq): string {
    return seq.map((node) => this.node(node)).join("");
  }

  private node(x: MathNode): string {
    const e = (s: MathSeq): string => this.el("e", this.seq(s));
    switch (x.k) {
      case "text":
        return this.run(x.text, this.look.run);
      case "frac":
        return this.el(
          "f",
          `${this.pr("fPr", x.bar ? "" : this.val("type", "noBar"))}${this.el("num", this.seq(x.num))}${this.el("den", this.seq(x.den))}`,
        );
      case "script": {
        const sub = x.sub === null ? "" : this.el("sub", this.seq(x.sub));
        const sup = x.sup === null ? "" : this.el("sup", this.seq(x.sup));
        const kind = x.sub === null ? "sSup" : x.sup === null ? "sSub" : "sSubSup";
        return this.el(kind, `${this.pr(`${kind}Pr`)}${e(x.e)}${sub}${sup}`);
      }
      case "pre":
        return this.el(
          "sPre",
          `${this.pr("sPrePr")}${this.el("sub", this.seq(x.sub))}${this.el("sup", this.seq(x.sup))}${e(x.e)}`,
        );
      case "root": {
        const hide = x.deg === null ? this.val("degHide", "1") : "";
        return this.el(
          "rad",
          `${this.pr("radPr", hide)}${this.el("deg", this.seq(x.deg ?? []))}${e(x.e)}`,
        );
      }
      case "brackets": {
        const chars =
          x.open === "(" && x.close === ")"
            ? ""
            : `${this.val("begChr", x.open)}${this.val("endChr", x.close)}`;
        return this.el("d", `${this.pr("dPr", chars)}${e(x.e)}`);
      }
      case "nary": {
        const props = `${x.chr === "∫" ? "" : this.val("chr", x.chr)}${x.sub === null ? this.val("subHide", "1") : ""}${x.sup === null ? this.val("supHide", "1") : ""}`;
        return this.el(
          "nary",
          `${this.pr("naryPr", props)}${this.el("sub", this.seq(x.sub ?? []))}${this.el("sup", this.seq(x.sup ?? []))}${e(x.e)}`,
        );
      }
      case "func":
        return this.el(
          "func",
          `${this.pr("funcPr")}${this.el("fName", this.run(x.name, this.look.name))}${e(x.e)}`,
        );
      case "accent":
        return this.el("acc", `${this.pr("accPr", this.val("chr", x.chr))}${e(x.e)}`);
      case "bar":
        return this.el("bar", `${this.pr("barPr", this.val("pos", "top"))}${e(x.e)}`);
      case "box":
        return this.el("borderBox", `${this.pr("borderBoxPr")}${e(x.e)}`);
      case "group": {
        const top = ABOVE.has(x.chr) ? `${this.val("pos", "top")}${this.val("vertJc", "bot")}` : "";
        return this.el(
          "groupChr",
          `${this.pr("groupChrPr", `${this.val("chr", x.chr)}${top}`)}${e(x.e)}`,
        );
      }
      case "limit": {
        const kind = x.low ? "limLow" : "limUpp";
        return this.el(kind, `${this.pr(`${kind}Pr`)}${e(x.e)}${this.el("lim", this.seq(x.lim))}`);
      }
      case "matrix": {
        const cols = x.rows[0]?.length ?? 0;
        const mcs = this.el(
          "mcs",
          this.el(
            "mc",
            this.el("mcPr", `${this.val("count", `${cols}`)}${this.val("mcJc", "center")}`),
          ),
        );
        const rows = x.rows.map((r) => this.el("mr", r.map(e).join(""))).join("");
        return this.el("m", `${this.pr("mPr", mcs)}${rows}`);
      }
      case "array":
        return this.el("eqArr", `${this.pr("eqArrPr")}${x.rows.map(e).join("")}`);
    }
  }
}

/** The math elements a parsed form writes, the content of an m:oMath. */
export const mathXml = (seq: MathSeq, look: MathLook): string => new Writer(look).seq(seq);
