// Class ids for the life of a session: a fresh read numbers classes by first use in tab order, so a write that
// fills a cell above the others would renumber every class the model read. Each new draft takes its classes' ids
// from a draft the model read, matched by what the class looks like; a new class takes the next id. A `style`
// named in draft `base` then names the same class in every later draft.
import type { StyleClassId, XfIndex } from "@agentic-office/types";
import { looksOf } from "../../core/sml/classes.ts";
import type { StyleClass, StyleTable, WorkbookModel, XfModel } from "../../core/sml/index.ts";

const looks = (c: StyleClass): string =>
  JSON.stringify([c.label, c.numberFormat.code, c.font, c.fill, c.border, c.align]);
const idNumber = (id: StyleClassId): number => Number(id.slice(1));

function tableOf(styles: StyleTable, idOf: ReadonlyMap<StyleClassId, StyleClassId>): StyleTable {
  const renamed = (id: StyleClassId): StyleClassId => idOf.get(id) ?? id;
  const classes = styles.classes
    .map((c) => ({ ...c, id: renamed(c.id) }))
    .sort((a, b) => idNumber(a.id) - idNumber(b.id));
  const xfs: XfModel[] = styles.xfs.map((x) => ({ ...x, class: renamed(x.class) }));
  const byId = new Map(classes.map((c) => [c.id, c]));
  const xf = (index: XfIndex): XfModel | undefined => xfs[index] ?? xfs[0];
  return {
    classes,
    xfs,
    numFmts: styles.numFmts,
    cellStyles: styles.cellStyles,
    dxfs: styles.dxfs,
    theme: styles.theme,
    xf,
    classOf: (index) => {
      const x = xf(index);
      return x === undefined ? undefined : byId.get(x.class);
    },
  };
}

/** The model with each class numbered as `ref` numbers the class that looks the same; the model itself when it is. */
export function numberedAs(model: WorkbookModel, ref: StyleTable): WorkbookModel {
  if (model.styles === ref) return model;
  const known = new Map(ref.classes.map((c) => [looks(c), c.id]));
  let last = Math.max(0, ...ref.classes.map((c) => idNumber(c.id)));
  const taken = new Set<StyleClassId>();
  const idOf = new Map<StyleClassId, StyleClassId>();
  for (const c of model.styles.classes) {
    const was = known.get(looks(c));
    const id = was !== undefined && !taken.has(was) ? was : (`S${++last}` as StyleClassId);
    taken.add(id);
    idOf.set(c.id, id);
  }
  if ([...idOf].every(([from, to]) => from === to)) return model;
  return { ...model, styles: tableOf(model.styles, idOf) };
}

/** What a class looks like in words: its named style, then "$#,##0", "bold", "blue font"; [] for none. */
export function classLooks(model: WorkbookModel, style: StyleClassId): string[] {
  const c = model.styles.classes.find((x) => x.id === style);
  if (c === undefined) return [];
  const named = model.styles.xf(c.xfs[0] ?? (0 as XfIndex))?.style ?? null;
  return [...(named === null ? [] : [named]), ...looksOf({ ...c, code: c.numberFormat.code })];
}
