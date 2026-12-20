// styles.md after a partial save: the rendering's lines, with each style line the save did not write put back as the
// agent wrote it, on its style's line even where the rendering gives that line another marker.
import { ROW, rowsOf, type Row } from "./styles.ts";

/** The rendering's styles.md, each style line the save did not write (`unsaved`, by line) put back as the agent wrote
 * it in place of its style's line. */
export function keptStyles(rendered: string, agent: string, unsaved: ReadonlySet<number>): string {
  const mine = rowsOf(agent).filter((r) => unsaved.has(r.line));
  if (mine.length === 0) return rendered;
  const lines = rendered.split("\n");
  const rows = rowsOf(rendered);
  const placed = new Set<Row>();
  for (const r of rows) {
    const m = mine.find((x) => x.key === r.key && x.style === r.style);
    if (m !== undefined) {
      lines[r.line - 1] = m.text;
      placed.add(m);
    }
  }
  // A line whose marker the rendering gives another style now goes on its style's line, under that line's marker;
  // one whose style the rendering shows on no line goes after the last style line.
  const added: string[] = [];
  for (const m of mine.filter((x) => !placed.has(x))) {
    const r = rows.find((x) => x.style === m.style && !mine.some((y) => y.key === x.key && y.style === x.style));
    if (r === undefined) added.push(m.text);
    else lines[r.line - 1] = rekeyed(m, r);
  }
  const last = rows.at(-1)?.line ?? 1;
  return [...lines.slice(0, last), ...added, ...lines.slice(last)].join("\n");
}

/** The agent's style line `m` under the marker of the rendered line `r` of its style, its look words as it wrote them. */
function rekeyed(m: Row, r: Row): string {
  const items = (ROW.exec(m.text)?.[2] ?? "").split(" · ");
  const look = (items[0]?.trim() === m.style ? items.slice(1) : items).join(" · ");
  const head = ROW.exec(r.text);
  const prefix = r.text.slice(0, r.text.length - (head?.[2]?.length ?? 0));
  return r.key.startsWith("[") ? `${prefix}${look}` : `${prefix}${m.style} · ${look}`;
}
