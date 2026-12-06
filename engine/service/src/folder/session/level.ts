// Bringing the folder level with a person's version, per block by anchor: a block the agent did not touch takes the
// person's line; one only the agent touched keeps the agent's; one both touched takes the person's, and the agent's
// text is kept as displaced, with both texts and the person. The agent's ↳ lines follow the same rule, and ones a
// person's change put back are told. A block the person added is written in place, and one the person deleted leaves
// the folder. The agent's new lines stay after the line they followed.
import type { FolderBase, FolderFile, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, ToolActor } from "@agentic-office/types";
import { byAnchor, fileText, groupsOf, groupText, type Group } from "./groups.ts";
import type { DisplacedEdit } from "./types.ts";

/** The agent's ↳ lines under a block a person changed, which the person's ↳ lines replaced. */
export interface PutBack {
  readonly anchor: AnchorId;
  readonly at: LineAt;
  readonly yours: readonly string[];
}

export interface Levelled {
  /** Each file of the person's rendering as the folder must read now. */
  readonly files: ReadonlyMap<string, string>;
  readonly displaced: readonly DisplacedEdit[];
  readonly putBack: readonly PutBack[];
}

interface Sides {
  readonly base: ReadonlyMap<AnchorId, Group>;
  readonly agent: ReadonlyMap<AnchorId, Group>;
  readonly person: ReadonlyMap<AnchorId, Group>;
}

const editable = (files: readonly FolderFile[]): FolderFile[] => files.filter((f) => f.editable);
const groupsIn = (files: readonly FolderFile[], text: (f: FolderFile) => string): Group[] =>
  editable(files).flatMap((f) => groupsOf(text(f)));

/** The agent's lines that no base block holds, by the base block they follow; null: before the first. */
function followersOf(agent: readonly Group[], s: Sides): Map<AnchorId | null, Group[]> {
  const out = new Map<AnchorId | null, Group[]>();
  let host: AnchorId | null = null;
  for (const g of agent) {
    const inBase = g.anchor !== null && s.base.has(g.anchor);
    if (inBase && g.anchor !== null && s.person.has(g.anchor)) host = g.anchor;
    else if (!inBase) out.set(host, [...(out.get(host) ?? []), g]);
  }
  return out;
}

const attachText = (g: Group): string => g.attach.map((l) => l.trimEnd()).join("\n");

function touched(a: AnchorId, s: Sides, named: ReadonlySet<AnchorId>) {
  const b = s.base.get(a);
  const mine = s.agent.get(a);
  const theirs = s.person.get(a);
  return {
    agent: b !== undefined && (mine === undefined || groupText(mine) !== groupText(b)),
    attach: b !== undefined && mine !== undefined && attachText(mine) !== attachText(b),
    was: b,
    person:
      b === undefined || theirs === undefined || groupText(theirs) !== groupText(b) || named.has(a),
    mine,
  };
}

/** One block of the person's rendering as the folder shows it, and the agent's text when the person's replaced it. */
function levelled(
  g: Group,
  s: Sides,
  named: ReadonlySet<AnchorId>,
): {
  groups: Group[];
  displaced: { anchor: AnchorId; yours: string; theirs: string } | null;
  putBack: readonly string[];
} {
  const a = g.anchor;
  const t = a === null ? null : touched(a, s, named);
  if (a === null || t === null || (!t.agent && !t.attach))
    return { groups: [g], displaced: null, putBack: [] };
  if (!t.person) {
    const groups =
      t.mine === undefined ? [] : [t.attach ? t.mine : { ...t.mine, attach: g.attach }];
    return { groups, displaced: null, putBack: [] };
  }
  const yours = t.mine === undefined ? "" : groupText(t.mine);
  return {
    groups: [g],
    displaced: t.agent ? { anchor: a, yours, theirs: groupText(g) } : null,
    putBack: (t.mine?.attach ?? []).filter((l) => !(t.was?.attach ?? []).includes(l)),
  };
}

/** Each block the person deleted that the agent had edited: the agent's text, kept as displaced. */
function goneUnder(base: FolderBase, s: Sides, actor: ToolActor): DisplacedEdit[] {
  const out: DisplacedEdit[] = [];
  for (const [a, b] of s.base) {
    const mine = s.agent.get(a);
    if (s.person.has(a) || mine === undefined || groupText(mine) === groupText(b)) continue;
    const at = base.blocks.get(a)?.at ?? { file: "body.md", line: 1 };
    out.push({ anchor: a, yours: groupText(mine), theirs: "", actor, at, reported: false });
  }
  return out;
}

/**
 * The folder levelled with `person`, the head's rendering: `base` is what the folder was compared with, `agent` each
 * file as the agent left it, `named` the line anchors the person's notes name.
 */
export function levelFolder(
  base: FolderBase,
  agent: ReadonlyMap<string, string>,
  person: readonly FolderFile[],
  actor: ToolActor,
  named: ReadonlySet<AnchorId>,
): Levelled {
  const agentGroups = groupsIn(base.files, (f) => agent.get(f.path) ?? f.text);
  const s: Sides = {
    base: byAnchor(groupsIn(base.files, (f) => f.text)),
    agent: byAnchor(agentGroups),
    person: byAnchor(groupsIn(person, (f) => f.text)),
  };
  const follow = followersOf(agentGroups, s);
  const displaced: DisplacedEdit[] = [];
  const putBack: PutBack[] = [];
  const files = new Map<string, string>();
  let lead = follow.get(null) ?? [];
  for (const f of person) {
    if (!f.editable) {
      files.set(f.path, f.text);
      continue;
    }
    const out: Group[] = [...lead];
    lead = [];
    for (const g of groupsOf(f.text)) {
      const line = out.reduce((n, x) => n + x.lines.length + x.attach.length, 0) + 1;
      const kept = levelled(g, s, named);
      out.push(...kept.groups);
      if (kept.displaced !== null)
        displaced.push({ ...kept.displaced, actor, at: { file: f.path, line }, reported: false });
      if (g.anchor !== null && kept.putBack.length > 0)
        putBack.push({ anchor: g.anchor, at: { file: f.path, line }, yours: kept.putBack });
      if (g.anchor !== null) out.push(...(follow.get(g.anchor) ?? []));
    }
    files.set(f.path, fileText(out));
  }
  displaced.push(...goneUnder(base, s, actor));
  return { files, displaced, putBack };
}
