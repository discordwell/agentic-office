// Chinese, Japanese and Korean words on a slide are measured as any other: such a letter is an em wide in every face,
// and a line of Chinese or Japanese may break between any two of them, so new cards, tables and boxes of them are taken,
// a table's columns hold their short words side by side, and words that run past their box are told.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const HEAD = '# slide · layout "Title and Content"\ntitle: ';
const cards = (title: string, all: readonly (readonly [string, string])[]): string =>
  [`${HEAD}${title}`, "content: pieces · row", ...all.flatMap(([h, t]) => [`  - heading: ${h}`, `    text: ${t}`])].join("\n");
const table = (title: string, rows: readonly (readonly string[])[]): string =>
  [`${HEAD}${title}`, "content:", ...rows.map((r) => `  | ${r.join(" | ")} |`)].join("\n");

const SCRIPTS: readonly (readonly [string, string, readonly (readonly [string, string])[]])[] = [
  ["Chinese", "夏季码头报告", [["上午班次", "渡船在九点离开码头，十点半到达对岸。"], ["夜间停靠", "夜间不开船，船只停在北侧船坞，由值班员巡查。"]]],
  ["Japanese", "夏の桟橋報告", [["午前の便", "渡し船は九時に桟橋を出て、対岸へ着きます。"], ["夜の係留", "夜は船を出しません。北側のドックに泊めます。"]]],
  ["Korean", "여름 부두 보고서", [["오전 운항", "나룻배는 아홉 시에 부두를 떠납니다."], ["야간 정박", "밤에는 배를 띄우지 않고 북쪽에 묶습니다."]]],
  ["a line of two scripts", "Quay 夏季报告", [["Morning 班次", "Ferry 1号在9:00离开Quay A，票价12.50元。"], ["Night 停靠", "22:00以后不开船，船只停在North Dock。"]]],
];

describe("new cards on a slide", () => {
  it.each(SCRIPTS)("hold words in %s", async (_, title, all) => {
    const { file, saved } = await newDeck(cards(title, all));
    expect(saved).not.toContain("cannot be measured");
    expect(saved).toContain("2 pieces composed on the slide");
    for (const [heading] of all) expect(slideXml(file, 2)).toContain(`<a:t>${heading}</a:t>`);
  });
});

/** Each column's room for words in points, the cells' sides taken off, and the size of the cells' words. */
function columns(xml: string): { readonly room: number[]; readonly pt: number } {
  const room = [...xml.matchAll(/<a:gridCol w="(\d+)"/gu)].map((m) => Number(m[1]) / 12_700 - 14.4);
  const sizes = [...xml.matchAll(/<a:tc>.*?<a:rPr[^>]* sz="(\d+)"/gu)].map((m) => Number(m[1]) / 100);
  return { room, pt: Math.max(18, ...sizes) };
}

describe("a new table's columns", () => {
  it.each([
    ["Chinese", [["船名", "停靠时间", "Notes"], ["白鹭", "四月至九月", "Call the watch room by radio before you come in, and put the rain cover on in winter"]]],
    ["Japanese", [["船名", "注意"], ["海燕", "入港の前に無線で当番室へ連絡してください"]]],
  ])("keep the short words of %s on one line", async (_, rows) => {
    const { file, saved } = await newDeck(table("船", rows));
    expect(saved).not.toContain("Not written");
    const { room, pt } = columns(slideXml(file, 2));
    rows[0]?.slice(0, -1).forEach((head, k) => expect(room[k]).toBeGreaterThanOrEqual(head.length * pt));
  });
});

it("Chinese words that run past their box are told with the height they need", async () => {
  const lines = Array.from({ length: 14 }, (_, i) => `  - 第${i + 1}条：渡船在九点离开码头，十点半到达对岸，途中经过灯塔和两座小岛，请提前到码头。`);
  const { saved } = await newDeck([`${HEAD}夏季码头报告`, "content:", ...lines].join("\n"));
  expect(saved).toMatch(/needs \d+\.\d+ in/u);
});
