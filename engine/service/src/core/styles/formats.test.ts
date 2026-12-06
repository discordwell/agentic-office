// One table per computed number format: the values 1 to 30, 99, 100 and 1,000, and each end of the format's range,
// with expected labels written from the source formats.ts cites for that format, never computed here.
// ECMA-376 Part 1 17.18.59 names each format; Unicode's code charts give the enclosed and full-width forms; Unicode
// CLDR's English rules give the words and the ordinal suffixes.
import { describe, expect, test } from "vitest";
import { COMPUTED_FORMATS, formatNumber } from "./formats.ts";

const VALUES = [...Array.from({ length: 30 }, (_, i) => i + 1), 99, 100, 1000];
const split = (s: string): string[] => s.split(" ");
const plain = (from: number, to: number, f: (n: number) => string): string[] =>
  Array.from({ length: to - from + 1 }, (_, i) => f(from + i));

/** Labels for VALUES in order, then each end of the range: [value, label or null]. */
const TABLES: Readonly<
  Record<string, { labels: readonly string[]; ends: readonly [number, string | null][] }>
> = {
  decimal: {
    labels: [...plain(1, 30, String), "99", "100", "1000"],
    ends: [
      [0, "0"],
      [-1, null],
    ],
  },
  decimalHalfWidth: {
    labels: [...plain(1, 30, String), "99", "100", "1000"],
    ends: [
      [0, "0"],
      [-1, null],
    ],
  },
  decimalFullWidth: {
    labels: split(
      "１ ２ ３ ４ ５ ６ ７ ８ ９ １０ １１ １２ １３ １４ １５ １６ １７ １８ １９ ２０ ２１ ２２ ２３ ２４ ２５ ２６ ２７ ２８ ２９ ３０ ９９ １００ １０００",
    ),
    ends: [
      [0, "０"],
      [-1, null],
    ],
  },
  decimalFullWidth2: {
    labels: split(
      "１ ２ ３ ４ ５ ６ ７ ８ ９ １０ １１ １２ １３ １４ １５ １６ １７ １８ １９ ２０ ２１ ２２ ２３ ２４ ２５ ２６ ２７ ２８ ２９ ３０ ９９ １００ １０００",
    ),
    ends: [
      [0, "０"],
      [-1, null],
    ],
  },
  decimalZero: {
    labels: [...split("01 02 03 04 05 06 07 08 09"), ...plain(10, 30, String), "99", "100", "1000"],
    ends: [
      [0, "0"],
      [-1, null],
    ],
  },
  upperRoman: {
    labels: split(
      "I II III IV V VI VII VIII IX X XI XII XIII XIV XV XVI XVII XVIII XIX XX XXI XXII XXIII XXIV XXV XXVI XXVII XXVIII XXIX XXX XCIX C M",
    ),
    ends: [
      [3999, "MMMCMXCIX"],
      [0, null],
      [4000, null],
    ],
  },
  lowerRoman: {
    labels: split(
      "i ii iii iv v vi vii viii ix x xi xii xiii xiv xv xvi xvii xviii xix xx xxi xxii xxiii xxiv xxv xxvi xxvii xxviii xxix xxx xcix c m",
    ),
    ends: [
      [3999, "mmmcmxcix"],
      [0, null],
      [4000, null],
    ],
  },
  upperLetter: {
    labels: split(
      `A B C D E F G H I J K L M N O P Q R S T U V W X Y Z AA BB CC DD UUUU VVVV ${"L".repeat(39)}`,
    ),
    ends: [[0, null]],
  },
  lowerLetter: {
    labels: split(
      `a b c d e f g h i j k l m n o p q r s t u v w x y z aa bb cc dd uuuu vvvv ${"l".repeat(39)}`,
    ),
    ends: [[0, null]],
  },
  decimalEnclosedCircle: {
    labels: [
      ...split("① ② ③ ④ ⑤ ⑥ ⑦ ⑧ ⑨ ⑩ ⑪ ⑫ ⑬ ⑭ ⑮ ⑯ ⑰ ⑱ ⑲ ⑳"),
      ...plain(21, 30, String),
      "99",
      "100",
      "1000",
    ],
    ends: [[0, null]],
  },
  decimalEnclosedCircleChinese: {
    labels: [
      ...split("① ② ③ ④ ⑤ ⑥ ⑦ ⑧ ⑨ ⑩ ⑪ ⑫ ⑬ ⑭ ⑮ ⑯ ⑰ ⑱ ⑲ ⑳"),
      ...plain(21, 30, String),
      "99",
      "100",
      "1000",
    ],
    ends: [[0, null]],
  },
  decimalEnclosedParen: {
    labels: [
      ...split("⑴ ⑵ ⑶ ⑷ ⑸ ⑹ ⑺ ⑻ ⑼ ⑽ ⑾ ⑿ ⒀ ⒁ ⒂ ⒃ ⒄ ⒅ ⒆ ⒇"),
      ...plain(21, 30, (n) => `(${n})`),
      "(99)",
      "(100)",
      "(1000)",
    ],
    ends: [[0, null]],
  },
  decimalEnclosedFullstop: {
    labels: [
      ...split("⒈ ⒉ ⒊ ⒋ ⒌ ⒍ ⒎ ⒏ ⒐ ⒑ ⒒ ⒓ ⒔ ⒕ ⒖ ⒗ ⒘ ⒙ ⒚ ⒛"),
      ...plain(21, 30, (n) => `${n}.`),
      "99.",
      "100.",
      "1000.",
    ],
    ends: [[0, null]],
  },
  ordinal: {
    labels: split(
      "1st 2nd 3rd 4th 5th 6th 7th 8th 9th 10th 11th 12th 13th 14th 15th 16th 17th 18th 19th 20th 21st 22nd 23rd 24th 25th 26th 27th 28th 29th 30th 99th 100th 1000th",
    ),
    ends: [
      [0, null],
      [111, "111th"],
      [112, "112th"],
      [113, "113th"],
      [101, "101st"],
    ],
  },
  cardinalText: {
    labels: [
      ...split(
        "One Two Three Four Five Six Seven Eight Nine Ten Eleven Twelve Thirteen Fourteen Fifteen Sixteen Seventeen Eighteen Nineteen Twenty Twenty-one Twenty-two Twenty-three Twenty-four Twenty-five Twenty-six Twenty-seven Twenty-eight Twenty-nine Thirty Ninety-nine",
      ),
      "One hundred",
      "One thousand",
    ],
    ends: [
      [0, "Zero"],
      [101, "One hundred one"],
      [1_100, "One thousand one hundred"],
      [
        999_999_999_999_999,
        "Nine hundred ninety-nine trillion nine hundred ninety-nine billion nine hundred ninety-nine million nine hundred ninety-nine thousand nine hundred ninety-nine",
      ],
      [1e15, null],
      [-1, null],
    ],
  },
  ordinalText: {
    labels: [
      ...split(
        "First Second Third Fourth Fifth Sixth Seventh Eighth Ninth Tenth Eleventh Twelfth Thirteenth Fourteenth Fifteenth Sixteenth Seventeenth Eighteenth Nineteenth Twentieth Twenty-first Twenty-second Twenty-third Twenty-fourth Twenty-fifth Twenty-sixth Twenty-seventh Twenty-eighth Twenty-ninth Thirtieth Ninety-ninth",
      ),
      "One hundredth",
      "One thousandth",
    ],
    ends: [
      [0, "Zeroth"],
      [101, "One hundred first"],
      [
        999_999_999_999_999,
        "Nine hundred ninety-nine trillion nine hundred ninety-nine billion nine hundred ninety-nine million nine hundred ninety-nine thousand nine hundred ninety-ninth",
      ],
      [1e15, null],
    ],
  },
  none: { labels: VALUES.map(() => ""), ends: [] },
};

describe("number formats", () => {
  test("every computed format but bullet has a table here", () => {
    expect(COMPUTED_FORMATS.filter((f) => f !== "bullet").sort()).toEqual(
      Object.keys(TABLES).sort(),
    );
  });

  test.each(Object.entries(TABLES))(
    "%s gives the cited labels for 1 to 30, 99, 100, 1,000 and its ends",
    (fmt, t) => {
      expect(VALUES.map((n) => formatNumber(fmt, n, "en-US"))).toEqual(t.labels);
      for (const [n, label] of t.ends)
        expect([n, formatNumber(fmt, n, "en-US")]).toEqual([n, label]);
    },
  );

  test("a format whose label is words is computed for English only", () => {
    expect(formatNumber("cardinalText", 3, "en-GB")).toBe("Three");
    expect(formatNumber("cardinalText", 3, "fr-FR")).toBeNull();
    expect(formatNumber("ordinal", 3, null)).toBeNull();
    expect(formatNumber("decimal", 3, "fr-FR")).toBe("3");
  });

  test("a format no public source defines is not computed", () => {
    for (const fmt of [
      "chicago",
      "hex",
      "russianLower",
      "japaneseCounting",
      "dollarText",
      "custom",
    ])
      expect(formatNumber(fmt, 1, "en-US")).toBeNull();
  });
});
