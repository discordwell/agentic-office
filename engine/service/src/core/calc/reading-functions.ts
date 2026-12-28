// What a function does with a text it is handed, for reading-sites.ts. A list that misses a function costs only
// work or a cell left for Excel, never a wrong value: a function in none of them is taken to make text, and a text
// handed to its value argument leaves the cell for Excel to work out.
const words = (s: string): readonly string[] => s.trim().split(/\s+/u);

/** Arguments a function takes as text or as any value, converting nothing: by index, or every one. */
export const KEPT: ReadonlyMap<string, readonly number[] | "all"> = new Map<
  string,
  readonly number[] | "all"
>([
  ...words(`
    LEN LENB TRIM CLEAN UPPER LOWER PROPER EXACT CONCATENATE CODE UNICODE HYPERLINK NUMBERVALUE TYPE ERROR.TYPE T N
    LET ARRAYTOTEXT VALUETOTEXT REGEXTEST REGEXREPLACE ISBLANK ISERR ISERROR ISLOGICAL ISNA ISNONTEXT ISNUMBER ISTEXT
    IF IFS IFERROR IFNA SWITCH COUNTIF COUNTIFS SUMIF SUMIFS AVERAGEIF AVERAGEIFS MAXIFS MINIFS
  `).map((f) => [f, "all"] as const),
  ...words(`
    LEFT RIGHT MID LEFTB RIGHTB MIDB REPT TEXTJOIN INDIRECT CELL VLOOKUP HLOOKUP LOOKUP MATCH XMATCH
  `).map((f) => [f, [0]] as const),
  ...words("FIND SEARCH FINDB SEARCHB TEXTBEFORE TEXTAFTER REGEXEXTRACT").map(
    (f) => [f, [0, 1]] as const,
  ),
  ...words("DATEDIF NETWORKDAYS.INTL WORKDAY.INTL").map((f) => [f, [2]] as const),
  ["SUBSTITUTE", [0, 1, 2]],
  ["REPLACE", [0, 3]],
  ["ADDRESS", [4]],
  ["TEXT", [1]],
  ["FILTER", [2]],
  ["XLOOKUP", [0, 3]],
]);

/** Functions whose every other value argument is a number: Excel reads a text there as arithmetic reads it. */
export const NUMBER_ARGS: ReadonlySet<string> = new Set(
  words(`
    HOUR MINUTE SECOND DAY MONTH YEAR WEEKDAY WEEKNUM ISOWEEKNUM DATE TIME EDATE EOMONTH DAYS DAYS360 DATEDIF
    NETWORKDAYS NETWORKDAYS.INTL WORKDAY WORKDAY.INTL YEARFRAC ROUND ROUNDUP ROUNDDOWN MROUND INT TRUNC MOD ABS SIGN
    SQRT POWER EXP LN LOG LOG10 QUOTIENT CEILING FLOOR CEILING.MATH FLOOR.MATH EVEN ODD FIXED DOLLAR
  `),
);

/**
 * Functions that read a text written or made straight into an argument as arithmetic does, SUM("5"&"0",1) being 51,
 * and pass over one a reference reaches.
 */
export const TOTALS: ReadonlySet<string> = new Set(words("SUM MAX MIN AVERAGE PRODUCT"));
/**
 * Functions that take a text as a number where Excel reads one and pass over it where it reads none: COUNT counts a
 * text written into it only then, and TEXT shows its value as a number only then, else the text. unread: what the
 * engine is handed for a text Excel reads no number in. IronCalc 0.9.1's COUNT counts "5" but not "7:00 pm", and no
 * error; its TEXT gives back every text it is handed.
 */
export const READABLE: ReadonlyMap<string, Readable> = new Map<string, Readable>([
  ["COUNT", { arg: "all", unread: "#VALUE!" }],
  ["TEXT", { arg: 0, unread: null }],
]);
export interface Readable {
  readonly arg: number | "all";
  readonly unread: string | null;
}

/** Functions whose result is a number, a truth value or an error, never a text. */
export const NUMERIC: ReadonlySet<string> = new Set([
  ...NUMBER_ARGS,
  ...words(`
    AND AREAS AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS CODE COLUMN COLUMNS COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS
    DATEVALUE ERROR.TYPE EXACT FALSE FIND FV IRR ISBLANK ISERR ISERROR ISEVEN ISFORMULA ISLOGICAL ISNA ISNONTEXT
    ISNUMBER ISODD ISREF ISTEXT LARGE LEN MATCH MAX MAXA MAXIFS MEDIAN MIN MINA MINIFS N NOT NOW NPER NPV OR
    PERCENTILE PERCENTRANK PI PMT PRODUCT PV QUARTILE RAND RANDBETWEEN RANK RANK.EQ RATE ROW ROWS SEARCH SMALL STDEV
    STDEV.P STDEV.S SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT SUMSQ TIMEVALUE TODAY TRUE TYPE UNICODE VALUE VAR VAR.P VAR.S
    XIRR XMATCH XNPV XOR AGGREGATE NUMBERVALUE SHEET SHEETS SEQUENCE RANDARRAY FREQUENCY MMULT MINVERSE MDETERM MUNIT
    LINEST LOGEST TREND GROWTH SLOPE INTERCEPT CORREL RSQ FORECAST FORECAST.LINEAR GEOMEAN HARMEAN AVEDEV DEVSQ
    PERCENTILE.INC PERCENTILE.EXC QUARTILE.INC QUARTILE.EXC RANK.AVG MODE MODE.SNGL COMBIN PERMUT FACT GCD LCM
    SIN COS TAN ASIN ACOS ATAN ATAN2 SINH COSH TANH RADIANS DEGREES SUMX2MY2 SUMX2PY2 SUMXMY2 BITAND BITOR BITXOR
  `),
]);

/** Functions whose result is one of their arguments, or a cell they reach, as it is: they make no text. */
export const PICKS: ReadonlySet<string> = new Set(
  words(`
    IF IFS IFERROR IFNA CHOOSE SWITCH INDEX VLOOKUP HLOOKUP XLOOKUP LOOKUP OFFSET INDIRECT LET FILTER SORT SORTBY
    UNIQUE TAKE DROP EXPAND WRAPROWS WRAPCOLS CHOOSEROWS CHOOSECOLS TRANSPOSE VSTACK HSTACK TOCOL TOROW SINGLE ANCHORARRAY
  `),
);
