const assert = require("node:assert/strict");
const { test } = require("node:test");
const { createWorkbook, parseTradeLine, parseTradeText, validateTrade } = require("../app.js");

function localDate(text) {
  const [year, month, day] = text.split("-").map(Number);
  return new Date(year, month - 1, day);
}

function tradeLine(dateText) {
  return `【中诚】 174D 012580499 25鄂交投SCP001 2.10 3000 ${dateText} 兴业银行 出给 天弘基金`;
}

// Capture the values handed to SheetJS: date conversion happens before serialization.
global.XLSX = {
  utils: {
    aoa_to_sheet: (rows) => ({ rows }),
    encode_cell: ({ r, c }) => `${r}:${c}`,
    book_new: () => ({ Sheets: {} }),
    book_append_sheet: (book, sheet, name) => { book.Sheets[name] = sheet; },
  },
};

for (const input of ["2026-06-03", "2026/06/03", " 2026/6/3 ", "2028-02-29"]) {
  test(`export preserves the actual date: ${input}`, () => {
    const book = createWorkbook([{ 谈判日: input, 交易日: input }]);
    const values = book.Sheets["Trade Records"].rows[1];
    const expected = input.includes("2028") ? [2028, 2, 29] : [2026, 6, 3];
    for (const value of values.slice(0, 2)) {
      assert.ok(value instanceof Date);
      assert.deepEqual([value.getFullYear(), value.getMonth() + 1, value.getDate()], expected);
    }
  });
}

for (const field of ["谈判日", "交易日"]) {
  for (const input of ["2026-02-30", "2026-02-29", "2026-13-01", "2026/06-03", "not a date"]) {
    test(`export rejects ${field}=${input} and identifies the record`, () => {
      assert.throws(
        () => createWorkbook([{}, { [field]: input }]),
        (error) => error.message.includes(`第 2 条记录的“${field}”日期无效：${input}`),
      );
    });
  }
}

test("unfilled optional dates remain blank", () => {
  const book = createWorkbook([{ 谈判日: "", 交易日: null }]);
  assert.deepEqual(book.Sheets["Trade Records"].rows[1].slice(0, 2), ["", ""]);
});

for (const dateText of ["01.04+0", "1/4+1", "1月4日+0", "0104+0", "104+0", "01.04交易所"]) {
  test(`infer the following year for ${dateText}`, () => {
    const result = parseTradeLine(tradeLine(dateText), localDate("2026-12-31"), "兴业银行");
    assert.equal(result.trade["交易日"], "2027-01-04");
    assert.equal(result.trade["谈判日"], "2026-12-31");
    assert.equal(result.trade["清算速度(0/1)"], /\+1|交易所/.test(dateText) ? "1" : "0");
    assert.deepEqual(result.warnings, ["交易日未注明年份，按最接近谈判日推定为 2027-01-04，请复核"]);
  });
}

test("January reference can infer a December date in the previous year", () => {
  const result = parseTradeLine(tradeLine("12.31+0"), localDate("2027-01-02"), "兴业银行");
  assert.equal(result.trade["交易日"], "2026-12-31");
  assert.match(result.warnings[0], /推定为 2026-12-31/);
});

test("a recent earlier date stays in the same year", () => {
  const result = parseTradeLine(tradeLine("06.01+0"), localDate("2026-06-03"), "兴业银行");
  assert.equal(result.trade["交易日"], "2026-06-01");
  assert.deepEqual(result.warnings, []);
});

for (const dateText of ["2026-01-04+0", "2026/01/04+0"]) {
  test(`explicit year is preserved: ${dateText}`, () => {
    const result = parseTradeLine(tradeLine(dateText), localDate("2026-12-31"), "兴业银行");
    assert.equal(result.trade["交易日"], "2026-01-04");
    assert.deepEqual(result.warnings, []);
  });
}

test("parenthetical trade dates use the same year inference", () => {
  const line = "【利顺】282690.SH(01.04 远) 26建园01 私募债 1.89 5000 兴业银行 出给 宁银理财";
  const result = parseTradeLine(line, localDate("2026-12-31"), "兴业银行");
  assert.equal(result.trade["交易日"], "2027-01-04");
  assert.ok(result.warnings.some((warning) => warning.includes("推定为 2027-01-04")));
});

test("explicit parenthetical year is not inferred", () => {
  const line = "【利顺】282690.SH(2026-01-04 远) 26建园01 私募债 1.89 5000 兴业银行 出给 宁银理财";
  const result = parseTradeLine(line, localDate("2026-12-31"), "兴业银行");
  assert.equal(result.trade["交易日"], "2026-01-04");
  assert.ok(!result.warnings.some((warning) => warning.includes("推定")));
});

test("an impossible month/day is left unrecognized, not rolled into March", () => {
  const result = parseTradeLine(tradeLine("02.30+0"), localDate("2026-12-31"), "兴业银行");
  assert.equal(result.trade["交易日"], "");
  assert.ok(result.warnings.includes("缺少交易日"));
});

test("validateTrade flags invalid dates and accepts valid hyphen or slash dates", () => {
  const base = {
    谈判日: "2026/06/03",
    交易日: "2027-01-04",
    中介: "中诚",
    债券代码: "012580499.IB",
    "面值（万元）": "3000",
    我行方向: "卖出",
    真实交易对手: "天弘基金",
    "清算速度(0/1)": "0",
    "收益率(%)": "2.10",
  };
  assert.deepEqual(validateTrade(base), []);
  for (const field of ["谈判日", "交易日"]) {
    for (const bad of ["2026-02-30", "not a date"]) {
      const issues = validateTrade({ ...base, [field]: bad });
      assert.ok(issues.some((issue) => issue.fields.includes(field) && issue.message === `${field}日期无效`));
    }
  }
});

test("cross-year diagnostics reach the batch results and the exported workbook", () => {
  const result = parseTradeText(tradeLine("01.04+0"), localDate("2026-12-31"), "兴业银行");
  assert.equal(result.diagnostics[0].lineNumber, 1);
  assert.match(result.diagnostics[0].message, /推定为 2027-01-04/);
  const book = createWorkbook(result.trades);
  const exported = book.Sheets["Trade Records"].rows[1][1];
  assert.deepEqual([exported.getFullYear(), exported.getMonth() + 1, exported.getDate()], [2027, 1, 4]);
});
