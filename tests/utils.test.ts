import { test, expect, vi } from "vitest";

import { quantile, areArraysIdenticalOrdered, processRangeData, InputData } from "../src/utils";

test("Quantile function", () => {
    let x = [...Array(10000).keys()];
    let probs = [0.025, 0.05, 0.25, 0.5, 0.75, 0.95, 0.975];
    let q1 = quantile(x, probs);
    expect(q1[0]).toBeCloseTo(249.975);
    expect(q1[1]).toBeCloseTo(499.95);
    expect(q1[2]).toBeCloseTo(2499.75);
    expect(q1[3]).toBeCloseTo(4999.5);
    expect(q1[4]).toBeCloseTo(7499.25);
    expect(q1[5]).toBeCloseTo(9499.05);
    expect(q1[6]).toBeCloseTo(9749.025);
});

test("Are arrays identical with same order", () => {
    let arr1 = [1, 2, 3];
    let arr2 = [3, 2, 1];
    let arr3 = [1, 3, 2];
    let arr4 = [1, 2, 3, 4];
    let arr5 = [...arr1];
    expect(areArraysIdenticalOrdered(arr1,arr2)).toBe(false);
    expect(areArraysIdenticalOrdered(arr1,arr3)).toBe(false);
    expect(areArraysIdenticalOrdered(arr1,arr4)).toBe(false);
    expect(areArraysIdenticalOrdered(arr1,arr5)).toBe(true);
});

test("processes numeric observations from a single-column range", () => {
  const result = processRangeData({
    rowCount: 3,
    columnCount: 1,
    values: [[1], [""], [3]],
  });

  expect(result.means).toEqual([1, 3]);
  expect(result.size).toBe(2);
  expect(result.mean).toBe(2);
});

test("calculates replicate statistics from a two-column range", () => {
  const result = processRangeData({
    rowCount: 2,
    columnCount: 2,
    values: [
      [1, 3],
      [2, 4],
    ],
  });

  expect(result.means).toEqual([2, 3]);
  expect(result.size).toBe(2);
  expect(result.sd).toBeCloseTo(2);
  expect(result.cv).toBeCloseTo(0.8);
});

test.each([
  {
    description: "no numeric observations",
    values: [[""], [""]],
  },
  {
    description: "only one numeric observation",
    values: [[1], [""]],
  },
])("rejects a range with $description", ({ values }) => {
  expect(() =>
    processRangeData({
      rowCount: values.length,
      columnCount: 1,
      values,
    })
  ).toThrow("At least two numeric observations are required.");
});

test.each([Number.NaN, Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY])(
  "rejects a non-finite numeric cell (%s)",
  (value) => {
    expect(() =>
      processRangeData({
        rowCount: 2,
        columnCount: 1,
        values: [[1], [value]],
      })
    ).toThrow("must contain");
  }
);

test("rejects a non-finite value in either replicate column", () => {
  expect(() =>
    processRangeData({
      rowCount: 2,
      columnCount: 2,
      values: [
        [1, 2],
        [3, Number.NaN],
      ],
    })
  ).toThrow("must contain");
});


function createMockRange(
  values: any[][],
  overrides: Partial<Record<keyof Excel.Range, unknown>> = {}
): Excel.Range {
  const rowCount = values.length;
  const columnCount = rowCount > 0 ? values[0].length : 0;

  const mock = {
    values,
    text: values.map(row => row.map(v => String(v ?? ""))),
    formulas: values,
    rowCount,
    columnCount,
    cellCount: rowCount * columnCount,
    address: "Sheet1!A1",
    load: vi.fn().mockReturnThis(),   // or vi.fn() for Vitest
    getCell: vi.fn((r: number, c: number) =>
      createMockRange([[values[r]?.[c]]])
    ),
    ...overrides,
  };

  return mock as unknown as Excel.Range;
}

test("Process range data two columns", () => {
    const x = [[0.5, 1.5], [1.5, 2.5], [2.5, 3.5], [3.5, 4.5],];
    const y = [[1.1, 1.1], [2.2, 2.2], [3.3, 3.3], [4.4, 4.4],];
    const xRange = createMockRange(x);
    const yRange = createMockRange(y);
    const xData: InputData = processRangeData(xRange);
    const yData: InputData = processRangeData(yRange);
    expect(xRange.columnCount).toEqual(2);
    expect(yRange.rowCount).toEqual(4);
    expect(areArraysIdenticalOrdered(xData.rows_imported, yData.rows_imported)).toBe(true);
    const expectedMeans = [1, 2, 3, 4];
    const expectedSumDevSq = [0.5, 0.5, 0.5, 0.5];
    //console.log(xData, yData);
    for (let i=0; i < xRange.rowCount; i++) {
        expect(xData.means[i]).toEqual(expectedMeans[i]);
        expect(xData.devsq[i]).toEqual(expectedSumDevSq[i]);
    }
});

test("Process range data one row missing", () => {
    const x = [[0.5, 1.5], ["", ""], [2.5, 3.5], [3.5, 4.5],];
    const y = [[1.1, 1.1], ["", ""], [3.3, 3.3], [4.4, 4.4],];
    const xRange = createMockRange(x);
    const yRange = createMockRange(y);
    const xData: InputData = processRangeData(xRange);
    const yData: InputData = processRangeData(yRange);
    expect(xRange.columnCount).toEqual(2);
    expect(yRange.rowCount).toEqual(4);
    expect(areArraysIdenticalOrdered(xData.rows_imported, yData.rows_imported)).toBe(true);
    expect(xData.size).toEqual(3);
    const expectedMeans = [1, 3, 4];
    const expectedSumDevSq = [0.5, 0.5, 0.5];
    //console.log(xData, yData);
    for (let i=0; i < xRange.rowCount; i++) {
        expect(xData.means[i]).toEqual(expectedMeans[i]);
        expect(xData.devsq[i]).toEqual(expectedSumDevSq[i]);
    }
});

test("Process range data missing one data", () => {
    const x = [[0.5, 1.5], [1.5, ""], [2.5, 3.5], [3.5, 4.5],];
    const xRange = createMockRange(x);
    expect(() => processRangeData(xRange)).toThrow("must contain");
});

test("Process range data missing finite number", () => {
    const x = [[0.5, 1.5], [1.5, NaN], [2.5, 3.5], [3.5, 4.5],];
    const xRange = createMockRange(x);
    expect(() => processRangeData(xRange)).toThrow("must contain");
});

test("Process range data unequal rows with 2 columns", () => {
    const x = [[0.5, 1.5], ["", ""], [2.5, 3.5], [3.5, 4.5],];
    const y = [[1.1, 1.1], [2.2, 2.2], [3.3, 3.3], [4.4, 4.4],];
    const xRange = createMockRange(x);
    const yRange = createMockRange(y);
    const xData: InputData = processRangeData(xRange);
    const yData: InputData = processRangeData(yRange);
    expect(areArraysIdenticalOrdered(xData.rows_imported, yData.rows_imported)).toBe(false);
});

test("Process range data unequal rows with 1 columns", () => {
    const x = [[0.5], [""], [2.5], [3.5],];
    const y = [[1.1], [2.2], [3.3], [4.4],];
    const xRange = createMockRange(x);
    const yRange = createMockRange(y);
    const xData: InputData = processRangeData(xRange);
    const yData: InputData = processRangeData(yRange);
    expect(areArraysIdenticalOrdered(xData.rows_imported, yData.rows_imported)).toBe(false);
});

test("Process range data missing one data", () => {
    const x = [[0.5], [NaN], [2.5], [3.5],];
    const xRange = createMockRange(x);
    expect(() => processRangeData(xRange)).toThrow("finite number");
});