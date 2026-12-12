/**
 * General Statistical Tools
 *
 */

/**
 * Calculate the q th quantile for the given probabilities.
 * Performs linear interpolation if quantiles occur between
 * ranked values.
 *
 * Created this routine initially but now replace with
 * jstat quantiles for consistency.
 *
 * @author Douglas Chesher
 *
 * @param arr must be an array of numeric values
 * @param probs is an array of probabilities ranging from 0 to 1
 * @returns array of quantiles
 */
export function quantile(arr: number[], probs: number[]): number[] {
  if (!Array.isArray(arr) || arr.length === 0) {
    return []; // Handle empty or invalid input
  }

  for (let q of probs) {
    if (q < 0 || q > 1) {
      throw new RangeError(`Quantiles must be between 0 and 1. q=${q}`);
    }
  }

  const sortedArr = [...arr].sort((a, b) => a - b); // Create a sorted copy
  const n = sortedArr.length;
  const quantiles = new Array<number>(probs.length);

  let getQuantile = function (sortedArr: number[], n: number, p: number): number {
    if (p === 1) {
      return sortedArr[n - 1]; // Maximum value
    }
    if (p === 0) {
      return sortedArr[0]; // Minimum value
    }

    const index = (n - 1) * p;
    const lowerIndex = Math.floor(index);
    const upperIndex = Math.ceil(index);

    // Interpolate the value if the index is not an integer.
    if (lowerIndex === upperIndex) {
      return sortedArr[lowerIndex]; // Exact match
    } else {
      // Linear interpolation
      const lowerValue = sortedArr[lowerIndex];
      const upperValue = sortedArr[upperIndex];
      return lowerValue + (upperValue - lowerValue) * (index - lowerIndex);
    }
  };

  for (let i = 0; i < probs.length; i++) {
    quantiles[i] = getQuantile(sortedArr, n, probs[i]);
  }

  return quantiles;
} //quantile

export function areArraysIdenticalOrdered(arr1: number[], arr2: number[]): boolean {
  if (arr1.length !== arr2.length) return false;
  return arr1.every((val, index) => val === arr2[index]);
}

/* Interface for the input data
 */
export interface InputData {
  means: number[];
  x1: number[];
  x2: number[];
  devsq: number[];
  sd: number;
  cv: number;
  size: number;
  mean: number;
  rows_imported: number[];
}

/*
 * Read data from the excel range and copy to an array. If there is more than one column
 * then calculate the mean.
 */
export function processRangeData(
  range: Pick<Excel.Range, "rowCount" | "columnCount" | "values">
): InputData {
  let means: number[] = [];
  let size = 0;

  // Validate the range data
  if (range === null || range === undefined) {
    throw new Error("Range is null or undefined");
  }
  if (range.rowCount === 0 || range.columnCount === 0) {
    throw new Error("Range is empty");
  }
  if (range.columnCount > 2) {
    throw new Error("Range has more than two columns");
  }
  let x1: number[] = [];
  let x2: number[] = [];
  let devsq: number[] = [];
  let sd = 0;
  let cv = 0;
  let mean = 0;
  let rows_imported: number[] = [];

  // If the range has two columns then we calculate assuming analysis was done in replicates
  if (range.columnCount === 2) {
    // Process two columns
    for (let i = 0; i < range.rowCount; i++) {
      // for (let j = 0; j < range.columnCount; j++) {
      //   const value = range.values[i][j];
      //   if (typeof value === "number" && !Number.isFinite(value)) {
      //     throw new RangeError(`Range contains a non-finite number at row ${i + 1}, column ${j + 1}.`);
      //   }
      // }
      //console.log(i, typeof range.values[i][0], typeof range.values[i][1]);
      //One or other values in the range is not numeric.
      if (
        (typeof range.values[i][0] === "number" && typeof range.values[i][1] !== "number") ||
        (typeof range.values[i][0] !== "number" && typeof range.values[i][1] === "number")
      ) {
        throw new RangeError(`Row ${i + 1} must contain ${range.columnCount} values`);
      }
      // Both values are numeric
      if (typeof range.values[i][0] === "number" && typeof range.values[i][1] === "number") {
        // Test not NaN
        if (!Number.isFinite(range.values[i][0]) || !Number.isFinite(range.values[i][1])) {
          throw new RangeError(`Row ${i + 1} must contain ${range.columnCount} values`);
        }
        x1.push(range.values[i][0]);
        x2.push(range.values[i][1]);
        // Calculate sum of squares of deviations
        devsq.push(
          Math.pow(range.values[i][0] - (range.values[i][1] + range.values[i][0]) / 2, 2) +
            Math.pow(range.values[i][1] - (range.values[i][0] + range.values[i][1]) / 2, 2)
        );
        // Calculate means for each pair
        means.push((range.values[i][0] + range.values[i][1]) / 2);
        rows_imported.push(i);
        size++;
      }
    }
  } else if (range.columnCount === 1) {
    // Process single column
    for (let i = 0; i < range.rowCount; i++) {
      // const value = range.values[i][0];
      // if (typeof value === "number" && !Number.isFinite(value)) {
      //   throw new RangeError(`Range contains a non-finite number at row ${i + 1}, column 1.`);
      // }
      if (typeof range.values[i][0] === "number") {
        if (!Number.isFinite(range.values[i][0])) {
          throw new RangeError(`Row ${i + 1} must contain a finite number.`);
        }
        x1.push(range.values[i][0]);
        means.push(range.values[i][0]);
        rows_imported.push(i);
        size++;
      }
    }
  }
  if (size < 2) {
    throw new RangeError("At least two numeric observations are required.");
  }
  if (range.columnCount === 2) {
    // Calculate standard deviation and coefficient of variation of the replicates.
    sd = Math.sqrt(devsq.reduce((a, b) => a + b, 0) / (size - 1));
    mean = means.reduce((a, b) => a + b, 0) / size;
    cv = sd / mean;
  } else {
    mean = means.reduce((a, b) => a + b, 0) / size;
  }
  return {
    means: means,
    x1: x1,
    x2: x2,
    devsq: devsq,
    sd: sd,
    cv: cv,
    size: size,
    mean: mean,
    rows_imported: rows_imported,
  };
}
