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