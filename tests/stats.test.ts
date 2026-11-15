import { test, expect } from "vitest";

import { quantile } from "../src/stats";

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