import { test, expect } from "vitest";
import {
    JackknifeConfidenceInterval,
    BootstrapConfidenceInterval,
    PassingBablokRegression,
    DemingRegression,
    WeightedDemingRegression,
    DEFAULT_ERROR_RATIO,
} from "../src/regression";

import {quantiles as qtile } from "jstat-esm";

const x = [10377.5, 4056, 2654, 4747, 1459.5, 5880, 3871, 2461, 1802, 1607.5,
    4329, 7911.5, 1798.5, 6504, 9506.5, 4781, 2122, 17859, 7064, 963.5,
    408.5, 5623, 4923.5, 2745, 1738.5, 7057, 3001.5, 895.5, 12155.5, 1290.5,
    943, 11312.5, 2700, 3561, 1711, 1006, 1180.5, 9007, 4438, 3606];

const y = [10741.5, 3848.5, 2655.5, 5190.5, 1554.5, 6025, 3861.5, 2533.5, 1858, 1636,
    4341.5, 8185, 1753.5, 6793, 9056, 4724.5, 2133.5, 16576.5, 7106.5, 986.5,
    481, 5603, 5046, 2799.5, 1721.5, 7547.5, 3009.5, 986.5, 11712, 1416,
    998.5, 11698.5, 2829, 3776.5, 1899, 1042, 1616, 9380.5, 4332.5, 3308.5];

const y2 = x.map(v => 5 + (2 * v));

function getBootstrapSamples(x: number[], y: number[]): { x: number[]; y: number[] } {
    const sx = new Array<number>(x.length);
    const sy = new Array<number>(y.length);
    for (let i = 0; i < x.length; i++) {
        let index = Math.floor(Math.random() * x.length);
        sx[i] = x[index];
        sy[i] = y[index];
    }
    return {
        x: sx,
        y: sy,
    };
}

test("getBootstrapSample", () => {
    let x = [...Array(30).keys()];
    let y = [...Array(30).keys()];
    let s = getBootstrapSamples(x,y);
    let counts = new Array(30).fill(0);

    expect(s.x.length).toBe(x.length);

    for (let i = 0; i < 10000; i++) {
        let s = getBootstrapSamples(x,y);
        for (let j=0;j<s.x.length;j++) {
            counts[s.x[j]] = counts[s.x[j]] + 1;
        }
    }
    for (let i=0; i < counts.length; i++) {
        expect(counts[i]).toBeGreaterThan(9500);
        expect(counts[i]).toBeLessThan(10500);
    }
});

test("Deming Known Slope Intercept", () => {
    // Slope 1, Intercept 0
    const regression = new DemingRegression();
    const reg = regression.calculate(x, x);
    expect(reg.slope).toBeCloseTo(1, 6);
    expect(reg.intercept).toBeCloseTo(0, 6);
    // Slope 2, Intercept 5
    const reg2 = regression.calculate(x, y2);
    expect(reg2.slope).toBeCloseTo(2, 6);
    expect(reg2.intercept).toBeCloseTo(5, 6);
});

test("Weighted Deming Known Slope Intercept", () => {
    // Slope 1, Intercept 0
    const regression = new WeightedDemingRegression();
    const reg = regression.calculate(x, x);
    expect(reg.slope).toBeCloseTo(1, 6);
    expect(reg.intercept).toBeCloseTo(0, 6);
    // Slope 2, Intercept 5
    const reg2 = regression.calculate(x, y2);
    expect(reg2.slope).toBeCloseTo(2, 6);
    expect(reg2.intercept).toBeCloseTo(5, 6);
});

test("Passing Bablok Known Slope Intercept", () => {
    // Slope 1, Intercept 0
    const regression = new PassingBablokRegression();
    const reg = regression.calculate(x, x);
    expect(reg.slope).toBeCloseTo(1, 6);
    expect(reg.intercept).toBeCloseTo(0, 6);
    // Slope 2, Intercept 5
    const reg2 = regression.calculate(x, y2);
    expect(reg2.slope).toBeCloseTo(2, 6);
    expect(reg2.intercept).toBeCloseTo(5, 6);
});

test("Deming Jackknife CI", () => {
    const errorRatio = 1;
    const regression = new DemingRegression(errorRatio);
    const ciObj = new JackknifeConfidenceInterval(x, y, regression);
    const ci = ciObj.calculate();
    expect(ci.intercept).toBeCloseTo(171.3, 1);
    expect(ci.slope).toBeCloseTo(0.9716, 4);
    expect(ci.interceptLCL).toBeCloseTo(-70.63, 2);
    expect(ci.interceptUCL).toBeCloseTo(413.23, 2);
    expect(ci.slopeLCL).toBeCloseTo(0.9010, 4);
    expect(ci.slopeUCL).toBeCloseTo(1.0421, 4);
});

test("Deming Jackknife CI Unequal Variance", () => {
    const errorRatio = 0.5;
    const regression = new DemingRegression(errorRatio);
    const ciObj = new JackknifeConfidenceInterval(x, y, regression);
    const ci = ciObj.calculate();
    expect(ci.intercept).toBeCloseTo(175.436, 1);
    expect(ci.slope).toBeCloseTo(0.97067, 4);
    expect(ci.interceptLCL).toBeCloseTo(-68.1636, 2);
    expect(ci.interceptUCL).toBeCloseTo(419.035, 2);
    expect(ci.slopeLCL).toBeCloseTo(0.89991, 4);
    expect(ci.slopeUCL).toBeCloseTo(1.04142, 4);
});

test("Jackknife CI too small", () => {
    const x0 = [1, 2];
    const y0 = [1, 2];
    const regression = new DemingRegression();
    const ciObj = new JackknifeConfidenceInterval(x0, y0, regression);
    expect(() => ciObj.calculate()).toThrow("Sample size");
});

test("Deming Errors", () => {
    let regression = new DemingRegression(-1);
    expect(() => regression.calculate(x, y)).toThrow("must be a positive number"); //error ration must be positive
    regression = new DemingRegression(1.0);
    let y0 = y.slice(0, y.length - 1);
    expect(() => regression.calculate(x, y0)).toThrow("length"); //arrays must be of equal length
    y0 = y0.concat(-5);
    expect(() => regression.calculate(x, y0)).toThrow("negative"); //arrays must not contain negative values
});

test("Weighted Deming Errors", () => {
    let regression = new WeightedDemingRegression(-1);
    expect(() => regression.calculate(x, y)).toThrow("must be a positive number"); //error ration must be positive
    regression = new WeightedDemingRegression(1.0);
    let y0 = y.slice(0, y.length - 1);
    expect(() => regression.calculate(x, y0)).toThrow("length"); //arrays must be of equal length
    y0 = y0.concat(-5);
    expect(() => regression.calculate(x, y0)).toThrow("negative"); //arrays must not contain negative values
    regression = new WeightedDemingRegression(1.0, 0, 0);
    expect(() => regression.calculate(x, y0)).toThrow("iterations must be a positive number");
    regression = new WeightedDemingRegression(1.0, 30, 0);
    expect(() => regression.calculate(x, y0)).toThrow("Threshold must be a positive number");
});

test("Passing Bablok Regression", () => {
    let regression = new PassingBablokRegression();
    let reg = regression.calculate(x, y);
    console.log(reg);
    // expected output from R mcr package version 1.3.3.1
    expect(reg.slope).toBeCloseTo(0.9987917, 4);
    expect(reg.intercept).toBeCloseTo(57.2280851, 3);
    expect(reg.slopeLCL).toBeCloseTo(0.9710559, 4);
    expect(reg.slopeUCL).toBeCloseTo(1.027696, 4);
    expect(reg.interceptLCL).toBeCloseTo(-8.774619, 3);
    expect(reg.interceptUCL).toBeCloseTo(125.435582, 3);
});

test("Passing Bablok Regression odd number of points", () => {
    let regression = new PassingBablokRegression();
    let p = x.slice(0, x.length - 1);
    //console.log(`p.length: ${p.length}`);
    let q = y.slice(0, y.length-1);
    let reg = regression.calculate(p, q);
    //console.log(reg);
    // expected output from R mcr package version 1.3.3.1
    expect(reg.slope).toBeCloseTo(0.9994451, 4);
    expect(reg.intercept).toBeCloseTo(56.0233074, 3);
    expect(reg.slopeLCL).toBeCloseTo(0.9727315, 4);
    expect(reg.slopeUCL).toBeCloseTo(1.027666, 4);
    expect(reg.interceptLCL).toBeCloseTo(-3.6560369, 3);
    expect(reg.interceptUCL).toBeCloseTo(129.351904, 3);
});

test("Weighted Deming Regression with jackknife confidence interval", () => {
    let regression = new WeightedDemingRegression();
    let reg = regression.calculate(x, y);
    let ci = new JackknifeConfidenceInterval(x, y, regression);
    let ciRes = ci.calculate();
    //console.log(ciRes);
    // expected output from R mcr package version 1.3.3.1
    expect(ciRes.slope).toBeCloseTo(0.9949122, 4); // output from R mcr package
    expect(ciRes.intercept).toBeCloseTo(80.3878188, 3);
    expect(ciRes.slopeLCL).toBeCloseTo(0.9751623, 4);
    expect(ciRes.slopeUCL).toBeCloseTo(1.014662, 4);
    expect(ciRes.interceptLCL).toBeCloseTo(44.8202707, 3);
    expect(ciRes.interceptUCL).toBeCloseTo(115.955367, 3);
    expect(ciRes.slopeSE).toBeCloseTo(0.009755964, 5);
    expect(ciRes.interceptSE).toBeCloseTo(17.569477709, 3);
});

test("Bootstrap CI for Passing-Bablok Regression", () => {
    let regression = new PassingBablokRegression();
    let ci = new BootstrapConfidenceInterval(x, y, regression, 10000, 0.05);
    let reg = ci.calculate();
    expect(reg.slope).toBeCloseTo(0.9987917, 4);
    expect(reg.intercept).toBeCloseTo(57.2280851, 3);
    expect(reg.slopeLCL).toBeCloseTo(0.9623, 2);
    expect(reg.slopeUCL).toBeCloseTo(1.0283, 2);
    //console.log(reg)
    expect(reg.interceptLCL).toBeGreaterThan(-8.5);
    expect(reg.interceptLCL).toBeLessThan(-6.0);
    expect(reg.interceptUCL).toBeGreaterThan(125);
    expect(reg.interceptUCL).toBeLessThan(135);
});
