import { FormulaExecutedStateType } from "@univerjs/engine-formula";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { recalculate, type FormulaRun } from "./recalculate";

type Signal = { start: boolean } | { end: FormulaExecutedStateType };

/**
 * Univer's calculation signals, sent by hand in the order the formula worker sends them. Like
 * Univer's command service, it keeps one listener list and walks that same list while it sends.
 */
class FakeFormula implements FormulaRun {
  requests = 0;
  private readonly heard: Array<(signal: Signal) => void> = [];

  requestCalculation() {
    this.requests += 1;
  }
  calculationStart(callback: (force: boolean) => void) {
    return this.listen((signal) => { if ("start" in signal) callback(signal.start); });
  }
  calculationEnd(callback: (state: FormulaExecutedStateType) => void) {
    return this.listen((signal) => { if ("end" in signal) callback(signal.end); });
  }
  start() {
    this.heard.forEach((listener) => listener({ start: true }));
  }
  end(state: FormulaExecutedStateType) {
    this.heard.forEach((listener) => listener({ end: state }));
  }
  listeners() {
    return this.heard.length;
  }
  private listen(listener: (signal: Signal) => void) {
    this.heard.push(listener);
    return { dispose: () => void this.heard.splice(this.heard.indexOf(listener), 1) };
  }
}

function track(promise: Promise<void>) {
  const seen = { state: "waiting" };
  promise.then(() => { seen.state = "done"; }, (error: Error) => { seen.state = error.message; });
  return async () => {
    await vi.advanceTimersByTimeAsync(0);
    return seen.state;
  };
}

describe("recalculate", () => {
  beforeEach(() => void vi.useFakeTimers());
  afterEach(() => void vi.useRealTimers());

  it("finishes when the calculation it asked for has ended", async () => {
    const formula = new FakeFormula();
    const state = track(recalculate(formula, 1000));
    expect(formula.requests).toBe(1);
    formula.start();
    expect(await state()).toBe("waiting");
    formula.end(FormulaExecutedStateType.SUCCESS);
    expect(await state()).toBe("done");
    expect(formula.listeners()).toBe(0);
  });

  it("does not take the end of an older calculation for its own", async () => {
    const formula = new FakeFormula();
    const state = track(recalculate(formula, 1000));
    formula.end(FormulaExecutedStateType.SUCCESS);
    expect(await state()).toBe("waiting");
    formula.start();
    formula.end(FormulaExecutedStateType.SUCCESS);
    expect(await state()).toBe("done");
  });

  it("waits for the restart when a calculation is stopped for newer changes", async () => {
    const formula = new FakeFormula();
    const state = track(recalculate(formula, 1000));
    formula.end(FormulaExecutedStateType.STOP_EXECUTION);
    formula.start();
    formula.end(FormulaExecutedStateType.STOP_EXECUTION);
    expect(await state()).toBe("waiting");
    formula.start();
    formula.end(FormulaExecutedStateType.SUCCESS);
    expect(await state()).toBe("done");
  });

  it("finishes every caller that waits for the same calculation", async () => {
    const formula = new FakeFormula();
    const states = [1, 2, 3].map(() => track(recalculate(formula, 1000)));
    formula.start();
    formula.end(FormulaExecutedStateType.SUCCESS);
    expect(await Promise.all(states.map((state) => state()))).toEqual(["done", "done", "done"]);
    expect(formula.listeners()).toBe(0);
  });

  it("finishes when there was no formula to calculate", async () => {
    const formula = new FakeFormula();
    const state = track(recalculate(formula, 1000));
    formula.start();
    formula.end(FormulaExecutedStateType.NOT_EXECUTED);
    expect(await state()).toBe("done");
  });

  it("fails at the time limit instead of reporting values that never arrived", async () => {
    const formula = new FakeFormula();
    const state = track(recalculate(formula, 1000));
    formula.start();
    await vi.advanceTimersByTimeAsync(999);
    expect(await state()).toBe("waiting");
    await vi.advanceTimersByTimeAsync(1);
    expect(await state()).toBe("Calculation end timeout");
    expect(formula.listeners()).toBe(0);
  });
});
