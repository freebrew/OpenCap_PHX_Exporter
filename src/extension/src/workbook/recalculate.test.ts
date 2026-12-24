import { FormulaExecutedStateType } from "@univerjs/engine-formula";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { recalculate, type FormulaRun } from "./recalculate";

/** Univer's calculation signals, sent by hand in the order the formula worker sends them. */
class FakeFormula implements FormulaRun {
  requests = 0;
  private readonly starts = new Set<(force: boolean) => void>();
  private readonly ends = new Set<(state: FormulaExecutedStateType) => void>();

  executeCalculation() {
    this.requests += 1;
  }
  calculationStart(callback: (force: boolean) => void) {
    this.starts.add(callback);
    return { dispose: () => void this.starts.delete(callback) };
  }
  calculationEnd(callback: (state: FormulaExecutedStateType) => void) {
    this.ends.add(callback);
    return { dispose: () => void this.ends.delete(callback) };
  }
  start() {
    for (const callback of [...this.starts]) callback(true);
  }
  end(state: FormulaExecutedStateType) {
    for (const callback of [...this.ends]) callback(state);
  }
  listeners() {
    return this.starts.size + this.ends.size;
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
