import { FormulaExecutedStateType } from "@univerjs/engine-formula";

/** The part of Univer's formula facade a recalculation needs. */
export interface FormulaRun {
  executeCalculation(): void;
  calculationStart(callback: (forceCalculation: boolean) => void): { dispose(): void };
  calculationEnd(callback: (functionsExecutedState: FormulaExecutedStateType) => void): { dispose(): void };
}

/**
 * Recalculates and resolves once every result is on the sheet.
 *
 * Univer's own onCalculationResultApplied() returns too early in two cases. The formula worker sends
 * its results one sheet at a time, and Univer counts them as applied after the first sheet. And when
 * a calculation is already running, Univer stops it and starts again with the newer changes, but
 * counts the stopped one as applied. So this follows the calculation that starts after the request,
 * through any restart, to its end notice, which the worker sends after the last sheet.
 */
export function recalculate(formula: FormulaRun, timeoutMs: number): Promise<void> {
  return new Promise((resolve, reject) => {
    let started = false;
    const finish = (settle: () => void) => {
      clearTimeout(timer);
      start.dispose();
      end.dispose();
      settle();
    };
    const timer = setTimeout(() => finish(() => reject(new Error("Calculation end timeout"))), timeoutMs);
    const start = formula.calculationStart(() => {
      started = true;
    });
    const end = formula.calculationEnd((state) => {
      if (!started) return;
      if (state === FormulaExecutedStateType.STOP_EXECUTION) started = false;
      else finish(resolve);
    });
    formula.executeCalculation();
  });
}
