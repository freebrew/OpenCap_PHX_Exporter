import { FormulaExecutedStateType, SetTriggerFormulaCalculationStartMutation } from "@univerjs/engine-formula";
import type { FUniver } from "@univerjs/presets";

/** What a recalculation needs from Univer. */
export interface FormulaRun {
  requestCalculation(): void;
  calculationStart(callback: (forceCalculation: boolean) => void): { dispose(): void };
  calculationEnd(callback: (functionsExecutedState: FormulaExecutedStateType) => void): { dispose(): void };
}

/**
 * Univer's executeCalculation() recalculates the whole workbook every time. This request covers the
 * edits still waiting and what depends on them, and an interrupted full calculation stays full.
 */
export function formulaRun(univerAPI: FUniver): FormulaRun {
  const formula = univerAPI.getFormula();
  return {
    requestCalculation: () => {
      void univerAPI.executeCommand(SetTriggerFormulaCalculationStartMutation.id, { forceCalculation: false }, { onlyLocal: true });
    },
    calculationStart: (callback) => formula.calculationStart(callback),
    calculationEnd: (callback) => formula.calculationEnd(callback),
  };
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
      settle();
      // Univer walks its live listener list: removing these during a signal would skip the next listener.
      queueMicrotask(() => {
        start.dispose();
        end.dispose();
      });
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
    formula.requestCalculation();
  });
}
