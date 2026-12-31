// One strap entry, the payload submitEntry sends. Cells are keyed by their 0-based column in
// Form Responses 1. A serial is always stored in capitals; a decimal may be blank (skip).

import { z } from "zod";
import { customProblems, normalizeCustomCells } from "./custom";
import { choiceOptions, stepColumns, type EntryFamily, type EntryStep, type RoundStep } from "./schema";

/** The wire shape of one entry, before it is checked against a family. */
export const entryPayloadSchema = z.object({
  which: z.string().min(1),
  cells: z.record(z.string(), z.string()),
  at: z.string().optional(),
  customTorques: z.record(z.string(), z.number().positive()).optional(),
});

export interface EntryPayload {
  which: string;
  /** Column index, or a Custom field name, to the text the user entered. */
  cells: Record<string, string>;
  /** When the entry was taken (ISO). The MWD Carrier card prints its date. Stamped when the sheets are sent. */
  at?: string;
  /** User-supplied make-up torque in ft-lbs for custom threads entered on this strap. */
  customTorques?: Record<string, number>;
}

export interface EntryProblem {
  stepId: string;
  message: string;
}

/** A serial or any text step, forced to capitals with the surrounding space removed. */
export function upperText(value: string): string {
  return value.trim().toUpperCase();
}

/** A decimal step: digits with one dot, or blank when the user skips it. Null when it is not a number. */
export function decimalText(value: string): string | null {
  const trimmed = value.trim();
  if (trimmed === "") return "";
  return /^\d*\.?\d+$/.test(trimmed) && trimmed !== "." ? trimmed : null;
}

/** A seal measure split into its two boxes. Only one is ever filled. */
export interface SealParts {
  btm: string;
  top: string;
}

/** "TOP 3.25" is measured from the TOP seal; any other value is from the BTM seal. Entry.html reads it the same way. */
export function sealParts(stored: string): SealParts {
  const top = /^TOP\s+(.*)$/i.exec(stored.trim());
  return top ? { btm: "", top: top[1] ?? "" } : { btm: stored.trim(), top: "" };
}

/** The stored value: a TOP number wins and is kept with its prefix. */
export function sealValue(parts: SealParts): string {
  const top = parts.top.trim();
  return top ? `TOP ${top}` : parts.btm.trim();
}

/** Which seal the arrow on the drawing runs to; "" when nothing is entered. */
export function sealSide(parts: SealParts): "top" | "btm" | "" {
  if (parts.top.trim()) return "top";
  return parts.btm.trim() ? "btm" : "";
}

/** The number a seal measure holds, without its TOP prefix. */
export function sealNumber(stored: string): string {
  const parts = sealParts(stored);
  return parts.top || parts.btm;
}

/** A seal measure ready to store, blank when skipped, null when its number is not one. */
export function sealText(value: string): string | null {
  const parts = sealParts(value);
  const text = decimalText(parts.top || parts.btm);
  if (text == null) return null;
  return sealValue(parts.top ? { btm: "", top: text } : { btm: text, top: "" });
}

/** Whether this step shows the two-seal panel for the type picked earlier in the entry. */
export function sealApplies(step: EntryStep, cells: Record<string, string>): boolean {
  return step.kind === "decimal" && !!step.seal && step.seal.types.includes((cells[step.seal.typeCol] ?? "").trim());
}

/**
 * Why a round's values cannot be saved, or null: a number that is not one. A running total that is
 * lower than the one before it is not a problem; it is kept as typed and never questioned.
 */
export function roundProblem(step: RoundStep, cells: Record<string, string>): string | null {
  if (step.decimal) {
    const bad = step.cols.filter((sub) => decimalText(cells[sub.col] ?? "") == null).map((sub) => `${sub.letter} ${sub.short}`);
    if (bad.length > 0) return `${step.field}: ${bad.join(", ")} must be a number or blank.`;
  }
  return null;
}

function cellValue(step: EntryStep, raw: string): string | null {
  switch (step.kind) {
    case "text":
      return upperText(raw);
    case "decimal":
      return step.seal ? sealText(raw) : decimalText(raw);
    case "round":
      return step.decimal ? decimalText(raw) : upperText(raw);
    case "choice":
    case "boxPin":
    case "threads":
    case "customBuilder":
      return raw.trim();
    default: {
      const never: never = step;
      return never;
    }
  }
}

/**
 * Check one entry against its family. A required step must be filled, a decimal must be a
 * number or blank, and a choice must be one of the options offered. The problems name the step.
 */
export function validateEntry(family: EntryFamily, payload: EntryPayload): EntryProblem[] {
  const problems: EntryProblem[] = [];
  if (payload.which !== family.which) problems.push({ stepId: "", message: `${payload.which} is not a ${family.which} entry.` });
  for (const step of family.steps) {
    const columns = stepColumns(step);
    const values = columns.map((col) => cellValue(step, payload.cells[col] ?? ""));
    const requiredValues = step.kind === "text" ? values.slice(0, 1) : values;
    if (step.required && requiredValues.every((value) => value === "")) {
      problems.push({ stepId: step.id, message: `${step.label} is required.` });
      continue;
    }
    if (step.kind === "text" && step.companionChoice) {
      const companion = step.companionChoice;
      const value = upperText(payload.cells[companion.col] ?? "");
      if (companion.required && value === "") {
        problems.push({
          stepId: step.id,
          message: `${companion.label} is required.`,
        });
      } else if (
        value !== "" &&
        !choiceOptions(family, companion).includes(value)
      ) {
        problems.push({
          stepId: step.id,
          message: `${companion.label} must be one of ${choiceOptions(family, companion).join(", ")}.`,
        });
      }
    }
    if (step.kind === "decimal" && values.some((value) => value == null)) {
      problems.push({ stepId: step.id, message: `${step.label} needs a number.` });
    }
    if (step.kind === "choice") {
      const allowed = choiceOptions(family, step);
      if (values[0] !== "" && values[0] != null && !allowed.includes(values[0])) {
        problems.push({ stepId: step.id, message: `${step.label} must be one of ${allowed.join(", ")}.` });
      }
    }
    if (step.kind === "customBuilder") problems.push(...customProblems(payload.cells));
    if (step.kind === "round") {
      const problem = roundProblem(step, payload.cells);
      if (problem) problems.push({ stepId: step.id, message: problem });
    }
  }
  return problems;
}

/** The entry with its text columns in capitals and its blanks dropped, ready to store. */
export function normalizeEntry(family: EntryFamily, payload: EntryPayload): EntryPayload {
  const cells: Record<string, string> = {};
  for (const step of family.steps) {
    for (const col of stepColumns(step)) {
      const value = cellValue(step, payload.cells[col] ?? "");
      if (value) cells[String(col)] = value;
    }
    if (step.kind === "customBuilder") Object.assign(cells, normalizeCustomCells(payload.cells));
  }
  return { which: family.which, cells };
}
