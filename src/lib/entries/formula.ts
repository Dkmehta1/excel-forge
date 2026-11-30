/** `excel-forge/formula` — formula evaluation engine (computes and caches formula results). */
export { evaluateCell, evaluateFormula, evaluateWorkbook, supportedFunctions } from '../formula/evaluate';
export type {
  CellResult, CustomFn, CustomScalar, CustomValue, EvaluateOptions, EvaluateResult, FormulaIssue,
} from '../formula/evaluate';
