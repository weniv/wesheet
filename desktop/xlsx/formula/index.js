// 수식 엔진: 주소 도우미, 파서, 계산기, 함수, 수식 글 고치기를 모아 내보낸다.
import { SUPPORTED_FUNCTIONS } from "./functions.js";
import { unsupportedParts as unsupportedWith } from "./transform.js";

export { MAX_COLS, MAX_ROWS, colToName, nameToCol, parseA1, parseRangeA1, parseSheetRef, quoteSheetName, rangeToA1, toA1 } from "./refs.js";
export { FormulaSyntaxError, functionNames, normalizeFunctionName, parseFormula, tokenize, walkAst } from "./parser.js";
export { ERRORS, FormulaError, evaluateFormula, evaluateNode, isError } from "./evaluate.js";
export { FUNCTIONS, LAZY_FUNCTIONS, SUPPORTED_FUNCTIONS } from "./functions.js";
export { Matrix, RangeRef, compareValues, numberToText, parseNumberText, toNumber, toText } from "./values.js";
export { BLOCKED_FUNCTIONS, checkFormulaSafety, formulaDependencies, removeSheetFromFormula, renameSheetInFormula, shiftFormula, translateFormula } from "./transform.js";

/** 계산기가 다루지 못하는 부분 목록 (비었으면 다 계산할 수 있다) */
export const unsupportedParts = (ast) => unsupportedWith(ast, SUPPORTED_FUNCTIONS);
