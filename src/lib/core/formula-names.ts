/**
 * Functions added after Excel 2007 must be stored with a `_xlfn.` prefix (FILTER and SORT with
 * `_xlfn._xlws.`), otherwise Excel shows #NAME?. Users write plain names (`XLOOKUP(...)`); the
 * writer adds prefixes and the reader removes them.
 */

const FUTURE_FUNCTIONS =
  'ACOT ACOTH AGGREGATE ARABIC BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND ' +
  'BITLSHIFT BITOR BITRSHIFT BITXOR CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV ' +
  'CHISQ.INV.RT CHISQ.TEST COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S ' +
  'CSC CSCH DAYS DECIMAL ERF.PRECISE ERFC.PRECISE EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST ' +
  'FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY ' +
  'FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS ' +
  'HYPGEOM.DIST IFNA IFS IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOWEEKNUM ' +
  'LOGNORM.DIST LOGNORM.INV MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NETWORKDAYS.INTL ' +
  'NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC ' +
  'PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST QUARTILE.EXC QUARTILE.INC RANK.AVG ' +
  'RANK.EQ RRI SEC SECH SHEET SHEETS SKEW.P STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV ' +
  'T.INV.2T T.TEST TEXTJOIN UNICHAR UNICODE VAR.P VAR.S WEBSERVICE WEIBULL.DIST WORKDAY.INTL XOR Z.TEST ' +
  // dynamic-array era
  'ANCHORARRAY ARRAYTOTEXT BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND HSTACK ISOMITTED LAMBDA LET ' +
  'MAKEARRAY MAP RANDARRAY REDUCE SCAN SEQUENCE SINGLE SORTBY TAKE TEXTAFTER TEXTBEFORE TEXTSPLIT TOCOL ' +
  'TOROW UNIQUE VALUETOTEXT VSTACK WRAPCOLS WRAPROWS XLOOKUP XMATCH IMAGE GROUPBY PIVOTBY PERCENTOF ' +
  'REGEXTEST REGEXEXTRACT REGEXREPLACE TRIMRANGE';

const WORKSHEET_FUNCTIONS = 'FILTER SORT';

let prefixes: Map<string, string> | undefined;

function getPrefixes(): Map<string, string> {
  if (!prefixes) {
    prefixes = new Map();
    for (const f of FUTURE_FUNCTIONS.split(' ')) prefixes.set(f, '_xlfn.');
    for (const f of WORKSHEET_FUNCTIONS.split(' ')) prefixes.set(f, '_xlfn._xlws.');
  }
  return prefixes;
}

function isNameChar(c: number): boolean {
  return (c >= 65 && c <= 90) || (c >= 97 && c <= 122) || (c >= 48 && c <= 57) || c === 46 || c === 95;
}

/** Apply `fn` to every function name (identifier directly followed by "("), outside literals. */
function mapFunctionNames(formula: string, fn: (name: string, prevChar: number) => string): string {
  let out = '';
  let i = 0;
  const n = formula.length;
  while (i < n) {
    const c = formula.charCodeAt(i);
    if (c === 34 || c === 39) {
      // "string" or 'sheet name' with doubled-quote escapes
      let j = i + 1;
      while (j < n) {
        if (formula.charCodeAt(j) === c) {
          if (formula.charCodeAt(j + 1) === c) j += 2;
          else break;
        } else j++;
      }
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (isNameChar(c)) {
      let j = i;
      while (j < n && isNameChar(formula.charCodeAt(j))) j++;
      const word = formula.slice(i, j);
      out += formula.charCodeAt(j) === 40 /* ( */ ? fn(word, i > 0 ? formula.charCodeAt(i - 1) : 0) : word;
      i = j;
      continue;
    }
    out += formula[i];
    i++;
  }
  return out;
}

/** "XLOOKUP(A1,B:B,C:C)" → "_xlfn.XLOOKUP(A1,B:B,C:C)". Already-prefixed names are kept. */
export function addFunctionPrefixes(formula: string): string {
  if (!formula.includes('(')) return formula;
  const map = getPrefixes();
  return mapFunctionNames(formula, (name) => {
    if (name.startsWith('_xl')) return name;
    const p = map.get(name.toUpperCase());
    return p ? p + name : name;
  });
}

/** Inverse of addFunctionPrefixes, for formulas read from a file. */
export function removeFunctionPrefixes(formula: string): string {
  if (!formula.includes('_xl')) return formula;
  return mapFunctionNames(formula, (name) =>
    name.startsWith('_xlfn._xlws.') ? name.slice(12) : name.startsWith('_xlfn.') ? name.slice(6) : name,
  );
}
