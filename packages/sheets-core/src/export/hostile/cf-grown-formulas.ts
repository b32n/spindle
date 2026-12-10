// The formulas of the 'grown-text' scenario of `cf-eval-probe.ts` (run by `cf-eval-hostile.test.ts`): each reads a text of 32,767 characters from B1 (and a size of 100,000 from C1) and asks for a result that would be far larger than a run may make, or
// than a process holds. Rules over A1:A100; none may be run for any cell of them.

/** A chain of `levels` REPLACEs, each joining the text of B1 once more to what the one before made. */
const replaces = (levels: number): string => {
  let inner = '$B$1';
  for (let i = 0; i < levels; i++) inner = `REPLACE(${inner},1,0,$B$1)`;
  return `LEN(${inner})>0`;
};

export const GROWN_FORMULAS: Readonly<Record<string, string>> = {
  'substitute-1': 'LEN(SUBSTITUTE($B$1,"a",REPT("b",16000)))>0',
  'substitute-2': 'LEN(SUBSTITUTE(SUBSTITUTE($B$1,"a",REPT("b",1000)),"b",REPT("c",16000)))>0',
  'substitute-3': 'LEN(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($B$1,"a",REPT("bb",500)),"b",REPT("c",8)),"c","dd"))>0',
  rept: 'LEN(REPT($B$1,32767))>0',
  concat: 'LEN(CONCAT($B$1,$B$1,$B$1,$B$1,$B$1,$B$1,$B$1,$B$1,$B$1,$B$1))>0',
  concatenate: 'LEN(CONCATENATE($B$1,$B$1,$B$1,$B$1,$B$1,$B$1,$B$1,$B$1,$B$1,$B$1))>0',
  textjoin: 'LEN(TEXTJOIN($B$1,FALSE,A1:A100))>0',
  ampersand: 'LEN($B$1&$B$1&$B$1&$B$1&$B$1&$B$1&$B$1&$B$1&$B$1&$B$1)>0',
  replace: replaces(10),
  text: 'LEN(TEXT($B$1,"@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@"))>0',
  'array-outer-product': 'COUNTA(SEQUENCE($C$1)&TRANSPOSE(SEQUENCE($C$1)))>0',
  'array-nested': 'LEN(TEXTJOIN(",",FALSE,FIXED(SEQUENCE($C$1),127)))>0',
  'array-element-wise': 'COUNT(ATAN2(SEQUENCE($C$1),TRANSPOSE(SEQUENCE($C$1))))>0',
};
