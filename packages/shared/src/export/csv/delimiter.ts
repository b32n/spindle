/** The delimiters a CSV or TSV file is read and written with: comma, semicolon (the spelling of most European locales) and tab. */
export type CsvDelimiter = ',' | ';' | '\t';

export const CSV_DELIMITERS: readonly CsvDelimiter[] = [',', ';', '\t'];
