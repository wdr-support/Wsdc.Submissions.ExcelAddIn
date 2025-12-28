/*
 * TypeScript types for Excel data structures
 */

// Excel cell reference for error mapping
export interface CellReference {
  sheetName: string;
  address: string; // e.g., "A1", "B5"
  row: number;
  column: number;
}

// Raw Excel data structures (before transformation to API format)
export interface ExcelEventInfo {
  eventName: string;
  eventStartDate: string;
  eventEndDate: string;
  eventLocation: string;
  scoreCaptureType: string;
}

export interface ExcelStaff {
  id: string;
  type: string;
  name: string;
  email: string;
  phone: string;
}

export interface ExcelCompetitorRow {
  divisionType: string;
  roundType: string;
  participant1Id: string;
  participant1Type: string;
  participant1Name: string;
  participant2Id: string;
  participant2Type: string;
  participant2Name: string;
  callback: string;
  judges: ExcelJudge[];
}

export interface ExcelJudge {
  id: string;
  name: string;
  score: string;
  violation: string;
}

export interface ExcelDivisionData {
  sheetName: string;
  divisionType: string;
  rows: ExcelCompetitorRow[];
}

// Complete Excel workbook data
export interface ExcelWorkbookData {
  eventInfo: ExcelEventInfo;
  staff: ExcelStaff[];
  divisions: ExcelDivisionData[];
}

// Error highlighting
export interface ErrorHighlight {
  cellReference: CellReference;
  error: {
    message: string;
    severity: string;
  };
}

