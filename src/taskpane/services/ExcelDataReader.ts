/*
 * Excel Data Reader Service
 * Reads event info, staff, and division data from Excel sheets
 */

/* global Excel */

import {
  ExcelEventInfo,
  ExcelStaff,
  ExcelDivisionData,
  ExcelCompetitorRow,
  ExcelJudge,
  ExcelWorkbookData,
} from "../types/ExcelTypes";

export class ExcelDataReader {
  /**
   * Read event information from vertical key-value pairs
   */
  async readEventInfo(): Promise<ExcelEventInfo> {
    return await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem("Event Info");
      const range = sheet.getRange("A3:B7");
      range.load("values");
      await context.sync();

      const values = range.values as any[][];

      return {
        eventName: String(values[0][1] || ""),
        eventStartDate: String(values[1][1] || ""),
        eventEndDate: String(values[2][1] || ""),
        eventLocation: String(values[3][1] || ""),
        scoreCaptureType: String(values[4][1] || ""),
      };
    });
  }

  /**
   * Read staff list from horizontal table starting at row 7
   */
  async readStaff(): Promise<ExcelStaff[]> {
    return await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem("Event Info");

      // Get range starting from A8 to the end of used range
      const usedRange = sheet.getRange("A12:E33");
      //const usedRange = startCell.getUsedRange();
      usedRange.load("values");
      await context.sync();

      const values = usedRange.values as any[][];
      const staff: ExcelStaff[] = [];

      // Process data rows until all cells in range A-E are blank
      for (let i = 0; i < values.length; i++) {
        const row = values[i];

        // Stop when all cells in the range A-E are blank
        if (!row[0] && !row[1] && !row[2] && !row[3] && !row[4]) break;

        staff.push({
          id: String(row[0] || ""),
          type: String(row[1] || ""),
          name: String(row[2] || ""),
          email: String(row[3] || ""),
          phone: String(row[4] || ""),
        });
      }

      return staff;
    });
  }

  /**
   * Read all divisions from the single Results sheet
   */
  async readDivisions(): Promise<ExcelDivisionData[]> {
    return await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem("Results");
      const usedRange = sheet.getUsedRange();
      usedRange.load("values");
      await context.sync();

      const values = usedRange.values as any[][];

      // Group rows by division type
      const divisionMap = new Map<string, ExcelCompetitorRow[]>();

      // Skip header row (index 0), process data rows
      for (let i = 1; i < values.length; i++) {
        const row = values[i];

        // Skip empty rows (check division type column)
        if (!row[0]) continue;

        const competitorRow = this.parseCompetitorRow(row);
        const divisionType = competitorRow.divisionType;

        if (!divisionMap.has(divisionType)) {
          divisionMap.set(divisionType, []);
        }
        divisionMap.get(divisionType)!.push(competitorRow);
      }

      // Convert map to array of ExcelDivisionData
      const divisions: ExcelDivisionData[] = [];
      divisionMap.forEach((rows, divisionType) => {
        divisions.push({
          sheetName: "Results",
          divisionType,
          rows,
        });
      });

      return divisions;
    });
  }

  /**
   * Parse a competitor row from Excel
   * Expected columns: Division Type | Round Type | Participant1 ID | Participant1 Type | Participant1 Name |
   *                   Participant2 ID | Participant2 Type | Participant2 Name | Callback |
   *                   Judge1 ID | Judge1 Name | Judge1 Score | Judge1 Violation | Judge2 ID | ...
   */
  private parseCompetitorRow(row: any[]): ExcelCompetitorRow {
    const judges: ExcelJudge[] = [];

    // Parse judges starting from column 9 (index 9)
    // Each judge has 4 columns: ID, Name, Score, Violation
    for (let i = 9; i < row.length; i += 4) {
      // Stop if we've run out of judge data
      if (i + 3 >= row.length) break;

      const judgeId = String(row[i] || "");
      const judgeName = String(row[i + 1] || "");

      // Skip if no judge ID or name
      if (!judgeId && !judgeName) break;

      judges.push({
        id: judgeId,
        name: judgeName,
        score: String(row[i + 2] || ""),
        violation: String(row[i + 3] || ""),
      });
    }

    return {
      divisionType: String(row[0] || ""),
      roundType: String(row[1] || ""),
      participant1Id: String(row[2] || ""),
      participant1Type: String(row[3] || ""),
      participant1Name: String(row[4] || ""),
      participant2Id: String(row[5] || ""),
      participant2Type: String(row[6] || ""),
      participant2Name: String(row[7] || ""),
      callback: String(row[8] || ""),
      judges,
    };
  }

  /**
   * Read all workbook data
   */
  async readAllData(): Promise<ExcelWorkbookData> {
    const [eventInfo, staff, divisions] = await Promise.all([
      this.readEventInfo(),
      this.readStaff(),
      this.readDivisions(),
    ]);

    return {
      eventInfo,
      staff,
      divisions,
    };
  }
}

