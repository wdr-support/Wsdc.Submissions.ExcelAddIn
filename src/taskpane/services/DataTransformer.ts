/*
 * Data Transformer Service
 * Transforms Excel data to API JSON format
 */

import {
  EventResultsRequest,
  Event,
  Division,
  Round,
  Competitor,
  Participant,
  Judge,
  Staff,
} from "../types/ApiTypes";
import {
  ExcelWorkbookData,
  ExcelDivisionData,
  ExcelCompetitorRow,
} from "../types/ExcelTypes";

export class DataTransformer {
  /**
   * Transform Excel workbook data to API request format
   */
  transformToApiFormat(excelData: ExcelWorkbookData): EventResultsRequest {
    const event: Event = {
      eventName: excelData.eventInfo.eventName,
      eventStartDate: this.formatDateTime(excelData.eventInfo.eventStartDate),
      eventEndDate: this.formatDateTime(excelData.eventInfo.eventEndDate),
      eventLocation: excelData.eventInfo.eventLocation,
      scoreCaptureType: excelData.eventInfo.scoreCaptureType as any,
      staff: this.transformStaff(excelData.staff),
      divisions: this.transformDivisions(excelData.divisions),
    };

    return { event };
  }

  /**
   * Transform staff data
   */
  private transformStaff(excelStaff: any[]): Staff[] {
    return excelStaff.map((staff) => ({
      id: staff.id,
      type: staff.type,
      name: staff.name,
      email: staff.email,
      phone: staff.phone,
    }));
  }

  /**
   * Transform divisions data
   */
  private transformDivisions(excelDivisions: ExcelDivisionData[]): Division[] {
    return excelDivisions.map((divisionData) => {
      // Group rows by round type
      const roundsMap = new Map<string, ExcelCompetitorRow[]>();

      for (const row of divisionData.rows) {
        if (!roundsMap.has(row.roundType)) {
          roundsMap.set(row.roundType, []);
        }
        roundsMap.get(row.roundType)!.push(row);
      }

      // Transform each round
      const rounds: Round[] = [];
      for (const [roundType, rows] of roundsMap.entries()) {
        rounds.push({
          type: roundType as any,
          competitors: rows.map((row) => this.transformCompetitor(row)),
        });
      }

      return {
        type: divisionData.divisionType as any,
        rounds,
      };
    });
  }

  /**
   * Transform a single competitor row
   */
  private transformCompetitor(row: ExcelCompetitorRow): Competitor {
    const participants: Participant[] = [];

    // Add participant 1 if present
    if (row.participant1Id || row.participant1Name) {
      participants.push({
        id: row.participant1Id,
        type: row.participant1Type as any,
        name: row.participant1Name,
      });
    }

    // Add participant 2 if present (for Finals)
    if (row.participant2Id || row.participant2Name) {
      participants.push({
        id: row.participant2Id,
        type: row.participant2Type as any,
        name: row.participant2Name,
      });
    }

    // Transform judges
    const judges: Judge[] = row.judges.map((judge) => ({
      id: judge.id,
      name: judge.name,
      score: judge.score,
      violation: judge.violation,
    }));

    // Callback is null for Finals, otherwise use the value
    const callback = row.callback && row.callback.trim() !== "" 
      ? (row.callback as any) 
      : null;

    return {
      participants,
      callback,
      judges,
    };
  }

  /**
   * Format date/time to ISO 8601 format
   * Handles Excel date serial numbers and string dates
   */
  private formatDateTime(dateValue: string | number): string {
    if (!dateValue) return "";

    // If it's already a string in ISO format, return it
    if (typeof dateValue === "string" && dateValue.includes("T")) {
      return dateValue;
    }

    // If it's a string date, try to parse it
    if (typeof dateValue === "string") {
      const date = new Date(dateValue);
      if (!isNaN(date.getTime())) {
        return date.toISOString();
      }
      return dateValue; // Return as-is if can't parse
    }

    // If it's an Excel serial number, convert it
    if (typeof dateValue === "number") {
      const date = this.excelSerialToDate(dateValue);
      return date.toISOString();
    }

    return String(dateValue);
  }

  /**
   * Convert Excel serial date number to JavaScript Date
   */
  private excelSerialToDate(serial: number): Date {
    // Excel dates start from 1900-01-01 (serial 1)
    // JavaScript dates start from 1970-01-01
    const excelEpoch = new Date(1899, 11, 30); // December 30, 1899
    const msPerDay = 86400000;
    return new Date(excelEpoch.getTime() + serial * msPerDay);
  }
}

