/*
 * Cell Mapper Service
 * Maps JSON property paths to Excel cell references and highlights errors
 */

/* global Excel */

import { ServiceError } from "../types/ApiTypes";
import { CellReference } from "../types/ExcelTypes";

export class CellMapper {
  /**
   * Map a JSON property path to an Excel cell reference
   * Example: "event.divisions[0].rounds[1].competitors[3].judges[2].score"
   * Maps to: Division sheet, specific round/competitor/judge cell
   */
  mapJsonPathToCell(propertyPath: string): CellReference | null {
    try {
      // Parse the property path
      const pathParts = this.parsePropertyPath(propertyPath);

      // Extract indices
      const divisionIndex = this.extractIndex(pathParts, "divisions");
      const roundIndex = this.extractIndex(pathParts, "rounds");
      const competitorIndex = this.extractIndex(pathParts, "competitors");
      const judgeIndex = this.extractIndex(pathParts, "judges");
      const participantIndex = this.extractIndex(pathParts, "participants");

      // Determine the property name (last part of path)
      const propertyName = pathParts[pathParts.length - 1];

      // For now, return a basic mapping
      // This will need to be enhanced based on actual sheet structure
      return {
        sheetName: divisionIndex !== null ? "Results" : "Event Info",
        address: "A1", // Placeholder - needs actual calculation
        row: 1,
        column: 1,
      };
    } catch (error) {
      console.error("Failed to map property path to cell:", error);
      return null;
    }
  }

  /**
   * Parse property path into parts
   * Example: "event.divisions[0].rounds[1].competitors[3]" 
   * Returns: ["event", "divisions[0]", "rounds[1]", "competitors[3]"]
   */
  private parsePropertyPath(path: string): string[] {
    return path.split(".");
  }

  /**
   * Extract array index from a path part
   * Example: "divisions[0]" returns 0
   */
  private extractIndex(pathParts: string[], propertyName: string): number | null {
    const part = pathParts.find((p) => p.startsWith(propertyName));
    if (!part) return null;

    const match = part.match(/\[(\d+)\]/);
    return match ? parseInt(match[1], 10) : null;
  }

  /**
   * Highlight error cells in Excel
   */
  async highlightErrorCells(errors: ServiceError[]): Promise<void> {
    await Excel.run(async (context) => {
      for (const error of errors) {
        // Skip errors without property paths (general errors)
        if (!error.propertyPath) continue;

        const cellRef = this.mapJsonPathToCell(error.propertyPath);
        if (!cellRef) continue;

        try {
          const sheet = context.workbook.worksheets.getItem(cellRef.sheetName);
          const range = sheet.getRange(cellRef.address);

          // Set background color based on severity
          const color = this.getSeverityColor(error.severity);
          range.format.fill.color = color;
          range.format.font.color = "#000000"; // Black text

          // Add a comment/note with the error message
          // Note: Excel.Comment API might not be available in all versions
          // range.getCell(0, 0).note = error.message;
        } catch (err) {
          console.error(`Failed to highlight cell ${cellRef.address}:`, err);
        }
      }

      await context.sync();
    });
  }

  /**
   * Clear all error highlights
   */
  async clearErrorHighlights(): Promise<void> {
    await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      sheets.load("items");
      await context.sync();

      for (const sheet of sheets.items) {
        const usedRange = sheet.getUsedRange();
        usedRange.format.fill.clear();
      }

      await context.sync();
    });
  }

  /**
   * Get color based on error severity
   */
  private getSeverityColor(severity: string): string {
    switch (severity) {
      case "Critical":
        return "#FF0000"; // Red
      case "Error":
        return "#FFC7CE"; // Light red
      case "Warning":
        return "#FFEB9C"; // Light yellow
      case "Info":
        return "#C6EFCE"; // Light green
      default:
        return "#FFC7CE"; // Default to light red
    }
  }

  /**
   * Enhanced cell mapping with actual sheet structure
   * This method will be called with division sheet names and row/column info
   */
  async mapErrorToActualCell(
    error: ServiceError,
    divisionSheetNames: string[]
  ): Promise<CellReference | null> {
    try {
      const pathParts = this.parsePropertyPath(error.propertyPath);
      
      // Extract indices
      const divisionIndex = this.extractIndex(pathParts, "divisions");
      const roundIndex = this.extractIndex(pathParts, "rounds");
      const competitorIndex = this.extractIndex(pathParts, "competitors");
      const judgeIndex = this.extractIndex(pathParts, "judges");

      // Get property name
      const propertyName = pathParts[pathParts.length - 1];

      // Map to actual sheet
      let sheetName = "Event Info";
      let row = 1;
      let column = 1;

      if (divisionIndex !== null) {
        sheetName = "Results";

        // Calculate row: header row (1) + competitor index + 1
        if (competitorIndex !== null) {
          row = competitorIndex + 2; // +2 for header row and 0-based index
        }

        // Calculate column based on property name
        column = this.getColumnForProperty(propertyName, judgeIndex);
      }

      const address = this.rowColToAddress(row, column);

      return {
        sheetName,
        address,
        row,
        column,
      };
    } catch (error) {
      console.error("Failed to map error to cell:", error);
      return null;
    }
  }

  /**
   * Get column index for a property name
   */
  private getColumnForProperty(propertyName: string, judgeIndex: number | null): number {
    // Base columns: Division Type (0), Round Type (1), Participant1 ID (2), Type (3), Name (4),
    //               Participant2 ID (5), Type (6), Name (7), Callback (8)
    // Judge columns start at 9: ID, Name, Score, Violation (4 columns per judge)

    const baseColumns: { [key: string]: number } = {
      divisionType: 0,
      roundType: 1,
      callback: 8,
    };

    if (propertyName in baseColumns) {
      return baseColumns[propertyName];
    }

    // Judge-related properties
    if (judgeIndex !== null) {
      const judgeBaseColumn = 9 + judgeIndex * 4;
      if (propertyName === "score") return judgeBaseColumn + 2;
      if (propertyName === "violation") return judgeBaseColumn + 3;
      if (propertyName === "id") return judgeBaseColumn;
      if (propertyName === "name") return judgeBaseColumn + 1;
    }

    return 0; // Default
  }

  /**
   * Convert row/column to Excel address (e.g., row=1, col=0 -> "A1")
   */
  private rowColToAddress(row: number, col: number): string {
    const colLetter = this.columnToLetter(col);
    return `${colLetter}${row}`;
  }

  /**
   * Convert column index to letter (0 -> A, 1 -> B, etc.)
   */
  private columnToLetter(col: number): string {
    let letter = "";
    while (col >= 0) {
      letter = String.fromCharCode((col % 26) + 65) + letter;
      col = Math.floor(col / 26) - 1;
    }
    return letter;
  }
}

