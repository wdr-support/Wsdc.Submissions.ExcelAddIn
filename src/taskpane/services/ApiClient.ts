/*
 * API Client for WSDC Submissions API
 * Handles HTTP requests with Bearer authentication
 */

import {
  EventResultsRequest,
  ValidationResponse,
  SubmissionResponse,
} from "../types/ApiTypes";

export class ApiClient {
  private baseUrl = "https://test.worlddanceregistry.com";

  /**
   * Validate event results without submitting
   * @param apiKey Bearer token for authentication
   * @param data Event results data
   * @returns Validation response with errors if any
   */
  async validateResults(
    apiKey: string,
    data: EventResultsRequest
  ): Promise<ValidationResponse> {
    try {
      // 🐛 DEBUG: Uncomment the line below to pause execution here
      // debugger;

      const url = `${this.baseUrl}/api/results/validate`;
      console.log(`[ApiClient] ========================================`);
      console.log(`[ApiClient] Starting validation request`);
      console.log(`[ApiClient] URL: ${url}`);
      console.log(`[ApiClient] API Key: ${apiKey.substring(0, 10)}...`);
      console.log(`[ApiClient] Request data:`, data);
      console.log(`[ApiClient] ========================================`);

      const response = await fetch(url, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          Authorization: `Bearer ${apiKey}`,
        },
        body: JSON.stringify(data),
      });

      console.log(`[ApiClient] Response received!`);
      console.log(`[ApiClient] Response status: ${response.status}`);
      console.log(`[ApiClient] Response headers:`, response.headers);

      // Parse response body (works for both success and error responses)
      const result = await response.json();
      console.log(`[ApiClient] Response body:`, result);

      if (!response.ok) {
        // HTTP error (400, 401, 500, etc.)
        console.error(`[ApiClient] HTTP ${response.status} error`);

        // Check if the API returned a structured error response
        if (result && result.hasErrors && Array.isArray(result.errors)) {
          // API returned proper validation errors - use them directly
          console.log(`[ApiClient] Returning ${result.errors.length} validation error(s)`);
          return result;
        }

        // API returned an unexpected error format - wrap it
        console.error(`[ApiClient] Unexpected error format:`, result);
        return {
          data: null,
          hasErrors: true,
          errors: [
            {
              errorCode: `HTTP_${response.status}`,
              message: `HTTP ${response.status}: ${result?.message || response.statusText}`,
              propertyPath: "",
              severity: "Error",
            },
          ],
        };
      }

      // Success response
      console.log(`[ApiClient] Success response`);
      return result;
    } catch (error) {
      // Handle network errors
      console.error(`[ApiClient] ========================================`);
      console.error(`[ApiClient] NETWORK ERROR CAUGHT!`);
      console.error(`[ApiClient] Error type:`, error?.constructor?.name);
      console.error(`[ApiClient] Error message:`, error instanceof Error ? error.message : "Unknown error");
      console.error(`[ApiClient] Full error object:`, error);
      console.error(`[ApiClient] ========================================`);

      return {
        data: null,
        hasErrors: true,
        errors: [
          {
            errorCode: "NETWORK_ERROR",
            message: `Network error: ${error instanceof Error ? error.message : "Unknown error"}. Check browser console for details.`,
            propertyPath: "",
            severity: "Critical",
          },
        ],
      };
    }
  }

  /**
   * Submit event results
   * @param apiKey Bearer token for authentication
   * @param data Event results data
   * @returns Submission response with summary
   */
  async submitResults(
    apiKey: string,
    data: EventResultsRequest
  ): Promise<SubmissionResponse> {
    try {
      // 🐛 DEBUG: Uncomment the line below to pause execution here
      // debugger;

      const url = `${this.baseUrl}/api/results/submit`;
      console.log(`[ApiClient] Submitting to: ${url}`);
      console.log(`[ApiClient] Request data:`, data);

      // Note: Assuming submit endpoint exists based on API pattern
      // If it doesn't exist, we can use validate endpoint for MVP
      const response = await fetch(url, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          Authorization: `Bearer ${apiKey}`,
        },
        body: JSON.stringify(data),
      });

      console.log(`[ApiClient] Response status: ${response.status}`);

      // Parse response body (works for both success and error responses)
      const result = await response.json();
      console.log(`[ApiClient] Response body:`, result);

      if (!response.ok) {
        // HTTP error (400, 401, 500, etc.)
        console.error(`[ApiClient] HTTP ${response.status} error`);

        // Check if the API returned a structured error response
        if (result && result.hasErrors && Array.isArray(result.errors)) {
          // API returned proper validation errors - use them directly
          console.log(`[ApiClient] Returning ${result.errors.length} validation error(s)`);
          return result;
        }

        // API returned an unexpected error format - wrap it
        console.error(`[ApiClient] Unexpected error format:`, result);
        return {
          data: null,
          hasErrors: true,
          errors: [
            {
              errorCode: `HTTP_${response.status}`,
              message: `HTTP ${response.status}: ${result?.message || response.statusText}`,
              propertyPath: "",
              severity: "Error",
            },
          ],
        };
      }

      // Success response
      console.log(`[ApiClient] Success response`);
      return result;
    } catch (error) {
      console.error(`[ApiClient] Network error:`, error);
      return {
        data: null,
        hasErrors: true,
        errors: [
          {
            errorCode: "NETWORK_ERROR",
            message: `Network error: ${error instanceof Error ? error.message : "Unknown error"}`,
            propertyPath: "",
            severity: "Critical",
          },
        ],
      };
    }
  }

  /**
   * Get schema information (optional, for future use)
   */
  async getSchema(): Promise<any> {
    try {
      const response = await fetch(`${this.baseUrl}/api/schemas/results`);
      if (!response.ok) {
        throw new Error(`HTTP ${response.status}: ${response.statusText}`);
      }
      return await response.json();
    } catch (error) {
      console.error("Failed to fetch schema:", error);
      return null;
    }
  }
}

