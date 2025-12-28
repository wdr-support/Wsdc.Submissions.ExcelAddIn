/*
 * WSDC Submissions Excel Add-in
 * Main orchestration logic
 */

/* global console, document, Excel, Office */

import { ApiClient } from "./services/ApiClient";
import { ExcelDataReader } from "./services/ExcelDataReader";
import { DataTransformer } from "./services/DataTransformer";
import { CellMapper } from "./services/CellMapper";
import { ValidationResponse, ServiceError } from "./types/ApiTypes";

// Service instances
const apiClient = new ApiClient();
const dataReader = new ExcelDataReader();
const dataTransformer = new DataTransformer();
const cellMapper = new CellMapper();

// State
let isValidated = false;
let lastValidationData: any = null;

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    // Show the app body
    document.getElementById("app-body").style.display = "block";

    // Wire up event handlers
    document.getElementById("validateBtn").onclick = handleValidate;
    document.getElementById("submitBtn").onclick = handleSubmit;
  }
});

/**
 * Handle Validate button click
 */
async function handleValidate() {
  try {
    // Get API key
    const apiKeyInput = document.getElementById("apiKey") as HTMLInputElement;
    const apiKey = apiKeyInput.value.trim();

    if (!apiKey) {
      showError("Please enter an API key");
      return;
    }

    // Show loading state
    showLoading("Validating data...");
    disableButtons();

    // Read Excel data
    const excelData = await dataReader.readAllData();

    // Transform to API format
    const apiData = dataTransformer.transformToApiFormat(excelData);

    // Store for later submission
    lastValidationData = apiData;

    // Call validation API
    const response = await apiClient.validateResults(apiKey, apiData);

    // Hide loading
    hideLoading();

    // Handle response
    if (response.hasErrors) {
      showValidationErrors(response.errors);
      await cellMapper.highlightErrorCells(response.errors);
      isValidated = false;
      disableSubmitButton();
    } else {
      showValidationSuccess(response);
      isValidated = true;
      enableSubmitButton();
    }
  } catch (error) {
    hideLoading();
    showError(`Validation failed: ${error instanceof Error ? error.message : "Unknown error"}`);
    isValidated = false;
    disableSubmitButton();
  } finally {
    enableButtons();
  }
}

/**
 * Handle Submit button click
 */
async function handleSubmit() {
  try {
    if (!isValidated || !lastValidationData) {
      showError("Please validate the data first");
      return;
    }

    // Get API key
    const apiKeyInput = document.getElementById("apiKey") as HTMLInputElement;
    const apiKey = apiKeyInput.value.trim();

    if (!apiKey) {
      showError("Please enter an API key");
      return;
    }

    // Show loading state
    showLoading("Submitting results...");
    disableButtons();

    // Call submission API
    const response = await apiClient.submitResults(apiKey, lastValidationData);

    // Hide loading
    hideLoading();

    // Handle response
    if (response.hasErrors) {
      showValidationErrors(response.errors);
    } else {
      showSubmissionSuccess(response);
      // Reset state after successful submission
      isValidated = false;
      lastValidationData = null;
      disableSubmitButton();
    }
  } catch (error) {
    hideLoading();
    showError(`Submission failed: ${error instanceof Error ? error.message : "Unknown error"}`);
  } finally {
    enableButtons();
  }
}

/**
 * Show loading indicator
 */
function showLoading(message: string) {
  const statusSection = document.getElementById("statusSection");
  const statusText = document.getElementById("statusText");
  const responseSection = document.getElementById("responseSection");

  statusText.textContent = message;
  statusSection.style.display = "block";
  responseSection.style.display = "none";
}

/**
 * Hide loading indicator
 */
function hideLoading() {
  const statusSection = document.getElementById("statusSection");
  statusSection.style.display = "none";
}

/**
 * Show validation errors
 */
function showValidationErrors(errors: ServiceError[]) {
  const responseSection = document.getElementById("responseSection");
  const responseContent = document.getElementById("responseContent");

  let html = '<div class="error-message">';
  html += '<h3>Validation Errors</h3>';
  html += `<p>Found ${errors.length} error(s). Please fix them and try again.</p>`;
  html += '<ul class="error-list">';

  for (const error of errors) {
    const severityClass = error.severity.toLowerCase();
    html += '<li>';
    html += `<span class="error-severity ${severityClass}">${error.severity}</span>`;
    html += `<strong>${error.errorCode}</strong>: ${error.message}`;
    if (error.propertyPath) {
      html += `<br><small style="color: #605e5c;">Path: ${error.propertyPath}</small>`;
    }
    html += '</li>';
  }

  html += '</ul>';
  html += '</div>';

  responseContent.innerHTML = html;
  responseSection.style.display = "block";
}

/**
 * Show validation success
 */
function showValidationSuccess(response: ValidationResponse) {
  const responseSection = document.getElementById("responseSection");
  const responseContent = document.getElementById("responseContent");

  let html = '<div class="success-message">';
  html += '<h3>✓ Validation Successful</h3>';
  html += '<p>All data is valid and ready to submit.</p>';

  if (response.data) {
    html += '<div class="summary-stats">';
    html += `<div class="stat-card"><div class="stat-value">${response.data.totalLeaders}</div><div class="stat-label">Leaders</div></div>`;
    html += `<div class="stat-card"><div class="stat-value">${response.data.totalFollowers}</div><div class="stat-label">Followers</div></div>`;
    html += `<div class="stat-card"><div class="stat-value">${response.data.totalParticipants}</div><div class="stat-label">Total Participants</div></div>`;
    html += `<div class="stat-card"><div class="stat-value">${response.data.divisions.length}</div><div class="stat-label">Divisions</div></div>`;
    html += '</div>';
  }

  html += '</div>';

  responseContent.innerHTML = html;
  responseSection.style.display = "block";
}

/**
 * Show submission success
 */
function showSubmissionSuccess(response: ValidationResponse) {
  const responseSection = document.getElementById("responseSection");
  const responseContent = document.getElementById("responseContent");

  let html = '<div class="success-message">';
  html += '<h3>✓ Submission Successful</h3>';
  html += '<p>Results have been successfully submitted to WSDC.</p>';

  if (response.data) {
    html += `<p><strong>Submitted at:</strong> ${new Date(response.data.submittedAt).toLocaleString()}</p>`;
    html += `<p><strong>Submitted by:</strong> ${response.data.submitterName} (${response.data.submitterEmail})</p>`;

    html += '<div class="summary-stats">';
    html += `<div class="stat-card"><div class="stat-value">${response.data.totalLeaders}</div><div class="stat-label">Leaders</div></div>`;
    html += `<div class="stat-card"><div class="stat-value">${response.data.totalFollowers}</div><div class="stat-label">Followers</div></div>`;
    html += `<div class="stat-card"><div class="stat-value">${response.data.totalParticipants}</div><div class="stat-label">Total Participants</div></div>`;
    html += `<div class="stat-card"><div class="stat-value">${response.data.divisions.length}</div><div class="stat-label">Divisions</div></div>`;
    html += '</div>';

    // Division details
    if (response.data.divisions.length > 0) {
      html += '<h4 style="margin-top: 20px;">Division Summary:</h4>';
      html += '<ul style="list-style: none; padding: 0;">';
      for (const div of response.data.divisions) {
        html += `<li style="padding: 8px; background: #f3f2f1; margin-bottom: 5px; border-radius: 2px;">`;
        html += `<strong>${div.divisionType}</strong>: ${div.totalCount} competitors`;
        html += ` (${div.leaderCount} leaders, ${div.followerCount} followers)`;
        html += `<br><small>Finals: ${div.finalsCompetitorCount} competitors</small>`;
        html += `</li>`;
      }
      html += '</ul>';
    }
  }

  html += '</div>';

  responseContent.innerHTML = html;
  responseSection.style.display = "block";
}

/**
 * Show error message
 */
function showError(message: string) {
  const responseSection = document.getElementById("responseSection");
  const responseContent = document.getElementById("responseContent");

  const html = `
    <div class="error-message">
      <h3>Error</h3>
      <p>${message}</p>
    </div>
  `;

  responseContent.innerHTML = html;
  responseSection.style.display = "block";
}

/**
 * Disable all buttons
 */
function disableButtons() {
  (document.getElementById("validateBtn") as HTMLButtonElement).disabled = true;
  (document.getElementById("submitBtn") as HTMLButtonElement).disabled = true;
}

/**
 * Enable buttons (except submit if not validated)
 */
function enableButtons() {
  (document.getElementById("validateBtn") as HTMLButtonElement).disabled = false;
  if (isValidated) {
    (document.getElementById("submitBtn") as HTMLButtonElement).disabled = false;
  }
}

/**
 * Enable submit button
 */
function enableSubmitButton() {
  (document.getElementById("submitBtn") as HTMLButtonElement).disabled = false;
}

/**
 * Disable submit button
 */
function disableSubmitButton() {
  (document.getElementById("submitBtn") as HTMLButtonElement).disabled = true;
}

