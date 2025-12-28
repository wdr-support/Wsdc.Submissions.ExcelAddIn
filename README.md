# WSDC Submissions Excel Add-in

Excel add-in for submitting dance competition results to the World Swing Dance Council (WSDC) API.

## 📋 Table of Contents

- [Quick Start](#-quick-start)
- [NPM Commands](#-npm-commands)
- [Excel Template Structure](#-excel-template-structure)
- [Sample Data](#-sample-data)
- [Architecture](#-architecture)
- [Features](#-features)
- [Troubleshooting](#-troubleshooting)
- [Debugging](#-debugging)

---

## 🚀 Quick Start

### Prerequisites
- Node.js (v14 or higher)
- Excel (Desktop version for Windows or macOS)

### Installation
```bash
npm install
```

### Running the Add-in

```bash
# Terminal 1: Start dev server
npm run dev-server

# Terminal 2: Start with blank workbook
npm start
```

**One-liner:**
```bash
npm run dev-server & npm run start
```

### Using the Add-in

1. The task pane opens automatically in Excel
2. Enter your API key: `sk_test_000000000000000000000000000000`
3. Prepare your Excel data (see [Excel Template Structure](#-excel-template-structure))
4. Click **"Validate Data"** to check for errors
5. Fix any validation errors
6. Click **"Submit Results"** to submit to WSDC

---

## 🔧 NPM Commands

### Start/Stop

| Command | Description |
|---------|-------------|
| `npm run dev-server` | Start webpack dev server (port 3000) |
| `npm start` | Launch Excel with blank workbook |
| `npm stop` | Stop Excel (dev server keeps running) |
| `npm run stop:dev-server` | Stop dev server only |
| `npm run stop:all` | Stop both Excel and dev server |

### Build & Validate

| Command | Description |
|---------|-------------|
| `npm run build` | Production build |
| `npm run build:dev` | Development build with source maps |
| `npm run watch` | Watch mode for development |
| `npm run validate` | Validate manifest.xml |
| `npm run lint` | Check code style |
| `npm run lint:fix` | Auto-fix code style issues |

### Quick Commands

```bash
# Full restart (after manifest changes)
npm run stop:all && npm run dev-server & npm run start:sample

# Kill dev server if port 3000 is stuck
lsof -ti:3000 | xargs kill -9

# Check if dev server is running
lsof -ti:3000
```

---

## 📊 Excel Template Structure

### Workbook Overview

Your Excel workbook must contain:
1. **"Event Info" sheet** - Event details and staff list
2. **"Results" sheet** - All competition results from all divisions

### Event Info Sheet

**Section 1: Event Information (Rows 1-5)**

Vertical key-value pairs (Column A = Label, Column B = Value):

| Column A | Column B |
|----------|----------|
| Event Name | Your Event Name |
| Event Start Date | 2024-01-15T09:00:00Z |
| Event End Date | 2024-01-15T18:00:00Z |
| Event Location | City, State |
| Score Capture Type | Digital or Paper |

**Important:** Dates must be in ISO 8601 format: `YYYY-MM-DDTHH:MM:SSZ`

**Section 2: Staff List (Starting Row 7)**

Horizontal table with headers:

| Staff ID | Staff Type | Staff Name | Staff Email | Staff Phone |
|----------|------------|------------|-------------|-------------|
| 001 | EVENT_DIRECTOR | John Doe | john@example.com | 555-1234 |
| 002 | CHIEF_JUDGE_PRIMARY | Jane Smith | jane@example.com | 555-5678 |

**Valid Staff Types:**
- `EVENT_DIRECTOR` (required: at least 1)
- `CHIEF_JUDGE_PRIMARY` (required: at least 1)
- `CHIEF_JUDGE_SECONDARY`
- `RAW_SCORE_JUDGE`
- `SCORE_PERSON`

### Results Sheet

The Results sheet contains all competition results from all divisions in a single table:

**Headers (Row 1):**
```
Division Type | Round Type | Participant1 ID | Participant1 Type | Participant1 Name |
Participant2 ID | Participant2 Type | Participant2 Name | Callback |
Judge1 ID | Judge1 Name | Judge1 Score | Judge1 Violation |
Judge2 ID | Judge2 Name | Judge2 Score | Judge2 Violation | ...
```

**Valid Division Types:**
- `Newcomer`
- `Novice`
- `Intermediate`
- `Advanced`
- `AllStar`
- `Champions`
- `Masters`
- `Juniors`
- `Sophisticated`

**Prelims/Quarters/Semis Example:**
- Solo competitors (Participant2 columns empty)
- Callback: `Yes`, `No`, `Alt1`, `Alt2`, `Alt3`
- Scores: `10` (called back) or `0` (not called back)

**Finals Example:**
- Couples (both Participant1 and Participant2 filled)
- No Callback column needed
- Scores: Placement numbers `1`, `2`, `3`, etc.

**Participant Types:**
- `Leader`
- `Follower`

**Example Data:**
```
Division Type | Round Type | Participant1 ID | Participant1 Type | Participant1 Name | ...
Novice        | Prelims    | 100             | Leader            | John Doe          | ...
Novice        | Finals     | 100             | Leader            | John Doe          | ...
Intermediate  | Prelims    | 200             | Follower          | Jane Smith        | ...
Advanced      | Finals     | 300             | Leader            | Bob Johnson       | ...
```

---

## 📁 Sample Data

The project includes sample files to help you get started:

### Files

- **`example-results.xlsx`** - Pre-generated Excel workbook with sample data
- **`create-sample-from-json.py`** - Python script to convert JSON to Excel

### Using Sample Data

**Option 1: Use the pre-generated Excel file**
```bash
npm run start:sample
```

**Option 2: Generate from JSON**
```bash
# Edit example-results.json with your data
python3 create-sample-from-json.py
# Opens example-results.xlsx
```

### Sample Data Contents

The sample workbook includes:
- **Event Info**: "The Test Event" with 3 staff members
- **Novice Division**:
  - Prelims: 45 competitors (20 Leaders, 25 Followers)
  - Finals: 10 couples
  - 4 judges scoring each competitor

---

## 🏗️ Architecture

### Project Structure

```
src/taskpane/
├── excel.ts                    # Main orchestration logic
├── taskpane.html               # UI
├── taskpane.css                # Styles
├── types/
│   ├── ApiTypes.ts             # API request/response types
│   └── ExcelTypes.ts           # Excel data structure types
└── services/
    ├── ApiClient.ts            # HTTP client with Bearer auth
    ├── ExcelDataReader.ts      # Read data from Excel sheets
    ├── DataTransformer.ts      # Transform Excel → API JSON
    └── CellMapper.ts           # Map JSON paths to Excel cells
```

### Data Flow

```
Excel Workbook
    ↓
ExcelDataReader (reads sheets)
    ↓
ExcelData (internal format)
    ↓
DataTransformer (transforms to API format)
    ↓
EventResultsRequest (API JSON)
    ↓
ApiClient (HTTP POST with Bearer auth)
    ↓
WSDC API (validate or submit)
    ↓
ValidationResponse (errors or success)
    ↓
CellMapper (highlights error cells)
    ↓
UI (displays results)
```

### Key Components

**ExcelDataReader**
- Reads "Event Info" sheet for event details and staff
- Reads "Results" sheet for all competitor data across all divisions
- Groups data by division type from the Division Type column
- Handles empty cells and data validation

**DataTransformer**
- Converts Excel format to WSDC API JSON format
- Groups competitors by round type
- Structures judges and scores correctly

**ApiClient**
- Makes HTTP requests to WSDC API
- Handles Bearer token authentication
- Includes detailed console logging for debugging

**CellMapper**
- Maps API error paths to Excel cell addresses
- Highlights error cells in red
- Helps users quickly find and fix errors

## 🤝 Contributing

This is a custom add-in for WSDC. For questions or issues, please contact the development team.

