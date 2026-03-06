# Excel to JSON Converter

A simple and flexible command‑line tool that converts Excel files (`.xlsx` / `.xls`) into structured JSON.
The tool uses the **left‑most column as the JSON key** and converts all remaining columns into fields.

## Features
- Convert entire workbooks or a specific sheet
- Uses the first column as the JSON dictionary key
- Automatically groups rows with the same key into lists
- Supports multiple sheets
- Optional per‑sheet grouped output
- Pretty‑print JSON output
- Supports `.xlsx` (openpyxl) and `.xls` (xlrd)

## Installation
### 1. Clone or download the project
```bash
git clone https://github.com/your-repo/excel-to-json.git
cd excel-to-json
```
### 2. Create a virtual environment
```bash
python3 -m venv .venv
source .venv/bin/activate
```
### 3. Install dependencies
```bash
pip install -r requirements.txt
```
If you don't have a requirements file:
```bash
pip install pandas openpyxl xlrd
```

## Usage
### Convert an entire Excel file
```bash
python main.py input.xlsx
```
### Convert a specific sheet by name
```bash
python main.py input.xlsx --sheet Sheet1
```
### Convert a specific sheet by index
```bash
python main.py input.xlsx --sheet 0
```
### Pretty‑printed JSON output
```bash
python main.py input.xlsx --pretty
```
### Always output list values
```bash
python main.py input.xlsx --always-list
```
### Group output by sheet name
```bash
python main.py input.xlsx --per-sheet
```
### Specify an output file
```bash
python main.py input.xlsx -o output.json
```

## Example
### Excel Input
| id | name | score |
|----|------|--------|
| a1 | Bob  | 10     |
| a2 | Joe  | 12     |
| a1 | Kim  | 11     |

### JSON Output
```json
{
  "a1": [
    { "name": "Bob", "score": 10 },
    { "name": "Kim", "score": 11 }
  ],
  "a2": {
    "name": "Joe",
    "score": 12
  }
}
```

## Project Structure
```
excel-to-json/
├── main.py
├── requirements.txt
└── README.md
```

## Notes
- `.xlsx` requires `openpyxl`
- `.xls` requires `xlrd`
- The first row of each sheet is treated as column headers
- The left-most column is used as the dictionary key
- Empty rows and empty key values are ignored
- Output JSON is UTF‑8 encoded

## License
MIT License
