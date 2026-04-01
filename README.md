# Translation Check - Exact Match Search Tool

A simple web-based application to search for exact, case-sensitive matches in an XML file and log results to an Excel spreadsheet.

## Features

✓ **Exact Case-Sensitive Search** - Matches must be identical, including uppercase/lowercase
✓ **XML Search** - Scans through message values in your XML file
✓ **Excel Logging** - Automatically appends results to Excel (Downloads folder)
✓ **Green/Red Status** - Visual feedback for found/not found results
✓ **Search History** - Tracks recent searches in browser
✓ **Simple UI** - Clean, intuitive interface

## Project Structure

```
Translation Check/
├── app.py                 # Flask backend
├── requirements.txt       # Python dependencies
├── data.xml              # Your XML database file
├── templates/
│   └── index.html        # Web interface
└── README.md             # This file
```

## Setup Instructions

### 1. Install Python Dependencies

```bash
cd "/Users/dinesh/Desktop/Translation Check"
pip install -r requirements.txt
```

### 2. Prepare Your XML File

Replace `data.xml` with your own XML file. The application looks for message elements:

```xml
<catalogue xml:lang="fr">
    <message key="titletext" context="">Your text here</message>
    <message key="another" context="">More text</message>
</catalogue>
```

### 3. Run the Application

```bash
python app.py
```

The server will start at: `http://localhost:5000`

### 4. Open in Browser

Navigate to `http://localhost:5000` in your web browser

## How It Works

1. **Enter Search String** - Type the text you want to find
2. **Click Search** - The text is searched in your XML file
3. **View Result** - Green = Found, Red = Not Found
4. **Check Excel** - Results are automatically saved to your Downloads folder as `Translation_Check_Results.xlsx`

## Search Behavior

- **Case-Sensitive**: "Hello" ≠ "hello"
- **Exact Match**: Searches for exact occurrences in message values
- **Column Structure in Excel**:
  - Column A: Search String
  - Column B: Status (present / not present)

## Example

### Your XML contains:
```xml
<message key="title">Cummins QuickServe Online</message>
```

### Searches:
- `Cummins QuickServe Online` → ✓ **FOUND** (green)
- `cummins quickserve online` → ✗ **NOT FOUND** (red) - case mismatch
- `Cummins` → ✗ **NOT FOUND** (red) - partial match not exact
- `Cummins QuickServe Online` → ✓ **FOUND** (green) - exact match

## Output File Location

Results are saved to:
`~/Downloads/Translation_Check_Results.xlsx`

Each search appends a new row with the search string and status.

## Troubleshooting

**Issue: "XML file not found"**
- Make sure `data.xml` is in the project root directory

**Issue: Results not saving to Excel**
- Check that Downloads folder exists
- Ensure you have write permissions

**Issue: Can't open localhost:5000**
- Make sure Flask is installed: `pip install Flask`
- Check that port 5000 is not in use

## Need to Update XML?

Simply replace `data.xml` with your new XML file and restart the application. No code changes needed!

---

Built with Flask, openpyxl, and vanilla JavaScript.
