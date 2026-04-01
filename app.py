import os
import xml.etree.ElementTree as ET
from flask import Flask, render_template, request, jsonify
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Side
from datetime import datetime
from pathlib import Path

app = Flask(__name__)

# Configuration
XML_FILE_PATH = os.path.join(os.path.dirname(__file__), 'data.xml')
EXCEL_FILE_PATH = os.path.join(str(Path.home()), 'Downloads', 'Translation_Check_Results.xlsx')
ACTIVE_SHEET = 'Sheet'  # Default sheet name

def extract_keys_from_xml(xml_path):
    """Extract all key attributes from message elements"""
    keys = []
    try:
        tree = ET.parse(xml_path)
        root = tree.getroot()
        
        # Find all message elements and get their key attribute
        for message in root.findall('.//message'):
            key = message.get('key')
            if key:
                keys.append(key)
    except Exception as e:
        print(f"Error reading XML: {e}")
    
    return keys

def search_in_xml(search_string):
    """Search for exact, case-sensitive match in XML keys"""
    keys = extract_keys_from_xml(XML_FILE_PATH)
    return search_string in keys

def update_excel(search_string, status):
    """Append search result to Excel file with serial number and timestamp"""
    global ACTIVE_SHEET
    try:
        # Define border style
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Check if Excel file exists
        if os.path.exists(EXCEL_FILE_PATH):
            wb = load_workbook(EXCEL_FILE_PATH)
            # Get or create the active sheet
            if ACTIVE_SHEET in wb.sheetnames:
                ws = wb[ACTIVE_SHEET]
            else:
                ws = wb.active
            
            # Find the last serial number
            last_row = ws.max_row
            serial_number = last_row if last_row > 1 else 1
        else:
            # Create new Excel file with headers
            wb = Workbook()
            ws = wb.active
            ws.title = ACTIVE_SHEET
            ws['A1'] = 'Serial Number'
            ws['B1'] = 'Search String'
            ws['C1'] = 'Status'
            ws['D1'] = 'Timestamp'
            
            # Apply border to headers
            for col in ['A1', 'B1', 'C1', 'D1']:
                ws[col].border = thin_border
            
            serial_number = 1
        
        # Find next empty row
        next_row = ws.max_row + 1
        
        # Get current timestamp
        timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        
        # Add data
        ws[f'A{next_row}'] = serial_number
        ws[f'B{next_row}'] = search_string
        ws[f'C{next_row}'] = status
        ws[f'D{next_row}'] = timestamp
        
        # Apply borders to all cells
        for col in ['A', 'B', 'C', 'D']:
            ws[f'{col}{next_row}'].border = thin_border
        
        # Adjust column widths
        ws.column_dimensions['A'].width = 15
        ws.column_dimensions['B'].width = 30
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 20
        
        wb.save(EXCEL_FILE_PATH)
        return True, f"Results saved to sheet '{ACTIVE_SHEET}'"
    except Exception as e:
        return False, f"Error updating Excel: {str(e)}"

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/search', methods=['POST'])
def api_search():
    data = request.json
    search_string = data.get('search_string', '')
    
    if not search_string:
        return jsonify({'error': 'Search string cannot be empty'}), 400
    
    # Check if XML file exists
    if not os.path.exists(XML_FILE_PATH):
        return jsonify({'error': 'XML file not found'}), 404
    
    # Search in XML keys
    found = search_in_xml(search_string)
    status = 'present' if found else 'not-present'
    
    # Update Excel
    success, message = update_excel(search_string, status)
    
    return jsonify({
        'found': found,
        'search_string': search_string,
        'status': status,
        'message': message
    })

@app.route('/api/check-files', methods=['GET'])
def check_files():
    """Check if required files exist"""
    xml_exists = os.path.exists(XML_FILE_PATH)
    return jsonify({
        'xml_exists': xml_exists,
        'xml_path': XML_FILE_PATH,
        'excel_path': EXCEL_FILE_PATH
    })

@app.route('/api/upload', methods=['POST'])
def upload_file():
    """Handle XML file upload"""
    try:
        # Check if file is in request
        if 'file' not in request.files:
            return jsonify({'error': 'No file uploaded'}), 400
        
        file = request.files['file']
        
        if file.filename == '':
            return jsonify({'error': 'No file selected'}), 400
        
        # Check if file is XML
        if not file.filename.endswith('.xml'):
            return jsonify({'error': 'Only XML files are allowed'}), 400
        
        # Validate XML structure
        try:
            file_content = file.read()
            ET.fromstring(file_content)
        except Exception as e:
            return jsonify({'error': f'Invalid XML file: {str(e)}'}), 400
        
        # Save the file
        with open(XML_FILE_PATH, 'wb') as f:
            f.write(file_content)
        
        return jsonify({
            'success': True,
            'message': f'File "{file.filename}" uploaded successfully and set as source of truth',
            'file_path': XML_FILE_PATH
        }), 200
    
    except Exception as e:
        return jsonify({'error': f'Upload failed: {str(e)}'}), 500

@app.route('/api/refresh-excel', methods=['POST'])
def refresh_excel():
    """Delete Excel file to refresh/clear all data"""
    try:
        if os.path.exists(EXCEL_FILE_PATH):
            os.remove(EXCEL_FILE_PATH)
            return jsonify({
                'success': True,
                'message': 'Excel file has been cleared successfully. All previous search records deleted.'
            }), 200
        else:
            return jsonify({
                'success': True,
                'message': 'No Excel file found. Already clear.'
            }), 200
    except Exception as e:
        return jsonify({'error': f'Failed to refresh: {str(e)}'}), 500

@app.route('/api/create-sheet', methods=['POST'])
def create_sheet():
    """Create a new sheet in Excel file"""
    global ACTIVE_SHEET
    try:
        data = request.get_json() or {}
        sheet_name = data.get('sheet_name', '').strip()
        
        # If no custom name provided, generate one with timestamp
        if not sheet_name:
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            new_sheet_name = f'Sheet_{timestamp}'
        else:
            # Validate sheet name length
            if len(sheet_name) > 31:
                return jsonify({'error': 'Sheet name must be 31 characters or less'}), 400
            
            # Check for invalid characters
            invalid_chars = ['\\', '/', '?', '*', '[', ']']
            if any(char in sheet_name for char in invalid_chars):
                return jsonify({'error': 'Sheet name cannot contain: \\ / ? * [ ]'}), 400
            
            new_sheet_name = sheet_name
        
        # Define border style
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Load or create workbook
        if os.path.exists(EXCEL_FILE_PATH):
            wb = load_workbook(EXCEL_FILE_PATH)
        else:
            wb = Workbook()
            wb.remove(wb.active)
        
        # Create new sheet
        ws = wb.create_sheet(new_sheet_name)
        
        # Add headers
        ws['A1'] = 'Serial Number'
        ws['B1'] = 'Search String'
        ws['C1'] = 'Status'
        ws['D1'] = 'Timestamp'
        
        # Apply border to headers
        for col in ['A1', 'B1', 'C1', 'D1']:
            ws[col].border = thin_border
        
        # Adjust column widths
        ws.column_dimensions['A'].width = 15
        ws.column_dimensions['B'].width = 30
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 20
        
        wb.save(EXCEL_FILE_PATH)
        
        # Update active sheet
        ACTIVE_SHEET = new_sheet_name
        
        return jsonify({
            'success': True,
            'message': f'New sheet "{new_sheet_name}" created and is now active',
            'sheet_name': new_sheet_name
        }), 200
    except Exception as e:
        return jsonify({'error': f'Failed to create sheet: {str(e)}'}), 500

@app.route('/api/get-active-sheet', methods=['GET'])
def get_active_sheet():
    """Get the currently active sheet name"""
    return jsonify({
        'active_sheet': ACTIVE_SHEET
    }), 200

@app.route('/api/get-sheets', methods=['GET'])
def get_sheets():
    """Get all sheet names from Excel file"""
    try:
        if os.path.exists(EXCEL_FILE_PATH):
            wb = load_workbook(EXCEL_FILE_PATH)
            sheets = wb.sheetnames
            return jsonify({
                'sheets': sheets,
                'active_sheet': ACTIVE_SHEET
            }), 200
        else:
            return jsonify({
                'sheets': ['Sheet'],
                'active_sheet': 'Sheet'
            }), 200
    except Exception as e:
        return jsonify({'error': f'Failed to get sheets: {str(e)}'}), 500

@app.route('/api/set-active-sheet', methods=['POST'])
def set_active_sheet():
    """Set the active sheet for writing search results"""
    global ACTIVE_SHEET
    try:
        data = request.json
        sheet_name = data.get('sheet_name', '')
        
        if not sheet_name:
            return jsonify({'error': 'Sheet name is required'}), 400
        
        # Verify sheet exists in workbook
        if os.path.exists(EXCEL_FILE_PATH):
            wb = load_workbook(EXCEL_FILE_PATH)
            if sheet_name not in wb.sheetnames:
                return jsonify({'error': f'Sheet "{sheet_name}" does not exist'}), 400
        
        ACTIVE_SHEET = sheet_name
        
        return jsonify({
            'success': True,
            'message': f'Active sheet changed to "{sheet_name}"',
            'active_sheet': ACTIVE_SHEET
        }), 200
    except Exception as e:
        return jsonify({'error': f'Failed to set sheet: {str(e)}'}), 500

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)