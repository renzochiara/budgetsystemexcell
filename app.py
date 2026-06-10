from flask import Flask, render_template, request, jsonify, send_file
from flask_cors import CORS
import pandas as pd
import pdfplumber
from openpyxl import load_workbook
from mistralai import Mistral
import os
from datetime import datetime
from dotenv import load_dotenv
import re

load_dotenv()

app = Flask(__name__)
CORS(app)

# Create folders
os.makedirs('uploads', exist_ok=True)
os.makedirs('outputs', exist_ok=True)

# Initialize Mistral
MISTRAL_API_KEY = os.getenv("MISTRAL_API_KEY")
client = Mistral(api_key=MISTRAL_API_KEY)

# Seasonal multipliers
SEASONAL_MULTIPLIERS = {
    "SC": {  # School
        "Jan": 1.2, "Feb": 1.2, "Mar": 1.2, "Apr": 1.1,
        "May": 0.8, "Jun": 0.8, "Jul": 0.8, "Aug": 0.8,
        "Sep": 1.1, "Oct": 1.1, "Nov": 1.2, "Dec": 1.2
    },
    "RG": {  # Regular/Tourism
        "Jan": 0.8, "Feb": 0.8, "Mar": 0.9, "Apr": 0.9,
        "May": 1.3, "Jun": 1.3, "Jul": 1.3, "Aug": 1.2,
        "Sep": 1.0, "Oct": 1.0, "Nov": 0.8, "Dec": 0.8
    }
}

def extract_pdf_data(pdf_path):
    """Extract all data from PDF report"""
    all_data = {
        'transient_revenue': 0,
        'monthly_revenue': 0,
        'total_revenue': 0,
        'expenses': {},
        'occupancy_rate': 0
    }
    
    with pdfplumber.open(pdf_path) as pdf:
        full_text = ''
        for page in pdf.pages:
            full_text += page.extract_text()
            
            # Extract tables
            tables = page.extract_tables()
            for table in tables:
                if not table:
                    continue
                    
                for row in table:
                    row_text = ' '.join([str(cell) for cell in row if cell]).lower()
                    
                    # Find revenue numbers
                    numbers = re.findall(r'[\d,]+\.?\d*', ' '.join([str(cell) for cell in row if cell]))
                    
                    if 'transient' in row_text:
                        for num in numbers:
                            try:
                                value = float(num.replace(',', ''))
                                if value > 1000:  # Likely revenue
                                    all_data['transient_revenue'] = value
                                    break
                            except:
                                pass
                    
                    elif 'monthly' in row_text or 'subscription' in row_text:
                        for num in numbers:
                            try:
                                value = float(num.replace(',', ''))
                                if value > 1000:
                                    all_data['monthly_revenue'] = value
                                    break
                            except:
                                pass
                    
                    elif 'total' in row_text and 'revenue' in row_text:
                        for num in numbers:
                            try:
                                value = float(num.replace(',', ''))
                                if value > 1000:
                                    all_data['total_revenue'] = value
                                    break
                            except:
                                pass
    
    # Calculate total if not found
    if all_data['total_revenue'] == 0:
        all_data['total_revenue'] = all_data['transient_revenue'] + all_data['monthly_revenue']
    
    return all_data

def fix_excel_template(template_path, pdf_data, config):
    """Main function to fix/update Excel template"""
    
    wb = load_workbook(template_path)
    
    # Find the main worksheet
    main_sheet = None
    for sheet in wb.sheetnames:
        if any(keyword in sheet.lower() for keyword in ['stationnement', 'fiche', 'main', 'budget', '1-']):
            main_sheet = sheet
            break
    
    if not main_sheet:
        main_sheet = wb.sheetnames[0]
    
    ws = wb[main_sheet]
    
    # 1. FIX REVENUE CELLS
    revenue_updates = {
        'K17': pdf_data['transient_revenue'],
        'K18': pdf_data['monthly_revenue'],
        'K26': pdf_data['total_revenue']
    }
    
    for cell_ref, value in revenue_updates.items():
        try:
            if value > 0:
                ws[cell_ref] = value
                ws[cell_ref].number_format = '#,##0.00'
                print(f"Updated {cell_ref} to {value}")
        except:
            pass
    
    # 2. FIX MONTHLY PROJECTIONS with seasonal multipliers
    parking_type = config.get('parking_type', 'SC')
    multipliers = SEASONAL_MULTIPLIERS.get(parking_type, SEASONAL_MULTIPLIERS['SC'])
    
    months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
    base_monthly = pdf_data['total_revenue'] / 12 if pdf_data['total_revenue'] > 0 else 10000
    
    for i, month in enumerate(months):
        cell_ref = f'K{20 + i}'  # Assuming row 20-31 for months
        try:
            projected = base_monthly * multipliers[month]
            ws[cell_ref] = projected
            ws[cell_ref].number_format = '#,##0.00'
        except:
            pass
    
    # 3. FIX SUPERVISOR COSTS
    supervisor_hours = config.get('supervisor_hours', 1)
    hourly_rate = 25.0
    monthly_cost = hourly_rate * supervisor_hours * 30
    
    # Find salary sheet
    salary_sheet = None
    for sheet in wb.sheetnames:
        if any(keyword in sheet.lower() for keyword in ['salaire', 'salary', 'personnel', '4-']):
            salary_sheet = sheet
            break
    
    if salary_sheet:
        ws_salary = wb[salary_sheet]
        # Try common cells for supervisor cost
        for cell in ['D10', 'C10', 'B10', 'E10']:
            try:
                ws_salary[cell] = monthly_cost
                ws_salary[cell].number_format = '#,##0.00'
                break
            except:
                pass
    
    # 4. UPDATE METADATA (Parking name, date, etc)
    parking_name = config.get('parking_name', 'CMO142')
    current_date = datetime.now().strftime('%Y-%m-%d')
    
    # Try to find cells with metadata
    metadata_cells = ['B2', 'C2', 'B3', 'C3', 'A1', 'B1']
    for cell in metadata_cells:
        try:
            current_value = str(ws[cell].value) if ws[cell].value else ''
            if 'parking' in current_value.lower() or 'cmo' in current_value.lower():
                ws[cell] = f"{parking_name} - Budget {current_date}"
                break
        except:
            pass
    
    # 5. ADD FORMULAS for calculations if missing
    try:
        # Add total expenses formula if needed
        if ws['K30'].value is None or ws['K30'].value == '':
            ws['K30'] = '=SUM(K20:K29)'
        
        # Add net profit formula
        if ws['K32'].value is None or ws['K32'].value == '':
            ws['K32'] = '=K26-K30'
    except:
        pass
    
    return wb

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_files():
    """Handle file uploads"""
    try:
        excel_file = request.files.get('excel')
        pdf_file = request.files.get('pdf')
        
        if not excel_file or not pdf_file:
            return jsonify({'error': 'Both files required'}), 400
        
        # Save files
        excel_path = os.path.join('uploads', f'template_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
        pdf_path = os.path.join('uploads', f'report_{datetime.now().strftime("%Y%m%d_%H%M%S")}.pdf')
        
        excel_file.save(excel_path)
        pdf_file.save(pdf_path)
        
        # Store paths in session (simple for demo)
        app.config['current_excel'] = excel_path
        app.config['current_pdf'] = pdf_path
        
        # Extract data from PDF
        pdf_data = extract_pdf_data(pdf_path)
        
        return jsonify({
            'success': True,
            'message': 'Files uploaded successfully',
            'preview': pdf_data
        })
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/fix-excel', methods=['POST'])
def fix_excel():
    """Fix the Excel template with PDF data and user config"""
    try:
        data = request.json
        config = {
            'parking_name': data.get('parking_name', 'CMO142'),
            'parking_type': data.get('parking_type', 'SC'),
            'supervisor_hours': float(data.get('supervisor_hours', 1))
        }
        
        excel_path = app.config.get('current_excel')
        pdf_path = app.config.get('current_pdf')
        
        if not excel_path or not pdf_path:
            return jsonify({'error': 'No files uploaded'}), 400
        
        # Extract PDF data
        pdf_data = extract_pdf_data(pdf_path)
        
        # Fix Excel template
        fixed_workbook = fix_excel_template(excel_path, pdf_data, config)
        
        # Save fixed file
        output_filename = f"{config['parking_name']}_budget_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        output_path = os.path.join('outputs', output_filename)
        fixed_workbook.save(output_path)
        
        # Also save a summary report
        summary = {
            'parking': config['parking_name'],
            'type': config['parking_type'],
            'date_generated': datetime.now().isoformat(),
            'revenue': pdf_data,
            'supervisor_cost': 25.0 * config['supervisor_hours'] * 30,
            'file': output_filename
        }
        
        summary_path = output_path.replace('.xlsx', '_summary.json')
        with open(summary_path, 'w') as f:
            json.dump(summary, f, indent=2)
        
        app.config['last_output'] = output_path
        
        return jsonify({
            'success': True,
            'message': f'Excel file fixed successfully!',
            'filename': output_filename,
            'summary': summary
        })
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/download/<filename>')
def download(filename):
    """Download the fixed Excel file"""
    file_path = os.path.join('outputs', filename)
    if os.path.exists(file_path):
        return send_file(file_path, as_attachment=True)
    return jsonify({'error': 'File not found'}), 404

@app.route('/ask-mistral', methods=['POST'])
def ask_mistral():
    """Chat with Mistral AI"""
    try:
        data = request.json
        question = data.get('question', '')
        
        # Get context from current data if available
        context = ""
        if app.config.get('current_pdf'):
            pdf_data = extract_pdf_data(app.config['current_pdf'])
            context = f"\nCurrent PDF shows: Transient Revenue: ${pdf_data['transient_revenue']:,}, Monthly Revenue: ${pdf_data['monthly_revenue']:,}, Total: ${pdf_data['total_revenue']:,}"
        
        response = client.chat.complete(
            model="mistral-small-latest",
            messages=[
                {"role": "system", "content": "You are a budget assistant for parking operations. Help with Excel templates, revenue calculations, and budget planning."},
                {"role": "user", "content": f"{question}{context}"}
            ]
        )
        
        return jsonify({
            'success': True,
            'response': response.choices[0].message.content
        })
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    app.run(debug=True, port=5000)
