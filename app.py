"""
Pull Sheet Processor - Web Application
Mobile-friendly interface for processing FlexRental pull sheets and prep reports
"""

from flask import Flask, render_template, request, send_file, jsonify
import pdfplumber
import re
from collections import defaultdict
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os
import tempfile
from datetime import datetime
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max file size
app.config['UPLOAD_FOLDER'] = tempfile.gettempdir()

ALLOWED_EXTENSIONS = {'pdf'}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


class PullSheetProcessor:
    """Extract and process pull sheet and prep report data from PDFs"""
    
    def __init__(self):
        self.pull_sheet_data = defaultdict(list)
        self.prep_report_data = defaultdict(dict)
        
    def extract_pull_sheet(self, pdf_path):
        """Extract items from a pull sheet PDF"""
        with pdfplumber.open(pdf_path) as pdf:
            sheet_name = None
            items = []
            
            for page in pdf.pages:
                text = page.extract_text()
                
                name_match = re.search(r'(CG-[A-Z]+)', text)
                if name_match and not sheet_name:
                    sheet_name = name_match.group(1)
                
                lines = text.split('\n')
                for line in lines:
                    match = re.match(r'^(\d+)\s+(.+?)(?:\s+([A-Z]{2,}))?$', line.strip())
                    if match:
                        qty = int(match.group(1))
                        item_name = match.group(2).strip()
                        
                        if item_name.upper() not in ['ITEM', 'QTY', 'NOTES', 'PREP']:
                            items.append({'qty': qty, 'item': item_name})
            
            if sheet_name and items:
                self.pull_sheet_data[sheet_name] = items
                return sheet_name, len(items)
            
            return None, 0
    
    def extract_prep_report(self, pdf_path):
        """Extract prep status from a prep report PDF"""
        with pdfplumber.open(pdf_path) as pdf:
            sheet_name = None
            prep_items = {}
            
            for page in pdf.pages:
                text = page.extract_text()
                
                name_match = re.search(r'Name:\s*(CG-[A-Z]+)', text)
                if name_match and not sheet_name:
                    sheet_name = name_match.group(1)
                
                lines = text.split('\n')
                for line in lines:
                    match = re.match(r'(\d+)\s*/\s*(\d+)\s+(.+?)(?:\s+([A-Z]{2,}))?$', line.strip())
                    if match:
                        prepped = int(match.group(1))
                        total = int(match.group(2))
                        item_name = match.group(3).strip()
                        
                        if item_name not in ['Description', 'ITEM', 'Notes']:
                            prep_items[item_name] = {
                                'prepped': prepped,
                                'total': total,
                                'complete': prepped == total
                            }
            
            if sheet_name and prep_items:
                self.prep_report_data[sheet_name] = prep_items
                return sheet_name, len(prep_items)
            
            return None, 0
    
    def categorize_item(self, item_name):
        """Categorize an item based on its name"""
        item_lower = item_name.lower()
        
        categories = {
            'RIGGING': ['pipe', 'cheeseboro', 'clamp', 'ratchet', 'stage deck', 'leg', 
                       'wood pad', 'allen key', 'shim', 'ladder', 'drape'],
            'LIGHTING': ['chauvet', 'ayrton', 'glp', 'martin', 'pixel line', 'colorforce',
                        'grandma', 'lens', 'gobo', 'well panel', 'leko', 'outcast'],
            'CABLE': ['cable', 'dmx', 'xlr', 'edison', 'true1', 'powercon', 'cat', 'ethernet',
                     'sdi', 'hdmi', 'usb', 'power strip', 'cube tap', 'extension', 'distro'],
            'VIDEO': ['magewell', 'panasonic', 'atem', 'camera riser', 'laptop', 'sager',
                     'totem', 'ki pro', 'flash drive', 'monitor', 'switcher', 'barco'],
            'AUDIO': ['yamaha', 'microphone', 'headset', 'dh5', 'rio', 'audio'],
            'CASES': ['case', 'workbox', 'pelican'],
            'TAPE': ['gaff tape', 'friction tape', 'electrical tape'],
            'TOOLS': ['wrench', 'lamp', 'glove'],
            'NETWORK': ['netron', 'netgear', 'network', 'switch', 'node', 'router'],
            'RACK': ['rack', 'ups', 'drawer'],
            'SAFETY': ['safety cable', 'omega bracket', 'trigger clamp', 'mega-claw'],
            'CONTROL': ['console', 'dust cover', 'lighting rack'],
        }
        
        for category, keywords in categories.items():
            if any(keyword in item_lower for keyword in keywords):
                return category
        
        return 'OTHER'
    
    def generate_zone_sheet(self, output_path):
        """Generate consolidated zone sheet Excel file"""
        consolidated = defaultdict(lambda: {
            'CG-AUD': 0, 'CG-LTG': 0, 'CG-STG': 0, 'CG-VID': 0,
            'total_prepped': 0
        })
        
        for sheet_name, items in self.pull_sheet_data.items():
            for item_data in items:
                item_name = item_data['item']
                qty = item_data['qty']
                consolidated[item_name][sheet_name] = qty
        
        for sheet_name, prep_items in self.prep_report_data.items():
            for item_name, prep_data in prep_items.items():
                if item_name in consolidated:
                    consolidated[item_name]['total_prepped'] += prep_data['prepped']
                else:
                    consolidated[item_name][sheet_name] = prep_data['total']
                    consolidated[item_name]['total_prepped'] = prep_data['prepped']
        
        categorized_items = []
        for item, data in sorted(consolidated.items()):
            category = self.categorize_item(item)
            total_qty = sum(data[sheet] for sheet in ['CG-AUD', 'CG-LTG', 'CG-STG', 'CG-VID'])
            
            categorized_items.append({
                'category': category,
                'item': item,
                'CG-LTG': data['CG-LTG'],
                'CG-STG': data['CG-STG'],
                'CG-AUD': data['CG-AUD'],
                'CG-VID': data['CG-VID'],
                'total': total_qty,
                'prepped': data['total_prepped']
            })
        
        categorized_items.sort(key=lambda x: (x['category'], x['item']))
        
        wb = Workbook()
        sheet = wb.active
        sheet.title = "Consolidated Pullsheet"
        
        header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        header_font = Font(bold=True, color='FFFFFF', size=11)
        complete_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
        incomplete_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
        partial_fill = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        center_align = Alignment(horizontal='center', vertical='center')
        
        headers = ['CATEGORY', 'ITEM', 'CG-LTG', 'CG-STG', 'CG-AUD', 'CG-VID', 'TOTAL', 'PREPPED', 'REMAINING', 'STATUS']
        for col, header in enumerate(headers, 1):
            cell = sheet.cell(row=1, column=col)
            cell.value = header
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center_align
            cell.border = border
        
        widths = [15, 50, 10, 10, 10, 10, 10, 10, 12, 12]
        for col, width in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(col)].width = width
        
        row = 2
        stats = {'complete': 0, 'in_progress': 0, 'not_started': 0}
        
        for item_data in categorized_items:
            total = item_data['total']
            prepped = item_data['prepped']
            remaining = total - prepped
            
            if prepped == 0:
                status = 'NOT STARTED'
                status_fill = incomplete_fill
                stats['not_started'] += 1
            elif prepped >= total:
                status = 'COMPLETE'
                status_fill = complete_fill
                stats['complete'] += 1
            else:
                status = 'IN PROGRESS'
                status_fill = partial_fill
                stats['in_progress'] += 1
            
            sheet.cell(row=row, column=1, value=item_data['category'])
            sheet.cell(row=row, column=2, value=item_data['item'])
            sheet.cell(row=row, column=3, value=item_data['CG-LTG'] if item_data['CG-LTG'] else '')
            sheet.cell(row=row, column=4, value=item_data['CG-STG'] if item_data['CG-STG'] else '')
            sheet.cell(row=row, column=5, value=item_data['CG-AUD'] if item_data['CG-AUD'] else '')
            sheet.cell(row=row, column=6, value=item_data['CG-VID'] if item_data['CG-VID'] else '')
            sheet.cell(row=row, column=7, value=total)
            sheet.cell(row=row, column=8, value=prepped)
            sheet.cell(row=row, column=9, value=remaining)
            sheet.cell(row=row, column=10, value=status)
            
            for col in range(1, 11):
                cell = sheet.cell(row=row, column=col)
                cell.border = border
                if col >= 3:
                    cell.alignment = center_align
            
            sheet.cell(row=row, column=10).fill = status_fill
            row += 1
        
        sheet.freeze_panes = 'A2'
        wb.save(output_path)
        
        return {
            'total_items': len(categorized_items),
            'stats': stats
        }


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/process', methods=['POST'])
def process_pdfs():
    if 'files' not in request.files:
        return jsonify({'error': 'No files uploaded'}), 400
    
    files = request.files.getlist('files')
    
    if not files or files[0].filename == '':
        return jsonify({'error': 'No files selected'}), 400
    
    processor = PullSheetProcessor()
    uploaded_files = []
    
    try:
        # Save uploaded files temporarily
        for file in files:
            if file and allowed_file(file.filename):
                filename = secure_filename(file.filename)
                filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                file.save(filepath)
                uploaded_files.append(filepath)
                
                # Process based on filename
                if 'prep' in filename.lower():
                    processor.extract_prep_report(filepath)
                else:
                    processor.extract_pull_sheet(filepath)
        
        # Generate consolidated pullsheet
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        output_filename = f'consolidated_pullsheet_{timestamp}.xlsx'
        output_path = os.path.join(app.config['UPLOAD_FOLDER'], output_filename)
        
        result = processor.generate_zone_sheet(output_path)
        
        # Clean up uploaded PDFs
        for filepath in uploaded_files:
            try:
                os.remove(filepath)
            except:
                pass
        
        return jsonify({
            'success': True,
            'filename': output_filename,
            'stats': result
        })
        
    except Exception as e:
        # Clean up on error
        for filepath in uploaded_files:
            try:
                os.remove(filepath)
            except:
                pass
        
        return jsonify({'error': str(e)}), 500


@app.route('/download/<filename>')
def download_file(filename):
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], secure_filename(filename))
    
    if not os.path.exists(filepath):
        return jsonify({'error': 'File not found'}), 404
    
    response = send_file(
        filepath,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    
    # Clean up file after sending
    @response.call_on_close
    def cleanup():
        try:
            os.remove(filepath)
        except:
            pass
    
    return response


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
