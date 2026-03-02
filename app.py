from flask import Flask, request, send_file
from flask_cors import CORS
from docx import Document
from io import BytesIO
import os

app = Flask(__name__)
CORS(app)

TEMPLATE_PATH = 'template.docx'

def replace_text_in_paragraph(paragraph, key, value):
    """Replace text in paragraph runs"""
    if key in paragraph.text:
        for run in paragraph.runs:
            if key in run.text:
                run.text = run.text.replace(key, value)

@app.route('/generate-bol', methods=['POST'])
def generate_bol():
    try:
        data = request.json
        
        # Load template
        doc = Document(TEMPLATE_PATH)
        
        # Replacements mapping
        replacements = {
            'TRAFIGURA ASIA TRADING PTE LTD': data.get('shipper', 'TRAFIGURA ASIA TRADING PTE LTD'),
            'TO THE ORDER OF NATIXIS SINGAPORE': data.get('consignee', 'TO THE ORDER OF NATIXIS SINGAPORE'),
            'XXX': data.get('notify_party', 'XXX'),  # Notify party
            'MT XXX': f"MT {data.get('vessel', 'XXX')}",
            'PULAU SERAYA POWER STATION, SINGAPORE': data.get('port_loading', 'PULAU SERAYA POWER STATION, SINGAPORE'),
            'XXX, INDONESIA': data.get('port_discharge', 'XXX, INDONESIA'),
            'GASOIL': data.get('cargo_desc', 'GASOIL'),
            'Capt. XXXXXXXXXX': f"Capt. {data.get('captain', 'XXXXXXXXXX')}",
        }
        
        # Replace in paragraphs
        for para in doc.paragraphs:
            for old, new in replacements.items():
                if old in para.text:
                    replace_text_in_paragraph(para, old, new)
        
        # Replace in tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        for old, new in replacements.items():
                            if old in para.text:
                                replace_text_in_paragraph(para, old, new)
                    
                    # Handle weight fields
                    cell_text = cell.text
                    if 'Metric Tons' in cell_text and data.get('metric_tons'):
                        for para in cell.paragraphs:
                            if 'Metric Tons' in para.text:
                                para.text = f"Metric Tons\n{data.get('metric_tons')}"
        
        # Save to BytesIO
        output = BytesIO()
        doc.save(output)
        output.seek(0)
        
        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name=f"BOL_{data.get('bl_number', 'SEAMARITIME')}.docx"
        )
    
    except Exception as e:
        return {'error': str(e)}, 500

@app.route('/')
def index():
    return 'BOL API running'

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(debug=False, host='0.0.0.0', port=port)
