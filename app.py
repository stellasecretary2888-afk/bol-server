from flask import Flask, request, send_file
from flask_cors import CORS
from docx import Document
from copy import deepcopy
from io import BytesIO
import os

app = Flask(__name__)
CORS(app)

TEMPLATE_PATH = 'template.docx'

def replace_in_runs(paragraph, old_text, new_text):
    """Replace text in paragraph runs while preserving ALL run formatting."""
    full_text = ''.join([run.text for run in paragraph.runs])
    if old_text not in full_text:
        return False
    # Replace in individual runs first (simple case)
    for run in paragraph.runs:
        if old_text in run.text:
            run.text = run.text.replace(old_text, new_text)
            return True
    # Handle split-run case: rebuild runs preserving format of first run
    if old_text in full_text:
        new_full = full_text.replace(old_text, new_text)
        if paragraph.runs:
            paragraph.runs[0].text = new_full
            for run in paragraph.runs[1:]:
                run.text = ''
        return True
    return False

def replace_in_cell(cell, old_text, new_text):
    """Replace text across all paragraphs in a cell."""
    for para in cell.paragraphs:
        replace_in_runs(para, old_text, new_text)

def set_cell_weight(table, row_idx, col_idx, value):
    """Set a weight value in a specific cell, preserving formatting."""
    try:
        cell = table.rows[row_idx].cells[col_idx]
        for para in cell.paragraphs:
            if para.runs:
                para.runs[0].text = value
                for run in para.runs[1:]:
                    run.text = ''
                return
        # No runs found, just set text
        cell.paragraphs[0].text = value
    except (IndexError, Exception):
        pass

@app.route('/generate-bol', methods=['POST'])
def generate_bol():
    try:
        data = request.json
        doc = Document(TEMPLATE_PATH)
        table = doc.tables[0]

        # ── SHIPPER (Row 1, cols 0-2) ──────────────────────────────
        shipper = data.get('shipper', '')
        if shipper:
            for col in [0, 1, 2]:
                replace_in_cell(table.rows[1].cells[col], 'TRAFIGURA ASIA TRADING PTE LTD', shipper)

        # ── CONSIGNEE (Row 3, cols 0-2) ────────────────────────────
        consignee = data.get('consignee', '')
        if consignee:
            for col in [0, 1, 2]:
                replace_in_cell(table.rows[3].cells[col], 'TO THE ORDER OF NATIXIS SINGAPORE', consignee)

        # ── NOTIFY PARTY (Row 5, cols 0-2) ────────────────────────
        notify = data.get('notify_party', '')
        if notify:
            for col in [0, 1, 2]:
                replace_in_cell(table.rows[5].cells[col], 'XXX', notify)

        # ── B/L NUMBER (Row 5, cols 3-5) ──────────────────────────
        bl_number = data.get('bl_number', '')
        if bl_number:
            # Only replace in cols 3-5, not cols 0-2 (already replaced with notify)
            for col in [3, 4, 5]:
                replace_in_cell(table.rows[5].cells[col], 'XXX', bl_number)

        # ── VESSEL (Row 7, cols 0-2) ───────────────────────────────
        vessel = data.get('vessel', '')
        if vessel:
            vessel_text = f'MT {vessel}' if not vessel.upper().startswith('MT') else vessel
            for col in [0, 1, 2]:
                replace_in_cell(table.rows[7].cells[col], 'MT XXX', vessel_text)

        # ── PORT OF LOADING (Row 9, cols 0-2) ─────────────────────
        port_loading = data.get('port_loading', '')
        if port_loading:
            for col in [0, 1, 2]:
                replace_in_cell(table.rows[9].cells[col], 'PULAU SERAYA POWER STATION, SINGAPORE', port_loading)

        # ── PORT OF DISCHARGE (Row 9, cols 3-6) ───────────────────
        port_discharge = data.get('port_discharge', '')
        if port_discharge:
            for col in [3, 4, 5]:
                try:
                    replace_in_cell(table.rows[9].cells[col], 'XXX, INDONESIA', port_discharge)
                except IndexError:
                    pass

        # ── CARGO DESCRIPTION (Rows 11-15, cols 0-2) ─────────────
        cargo = data.get('cargo_desc', '')
        if cargo:
            for row_idx in [11, 12, 13, 14, 15]:
                for col in [0, 1, 2]:
                    try:
                        replace_in_cell(table.rows[row_idx].cells[col], 'GASOIL', cargo)
                    except IndexError:
                        pass

        # ── WEIGHT VALUES (col 3 = value column) ─────────────────
        weight_map = {
            'metric_tons': 11,
            'long_tons': 12,
            'kl_15c': 13,
            'kl_obs': 14,
            'us_barrels': 15,
        }
        for field, row_idx in weight_map.items():
            value = data.get(field, '')
            if value:
                try:
                    cell = table.rows[row_idx].cells[3]
                    # Value goes in the second paragraph (first is the label)
                    paras = cell.paragraphs
                    if len(paras) >= 2:
                        target_para = paras[1]
                    else:
                        target_para = paras[0]
                    if target_para.runs:
                        target_para.runs[0].text = value
                        for run in target_para.runs[1:]:
                            run.text = ''
                    else:
                        target_para.text = value
                except (IndexError, Exception):
                    pass

        # ── REMARKS (Row 17, all cols) ─────────────────────────────
        remarks = data.get('remarks', '')
        if remarks:
            for col in range(6):
                try:
                    replace_in_cell(table.rows[17].cells[col], '"Clean on Board"', remarks)
                except IndexError:
                    pass

        # ── CAPTAIN / SIGNATURE (Row 20) ───────────────────────────
        captain = data.get('captain', '')
        if captain:
            for col in [2, 3, 4, 5]:
                try:
                    replace_in_cell(table.rows[20].cells[col], 'Capt. XXXXXXXXXX', f'Capt. {captain}')
                    replace_in_cell(table.rows[20].cells[col], 'MT XXX', f'MT {vessel}' if vessel else 'MT XXX')
                except IndexError:
                    pass

        # ── PLACE & DATE OF ISSUE (Row 20, col 0) ─────────────────
        issue_place = data.get('issue_place', '')
        if issue_place:
            replace_in_cell(table.rows[20].cells[0], 'PULAU SERAYA POWER STATION, SINGAPORE', issue_place)
            replace_in_cell(table.rows[20].cells[0], 'XXX January 2026', '')

        # ── Save and return ────────────────────────────────────────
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
        import traceback
        return {'error': str(e), 'trace': traceback.format_exc()}, 500

@app.route('/')
def index():
    return 'Seamaritime BOL API — Running'

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 8080))
    app.run(debug=False, host='0.0.0.0', port=port)
