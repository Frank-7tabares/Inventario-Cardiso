import http.server
import socketserver
import json
import urllib.request
import urllib.error
import base64
import os
import openpyxl
import shutil
import zipfile
import re
from openpyxl.utils import get_column_letter

PORT = 5000
EXCEL_PATH = "INVENTARIO 1 AGOSTO 2026 FINAL.xlsm"

def similarity(s1, s2):
    s1, s2 = s1.lower().strip(), s2.lower().strip()
    if s1 == s2:
        return 1.0
    
    # Simple edit distance (Levenshtein)
    m, n = len(s1), len(s2)
    dp = [[0] * (n + 1) for _ in range(m + 1)]
    for i in range(m + 1):
        dp[i][0] = i
    for j in range(n + 1):
        dp[0][j] = j
    for i in range(1, m + 1):
        for j in range(1, n + 1):
            if s1[i-1] == s2[j-1]:
                dp[i][j] = dp[i-1][j-1]
            else:
                dp[i][j] = 1 + min(dp[i-1][j], dp[i][j-1], dp[i-1][j-1])
    distance = dp[m][n]
    max_len = max(m, n)
    if max_len == 0:
        return 1.0
    return 1.0 - (distance / max_len)

def token_similarity(s1, s2):
    s1_clean = s1.lower().replace('*', ' ').replace('x', ' ').replace('-', ' ').replace(',', ' ')
    s2_clean = s2.lower().replace('*', ' ').replace('x', ' ').replace('-', ' ').replace(',', ' ')
    s1_words = set(s1_clean.split())
    s2_words = set(s2_clean.split())
    if not s1_words or not s2_words:
        return 0.0
    intersection = s1_words.intersection(s2_words)
    union = s1_words.union(s2_words)
    return len(intersection) / len(union)

def match_score(s1, s2):
    # Combine edit distance and token overlap
    lev = similarity(s1, s2)
    tok = token_similarity(s1, s2)
    return 0.4 * lev + 0.6 * tok

def get_cell_value_and_formula(cell_xml):
    f_match = re.search(r'<f[^>]*>(.*?)</f>', cell_xml)
    v_match = re.search(r'<v[^>]*>(.*?)</v>', cell_xml)
    return (v_match.group(1) if v_match else None), (f_match.group(1) if f_match else None)

def rebuild_cell_xml(cell_xml, cell_ref, new_value, new_formula=None):
    s_match = re.search(r'\bs="(\d+)"', cell_xml)
    s_attr = f' s="{s_match.group(1)}"' if s_match else ''
    
    if new_formula:
        return f'<c r="{cell_ref}"{s_attr}><f>{new_formula}</f></c>'
    elif new_value is not None and str(new_value).strip() != "":
        val_str = str(new_value).strip()
        try:
            float(val_str)
            return f'<c r="{cell_ref}"{s_attr}><v>{val_str}</v></c>'
        except ValueError:
            return f'<c r="{cell_ref}"{s_attr} t="inlineStr"><is><t>{val_str}</t></is></c>'
    else:
        return f'<c r="{cell_ref}"{s_attr}/>'

# Load excel items
def get_excel_items():
    if not os.path.exists(EXCEL_PATH):
        return []
    
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    sheet = wb["INVENTARIO"]
    
    wb_formulas = openpyxl.load_workbook(EXCEL_PATH, data_only=False)
    sheet_formulas = wb_formulas["INVENTARIO"]
    
    items = []
    # Columns:
    # A (1): TIPO, B (2): PROVEEDOR, C (3): DESCRIPTION, D (4): QTY, E (5): UNIT_PKG, F (6): COST, G (7): TOTAL, H (8): DIFF, T (20): PREV_QTY
    for r in range(4, 461):
        desc = sheet.cell(row=r, column=3).value
        # If there's no description, we skip unless it's a specific row with formulas
        if not desc:
            continue
            
        qty_val = sheet.cell(row=r, column=4).value
        qty_formula = sheet_formulas.cell(row=r, column=4).value
        
        prev_qty_val = sheet.cell(row=r, column=20).value
        prev_qty_formula = sheet_formulas.cell(row=r, column=20).value
        
        final_qty = str(qty_val) if qty_val is not None and str(qty_val).strip() != "" else (str(qty_formula) if qty_formula is not None and str(qty_formula).strip() != "" else "")
        final_prev_qty = str(prev_qty_val) if prev_qty_val is not None and str(prev_qty_val).strip() != "" else (str(prev_qty_formula) if prev_qty_formula is not None and str(prev_qty_formula).strip() != "" else "")

        item = {
            "row": r,
            "type": sheet.cell(row=r, column=1).value or "OTRO",
            "provider": sheet.cell(row=r, column=2).value or "",
            "name": desc,
            "quantity": final_qty,
            "quantity_formula": str(qty_formula) if qty_formula is not None and str(qty_formula).startswith("=") else "",
            "unit_pkg": sheet.cell(row=r, column=5).value or 1,
            "cost_kg": sheet.cell(row=r, column=6).value or 0,
            "total": sheet.cell(row=r, column=7).value or 0,
            "difference": sheet.cell(row=r, column=8).value or "",
            "prev_quantity": final_prev_qty,
            "prev_quantity_formula": str(prev_qty_formula) if prev_qty_formula is not None and str(prev_qty_formula).startswith("=") else ""
        }
        items.append(item)
        
    wb.close()
    wb_formulas.close()
    return items

class InventoryHandler(http.server.SimpleHTTPRequestHandler):
    
    def end_headers(self):
        # Allow CORS
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type, X-Gemini-API-Key')
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(200)
        self.end_headers()

    def do_GET(self):
        if self.path == "/" or self.path == "/index.html":
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            with open("index.html", "rb") as f:
                self.wfile.write(f.read())
        elif self.path == "/logo.png":
            if os.path.exists("logo.png"):
                self.send_response(200)
                self.send_header("Content-Type", "image/png")
                self.end_headers()
                with open("logo.png", "rb") as f:
                    self.wfile.write(f.read())
            else:
                self.send_response(404)
                self.end_headers()
        elif self.path == "/api/inventory":
            try:
                items = get_excel_items()
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                self.wfile.write(json.dumps({"success": True, "items": items}).encode("utf-8"))
            except Exception as e:
                self.send_response(500)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                self.wfile.write(json.dumps({"success": False, "error": str(e)}).encode("utf-8"))
        elif self.path.endswith(".xlsm"):
            # Serve exported files directly from the current directory
            from urllib.parse import unquote
            filename = os.path.basename(unquote(self.path))
            if os.path.exists(filename):
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.ms-excel.sheet.macroEnabled.12")
                self.end_headers()
                with open(filename, "rb") as f:
                    self.wfile.write(f.read())
            else:
                self.send_response(404)
                self.end_headers()
        else:
            # Fallback to default handler
            super().do_GET()

    def do_POST(self):
        content_length = int(self.headers['Content-Length'])
        post_data = self.rfile.read(content_length)
        
        if self.path == "/api/upload-ocr":
            try:
                req_json = json.loads(post_data.decode("utf-8"))
                image_base64_full = req_json.get("image")
                api_key = self.headers.get("X-Gemini-API-Key") or os.environ.get("GEMINI_API_KEY")
                
                if not api_key:
                    self.send_response(400)
                    self.send_header("Content-Type", "application/json")
                    self.end_headers()
                    self.wfile.write(json.dumps({"success": False, "error": "API Key de Gemini no proporcionada. Por favor ingrésala en la interfaz."}).encode("utf-8"))
                    return
                
                # Extract pure base64 data and mime type
                if "," in image_base64_full:
                    header, base64_data = image_base64_full.split(",", 1)
                    mime_type = header.split(";")[0].split(":")[1]
                else:
                    base64_data = image_base64_full
                    mime_type = "image/jpeg"
                
                gemini_url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={api_key}"
                
                prompt = (
                    "Eres un asistente experto en transcripción de inventarios manuscritos de plantas de alimentos.\n"
                    "Analiza la imagen adjunta de la hoja de inventario manuscrita de la empresa de carnes frías Cardiso.\n"
                    "Debes transcribir con precisión milimétrica todos los nombres de productos escritos a mano y su cantidad correspondiente.\n"
                    "REGLAS CRÍTICAS PARA CANTIDADES:\n"
                    "1. Si la cantidad es un número entero simple, escribe ese número (ej. '186', '5', '3').\n"
                    "2. Si la cantidad es una expresión matemática (ej. '36+32', '25+10', '1+1', '75+14.5'), transcríbela tal cual (ej. '36+32').\n"
                    "3. Si la cantidad incluye unidades y fracciones o multiplicaciones (ej. '56*6.85'), consérvala (ej. '56*6.85').\n"
                    "4. Si la cantidad indica kilos y gramos (ej. '8 kilos y 185 gramos', '8.185', '8k 185g'), transcríbela como una suma decimal de kilos (ej. '8+0.185' o '8.185'). Recuerda dividir los gramos por 1000. Por ejemplo: '8 kilos y 185 gramos' es '=8+0.185' o '8+0.185'; '10 kilos y 500 gramos' es '10+0.5'.\n"
                    "5. Si no hay cantidad o hay tachones, escribe '-'.\n\n"
                    "Responde estrictamente en formato JSON con la siguiente estructura, sin bloques de código markdown ni explicaciones:\n"
                    "{\n"
                    "  \"items\": [\n"
                    "    { \"scanned_name\": \"Nombre del producto manuscrito\", \"scanned_qty\": \"Cantidad o fórmula transcrita\" }\n"
                    "  ]\n"
                    "}"
                )
                
                payload = {
                    "contents": [
                        {
                            "parts": [
                                {
                                    "text": prompt
                                },
                                {
                                    "inlineData": {
                                        "mimeType": mime_type,
                                        "data": base64_data
                                    }
                                }
                            ]
                        }
                    ],
                    "generationConfig": {
                        "responseMimeType": "application/json"
                    }
                }
                
                req = urllib.request.Request(
                    gemini_url,
                    data=json.dumps(payload).encode("utf-8"),
                    headers={"Content-Type": "application/json"}
                )
                
                print("Sending image to Gemini API for OCR...")
                with urllib.request.urlopen(req) as response:
                    res_body = response.read().decode("utf-8")
                    gemini_res = json.loads(res_body)
                
                # Parse output from Gemini
                text_output = gemini_res["candidates"][0]["content"]["parts"][0]["text"]
                scanned_data = json.loads(text_output)
                scanned_items = scanned_data.get("items", [])
                
                # Get excel items for matching
                excel_items = get_excel_items()
                
                # Run fuzzy matching
                matched_results = []
                for s_item in scanned_items:
                    s_name = s_item.get("scanned_name", "")
                    s_qty = s_item.get("scanned_qty", "")
                    
                    if not s_name:
                        continue
                        
                    best_match = None
                    best_score = -1.0
                    
                    for ex_item in excel_items:
                        score = match_score(s_name, ex_item["name"])
                        if score > best_score:
                            best_score = score
                            best_match = ex_item
                    
                    match_row = None
                    matched_name = None
                    if best_match and best_score > 0.45:
                        match_row = best_match["row"]
                        matched_name = best_match["name"]
                    
                    matched_results.append({
                        "scanned_name": s_name,
                        "scanned_qty": s_qty,
                        "matched_row": match_row,
                        "matched_name": matched_name,
                        "score": round(best_score * 100, 1)
                    })
                
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                self.wfile.write(json.dumps({"success": True, "matches": matched_results}).encode("utf-8"))
                
            except urllib.error.HTTPError as he:
                err_content = he.read().decode("utf-8")
                print(f"Gemini API HTTP Error: {he.code} | {err_content}")
                self.send_response(500)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                self.wfile.write(json.dumps({"success": False, "error": f"API Error: {he.code} | {err_content}"}).encode("utf-8"))
            except Exception as e:
                import traceback
                traceback.print_exc()
                self.send_response(500)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                self.wfile.write(json.dumps({"success": False, "error": str(e)}).encode("utf-8"))
        elif self.path == "/api/export-excel":
            try:
                req_json = json.loads(post_data.decode("utf-8"))
                new_data = req_json.get("inventory_data", {}) # dict mapping row_number -> quantity (str)
                month_name = req_json.get("month_name", "AGOSTO 2026").upper()
                
                if not os.path.exists(EXCEL_PATH):
                    self.send_response(404)
                    self.send_header("Content-Type", "application/json")
                    self.end_headers()
                    self.wfile.write(json.dumps({"success": False, "error": f"Archivo base {EXCEL_PATH} no encontrado."}).encode("utf-8"))
                    return
                
                export_filename = f"INVENTARIO 1 {month_name} 3.xlsm"
                export_path = os.path.join(os.getcwd(), export_filename)
                
                # 1. Read sheet2.xml directly from the template
                with zipfile.ZipFile(EXCEL_PATH, 'r') as z:
                    sheet2_xml = z.read("xl/worksheets/sheet2.xml").decode("utf-8")
                
                # 2. Modify sheet2_xml content (copy D to T, overwrite D with new_data)
                cell_pattern = re.compile(r'(<c r="([A-Z]+)\d+"[^>]*>(?:(?!<c ).)*?</c>|<c r="([A-Z]+)\d+"[^>]*/>)')
                
                def replace_row(match):
                    row_tag = match.group(1)
                    cells_content = match.group(2)
                    row_close = match.group(3)
                    
                    row_num_match = re.search(r'\br="(\d+)"', row_tag)
                    if not row_num_match:
                        return match.group(0)
                    row_num = int(row_num_match.group(1))
                    
                    if not (4 <= row_num <= 460):
                        return match.group(0)
                    
                    matches = cell_pattern.findall(cells_content)
                    row_cells = {}
                    for cell_xml, col1, col2 in matches:
                        col = col1 if col1 else col2
                        row_cells[col] = cell_xml
                        
                    # Copy D to T
                    d_val, d_form = None, None
                    if 'D' in row_cells:
                        d_val, d_form = get_cell_value_and_formula(row_cells['D'])
                        
                    if d_val is not None or d_form is not None:
                        new_t_val, new_t_form = d_val, d_form
                        if 'T' in row_cells:
                            row_cells['T'] = rebuild_cell_xml(row_cells['T'], f"T{row_num}", new_t_val, new_t_form)
                        else:
                            if new_t_form:
                                row_cells['T'] = f'<c r="T{row_num}" s="2"><f>{new_t_form}</f></c>'
                            else:
                                row_cells['T'] = f'<c r="T{row_num}" s="2"><v>{new_t_val}</v></c>'
                    else:
                        if 'T' in row_cells:
                            row_cells['T'] = f'<c r="T{row_num}" s="2"/>'
                            
                    # Write new D
                    row_str = str(row_num)
                    if row_str in new_data:
                        qty_str = str(new_data[row_str]).strip()
                        if qty_str in ["", "-", "="]:
                            new_d_val, new_d_form = None, None
                        elif qty_str.startswith("="):
                            new_d_val, new_d_form = None, qty_str[1:]
                        elif any(op in qty_str for op in ["+", "*", "/"]):
                            new_d_val, new_d_form = None, qty_str
                        else:
                            new_d_val, new_d_form = qty_str, None
                            
                        if 'D' in row_cells:
                            row_cells['D'] = rebuild_cell_xml(row_cells['D'], f"D{row_num}", new_d_val, new_d_form)
                        else:
                            if new_d_form:
                                row_cells['D'] = f'<c r="D{row_num}" s="17"><f>{new_d_form}</f></c>'
                            else:
                                row_cells['D'] = f'<c r="D{row_num}" s="17"><v>{new_d_val}</v></c>'
                    else:
                        if 'D' in row_cells:
                            row_cells['D'] = f'<c r="D{row_num}" s="17"/>'
                            
                    sorted_cols = sorted(row_cells.keys(), key=lambda x: (len(x), x))
                    assembled_cells = "".join(row_cells[c] for c in sorted_cols)
                    return f"{row_tag}{assembled_cells}{row_close}"
                
                # Apply replacements
                modified_xml = re.sub(r'(<row r="\d+"[^>]*>)(.*?)(</row>)', replace_row, sheet2_xml, flags=re.DOTALL)
                
                # Update headers
                g2_pattern = r'<c r="G2"[^>]*>.*?</c>|<c r="G2"[^>]*/>'
                new_g2 = f'<c r="G2" s="6" t="inlineStr"><is><t>{month_name}</t></is></c>'
                modified_xml = re.sub(g2_pattern, new_g2, modified_xml)

                t3_pattern = r'<c r="T3"[^>]*>.*?</c>|<c r="T3"[^>]*/>'
                new_t3 = '<c r="T3" s="7" t="inlineStr"><is><t>2026-06-01 00:00:00</t></is></c>'
                modified_xml = re.sub(t3_pattern, new_t3, modified_xml)

                # 3. Create the final exported ZIP file
                shutil.copy(EXCEL_PATH, export_path)
                temp_zip_path = export_path + ".tmp"
                
                with zipfile.ZipFile(export_path, 'r') as yin:
                    with zipfile.ZipFile(temp_zip_path, 'w', zipfile.ZIP_DEFLATED) as yout:
                        for item in yin.infolist():
                            # Skip calcChain to force clean rebuild on load
                            if item.filename == "xl/calcChain.xml":
                                continue
                            elif item.filename == "xl/worksheets/sheet2.xml":
                                yout.writestr(item, modified_xml.encode("utf-8"))
                            else:
                                yout.writestr(item, yin.read(item.filename))
                                
                if os.path.exists(export_path):
                    os.remove(export_path)
                os.rename(temp_zip_path, export_path)
                
                # Copy to Downloads for easy access
                downloads_path = os.path.join(r"c:\Users\frank\Downloads", export_filename)
                try:
                    if os.path.exists(downloads_path):
                        os.remove(downloads_path)
                    shutil.copy(export_path, downloads_path)
                    print(f"Copiado a descargas exitosamente: {downloads_path}")
                except Exception as de:
                    print(f"Error copying to downloads: {de}")
                
                print(f"Workbook exported successfully using safe XML save: {export_filename}")
                
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                self.wfile.write(json.dumps({"success": True, "download_filename": export_filename}).encode("utf-8"))
                
            except Exception as e:
                import traceback
                traceback.print_exc()
                self.send_response(500)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                self.wfile.write(json.dumps({"success": False, "error": str(e)}).encode("utf-8"))
        else:
            self.send_response(404)
            self.end_headers()

def run_server():
    server_address = ('', PORT)
    socketserver.TCPServer.allow_reuse_address = True
    with socketserver.TCPServer(server_address, InventoryHandler) as httpd:
        print(f"Server started at http://localhost:{PORT}")
        httpd.serve_forever()

if __name__ == '__main__':
    run_server()
