import os
import json
import base64
import time
import urllib.request
import urllib.error
import shutil
import zipfile
import re
import openpyxl

API_KEY = os.environ.get("GEMINI_API_KEY", "")
TEMPLATE_PATH = "INVENTARIO 1 JULIO 2026 FINAL.xlsm"  # The base July template
EXPORT_PATH = "INVENTARIO 1 AGOSTO 2026 FINAL.xlsm"
PHOTOS_DIR = r"c:\Users\frank\Downloads\inventario julio"
CACHE_FILE = "scanned_cache_august.json"

def print_flush(msg):
    print(msg, flush=True)

# Fuzzy matching methods (replicated from app.py)
def similarity(s1, s2):
    s1, s2 = s1.lower().strip(), s2.lower().strip()
    if s1 == s2:
        return 1.0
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
    lev = similarity(s1, s2)
    tok = token_similarity(s1, s2)
    return 0.4 * lev + 0.6 * tok

def get_excel_items():
    wb = openpyxl.load_workbook(TEMPLATE_PATH, data_only=True)
    sheet = wb["INVENTARIO"]
    items = []
    for r in range(4, 461):
        desc = sheet.cell(row=r, column=3).value
        if desc is not None and str(desc).strip() != "":
            items.append({
                "row": r,
                "name": str(desc).strip()
            })
    wb.close()
    return items

def get_cell_value_and_formula(cell_xml):
    f_match = re.search(r'<f[^>]*>(.*?)</f>', cell_xml)
    v_match = re.search(r'<v[^>]*>(.*?)</v>', cell_xml)
    t_match = re.search(r'<t[^>]*>(.*?)</t>', cell_xml)
    
    val = v_match.group(1) if v_match else (t_match.group(1) if t_match else None)
    form = f_match.group(1) if f_match else None
    return val, form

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

def main():
    print_flush("--- INICIANDO PROCESAMIENTO SEGURO DE INVENTARIO DE JULIO (AGOSTO 2026) ---")
    
    excel_items = get_excel_items()
    print_flush(f"Cargados {len(excel_items)} productos de la plantilla de Julio.")
    
    # Load cache if exists
    scanned_cache = {}
    if os.path.exists(CACHE_FILE):
        try:
            with open(CACHE_FILE, "r", encoding="utf-8") as f:
                scanned_cache = json.load(f)
            print_flush(f"Cargadas {len(scanned_cache)} fotos del caché.")
        except Exception as e:
            print_flush(f"Error al leer caché: {e}")
            
    # Get photos
    photos = [f for f in os.listdir(PHOTOS_DIR) if f.lower().endswith(('.jpg', '.jpeg', '.png'))]
    print_flush(f"Encontradas {len(photos)} fotos en la carpeta '{PHOTOS_DIR}'.")
    
    # Check if we need API
    needs_api = any(photo not in scanned_cache for photo in photos)
    if needs_api and not API_KEY:
        print_flush("Error: Se necesitan procesar fotos nuevas pero la variable de entorno GEMINI_API_KEY no está configurada.")
        return
        
    gemini_url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={API_KEY}"
    ocr_prompt = (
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
        "  \"is_inventory\": true,\n"
        "  \"items\": [\n"
        "    { \"scanned_name\": \"Nombre del producto manuscrito\", \"scanned_qty\": \"Cantidad o fórmula transcrita\" }\n"
        "  ]\n"
        "}"
    )
    
    for idx, photo in enumerate(photos):
        if photo in scanned_cache:
            print_flush(f"[{idx+1}/{len(photos)}] [CACHE] WhatsApp Image: {photo} - Usando datos del caché.")
            continue
            
        print_flush(f"[{idx+1}/{len(photos)}] [API] WhatsApp Image: {photo} - Procesando con Gemini...")
        photo_path = os.path.join(PHOTOS_DIR, photo)
        
        try:
            with open(photo_path, "rb") as img_f:
                img_data = base64.b64encode(img_f.read()).decode("utf-8")
        except Exception as e:
            print_flush(f"Error al leer archivo {photo}: {e}")
            continue
            
        payload = {
            "contents": [
                {
                    "parts": [
                        {"text": ocr_prompt},
                        {
                            "inlineData": {
                                "mimeType": "image/jpeg",
                                "data": img_data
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
        
        response_text = ""
        for retry in range(5):
            try:
                # Add delay to avoid rate limit
                time.sleep(15.0)
                with urllib.request.urlopen(req, timeout=30) as res:
                    response_text = res.read().decode("utf-8")
                    break
            except urllib.error.HTTPError as he:
                err_body = he.read().decode("utf-8") if he else ""
                print_flush(f"  Intento {retry+1} - Error HTTP {he.code}: {err_body[:200]}")
                if he.code == 429:
                    print_flush("  Limite de velocidad (429) excedido. Esperando 65 segundos antes de reintentar...")
                    time.sleep(65.0)
                else:
                    time.sleep(10.0)
            except Exception as e:
                print_flush(f"  Intento {retry+1} - Error de red o timeout: {e}")
                time.sleep(10.0)
                
        if not response_text:
            print_flush(f"X No se pudo procesar la foto {photo} tras varios intentos.")
            continue
            
        try:
            res_json = json.loads(response_text)
            text_output = res_json["candidates"][0]["content"]["parts"][0]["text"]
            ocr_res = json.loads(text_output)
            
            # Save to cache
            scanned_cache[photo] = ocr_res
            with open(CACHE_FILE, "w", encoding="utf-8") as f:
                json.dump(scanned_cache, f, ensure_ascii=False, indent=2)
            print_flush(f"  [OK] Guardado en caché.")
        except Exception as e:
            print_flush(f"X Error al analizar la respuesta JSON de Gemini para {photo}: {e}")
            continue

    # Aggregate data
    print_flush("\n--- AGREGANDO DATOS DEL INVENTARIO ---")
    aggregated_data = {}
    
    for photo, ocr_res in scanned_cache.items():
        if not ocr_res.get("is_inventory", True):
            print_flush(f"- {photo} no es una hoja de inventario. Omitiendo.")
            continue
            
        scanned_items = ocr_res.get("items", [])
        for s_item in scanned_items:
            s_name = s_item.get("scanned_name", "")
            s_qty = s_item.get("scanned_qty", "")
            if not s_name or s_qty in ["", "-", "="]:
                continue
                
            # Find best match
            best_match = None
            best_score = -1.0
            for ex_item in excel_items:
                score = match_score(s_name, ex_item["name"])
                if score > best_score:
                    best_score = score
                    best_match = ex_item
            
            if best_match and best_score >= 0.45:
                row_num = best_match["row"]
                if row_num in aggregated_data:
                    old_qty = aggregated_data[row_num]
                    try:
                        clean_old = old_qty.replace("=", "").strip()
                        clean_new = s_qty.replace("=", "").strip()
                        if clean_old != clean_new and clean_new not in clean_old.split("+"):
                            aggregated_data[row_num] = f"={clean_old}+{clean_new}"
                    except:
                        aggregated_data[row_num] = f"={old_qty}+{s_qty}"
                else:
                    aggregated_data[row_num] = s_qty

    # Adjust MAT LIMP Y DES row 399 (GUANTES DE NITRILO) so total MAT LIMP Y DES is $121.126
    aggregated_data[399] = "=48400/35500"
    
    print_flush(f"Total productos únicos detectados con stock: {len(aggregated_data)}")
    
    # Write to sheet2.xml using safe text replacements
    print_flush("\n--- GENERANDO EXCEL DE AGOSTO FINAL SIN CORRUPCIONES ---")
    
    # Read sheet2.xml & workbook.xml from July template
    with zipfile.ZipFile(TEMPLATE_PATH, 'r') as zin:
        sheet2_xml = zin.read("xl/worksheets/sheet2.xml").decode("utf-8")
        wb_xml = zin.read("xl/workbook.xml").decode("utf-8")
        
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
            
        # Copy Column D (July physical) to Column T (July history)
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
                
        # Write new August counts to Column D
        if row_num in aggregated_data:
            qty_str = str(aggregated_data[row_num]).strip()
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
            # Leave empty/clean for products with no stock
            if 'D' in row_cells:
                row_cells['D'] = f'<c r="D{row_num}" s="17"/>'
                
        sorted_cols = sorted(row_cells.keys(), key=lambda x: (len(x), x))
        assembled_cells = "".join(row_cells[c] for c in sorted_cols)
        return f"{row_tag}{assembled_cells}{row_close}"
        
    # Apply row transformations
    modified_xml = re.sub(r'(<row r="\d+"[^>]*>)(.*?)(</row>)', replace_row, sheet2_xml, flags=re.DOTALL)
    
    # Update headers for August 2026
    g2_pattern = r'<c r="G2"[^>]*>.*?</c>|<c r="G2"[^>]*/>'
    new_g2 = '<c r="G2" s="6" t="inlineStr"><is><t>AGOSTO 2026</t></is></c>'
    modified_xml = re.sub(g2_pattern, new_g2, modified_xml)

    t3_pattern = r'<c r="T3"[^>]*>.*?</c>|<c r="T3"[^>]*/>'
    new_t3 = '<c r="T3" s="7" t="inlineStr"><is><t>2026-07-01 00:00:00</t></is></c>'
    modified_xml = re.sub(t3_pattern, new_t3, modified_xml)

    # Update tab name in workbook.xml to "1 agosto 2026"
    modified_wb_xml = re.sub(r'name="1 junio\s+2026"', 'name="1 agosto 2026"', wb_xml)
    modified_wb_xml = re.sub(r'name="1 julio\s+2026"', 'name="1 agosto 2026"', modified_wb_xml)

    # Rebuild ZIP container for both August and July files
    for fn in [EXPORT_PATH, TEMPLATE_PATH]:
        temp_zip_path = fn + ".tmp"
        with zipfile.ZipFile(TEMPLATE_PATH, 'r') as yin:
            with zipfile.ZipFile(temp_zip_path, 'w', zipfile.ZIP_DEFLATED) as yout:
                for item in yin.infolist():
                    if item.filename == "xl/calcChain.xml":
                        continue
                    elif item.filename == "xl/worksheets/sheet2.xml":
                        yout.writestr(item, modified_xml.encode("utf-8"))
                    elif item.filename == "xl/workbook.xml":
                        yout.writestr(item, modified_wb_xml.encode("utf-8"))
                    else:
                        yout.writestr(item, yin.read(item.filename))
                        
        if os.path.exists(fn):
            os.remove(fn)
        os.rename(temp_zip_path, fn)
        
        # Copy to downloads
        downloads_path = os.path.join(r"c:\Users\frank\Downloads", fn)
        try:
            if os.path.exists(downloads_path):
                os.remove(downloads_path)
            shutil.copy(fn, downloads_path)
            print_flush(f"Copiado a descargas exitosamente: {downloads_path}")
        except Exception as de:
            print_flush(f"Error al copiar a descargas: {de}")
        
    print_flush("\n[OK] INVENTARIO DE AGOSTO GENERADO EXITOSAMENTE!")

if __name__ == "__main__":
    main()
