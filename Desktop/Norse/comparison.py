import fitz  # PyMuPDF
import pdfplumber
import camelot
import pandas as pd
import math
import time
import re
import os
import glob
from openpyxl import load_workbook
from openpyxl.styles import Border, Side, Font, PatternFill, Alignment

# ==========================================
# --- SECTION 1: Unified Utility Functions ---
# ==========================================

def clean_shadow_text(text):
    if not text or text == "[No text found]": return text
    cleaned_lines = []
    for line in text.split('\n'):
        cleaned_words = []
        for word in line.split():
            if len(word) > 1 and len(word) % 2 == 0:
                if all(word[i] == word[i+1] for i in range(0, len(word), 2)):
                    word = word[::2]
            cleaned_words.append(word)
        cleaned_lines.append(" ".join(cleaned_words))
        
    final_text = "\n".join(cleaned_lines)
    # --- NEW: Globally remove "Date Stamp / sign" ---
    final_text = re.sub(r'(?i)date stamp\s*/\s*sign', '', final_text)
    return final_text.strip()

def remove_starting_y(text):
    if not text or text == "[No text found]": return text
    clean_text = text.strip()
    if clean_text.lower().startswith('y'):
        if len(clean_text) > 1 and clean_text[1] == ' ':
            return clean_text[2:].strip()
        else:
            return clean_text[1:]
    return clean_text

def remove_p_prefix(text):
    if not text or text == "[No text found]": return text
    clean_text = text.strip()
    if clean_text.startswith("P"): return clean_text[1:]
    return clean_text

def remove_py_prefix(text):
    if not text or text == "[No text found]": return text
    clean_text = text.strip()
    if clean_text.startswith("PY"): return clean_text[2:]
    return clean_text

def remove_prefix_word(text, prefix):
    if not text: return ""
    pattern = re.compile(rf"^{prefix}\s*", re.IGNORECASE)
    return pattern.sub("", text).strip()

def get_between(text, start_word, end_word=None):
    if not text: return ""
    if end_word:
        pattern = re.compile(rf"{start_word}(.*?){end_word}", re.IGNORECASE | re.DOTALL)
        match = pattern.search(text)
        if match: return match.group(1).strip()
        
        fallback_pattern = re.compile(rf"{start_word}(.*)", re.IGNORECASE | re.DOTALL)
        fallback_match = fallback_pattern.search(text)
        return fallback_match.group(1).strip() if fallback_match else ""
    else:
        pattern = re.compile(rf"{start_word}(.*)", re.IGNORECASE | re.DOTALL)
        match = pattern.search(text)
        return match.group(1).strip() if match else ""

def get_before(text, end_word):
    if not text: return ""
    pattern = re.compile(rf"^(.*?){end_word}", re.IGNORECASE | re.DOTALL)
    match = pattern.search(text)
    return match.group(1).strip() if match else ""

def get_after_second(text, target_word):
    if not text: return ""
    parts = re.split(rf"(?i){re.escape(target_word)}", text, maxsplit=2)
    if len(parts) == 3: return parts[2].strip() 
    elif len(parts) == 2: return parts[1].strip() 
    return ""


# ==========================================
# --- SECTION 2: Spatial Anchors & Routing ---
# ==========================================

# --- ELB Anchors ---
def find_all_phrase_coords(page, target_phrase, min_x=0, max_x=9999):
    target_words = [w.lower() for w in target_phrase.split()]
    words = page.extract_words(keep_blank_chars=False)
    matches = []
    for i in range(len(words) - len(target_words) + 1):
        is_match = True
        for j, tw in enumerate(target_words):
            if tw not in words[i+j]['text'].lower():
                is_match = False
                break
        if is_match:
            x0 = words[i]['x0']
            if min_x <= x0 <= max_x:
                top = min(w['top'] for w in words[i:i+len(target_words)])
                x1 = words[i+len(target_words)-1]['x1']
                bottom = max(w['bottom'] for w in words[i:i+len(target_words)])
                matches.append((x0, top, x1, bottom))
    return matches

def find_phrase_coords(page, target_phrase, occurrence=1, min_x=0, max_x=9999):
    matches = find_all_phrase_coords(page, target_phrase, min_x, max_x)
    if matches and len(matches) >= occurrence:
        return matches[occurrence - 1]
    return None

# --- NEW AMOS Identifiers & Anchors ---
def detect_amos_document_type(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        words = page.extract_words(keep_blank_chars=False)

        lines = {}
        for w in words:
            line_y = round(w['top'] / 5) * 5 
            if line_y not in lines: lines[line_y] = []
            lines[line_y].append(w)

        for y, line_words in lines.items():
            line_words.sort(key=lambda w: w['x0'])
            line_text = " ".join([w['text'].lower() for w in line_words])

            if "workorder" in line_text and ("performed" in line_text or "closed" in line_text):
                return "closed"
            if "transfer" in line_text and ("baseline" in line_text or "date" in line_text):
                return "transfer"
    return "unknown" 

def is_amos_document(pdf_path):
    return detect_amos_document_type(pdf_path) in ["closed", "transfer"]

def find_leftmost_phrase_coords(pdf_path, target_phrase, page_number=1):
    target_words = [w.lower() for w in target_phrase.split()]
    matches = []
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[page_number - 1]
        words = page.extract_words(keep_blank_chars=False)
        for i in range(len(words) - len(target_words) + 1):
            is_match = True
            for j, tw in enumerate(target_words):
                if tw not in words[i+j]['text'].lower():
                    is_match = False
                    break
            if is_match:
                x0 = words[i]['x0']
                top = min(w['top'] for w in words[i:i+len(target_words)])
                x1 = words[i+len(target_words)-1]['x1']
                bottom = max(w['bottom'] for w in words[i:i+len(target_words)])
                matches.append((x0, top, x1, bottom))
    if matches:
        return min(matches, key=lambda x: x[0]) 
    return None

def extract_paragraph_between_coords(pdf_path, coord1, coord2=None, page_number=1, max_font_size=20):
    if not coord1: return ""
    _, _, _, bottom1 = coord1
    
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[page_number - 1]
        
        # --- THE FAILSAFE: If bottom anchor is missing, go to bottom of page ---
        if coord2:
            _, top2, _, _ = coord2
        else:
            top2 = page.height  
            
        if top2 <= bottom1 + 1: return ""
        
        crop_box = (0, bottom1 + 1, page.width, top2 - 1)
        cropped_page = page.crop(crop_box)
        
        def drop_watermark(obj):
            if obj.get("object_type") == "char":
                return obj.get("size", 0) < max_font_size
            return True 
            
        clean_cropped_page = cropped_page.filter(drop_watermark)
        text = clean_cropped_page.extract_text()
        return text if text else ""

# ==========================================
# --- SECTION 3: NEW AMOS Data Extractor ---
# ==========================================

def extract_component_table(pdf_path, page_number=1):
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[page_number - 1]
        words = page.extract_words(keep_blank_chars=False)

        top_y, bottom_y = None, None
        for i in range(len(words) - 1):
            if "component" in words[i]['text'].lower() and "changes" in words[i+1]['text'].lower():
                top_y = words[i+1]['bottom'] + 2
                break
        for i in range(len(words) - 1):
            if "work" in words[i]['text'].lower() and "performed" in words[i+1]['text'].lower():
                if top_y and words[i]['top'] > top_y:
                    bottom_y = words[i]['top'] - 2
                    break

    if top_y is None or bottom_y is None: return None

    camelot_y1 = page.height - top_y + 15 
    camelot_y2 = page.height - bottom_y - 15
    table_area = f"0,{camelot_y1},{page.width},{camelot_y2}"

    try:
        tables = camelot.read_pdf(pdf_path, pages=str(page_number), flavor='lattice', table_areas=[table_area], line_scale=80, shift_text=['l', 'r'], split_text=True)
        if tables.n > 0:
            df = tables[0].df
            df = df.replace(to_replace=[r'\n', r'\r'], value=' ', regex=True).map(lambda x: x.strip() if isinstance(x, str) else x)
            if len(df) >= 4:
                clean_df = df.iloc[3:].copy()
                clean_df.columns = [str(h).strip() for h in df.iloc[2].tolist()]
                return clean_df
    except Exception:
        pass
    return None

def get_reference_and_description(pdf_path, target_string, exact_match=False, split_wall=85):
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        words = page.extract_words(keep_blank_chars=False)
        target_lower = target_string.lower()
        
        anchor = None
        for word in words:
            if exact_match:
                clean_word = re.sub(r'[^a-zA-Z0-9]', '', word['text']).lower()
                if clean_word == target_lower:
                    anchor = word; break
            else:
                if target_lower in word['text'].lower():
                    anchor = word; break
                    
        if not anchor: return "", ""

        y_top, y_bottom = anchor['top'], anchor['bottom']
        start_x = anchor['x1']
        boundary = start_x + split_wall
        ref_words, desc_words = [], []
        
        for word in words:
            if (word['bottom'] > y_top - 5) and (word['top'] < y_bottom + 5):
                if word['x0'] >= start_x - 2:
                    if word['x1'] <= boundary: ref_words.append(word)
                    else: desc_words.append(word)

        ref_words.sort(key=lambda w: w['x0'])
        desc_words.sort(key=lambda w: w['x0'])
        
        ref_text = remove_starting_y(clean_shadow_text(" ".join([w['text'] for w in ref_words])))
        desc_text = remove_starting_y(clean_shadow_text(" ".join([w['text'] for w in desc_words])))
        return ref_text, desc_text

def get_value_below_right(pdf_path, target_string, max_value_length=150, first_word_only=False): 
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        words = page.extract_words(keep_blank_chars=False)
        
        anchor = next((w for w in words if target_string.lower() in w['text'].lower()), None)
        if not anchor: return ""

        min_dist = float('inf')
        nearest_word = None
        for word in words:
            if word == anchor or word['top'] < anchor['bottom'] - 5 or word['x0'] < anchor['x1'] - 15: continue
            dist = math.sqrt((word['x0'] - anchor['x0'])**2 + (word['top'] - anchor['bottom'])**2)
            if dist < min_dist: min_dist, nearest_word = dist, word

        if not nearest_word: return ""

        y_top, y_bottom = nearest_word['top'], nearest_word['bottom']
        start_x = nearest_word['x0']
        
        value_words = [w for w in words if (w['bottom'] > y_top - 5) and (w['top'] < y_bottom + 5) and (w['x0'] >= start_x - 2) and (w['x1'] <= start_x + max_value_length)]
        value_words.sort(key=lambda w: w['x0'])
        if not value_words: return ""

        raw_text = value_words[0]['text'] if first_word_only else " ".join([w['text'] for w in value_words])
        return remove_starting_y(clean_shadow_text(raw_text))

def get_dynamic_date_value(pdf_path, doc_type, max_value_length=150, left_expansion=50, y_penalty=5.0):
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        words = page.extract_words(keep_blank_chars=False)
        
        date_candidates = [w for w in words if "date" in w['text'].lower()]
        if not date_candidates: return ""
        
        target_date = max(date_candidates, key=lambda w: w['x0']) if doc_type == "transfer" else min(date_candidates, key=lambda w: w['x0'])
        
        min_dist = float('inf')
        nearest_word = None
        for word in words:
            if word == target_date: continue
                
            if doc_type == "transfer":
                if word['top'] < target_date['bottom'] - 5: continue 
                if word['x0'] > target_date['x1'] + 50 or word['x1'] < target_date['x0'] - 50: continue
            else:
                if word['top'] < target_date['top'] - 5: continue 

            dist = math.sqrt(((target_date['x0'] + target_date['x1'])/2 - (word['x0'] + word['x1'])/2)**2 + (y_penalty * ((target_date['top'] + target_date['bottom'])/2 - (word['top'] + word['bottom'])/2))**2)
            if dist < min_dist: min_dist, nearest_word = dist, word

        if not nearest_word: return ""

        y_top, y_bottom = nearest_word['top'], nearest_word['bottom']
        start_x = nearest_word['x0'] - left_expansion
        
        value_words = sorted([w for w in words if (w['bottom'] > y_top - 5) and (w['top'] < y_bottom + 5) and (w['x0'] >= start_x) and (w['x1'] <= nearest_word['x0'] + max_value_length)], key=lambda w: w['x0'])
        return remove_starting_y(clean_shadow_text(" ".join([w['text'] for w in value_words])))

def get_transfer_station_and_date(pdf_path, max_distance=200):
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        words = page.extract_words(keep_blank_chars=False)

        anchor = next((w for w in words if "station" in w['text'].lower()), None)
        if not anchor: return "", ""

        min_dist = float('inf')
        station_word = None
        for w in words:
            if w == anchor or w['top'] < anchor['bottom'] - 5 or w['x0'] < anchor['x1'] - 15: continue
            dist = math.sqrt((w['x0'] - anchor['x0'])**2 + (w['top'] - anchor['bottom'])**2)
            if dist < min_dist: min_dist, station_word = dist, w

        if not station_word: return "", ""
        val_station = remove_starting_y(clean_shadow_text(station_word['text']))

        y_top, y_bottom = station_word['top'], station_word['bottom']
        start_x = station_word['x1']
        boundary = start_x + max_distance

        date_words = [w for w in words if (w['bottom'] > y_top - 5) and (w['top'] < y_bottom + 5) and (w['x0'] >= start_x + 2) and (w['x1'] <= boundary)]
        date_words.sort(key=lambda w: w['x0'])
        val_date = remove_starting_y(clean_shadow_text(" ".join([w['text'] for w in date_words])))

        return val_station, val_date

def extract_amos_data(pdf_path):
    """THE NEW SPATIAL AMOS EXTRACTOR"""
    doc_type = detect_amos_document_type(pdf_path)
    
    val_wo = get_value_below_right(pdf_path, "w/o")
    val_reg = get_value_below_right(pdf_path, "Registration") 
    val_flight_ref, val_flight_desc = get_reference_and_description(pdf_path, "Flight", exact_match=False)
    val_tl_ref, val_tl_desc = get_reference_and_description(pdf_path, "TL", exact_match=True)
    
    if doc_type == "transfer":
        val_station, val_date = get_transfer_station_and_date(pdf_path)
    else:
        val_station = get_value_below_right(pdf_path, "station", first_word_only=True)
        val_date = get_dynamic_date_value(pdf_path, doc_type, left_expansion=50)

    # Clean the date
    val_date = re.sub(r'(?i)stamp|sign|/', '', val_date)
    val_date = re.sub(r'\s+', ' ', val_date).strip()

    leftmost_desc_coord = find_leftmost_phrase_coords(pdf_path, "Description")
    leftmost_action_coord = find_leftmost_phrase_coords(pdf_path, "Action")
    
    # Using your exact logic: since it's the only one on the page, this is the safest anchor!
    leftmost_carried_coord = find_leftmost_phrase_coords(pdf_path, "workorder")

    # --- SAFETY VARIABLES ---
    val_desc_step_1 = ""
    val_action_step_1 = ""

    if leftmost_desc_coord and leftmost_action_coord:
        # ==========================================
        # --- THE FIX: max_font_size=100 BYPASSES THE WATERMARK FILTER ---
        # ==========================================
        raw_para_2 = extract_paragraph_between_coords(pdf_path, leftmost_desc_coord, leftmost_action_coord, max_font_size=100)
        raw_para_3 = extract_paragraph_between_coords(pdf_path, leftmost_action_coord, leftmost_carried_coord, max_font_size=100)

        # Let's print exactly what it finds so we have proof!
        print(f"\n🔍 RAW ACTION TEXT DETECTED: {repr(raw_para_3)}\n")

        # --- SAFETY SLICES ---
        if raw_para_2: 
            raw_para_2 = re.split(r'(?i)\bAction\b', raw_para_2)[0]
            
        if raw_para_3: 
            raw_para_3 = re.split(r'(?i)work\s*performed', raw_para_3)[0]

        val_desc_step_1 = remove_starting_y(clean_shadow_text(raw_para_2)).strip()
        val_desc_step_1 = re.sub(r'(?i)comments\s*:\s*', '', val_desc_step_1).strip()
        
        # --- FAULT DESCRIPTION SNIPER ---
        fault_line = ""
        for line in val_desc_step_1.split('\n'):
            if re.search(r'(?i)fault[_\s]*description', line):
                fault_line = re.sub(r'(?i)fault[_\s]*description[:\-]*\s*', '', line).strip()
                break
                
        if fault_line:
            val_desc_step_1 = fault_line 
        
        val_action_step_1 = remove_starting_y(clean_shadow_text(raw_para_3)).strip()
        val_action_step_1 = re.sub(r'(?i)action\s*document\s*reference\s*:', '', val_action_step_1).strip()

    # Map to the format expected by the Comparison Engine
    # --- NEW: Execute Component Table Extraction (Optional) ---
    comp_df = extract_component_table(pdf_path)
    comp_data = comp_df.iloc[0].to_dict() if comp_df is not None and not comp_df.empty else {}

    # Map to the format expected by the Comparison Engine
    results = {
        "W/O": val_wo,
        "Registration": val_reg,
        "Flight reference": val_flight_ref,
        "Flight description": val_flight_desc,
        "TL Reference": val_tl_ref,
        "TL Description": val_tl_desc,
        "Description step 1": val_desc_step_1,
        "Action Step 1-1": val_action_step_1,
        "Date": val_date,
        "place/station": val_station,
        "DocType": "Transfer" if doc_type == "transfer" else "Close",
        
        # --- NEW: Safely add Component Data ---
        "PN Off": comp_data.get("PN Off", ""),
        "SN Off": comp_data.get("SN Off", ""),
        "PN On": comp_data.get("PN On", ""),
        "SN On": comp_data.get("SN On", "")
    }
    return results


# ==========================================
# --- SECTION 4: ELB Data Extractor ---
# ==========================================

def extract_elb_data(pdf_path):
    """Extracts data specifically for an ELB document. Uses Multi-block logic."""
    def extract_vertical_block(page_crop, top_phrase, bottom_phrase=None, top_occ=1, left_buffer=20, top_phrase_min_x=0, top_phrase_max_x=9999):
        top_coords = find_phrase_coords(page_crop, top_phrase, occurrence=top_occ, min_x=top_phrase_min_x, max_x=top_phrase_max_x)
        if not top_coords: return ""
        bottom_coords = None
        if bottom_phrase:
            all_bottom_coords = find_all_phrase_coords(page_crop, bottom_phrase)
            for coords in all_bottom_coords:
                if coords[1] > top_coords[3]: 
                    bottom_coords = coords
                    break
        bottom_boundary = bottom_coords[1] - 2 if bottom_coords else page_crop.bbox[3]
        left_boundary = max(0, top_coords[0] - left_buffer)
        top_boundary = top_coords[3] + 2
        right_boundary = page_crop.bbox[2]
        if bottom_boundary <= top_boundary: return ""
        raw_text = page_crop.crop((left_boundary, top_boundary, right_boundary, bottom_boundary)).extract_text()
        return clean_shadow_text(raw_text.strip()) if raw_text else ""
    
        # ==========================================
    # PASTE IT RIGHT HERE: 2nd Helper Function
    # ==========================================
    def extract_fluid_table(page_crop):
        """Specifically extracts the borderless 2-column table from a Fluid Uplift block."""
        top_c = find_phrase_coords(page_crop, "fluid uplift")
        bot_c = find_phrase_coords(page_crop, "crs signature", occurrence=1)
        if not top_c: return ""
        
        bot_y = bot_c[1] - 2 if bot_c else page_crop.bbox[3]
        try:
            table_crop = page_crop.crop((0, top_c[3] + 2, page_crop.bbox[2], bot_y))
            words = table_crop.extract_words(keep_blank_chars=False)
        except ValueError:
            return ""
            
        if not words: return ""
        
        lines = []
        current_line = []
        current_top = None
        
        for w in words:
            if current_top is None:
                current_top = w['top']
                current_line.append(w)
            elif abs(w['top'] - current_top) < 5:  
                current_line.append(w)
            else:
                lines.append(current_line)
                current_line = [w]
                current_top = w['top']
        if current_line:
            lines.append(current_line)

        out = []
        for line in lines:
            line = sorted(line, key=lambda w: w['x0'])
            if len(line) < 2: break
            
            max_gap = 0
            split_index = 0
            for i in range(len(line) - 1):
                gap = line[i+1]['x0'] - line[i]['x1']
                if gap > max_gap:
                    max_gap = gap
                    split_index = i + 1
                    
            if max_gap > 15:
                col1 = " ".join([w['text'] for w in line[:split_index]])
                col2 = " ".join([w['text'] for w in line[split_index:]])
                out.append(f"{col1}: {col2}") # <-- NEW (Replaced with colon)
            else:
                break
                
        return "\n".join(out)

    results_list = []
    with pdfplumber.open(pdf_path) as pdf:
        first_page = pdf.pages[0]
        # Aircraft Tail Global
        try:
            raw_tail = first_page.crop((170.00, 34.00, 245.00, 55.00)).extract_text()
            val_aircraft_tail = raw_tail.strip() if raw_tail else ""
        except ValueError:
            val_aircraft_tail = ""
            
        # Workorder Global
        full_page_text = clean_shadow_text(first_page.extract_text())
        wo_line = next((line for line in full_page_text.split('\n') if "amos workorder" in line.lower()), "")
        raw_amos_workorder = get_between(wo_line, "Workorder").strip()
        val_amos_workorder = raw_amos_workorder.split()[0] if raw_amos_workorder else ""

        def drop_watermark(obj):
            if obj.get("object_type") == "char": return obj.get("size", 0) < 20
            return True 
            
        page = first_page.filter(drop_watermark)
        
        crs_anchor = find_phrase_coords(page, "CRS Signature")
        master_x = crs_anchor[0] if crs_anchor else 250 
        header_min_x = master_x - 15
        header_max_x = master_x + 15

        raised_by_coords = find_all_phrase_coords(page, "Raised by")
        fluid_uplift_coords = find_all_phrase_coords(page, "Fluid Uplift") # <-- ADD THIS LINE
        
        raw_pdsc_list = find_all_phrase_coords(page, "PDSC")
        pdsc_coords_list = [min(raw_pdsc_list, key=lambda c: c[0])] if raw_pdsc_list else []
        
        anchors = []
        if raised_by_coords:
            for c in raised_by_coords: anchors.append({"type": "standard", "coords": c})
        if fluid_uplift_coords:                                            # <-- ADD THIS BLOCK
            for c in fluid_uplift_coords: anchors.append({"type": "fluid", "coords": c})
        if pdsc_coords_list:
            for c in pdsc_coords_list: anchors.append({"type": "pdsc", "coords": c})
            
        anchors.sort(key=lambda x: x["coords"][1])
        
        for i, anchor_obj in enumerate(anchors):
            block_type_detected = anchor_obj["type"]
            rb_coord = anchor_obj["coords"]
            
            band_top = max(0, rb_coord[1] - 80)
            band_bottom = anchors[i+1]["coords"][1] - 10 if i + 1 < len(anchors) else page.bbox[3]
            block_crop = page.crop((0, band_top, page.bbox[2], band_bottom))
            
            row_data = {
                "Aircraft tail": val_aircraft_tail,
                "AMOS Workorder": val_amos_workorder,
                "Date": "",
                "Station": "",
                "TL": "", "Description": "", "Block Type": "",
                "Close": "", "Action taken": ""
            }
            
            para_3 = ""

            if block_type_detected == "standard":
                close_coords = find_phrase_coords(block_crop, "close", min_x=header_min_x, max_x=header_max_x)
                defer_coords = find_phrase_coords(block_crop, "defer action", min_x=header_min_x, max_x=header_max_x)
                
                action_word = ""
                if close_coords and defer_coords:
                    action_word = "close" if close_coords[1] < defer_coords[1] else "defer action"
                    row_data["Block Type"] = "Close" if close_coords[1] < defer_coords[1] else "Defer Action"
                elif close_coords:
                    action_word = "close"
                    row_data["Block Type"] = "Close"
                elif defer_coords:
                    action_word = "defer action"
                    row_data["Block Type"] = "Defer Action"

                if action_word:
                    # Paragraph 1 logic
                    b_coords = find_phrase_coords(block_crop, "Raised by")
                    r_coords = find_phrase_coords(block_crop, action_word, min_x=header_min_x, max_x=header_max_x)
                    if b_coords and r_coords:
                        p1_crop = block_crop.crop((0, max(0, r_coords[1]-20), r_coords[0]-2, b_coords[1]-2))
                        p1_text = clean_shadow_text(p1_crop.extract_text().strip())
                        before_amos = get_before(p1_text, "AMOS").replace('\n', ' ')
                        tl_parts = before_amos.split(maxsplit=1)
                        row_data["TL"] = tl_parts[0] if tl_parts else ""
                        row_data["Description"] = tl_parts[1].strip() if len(tl_parts) > 1 else ""

                    # Paragraph 2 logic
                    # Paragraph 2 logic
                    para_2 = extract_vertical_block(block_crop, action_word, "time booking", left_buffer=5, top_phrase_min_x=header_min_x, top_phrase_max_x=header_max_x)
                    
                    if row_data["Block Type"] == "Close":
                        val_close = get_before(para_2, "ATA").replace('\n', ' ')
                        val_amm = get_after_second(para_2, "AMM").replace('\n', ' ')
                        
                        # ==========================================
                        # --- NEW: MERGE CLOSE AND AMM COLUMNS ---
                        # ==========================================
                        if val_amm and val_amm != "-":
                            row_data["Close"] = f"{val_close} {val_amm}".strip()
                        else:
                            row_data["Close"] = val_close.strip()
                            
                    else:
                        row_data["Action taken"] = get_before(para_2, "ATA").replace('\n', ' ')
                        
                    # Extract para_3 for Standard
                    para_3 = extract_vertical_block(block_crop, "CRS Signature", bottom_phrase=None, left_buffer=5, top_phrase_min_x=header_min_x, top_phrase_max_x=header_max_x)

            elif block_type_detected == "pdsc":
                row_data["Block Type"] = "Close"
                pdsc_line_crop = page.crop((0, max(0, rb_coord[1] - 10), page.bbox[2], min(page.bbox[3], rb_coord[3] + 10)))
                before_pdsc = get_before(clean_shadow_text(pdsc_line_crop.extract_text()), "PDSC").strip()
                
                row_data["TL"] = before_pdsc.split()[-1] if before_pdsc else ""
                row_data["Description"] = "PDSC"
                row_data["Close"] = get_between(clean_shadow_text(block_crop.extract_text()), "comments", "CRS")
                
                # Extract para_3 for PDSC
                pdsc_crop = block_crop.crop((0, rb_coord[3] - 2, block_crop.bbox[2], block_crop.bbox[3]))
                para_3 = extract_vertical_block(pdsc_crop, "CRS Signature", bottom_phrase=None, left_buffer=5)
                if not para_3:
                    para_3 = extract_vertical_block(pdsc_crop, "CRS", bottom_phrase=None, left_buffer=5)
                    
            elif block_type_detected == "fluid":
                row_data["Block Type"] = "Close"
                
                fluid_line_crop = page.crop((0, rb_coord[1] - 10, page.bbox[2], rb_coord[3] + 10))
                fluid_line_text = clean_shadow_text(fluid_line_crop.extract_text())
                before_fluid = get_before(fluid_line_text, "Fluid").strip()
                row_data["TL"] = before_fluid.split()[-1] if before_fluid else ""
                
                # Column C: Description
                row_data["Description"] = "Fluid Uplift"
                
                # Column F: Close
                row_data["Close"] = extract_fluid_table(block_crop)
                
                # Pull CRS strictly BELOW the word 'Fluid'
                fu_crop = block_crop.crop((0, rb_coord[3] - 2, block_crop.bbox[2], block_crop.bbox[3]))
                para_3 = extract_vertical_block(fu_crop, "CRS Signature", bottom_phrase=None, left_buffer=5)
                if not para_3:
                    para_3 = extract_vertical_block(fu_crop, "CRS", bottom_phrase=None, left_buffer=5)

            # ==========================================
            # --- Parse CRS Block for Station & Date ---
            # ==========================================
            val_station = ""
            val_date = ""
            
            if para_3:
                val_station = get_between(para_3, "Station", "Eng").replace('\n', ' ').strip()
                raw_date = get_between(para_3, "date").replace('\n', ' ')
                
                z_match = re.search(r'(?i)(.*?z)', raw_date)
                if z_match:
                    val_date = z_match.group(1).strip()
                else:
                    val_date = re.split(r'(?i)\bpage\b', raw_date)[0].strip()

            row_data["Station"] = val_station
            row_data["Date"] = val_date
            # ==========================================

            results_list.append(row_data)

    return results_list


# ==========================================
# --- SECTION 5: Matching Engine (UNCHANGED) ---
# ==========================================

def standardize_date(date_string):
    """Extracts date, ignores time, and formats to DD-MMM-YYYY"""
    if not date_string: return ""
    # Looks for: 1 or 2 digits, a separator, 3 letters, a separator, 2 or 4 digits
    match = re.search(r'(?i)(\d{1,2})[\s\-\./]+([a-z]{3})[\s\-\./]+(\d{2,4})', date_string)
    if match:
        day = match.group(1).zfill(2) # Adds leading zero (e.g. '3' becomes '03')
        month = match.group(2).upper()
        year = match.group(3)
        if len(year) == 2: year = "20" + year # Converts '26' to '2026'
        return f"{day}-{month}-{year}"
    return date_string

def compare_documents(amos_data, elb_blocks):
    """Compares the extracted AMOS dictionary with the ELB blocks based on rules."""
    elb_data = elb_blocks[0] if elb_blocks else {}
    report_rows = []
    doc_type = amos_data.get("DocType", "Unknown")

    def create_row(field_name, amos_val, elb_val, match_status):
        return {
            "Field": field_name,
            "AMOS Value": amos_val,
            "ELB Value": elb_val,
            "Match Status": match_status
        }

    def check_match(val1, val2, field=""):
        if val1 == "" and val2 == "": return ""
        
        # 1. Special Date Rule
        if field == "Date":
            if standardize_date(str(val1)) == standardize_date(str(val2)):
                return "Match"
            return "Data mismatch with AMOS-generated paper copy or ELB paper copy."
            
        # ==========================================
        # --- NEW: THE "AMM" WORD ERASER ---
        # ==========================================
        # \b ensures it only deletes the exact word "AMM" and not letters inside other words!
        temp_val1 = re.sub(r'(?i)\bAMM\b', '', str(val1))
        temp_val2 = re.sub(r'(?i)\bAMM\b', '', str(val2))
        
        # 2. Clean text for other rules (removes spaces/special characters)
        clean_val1 = re.sub(r'[^a-zA-Z0-9]', '', temp_val1.lower())
        clean_val2 = re.sub(r'[^a-zA-Z0-9]', '', temp_val2.lower())
        
        # 3. Special Description Rule (Substring match)
        if field == "Description":
            if clean_val1 and clean_val1 in clean_val2:
                return "Match"
            return "Data mismatch with AMOS-generated paper copy or ELB paper copy."
            
        # 4. Standard Exact Match for everything else
        if clean_val1 == clean_val2: 
            return "Match"
            
        return "Data mismatch with AMOS-generated paper copy or ELB paper copy."
        
    def check_d_dd_match(val1, val2):
        if val1 == "" and val2 == "": return ""
        
        # 1. Flatten all newlines/tabs into single spaces and make lowercase
        clean_val1 = " ".join(val1.split()).lower()
        clean_val2 = " ".join(val2.split()).lower()
        
        # 2. Normalize a leading "dd" into a "d" (only at the very start of the sentence)
        clean_val1 = re.sub(r'^dd\b', 'd', clean_val1)
        clean_val2 = re.sub(r'^dd\b', 'd', clean_val2)
        
        # 3. Compare the cleaned sentences
        if clean_val1 == clean_val2: 
            return "Match"
            
        return "Data mismatch with AMOS-generated paper copy or ELB paper copy."
        
    def validate_manual_ref(text):
        if not text: return "Valid"
        match = re.search(r'(?i)\b(AMM|CMM|SRM)\b', text)
        if not match: return "Valid" 
        sliced_text = text[match.start():]
        pattern = re.search(r'(?i)^(AMM|CMM|SRM)\s+[a-zA-Z0-9\-]+\s+REV\.?\s*\d+', sliced_text)
        if pattern: return "Valid"
        else: return "At Action, Manual Ref/Rev is missing. Kindly confirm and update."
        
    def validate_mel_ref(text):
        if not text: return "Valid"
        match = re.search(r'(?i)\bMEL\b', text)
        if not match: return "Valid" 
        sliced_text = text[match.start():]
        pattern = re.search(r'(?i)^MEL.*?\bREV\.?\s*5\b', sliced_text)
        if pattern: return "Valid"
        else: return "MEL is given but Rev is missing. Kindly confirm and update."
        
    def validate_pdsc_rev18(text):
        if not text: return "At Action, ETOPS PDSC Rev should be 18 instead of 'xx'. Kindly confirm and update."
        match = re.search(r'(?i)\bRev\b[^\d]*(\d+)', text)
        if match:
            rev_num = match.group(1)
            if rev_num == "18": return "Valid"
            else: return f"At Action, ETOPS PDSC Rev should be 18 instead of '{rev_num}'. Kindly confirm and update."
        else:
            return "At Action, ETOPS PDSC Rev should be 18 instead of 'xx'. Kindly confirm and update."

    # ==========================================
    # --- FLUID UPLIFT IDENTIFIER & CLEANER ---
    # ==========================================
    elb_desc = elb_data.get("Description", "")
    elb_desc_clean = re.sub(r'(?i)comments\s*:\s*', '', elb_desc).strip() 
    
    # Check if this is a Fluid Uplift block
    is_fluid_uplift = "fluid uplift" in elb_desc_clean.lower()

    def clean_fluid_action(text):
        """Removes Date, AMM Revision, and anything in parentheses from RHS"""
        if not text: return ""
        cleaned_lines = []
        for line in text.split('\n'):
            if ':' not in line:
                cleaned_lines.append(line)
                continue
                
            parts = line.split(':', 1)
            lhs = parts[0].strip().lower()
            rhs = parts[1].strip()
            
            # 1. Skip rows if LHS contains Date or AMM Revision
            if "date" in lhs or "amm revision" in lhs:
                continue
                
            # 2. Remove anything inside parentheses from the RHS (e.g., "b(cd)" becomes "b")
            rhs = re.sub(r'\(.*?\)', '', rhs).strip()
            
            # Rebuild the line with the clean data
            cleaned_lines.append(f"{parts[0].strip()}: {rhs}")
            
        return "\n".join(cleaned_lines)
    # ==========================================

    # --- Rule 1: AMOS W/O vs ELB AMOS Workorder ---
    amos_wo = amos_data.get("W/O", "")
    elb_wo = elb_data.get("AMOS Workorder", "")
    if not is_fluid_uplift: # Skipped for Fluid Uplift
        report_rows.append(create_row("Workorder", amos_wo, elb_wo, check_match(amos_wo, elb_wo)))

    # --- Rule 2: AMOS Registration vs ELB Aircraft tail ---
    amos_reg = amos_data.get("Registration", "")
    elb_tail = elb_data.get("Aircraft tail", "")
    report_rows.append(create_row("Registration / Tail", amos_reg, elb_tail, check_match(amos_reg, elb_tail)))

    # --- Rule 3: AMOS TL Reference vs ELB TL ---
    amos_tl = amos_data.get("TL Reference", "")
    elb_tl = elb_data.get("TL", "")
    if not is_fluid_uplift: # Skipped for Fluid Uplift
        report_rows.append(create_row("TL Reference", amos_tl, elb_tl, check_match(amos_tl, elb_tl)))

    # --- Rule 4: AMOS Description Step 1 vs ELB Description ---
    amos_desc_raw = amos_data.get("Description step 1", "")
    amos_desc_clean = re.sub(r'(?i)^Fault_description\s*:\s*', '', amos_desc_raw)
    amos_desc_clean = re.sub(r'(?i)comments\s*:\s*', '', amos_desc_clean).strip() 
    
    if not is_fluid_uplift: # Skipped for Fluid Uplift
        report_rows.append(create_row("Description", amos_desc_clean, elb_desc_clean, check_match(amos_desc_clean, elb_desc_clean, field="Description")))

    # --- Rule 5: Action taken / Close ---
    # --- Rule 5: Action taken / Close ---
    def truncate_after_rev(text):
        if not text: return ""
        # Removed the '?' to make it GREEDY so it captures ALL lines up to the final REV!
        match = re.search(r'(?i)^(.*rev[.\-\s]*\d+)', text, re.DOTALL)
        return match.group(1).strip() if match else text.strip()

    amos_action = truncate_after_rev(amos_data.get("Action Step 1-1", ""))
    
    if doc_type == "Transfer":
        elb_action = truncate_after_rev(elb_data.get("Action taken", ""))
        
        # Apply special Fluid Uplift cleaning rules to ELB text
        if is_fluid_uplift: 
            elb_action = clean_fluid_action(elb_action)
            
        report_rows.append(create_row("Action / Defer", amos_action, elb_action, check_match(amos_action, elb_action)))
    else: 
        elb_close = truncate_after_rev(elb_data.get("Close", ""))
        
        # Apply special Fluid Uplift cleaning rules to ELB text
        if is_fluid_uplift: 
            elb_close = clean_fluid_action(elb_close)
            
        report_rows.append(create_row("Action / Close", amos_action, elb_close, check_match(amos_action, elb_close)))
        
    # ==========================================
    # --- PASTE THE NEW RULES RIGHT HERE ---
    # ==========================================
    amos_date = amos_data.get("Date", "")
    elb_date = elb_data.get("Date", "") 
    report_rows.append(create_row("Date", amos_date, elb_date, check_match(amos_date, elb_date, field="Date")))

    # --- Rule 5.2: Station Comparison ---
    amos_station = amos_data.get("place/station", "")
    elb_station = elb_data.get("Station", "") 
    report_rows.append(create_row("Station", amos_station, elb_station, check_match(amos_station, elb_station)))
    # ==========================================
        
    # --- Rule 6: Manual Ref/Rev Audit ---
    elb_action_text = elb_data.get("Action taken", "") if doc_type == "Transfer" else elb_data.get("Close", "")
    amos_audit_result = validate_manual_ref(amos_action)
    elb_audit_result = validate_manual_ref(elb_action_text)
    audit_match_status = "Match" if amos_audit_result == "Valid" and elb_audit_result == "Valid" else "Data mismatch with AMOS-generated paper copy or ELB paper copy."
    report_rows.append(create_row("Manual Ref/Rev Check", amos_audit_result, elb_audit_result, audit_match_status))
    
    # --- Rule 7: MEL Rev 5 Audit ---
    amos_mel_result = validate_mel_ref(amos_action)
    elb_mel_result = validate_mel_ref(elb_action_text)
    mel_match_status = "Match" if amos_mel_result == "Valid" and elb_mel_result == "Valid" else "Data mismatch with AMOS-generated paper copy or ELB paper copy."
    report_rows.append(create_row("MEL Rev Check", amos_mel_result, elb_mel_result, mel_match_status))
    
    # --- Rule 8: PDSC Rev 18 Check (Close Documents Only) ---
    if doc_type == "Close":
        pdsc_block = next((block for block in elb_blocks if block.get("Description", "") == "PDSC"), None)
        if pdsc_block:
            elb_close_text = pdsc_block.get("Close", "")
            pdsc_audit_result = validate_pdsc_rev18(elb_close_text)
            pdsc_match_status = "Match" if pdsc_audit_result == "Valid" else "Data mismatch with AMOS-generated paper copy or ELB paper copy."
            report_rows.append(create_row("PDSC Rev 18 Check", "N/A (ELB Check)", pdsc_audit_result, pdsc_match_status))
        else:
            report_rows.append(create_row("PDSC Rev 18 Check", "N/A", "Not found PDSC", "Match"))
    else:
        report_rows.append(create_row("PDSC Rev 18 Check", "N/A", "Not a close document", "Match"))

    pn_off = amos_data.get("PN Off", "")
    
    # If pn_off has text, we know the table was found! Add the rows to Excel.
    if pn_off: 
        report_rows.append(create_row("Component: PN Off", pn_off, "N/A", "Info Only"))
        report_rows.append(create_row("Component: SN Off", amos_data.get("SN Off", ""), "N/A", "Info Only"))
        report_rows.append(create_row("Component: PN On", amos_data.get("PN On", ""), "N/A", "Info Only"))
        report_rows.append(create_row("Component: SN On", amos_data.get("SN On", ""), "N/A", "Info Only"))

    return report_rows


# ==========================================
# --- SECTION 6: Main Execution Block ---
# ==========================================
if __name__ == "__main__":
    folder_path = r"C:\Users\medat\Desktop\Norse\close"
    pdf_files = sorted(glob.glob(os.path.join(folder_path, "*.pdf")))
    
    print(f"--- Initialization ---")
    print(f"Found {len(pdf_files)} PDF files in the folder.")
    
    amos_doc_data = None
    elb_doc_data = None

    # --- 1. Identify and Extract ---
    for pdf_path in pdf_files:
        filename = os.path.basename(pdf_path)
        print(f"\nProcessing: {filename}")
        
        # Using the NEW detector to sort AMOS from ELB
        if is_amos_document(pdf_path):
            print("-> Identity: AMOS Document")
            amos_doc_data = extract_amos_data(pdf_path)
        else:
            print("-> Identity: ELB Document")
            elb_blocks = extract_elb_data(pdf_path)

    # --- 2. Compare and Report ---
    if amos_doc_data and elb_blocks:
        print(f"\n--- Running Comparison Engine ({amos_doc_data.get('DocType', 'Unknown')} Logic) ---")
        
        report_data = compare_documents(amos_doc_data, elb_blocks)
        
        # --- Build Excel ---
        output_path = f"Comparison_Report_{int(time.time())}.xlsx"
        df_out = pd.DataFrame(report_data)
        df_out.to_excel(output_path, index=False)
        
        wb = load_workbook(output_path)
        ws = wb.active
        ws.title = "Match Report"

        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border
            
        for row in range(2, len(report_data) + 2):
            for col in range(1, 5):
                cell = ws.cell(row=row, column=col)
                cell.border = thin_border
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                
                if col == 4:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    if cell.value == "Match":
                        cell.fill = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid") # Green
                    elif cell.value and cell.value != "Match":
                        cell.fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid") # Red
                        cell.font = Font(color="FFFFFF", bold=True)

        ws.column_dimensions["A"].width = 25 
        ws.column_dimensions["B"].width = 50 
        ws.column_dimensions["C"].width = 50 
        ws.column_dimensions["D"].width = 15 

        try:
            wb.save(output_path)
            print(f"🚀 Success! Comparison Report generated: {output_path}")
        except PermissionError:
            new_path = f"Comparison_Report_NEW_{int(time.time())}.xlsx"
            wb.save(new_path)
            print(f"⚠️ File was open! Saved safely to: {new_path}")
            
    else:
        print("\n[Error] Could not find both an AMOS document and an ELB document in the folder to compare.")