#!/usr/bin/env python3
"""
Batch Walmart PO RTF Parser - v3
- Each unique PO processed only once (avoid duplication across overlapping RTF files)
- Material-to-item assignment via keyword phrase matching (>50% word overlap)
- Factory sheets copy template headers (rows 1-7) with full formatting
- Thin borders + Calibri 9pt applied to all data rows
"""
import os, re, glob, datetime
from copy import copy
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from collections import OrderedDict

DEBUG = False

# ─── Style constants (from template) ──────────────────────────────────────
THIN_BORDER = Border(
    left=Side(style='thin', color='FF000000'),
    right=Side(style='thin', color='FF000000'),
    top=Side(style='thin', color='FF000000'),
    bottom=Side(style='thin', color='FF000000'),
)
DATA_FONT = Font(name='Calibri', sz=9)

# ─── Helpers ──────────────────────────────────────────────────────────────

def extract_date(d):
    if not d: return None
    m = re.match(r'(\d{2})/(\d{2})/(\d{4})', str(d))
    return datetime.date(int(m.group(3)), int(m.group(1)), int(m.group(2))) if m else None

def clean_val(s):
    if s is None: return ''
    return str(s).strip().strip('"').strip("'").strip()

def parse_num(s):
    if not s: return 0.0
    s = str(s).replace(',','').replace('$','').strip()
    try: return float(s)
    except: return 0.0

def parse_int(s):
    if not s: return 0
    s = str(s).replace(',','').strip()
    try: return int(float(s))
    except: return 0

def apply_data_format(ws, row_start, row_end, max_col):
    for r in range(row_start, row_end + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.border = THIN_BORDER
            cell.font = DATA_FONT

# ─── File-level PO grouping ────────────────────────────────────────────────

def group_po_pages(text):
    pages = re.split(r'(?=Purchase Order:\s+\d{10})', text)
    po_groups = OrderedDict()
    for page in pages:
        page = page.strip()
        if not page: continue
        po_match = re.search(r'Purchase Order:\s+(\d{10})', page[:200])
        if not po_match:
            po_match = re.search(r'Purchase Order:\s+(\d{10})', page)
            if not po_match:
                if po_groups:
                    last_po = list(po_groups.keys())[-1]
                    po_groups[last_po].append(page)
                continue
        po_num = po_match.group(1)
        if po_num not in po_groups:
            po_groups[po_num] = []
        po_groups[po_num].append(page)
    return {pn: '\n'.join(pp) for pn, pp in po_groups.items()}

# ─── PO Parser ───────────────────────────────────────────────────────────────

def parse_po(po_text, po_number):
    result_data = []
    dc = '???'
    ship_date = cancel_date = in_store_date = None
    total_cartons = total_qty = 0
    remark_text = pack_comments_text = ''
    factory_nbr = factory_name = ''

    dc_re = re.search(
        r'(RIDGEVILLE\s+SC\s+FLOW|SOUTHGATE[\s-]+FLOW|SAVANNAH[\s-]+FLOW|SUFFOLK[\s-]+FLOW|'
        r'HOUSTON\s+FLOW|MOBILE\s+FLOW|ELWOOD\s+FLOW|MIDWEST\s+FLOW[\s-]*WC|EASTVALE[\s-]+FLOW)'
        r'\s+(\d{2}/\d{2}/\d{4})\s+([\d,]+)\s+([\d,]+)\s+([\d.]+)\s+([\d.]+)',
        po_text, re.IGNORECASE
    )
    if dc_re:
        dc = clean_val(dc_re.group(1))
        ship_date = extract_date(dc_re.group(2))
        total_cartons = parse_int(dc_re.group(3))
        total_qty = parse_int(dc_re.group(4))

    cancel_match = re.search(r'(\d{2}/\d{2}/\d{4})\s+[\d,.]+\(feet\)', po_text)
    if cancel_match: cancel_date = extract_date(cancel_match.group(1))

    isd_match = re.search(r'In Store Date:\s*(\d{2}/\d{2}/\d{4})', po_text)
    if isd_match: in_store_date = extract_date(isd_match.group(1))

    fact_match = re.search(r'^FACTORY:\s*(\d+)\s*$[\s]*^(.+?)$', po_text, re.MULTILINE)
    if not fact_match:
        fact_match = re.search(r'FACTORY:\s*(\d+)\s*\n\s+(.+?)(?:\n|\r)', po_text)
    if fact_match:
        factory_nbr = clean_val(fact_match.group(1))
        factory_name = clean_val(fact_match.group(2).split('\n')[0].strip())

    sc_match = re.search(r'Ship Comments:\s*-+\s*(.*?)(?:\n\s*\n\s*\n\s*\n\s*\n)', po_text, re.DOTALL)
    if not sc_match:
        sc_match = re.search(r'Ship Comments:\s*-+\s*(.*?)(?=PRODUCT:|Pack Description:|_____)', po_text, re.DOTALL)
    if sc_match: remark_text = clean_val(sc_match.group(1))

    pc_block = re.search(r'PACK COMMENTS:\s*(.*?)(?:\n\s*\n\s*\n\s*\n\s*\n)', po_text, re.DOTALL)
    if pc_block: pack_comments_text = clean_val(pc_block.group(1))

    full_remark = remark_text
    if pack_comments_text:
        full_remark = (full_remark + '\n' + pack_comments_text) if full_remark else pack_comments_text

    pack_starts = [m.start() for m in re.finditer(r'Pack Description:', po_text)]
    for ps_idx, ps_start in enumerate(pack_starts):
        if ps_idx + 1 < len(pack_starts):
            ps_end = pack_starts[ps_idx + 1]
        else:
            pc_pos = po_text.find('PACK COMMENTS:', ps_start)
            ps_end = pc_pos if pc_pos > ps_start else len(po_text)
        pack_section = po_text[ps_start:ps_end]
        pack_result = parse_pack(pack_section, po_number, dc, factory_nbr, factory_name,
                                ship_date, cancel_date, in_store_date,
                                total_cartons, total_qty, full_remark)
        if pack_result:
            result_data.append(pack_result)
    return result_data

def parse_pack(text, po_number, dc, factory_nbr, factory_name,
              ship_date, cancel_date, in_store_date,
              total_cartons, total_qty, remark):
    pdesc = re.search(r'Pack Description:\s*(.+?)\s+FINELINE', text)
    product_name = clean_val(pdesc.group(1)) if pdesc else ''
    fc = re.search(r'FIRST COST\s+([\d.]+)', text)
    first_cost = parse_num(fc.group(1)) if fc else 0.0
    nfc = re.search(r'NET FIRST COST\s+([\d.]+)', text)
    fob_nb = parse_num(nfc.group(1)) if nfc else 0.0
    vq = re.search(r'Qty \(ea\):\s*(\d+)', text)
    case_pack = parse_int(vq.group(1)) if vq else 0
    cm = re.search(r'Cubic Meter:\s+([\d.]+)', text)
    cbm_per_ctn = parse_num(cm.group(1)) if cm else 0.0
    wk = re.search(r'Weight KGS:\s+([\d.]+)\s+([\d.]+)', text)
    gw_per_ctn = parse_num(wk.group(1)) if wk else 0.0
    nw_per_ctn = parse_num(wk.group(2)) if wk else 0.0
    pl = re.search(r'Pack Length:\s+([\d.]+)', text)
    pw = re.search(r'Pack Width:\s+([\d.]+)', text)
    ph = re.search(r'Pack Height:\s+([\d.]+)', text)
    case_l = parse_num(pl.group(1)) if pl else 0.0
    case_w = parse_num(pw.group(1)) if pw else 0.0
    case_h = parse_num(ph.group(1)) if ph else 0.0
    tcl = re.search(r'Total Cartons per Line:\s*([\d,]+)', text)
    cartons_per_line = parse_int(tcl.group(1)) if tcl else 0
    rp = re.search(r'RETAIL\s+([\d.]+)', text)
    retail = parse_num(rp.group(1)) if rp else 0.0
    vs = re.search(r'Vendor Stock:\s*(\d+)', text)
    vendor_stock = clean_val(vs.group(1)) if vs else ''
    ai = re.search(r'Assortment Id:\s*(\d+)', text)
    ii = re.search(r'Item Id:\s*(\d+)', text)
    customer_item = clean_val(ai.group(1)) if ai else (clean_val(ii.group(1)) if ii else '')
    is_single = 'Single Item Pack' in text
    cdu_children = parse_cdu(text, vendor_stock, case_pack, is_single, customer_item)
    total_fob = cartons_per_line * case_pack * fob_nb if fob_nb > 0 else 0.0
    return {
        'po': po_number, 'dc': dc, 'item_nbr': vendor_stock,
        'description': product_name, 'ship_date': ship_date,
        'cancel_date': cancel_date, 'in_store_date': in_store_date,
        'first_cost': first_cost, 'fob_nb': fob_nb, 'case_pack': case_pack,
        'case_l': case_l, 'case_w': case_w, 'case_h': case_h,
        'cbm_per_ctn': cbm_per_ctn, 'gw_per_ctn': gw_per_ctn, 'nw_per_ctn': nw_per_ctn,
        'total_cartons': cartons_per_line, 'retail': retail,
        'customer_item': customer_item, 'total_fob': total_fob,
        'factory_nbr': factory_nbr, 'factory_name': factory_name,
        'remark': remark, 'is_single_item_pack': is_single,
        'cdu_children': cdu_children,
    }

def parse_cdu(text, vendor_stock, case_pack, is_single, customer_item):
    children = []
    lines = text.split('\n')
    cdu_start = cdu_end = None
    for i, line in enumerate(lines):
        if 'QUANTITY' in line and 'ITEM NBR' in line and 'MFG STOCK NBR' in line and 'UPC NBR' in line:
            cdu_start = i
            break
    if cdu_start is None: return children
    for j in range(cdu_start, min(cdu_start + 5, len(lines))):
        if lines[j].strip().startswith('_') and lines[j].strip().replace('_','').strip() == '':
            cdu_start = j + 1
            break
    for k in range(cdu_start, len(lines)):
        stripped = lines[k].strip()
        if stripped.startswith('_') and stripped.replace('_','').strip() == '' and k > cdu_start:
            cdu_end = k; break
        if 'PACK COMMENTS' in stripped:
            cdu_end = k; break
    if cdu_end is None: cdu_end = len(lines)
    cdu_lines = lines[cdu_start:cdu_end]

    if is_single:
        for i, line in enumerate(cdu_lines):
            stripped = line.strip()
            if not stripped or stripped.startswith('VNDR STK NBR') or stripped.startswith('UPC DESCRIPTION'):
                continue
            parts = stripped.split()
            if parts and parts[0].isdigit():
                qty_val = parse_int(parts[0])
                item_nbr_val = parts[1] if len(parts) >= 2 and parts[1].isdigit() else ''
                upc_val = ''
                for part in parts:
                    if len(part) >= 12 and part.isdigit(): upc_val = part; break
                vndr_stk_val = vendor_stock
                desc_val = ''
                if i + 1 < len(cdu_lines):
                    nl = cdu_lines[i+1].strip()
                    if not nl.startswith('VNDR STK NBR') and not nl.startswith('UPC DESCRIPTION'):
                        np = nl.split()
                        if np and np[0].isdigit():
                            vndr_stk_val = np[0]; desc_val = ' '.join(np[1:])
                children.append({'qty': qty_val if qty_val > 0 else case_pack,
                                'item_nbr': item_nbr_val if item_nbr_val else customer_item,
                                'vndr_stk': vndr_stk_val if vndr_stk_val else vendor_stock,
                                'desc': desc_val, 'upc': upc_val})
                break
    else:
        i = 0
        while i < len(cdu_lines):
            line = cdu_lines[i].strip()
            if not line or 'VNDR STK NBR' in line or 'UPC DESCRIPTION' in line:
                i += 1; continue
            parts = line.split()
            if parts and parts[0].isdigit() and len(parts) >= 2:
                qty_val = parse_int(parts[0])
                item_nbr_val = parts[1] if parts[1].isdigit() else ''
                upc_val = ''
                for part in reversed(parts):
                    cp = part.replace('-','')
                    if len(cp) >= 12 and cp.isdigit(): upc_val = cp; break
                vndr_stk_val = ''; desc_val = ''
                if i + 1 < len(cdu_lines):
                    nl = cdu_lines[i+1].strip()
                    if not nl.startswith('VNDR STK NBR') and not nl.startswith('UPC DESCRIPTION') and nl:
                        np = nl.split()
                        if np and np[0].isdigit():
                            vndr_stk_val = np[0]; desc_val = ' '.join(np[1:])
                if vndr_stk_val:
                    if len(vndr_stk_val) >= 12: i += 1; continue
                    children.append({'qty': qty_val, 'item_nbr': item_nbr_val,
                                     'vndr_stk': vndr_stk_val, 'desc': desc_val, 'upc': upc_val})
                    i += 2; continue
            i += 1
    return children


def parse_materials_from_po(po_text):
    materials = []
    tariff_header = re.search(r'TARIFF#\s+CUSTOMS DESCRIPTION[\s_]+', po_text)
    if not tariff_header: return materials
    tariff_content = po_text[tariff_header.end():]

    entries = re.findall(
        r'(\d{4}\.\d{2}\.\d{2}\.\d{2})\s+(.+?)(?=\d{4}\.\d{2}\.\d{2}\.\d{2}|\Z)',
        tariff_content, re.DOTALL
    )
    if not entries:
        entries = re.findall(
            r'(\d{2}\.\d{2}\.\d{2}\.\d{2})\s+(.*?)(?=\n\s*\d{2}\.\d{2}\.\d{2}\.\d{2}|\Z)',
            tariff_content, re.DOTALL
        )
    if not entries:
        es = list(re.finditer(r'\b(\d{4}\.\d{2}\.\d{2}\.\d{2})\s+', tariff_content))
        for i, m in enumerate(es):
            start = m.start()
            end = es[i+1].start() if i+1 < len(es) else len(tariff_content)
            et = tariff_content[start:end]
            hts = m.group(1)
            materials.append(parse_single_tariff_entry(et, hts))
        return materials

    for hts_code, entry_text in entries:
        materials.append(parse_single_tariff_entry(entry_text, hts_code))
    return materials

def parse_single_tariff_entry(entry_text, hts_code):
    hts_code = clean_val(hts_code)
    customs_desc = clean_val(entry_text.split('\n')[0])
    common_name = ''
    cn = re.search(r'COMMON NAME:\s*(.+?)$', entry_text, re.MULTILINE)
    if cn: common_name = clean_val(cn.group(1))
    material_desc = ''
    md = re.search(r'MATERIAL DESC:\s*(.+?)$', entry_text, re.MULTILINE)
    if md: material_desc = clean_val(md.group(1))
    classifier = ''
    ct = re.search(r'CLASSIFIER TYPE:\s*(COPIED QUOTE|WALMART)', entry_text)
    if ct: classifier = clean_val(ct.group(1))
    trade_war = ''
    tw = re.search(r'2nd TARIFF#:\s*([\d.]+)\s*\.?\s*(.+?)$', entry_text, re.MULTILINE)
    if tw:
        tw_code = clean_val(tw.group(1))
        tw_desc = clean_val(tw.group(2))
        trade_war = f'{tw_code} {tw_desc}'
    return {
        'item': '', 'desc': customs_desc, 'hts': hts_code,
        'custom_name': customs_desc, 'common_name': common_name,
        'material': material_desc, 'classifier': classifier, 'trade_war': trade_war,
    }


def assign_materials_to_items(packs, materials, primary_item=None):
    """
    Assign materials to items using phrase-level keyword matching.
    - Single-item PO: all materials go to that item.
    - Multi-item PO: assign by keyword overlap (>50% of common-name words).
      Unmatched materials go to PRIMARY item only.
    """
    if not packs or not materials: return []
    result = []
    pack_list = [(p['description'], p['item_nbr']) for p in packs if p['description'] and p['item_nbr']]
    if not pack_list: return []
    is_multi = len(pack_list) > 1

    for m in materials:
        common_name = m.get('common_name', '').upper()
        common_words = [w for w in re.split(r'[\s,\-&/]+', common_name) if len(w) >= 3]
        num_words = len(common_words)

        for desc, item_nbr in pack_list:
            desc_upper = desc.upper()
            desc_words = [w for w in re.split(r'[\s,\-&/]+', desc_upper) if len(w) >= 3]

            is_primary_item = (primary_item and str(item_nbr) == str(primary_item))

            if not is_multi:
                # Single-item PO: all materials go to the only item
                result.append({**m, 'item': item_nbr, 'desc': desc})
                continue

            # For multi-item PO: PRIMARY item gets ALL materials unconditionally.
            # Secondary items get materials only if keyword overlapping threshold is met.
            if is_primary_item:
                result.append({**m, 'item': item_nbr, 'desc': desc})
            else:
                match_count = 0
                for cw in common_words:
                    for dw in desc_words:
                        if cw in dw or dw in cw:
                            match_count += 1
                            break
                threshold = num_words // 2  # need >50%
                if match_count > threshold:
                    result.append({**m, 'item': item_nbr, 'desc': desc})

    return result


# ─── Template helper for factory sheets ────────────────────────────────────

def copy_factory_template(wb, template_sheet_name, new_sheet_name):
    template_ws = wb[template_sheet_name]
    new_ws = wb.create_sheet(title=new_sheet_name)
    for row in template_ws.iter_rows(min_row=1, max_row=7, min_col=1, max_col=34):
        for cell in row:
            nc = new_ws.cell(cell.row, cell.column)
            nc.value = cell.value
            if cell.has_style:
                nc.font = copy(cell.font)
                nc.border = copy(cell.border)
                nc.fill = copy(cell.fill)
                nc.alignment = copy(cell.alignment)
                nc.number_format = cell.number_format
    for col_l, col_d in template_ws.column_dimensions.items():
        if col_d.width: new_ws.column_dimensions[col_l].width = col_d.width
        new_ws.column_dimensions[col_l].hidden = col_d.hidden
    for mr in template_ws.merged_cells.ranges:
        new_ws.merge_cells(str(mr))
    return new_ws


# ─── Main ────────────────────────────────────────────────────────────────────

def ensure_rtf_conversion(txt_dir='_rtf_txt'):
    """Convert poDel*.rtf files to text if text files don't exist yet."""
    import glob
    txt_files = sorted(glob.glob(f'{txt_dir}/poDel*.txt'))
    
    # If txt files already exist, no conversion needed
    if txt_files:
        return True
    
    # Try to find and convert RTF files
    rtf_files = sorted(glob.glob('poDel*.rtf'))
    if not rtf_files:
        print(f"✗ No poDel*.rtf or poDel*.txt files found in {txt_dir}.")
        print(f"  CWD contents: {os.listdir('.')}")
        return False
    
    print(f"\n📄 Converting {len(rtf_files)} RTF files to text...")
    try:
        from rtf_parser import convert_all_rtfs
        convert_all_rtfs('.', txt_dir)
    except (RuntimeError, ImportError):
        # Fall back to textutil
        import subprocess
        os.makedirs(txt_dir, exist_ok=True)
        for f in rtf_files:
            fname = os.path.basename(f)
            out = f'{txt_dir}/{fname.replace(".rtf", ".txt")}'
            print(f"  Converting {fname} via textutil...")
            subprocess.run(['textutil', '-convert', 'txt', f, '-output', out], check=True, timeout=30)
    print("Done.")
    return True


def main():
    txt_dir = '_rtf_txt'
    
    # Auto-convert RTF files if needed
    if not ensure_rtf_conversion(txt_dir):
        return

    # ── Phase 1: Collect all PO data (each unique PO processed only once) ──
    po_data = OrderedDict()

    for txt_path in sorted(glob.glob(f'{txt_dir}/poDel*.txt')):
        fname = os.path.basename(txt_path)
        primary_item = ''
        pm = re.search(r'_(\d+)\.txt$', fname)
        if pm: primary_item = pm.group(1)

        with open(txt_path, 'r', encoding='utf-8', errors='replace') as f:
            text = f.read()

        po_groups = group_po_pages(text)
        for po_num, po_text in po_groups.items():
            if po_num not in po_data:
                po_data[po_num] = {'packs': None, 'materials': None, 'primary_item': ''}

            # Use FIRST file's primary item (files sorted alphabetically)
            if primary_item and not po_data[po_num]['primary_item']:
                po_data[po_num]['primary_item'] = primary_item

            # Parse packs and materials only once
            if po_data[po_num]['packs'] is None:
                po_data[po_num]['packs'] = parse_po(po_text, po_num)
            if po_data[po_num]['materials'] is None:
                po_data[po_num]['materials'] = parse_materials_from_po(po_text)

    # ── Phase 2: Assign materials per unique PO ──
    all_packs = []
    all_materials = []
    print(f"\n{'='*60}")
    print("📄 Processing unique POs...")
    print(f"{'='*60}")
    for po_num, data in po_data.items():
        packs = data['packs'] or []
        mats = data['materials'] or []
        primary_item = data.get('primary_item', '') or None

        all_packs.extend(packs)

        if packs and mats:
            assigned = assign_materials_to_items(packs, mats, primary_item)
            all_materials.extend(assigned)
            print(f"   PO {po_num}: {len(packs)} pack(s), {len(mats)} material(s)"
                  f" → {len(assigned)} assigned (primary={primary_item})")
        else:
            print(f"   PO {po_num}: {len(packs)} pack(s), {len(mats)} material(s)")

    print(f"\n{'='*60}")
    print(f"Total unique POs: {len(po_data)}")
    print(f"Total packs: {len(all_packs)}")
    print(f"Total raw material assignments: {len(all_materials)}")

    # ── Deduplicate packs ──
    seen = {}
    for p in all_packs:
        key = (p['po'], p['dc'], p['item_nbr'])
        if key not in seen:
            seen[key] = p
        else:
            ex = seen[key]
            if len(p['cdu_children']) > len(ex.get('cdu_children', [])): seen[key] = p
            elif p['factory_nbr'] and not ex['factory_nbr']: seen[key] = p
    deduped_packs = list(seen.values())
    print(f"Packs after dedup: {len(deduped_packs)}")

    # ── Deduplicate materials (case-insensitive) ──
    seen_mats = set()
    unique_mats = []
    for m in all_materials:
        key = (m['hts'], m['classifier'],
               m.get('material', '').upper(),
               m.get('common_name', '').upper(),
               m.get('item', ''))
        if key not in seen_mats:
            seen_mats.add(key)
            unique_mats.append(m)
    print(f"Materials after dedup: {len(unique_mats)}")

    # ── Build CDU list ──
    cdu_rows_raw = []
    for p in deduped_packs:
        for child in p['cdu_children']:
            cdu_rows_raw.append({
                'mother_item': parse_int(p['item_nbr']),
                'mother_cust': parse_int(p['customer_item']),
                'mother_desc': p['description'],
                'fob_nb': p['fob_nb'], 'retail': p['retail'],
                'single_item': parse_int(child.get('vndr_stk', '')),
                'single_desc': child.get('desc', ''),
                'single_cust': parse_int(child.get('item_nbr', '')),
                'qty_cdu': child.get('qty', 0), 'upc': child.get('upc', ''),
            })
    seen_cdu = set()
    cdu_rows = []
    for c in cdu_rows_raw:
        key = (c['mother_item'], c['single_item'])
        if key not in seen_cdu: seen_cdu.add(key); cdu_rows.append(c)
    print(f"CDU rows: {len(cdu_rows_raw)} raw → {len(cdu_rows)} deduped")

    # ═══════════════════════════════════════
    # Build Excel
    # ═══════════════════════════════════════
    output_file = 'Walmart_PO_Batch_Results.xlsx'
    wb = load_workbook('Walmart_PO_Template_Test.xlsx')

    # ── PO Information ──
    ws_po = wb['PO Information']
    for row in ws_po.iter_rows(min_row=2, max_row=ws_po.max_row, max_col=23):
        for cell in row: cell.value = None

    for i, p in enumerate(deduped_packs):
        r = 2 + i
        ws_po.cell(r, 1, p['dc'])
        ws_po.cell(r, 2, parse_int(p['item_nbr']))
        ws_po.cell(r, 3, p['po'])
        if p['cancel_date']: ws_po.cell(r, 4, p['cancel_date'])
        if p['ship_date']: ws_po.cell(r, 5, p['ship_date'])
        if p['in_store_date']: ws_po.cell(r, 6, p['in_store_date'])
        ws_po.cell(r, 7, parse_int(p['customer_item']))
        ws_po.cell(r, 8, p['description'])
        qty = p['total_cartons'] * p['case_pack']
        ws_po.cell(r, 9, qty)
        ws_po.cell(r, 10, p['total_cartons'])
        ws_po.cell(r, 11, p['first_cost'])
        ws_po.cell(r, 12, p['fob_nb'])
        ws_po.cell(r, 13, round(p['total_fob'], 2))
        ws_po.cell(r, 14, p['retail'])
        factory_full = f"{p['factory_nbr']} {p['factory_name']}" if p['factory_nbr'] else ''
        ws_po.cell(r, 15, factory_full)
        ws_po.cell(r, 16, p['case_pack'])
        ws_po.cell(r, 17, p['case_pack'])
        ws_po.cell(r, 18, p['case_l'])
        ws_po.cell(r, 19, p['case_w'])
        ws_po.cell(r, 20, p['case_h'])
        ws_po.cell(r, 21, p['cbm_per_ctn'])
        ws_po.cell(r, 22, p['gw_per_ctn'])
        ws_po.cell(r, 23, p['remark'])

    if deduped_packs:
        apply_data_format(ws_po, 2, 1 + len(deduped_packs), 23)

    # ── Item Material Breakdown ──
    ws_mat = wb['Item Material Breakdown']
    for row in ws_mat.iter_rows(min_row=2, max_row=ws_mat.max_row, max_col=8):
        for cell in row: cell.value = None

    for i, m in enumerate(unique_mats):
        r = 2 + i
        ws_mat.cell(r, 1, parse_int(m.get('item', '')))
        ws_mat.cell(r, 2, m.get('desc', ''))
        ws_mat.cell(r, 3, m.get('hts', ''))
        ws_mat.cell(r, 4, m.get('custom_name', ''))
        ws_mat.cell(r, 5, m.get('common_name', ''))
        ws_mat.cell(r, 6, m.get('material', ''))
        ws_mat.cell(r, 7, m.get('classifier', ''))
        ws_mat.cell(r, 8, m.get('trade_war', ''))

    if unique_mats:
        apply_data_format(ws_mat, 2, 1 + len(unique_mats), 8)

    # ── Each CDU Breakdown ──
    ws_cdu = wb['Each CDU Breakdown']
    for row in ws_cdu.iter_rows(min_row=2, max_row=ws_cdu.max_row, max_col=10):
        for cell in row: cell.value = None

    for i, c in enumerate(cdu_rows):
        r = 2 + i
        ws_cdu.cell(r, 1, c['mother_item'])
        ws_cdu.cell(r, 2, c['mother_cust'])
        ws_cdu.cell(r, 3, c['mother_desc'])
        ws_cdu.cell(r, 4, c['fob_nb'])
        ws_cdu.cell(r, 5, c['retail'])
        ws_cdu.cell(r, 6, c['single_item'])
        ws_cdu.cell(r, 7, c['single_desc'])
        ws_cdu.cell(r, 8, c['single_cust'])
        ws_cdu.cell(r, 9, c['qty_cdu'])
        ws_cdu.cell(r, 10, c['upc'])

    if cdu_rows:
        apply_data_format(ws_cdu, 2, 1 + len(cdu_rows), 10)

    # ── Create 出货清单 sheets using template copy ──
    factory_groups = {
        '36236656': {'items': ['12688'], 'name': '12688'},
        '28089265': {'items': ['12696', '12715', '61690'], 'name': '12696 12715 61690'},
        '36111991': {'items': ['12681', '12685', '12775'], 'name': '12681 12685 12775'},
    }
    factory_info = {}
    for p in deduped_packs:
        fn = p['factory_nbr']
        if fn and fn not in factory_info:
            factory_info[fn] = p['factory_name']

    template_sheet_name = '12334 12391 12344 12354'

    for fkey, finfo in factory_groups.items():
        sheet_name = finfo['name']
        factory_full = f"{fkey} {factory_info.get(fkey, '')}" if factory_info.get(fkey) else fkey
        factory_items_set = set(finfo['items'])
        factory_packs = [p for p in deduped_packs if p['item_nbr'] in factory_items_set]

        if not factory_packs:
            print(f"⚠ No data for factory {fkey}, skipping")
            continue

        ws_f = copy_factory_template(wb, template_sheet_name, sheet_name)
        ws_f.cell(5, 2, factory_full)

        for idx, p in enumerate(factory_packs):
            r = 8 + idx
            ws_f.cell(r, 3, p['dc'])
            ws_f.cell(r, 4, parse_int(p['po']))
            ws_f.cell(r, 5, parse_int(p['item_nbr']))
            ws_f.cell(r, 6, parse_int(p['customer_item']))
            ws_f.cell(r, 7, p['description'])
            ws_f.cell(r, 9, p['fob_nb'])
            ws_f.cell(r, 11, round(p['total_fob'], 2))
            if p['ship_date']: ws_f.cell(r, 12, p['ship_date'])
            if p['cancel_date']: ws_f.cell(r, 13, p['cancel_date'])
            ws_f.cell(r, 21, p['case_pack'])
            ws_f.cell(r, 22, p['case_pack'])
            ws_f.cell(r, 23, p['total_cartons'] * p['case_pack'])
            ws_f.cell(r, 24, p['total_cartons'])
            ws_f.cell(r, 25, p['case_l'])
            ws_f.cell(r, 26, p['case_w'])
            ws_f.cell(r, 27, p['case_h'])
            ws_f.cell(r, 28, p['cbm_per_ctn'])
            ws_f.cell(r, 29, p['gw_per_ctn'])
            ws_f.cell(r, 30, p['nw_per_ctn'])
            ws_f.cell(r, 31, round(p['cbm_per_ctn'] * p['total_cartons'], 4))
            ws_f.cell(r, 32, round(p['gw_per_ctn'] * p['total_cartons'], 2))
            ws_f.cell(r, 33, round(p['nw_per_ctn'] * p['total_cartons'], 2))

        if factory_packs:
            apply_data_format(ws_f, 8, 7 + len(factory_packs), 34)

        print(f"Created sheet '{sheet_name}': {len(factory_packs)} items")

    # ── Delete old factory template sheets ──
    for sname in ['12334 12391 12344 12354', '12364 12339']:
        if sname in wb.sheetnames: del wb[sname]

    wb.save(output_file)
    print(f"\n✅ Saved: {output_file}")

    # ── Summary ──
    print(f"\n{'='*60}")
    print("📊 VERIFICATION SUMMARY")
    print(f"{'='*60}")
    print(f"Total unique POs: {len(po_data)}")
    print(f"Total PO Information rows: {len(deduped_packs)}")
    print(f"Total Material entries: {len(unique_mats)}")
    print(f"Total CDU Breakdown rows: {len(cdu_rows)}")
    for fkey, finfo in factory_groups.items():
        fp = [p for p in deduped_packs if p['item_nbr'] in set(finfo['items'])]
        print(f"  Factory {fkey} ({finfo['name']}): {len(fp)} items")
    print(f"{'='*60}")

if __name__ == '__main__':
    main()
