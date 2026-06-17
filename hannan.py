import os
import sys
import time
import json
import pyotp
import datetime
from datetime import datetime, date
import re
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from SmartApi import SmartConnect

# ==========================================
# 1. SCRIP MASTER FAST LOOKUP SYSTEM
# ==========================================
class ScripMasterLookup:
    def __init__(self, filename="OpenAPIScripMaster.json"):
        self.filename = filename
        self.index = {}
        self.load_and_index()
        
    def load_and_index(self):
        print(f"[INFO] Loading Scrip Master file '{self.filename}'...")
        t0 = time.time()
        if not os.path.exists(self.filename):
            print(f"[ERROR] Scrip Master file '{self.filename}' not found! Please download it first.")
            sys.exit(1)
            
        with open(self.filename, 'r') as f:
            data = json.load(f)
        print(f"[INFO] Loaded {len(data)} scrips in {time.time()-t0:.2f} seconds. Building index...")
        
        t1 = time.time()
        nfo_expiries_set = set()
        mcx_expiries_set = set()
        for x in data:
            if x.get('exch_seg') in ('NFO', 'MCX') and x.get('symbol', '').endswith(('CE', 'PE')):
                name = x['name'].upper()
                expiry = x['expiry'].upper()
                try:
                    strike = int(round(float(x['strike']) / 100.0))
                except Exception:
                    continue
                opt_type = x['symbol'][-2:].upper()
                exch_seg = x.get('exch_seg')
                
                self.index[(name, expiry, strike, opt_type)] = {
                    'token': x['token'],
                    'symbol': x['symbol'],
                    'lotsize': int(x['lotsize']),
                    'exch_seg': exch_seg
                }
                if expiry:
                    if exch_seg == 'NFO' and name in ('NIFTY', 'BANKNIFTY', 'FINNIFTY', 'MIDCPNIFTY'):
                        nfo_expiries_set.add(expiry)
                    elif exch_seg == 'MCX' and name in ('GOLD', 'SILVER', 'CRUDEOIL', 'NATURALGAS', 'GOLDM', 'SILVERM', 'CRUDEOILM', 'NATGASMINI'):
                        mcx_expiries_set.add(expiry)
                    
        # Sort NFO expiries chronologically
        parsed_nfo_dates = []
        for exp in nfo_expiries_set:
            try:
                dt = datetime.strptime(exp, "%d%b%Y").date()
                if dt > date.today():
                    parsed_nfo_dates.append((dt, exp))
            except Exception:
                continue
        parsed_nfo_dates.sort(key=lambda item: item[0])
        self.sorted_nfo_expiries = [item[1] for item in parsed_nfo_dates[:35]]

        # Sort MCX expiries chronologically
        parsed_mcx_dates = []
        for exp in mcx_expiries_set:
            try:
                dt = datetime.strptime(exp, "%d%b%Y").date()
                if dt > date.today():
                    parsed_mcx_dates.append((dt, exp))
            except Exception:
                continue
        parsed_mcx_dates.sort(key=lambda item: item[0])
        self.sorted_mcx_expiries = [item[1] for item in parsed_mcx_dates[:35]]

        print(f"[INFO] Indexed {len(self.index)} option contracts in {time.time()-t1:.2f} seconds.")
        print(f"[INFO] Found {len(self.sorted_nfo_expiries)} dynamic NFO expiries and {len(self.sorted_mcx_expiries)} dynamic MCX expiries.")

    def lookup(self, name, expiry, strike, opt_type):
        if not name or not expiry or strike is None or not opt_type:
            return None
        name = str(name).strip().upper()
        expiry = str(expiry).strip().upper()
        try:
            strike = int(round(float(strike)))
        except Exception:
            return None
        opt_type = str(opt_type).strip().upper()
        return self.index.get((name, expiry, strike, opt_type))

# ==========================================
# 2. SELF-HEALING LOGIN & AUTHENTICATION
# ==========================================
def get_authenticated_client():
    """
    Attempts to resume session using tokens.json. Strips "Bearer " prefix for REST quote calls.
    """
    try:
        import credentials as cr
    except ImportError:
        print("[ERROR] 'credentials.py' file not found!")
        sys.exit(1)
        
    obj = SmartConnect(api_key=cr.api_key)
    tokens_path = "tokens.json"
    
    if os.path.exists(tokens_path):
        try:
            with open(tokens_path, "r") as f:
                tokens = json.load(f)
            
            raw_jwt = tokens["jwtToken"].replace("Bearer ", "")
            obj.setAccessToken(raw_jwt)
            obj.setRefreshToken(tokens["refreshToken"])
            if tokens.get("feedToken"):
                obj.setFeedToken(tokens["feedToken"])
            
            profile = obj.getProfile(raw_jwt)
            if profile and profile.get("status") is True:
                print(f"[SUCCESS] Resumed API session for {profile['data']['name']} (Client: {profile['data']['clientcode']})")
                return obj
            else:
                print("[WARNING] Tokens expired. Performing fresh login...")
        except Exception as e:
            print(f"[WARNING] Error reading tokens.json: {e}")
            
    try:
        print("[INFO] Logging in with PyOTP...")
        totp_now = pyotp.TOTP(cr.token).now()
        data = obj.generateSession(cr.username, cr.pwd, totp_now)
        
        if data and data.get("status"):
            print("[SUCCESS] Login Successful!")
            tokens = {
                "jwtToken": data['data']['jwtToken'],
                "refreshToken": data['data']['refreshToken'],
                "feedToken": data['data'].get('feedToken') or obj.getfeedToken()
            }
            with open(tokens_path, "w") as f:
                json.dump(tokens, f, indent=4)
                
            raw_jwt = tokens["jwtToken"].replace("Bearer ", "")
            obj.setAccessToken(raw_jwt)
            obj.setRefreshToken(tokens["refreshToken"])
            return obj
        else:
            print(f"[ERROR] Authentication failed: {data}")
            return None
    except Exception as e:
        print(f"[ERROR] Exception during Authentication: {e}")
        return None

# ==========================================
# 3. EXCEL INITIALIZATION & CLEAN STYLING
# ==========================================
def setup_worksheet_layout(ws, sample_data, sorted_expiries, reference_col="A"):
    """
    Applies standard styling, headers, column widths, sample data, and data validation dropdowns
    to an openpyxl worksheet.
    """
    ws.views.sheetView[0].showGridLines = True
    font_family = "Segoe UI"
    
    # Headers (16 columns)
    headers = [
        "SYMBOLE/STRIKE", "CE/PE", "EXPIRY", "BUY/SELL", "LOT",
        "BUY DIFF", "SELL DIFF", "LTP", "BID", "ASK", "QTY", "TARGET BUY", "TARGET SELL", "TRADE ACTION", "EXECUTE (GO)", "Status / Logs"
    ]
    
    header_font = Font(name=font_family, size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")  # steel dark blue
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    
    for col_idx, h_text in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.value = h_text
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
        
    ws.row_dimensions[1].height = 28
    
    # Format Fills
    strat_header_fill = PatternFill(start_color="EAEDED", end_color="EAEDED", fill_type="solid")  # light gray-blue
    buy_diff_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")      # soft green
    sell_diff_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")     # soft orange
    leg_fill_even = PatternFill(start_color="F9FAFA", end_color="F9FAFA", fill_type="solid")
    leg_fill_odd = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    
    for r_offset, row_cells in enumerate(sample_data, 2):
        is_header = r_offset in (2, 7, 12)
        is_leg = r_offset in (3, 4, 8, 9, 13, 14)
        
        if not is_header and not is_leg:
            # Clean, blank separator rows
            ws.row_dimensions[r_offset].height = 20
            continue
            
        ws.row_dimensions[r_offset].height = 28 if is_header else 22
        
        for c_idx, val in enumerate(row_cells, 1):
            cell = ws.cell(row=r_offset, column=c_idx)
            cell.value = val
            cell.font = Font(name=font_family, size=11 if is_header else 10, bold=(is_header or c_idx in (6, 7)))
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border
            
            # Styling colors
            if is_header:
                cell.fill = strat_header_fill
            else:
                if c_idx == 6: # Column F (BUY DIFF)
                    cell.fill = buy_diff_fill
                    cell.font = Font(name=font_family, size=10, bold=True, color="375623")
                elif c_idx == 7: # Column G (SELL DIFF)
                    cell.fill = sell_diff_fill
                    cell.font = Font(name=font_family, size=10, bold=True, color="C65911")
                elif r_offset % 2 == 0:
                    cell.fill = leg_fill_even
                else:
                    cell.fill = leg_fill_odd
                    
    # Column Widths
    column_widths = {
        "A": 20, "B": 10, "C": 15, "D": 12, "E": 10, "F": 14,
        "G": 14, "H": 10, "I": 10, "J": 10, "K": 10, "L": 15, "M": 15, "N": 18, "O": 15, "P": 35
    }
    for col, width in column_widths.items():
        ws.column_dimensions[col].width = width
        
    # Dropdowns
    from openpyxl.worksheet.datavalidation import DataValidation
    
    # 1. CE/PE Dropdown validation (Col B)
    dv_type = DataValidation(type="list", formula1="=Lists!$B$2:$B$3", allow_blank=True)
    dv_type.showErrorMessage = False
    ws.add_data_validation(dv_type)
    dv_type.add("B2:B1000")
    
    # 2. Expiry Dropdown validation (Col C) using sheet-specific reference column
    exp_len = len(sorted_expiries) + 1
    dv_expiry = DataValidation(type="list", formula1=f"=Lists!${reference_col}$2:${reference_col}${exp_len}", allow_blank=True)
    dv_expiry.showErrorMessage = False
    ws.add_data_validation(dv_expiry)
    dv_expiry.add("C2:C1000")
    
    # 3. BUY/SELL Dropdown validation (Col D)
    dv_action = DataValidation(type="list", formula1="=Lists!$C$2:$C$3", allow_blank=True)
    dv_action.showErrorMessage = False
    ws.add_data_validation(dv_action)
    dv_action.add("D2:D1000")
    
    # 4. Trade Action Dropdown validation (Col N)
    dv_trade = DataValidation(type="list", formula1="=Lists!$E$3:$E$7", allow_blank=True)
    dv_trade.showErrorMessage = False
    ws.add_data_validation(dv_trade)
    dv_trade.add("N2:N1000")
    
    # 5. Execute Action Dropdown validation (Col O)
    dv_execute = DataValidation(type="list", formula1="=Lists!$F$2:$F$3", allow_blank=True)
    dv_execute.showErrorMessage = False
    ws.add_data_validation(dv_execute)
    dv_execute.add("O2:O1000")


def init_excel_file(filename="hannan.xlsx", lookup_engine=None):
    """
    Creates the user's custom vertical strategy layout with Data Validation dropdowns.
    Always starts fresh by programmatically closing and deleting any open/existing file.
    """
    # 1. Programmatically close the workbook if it is open in Excel to release the file lock
    try:
        import win32com.client
        excel = win32com.client.GetActiveObject("Excel.Application")
        excel.DisplayAlerts = False
        for wb in excel.Workbooks:
            if wb.Name == filename:
                print(f"[INFO] Programmatically closing active Excel workbook '{filename}' to release lock...")
                wb.Close(SaveChanges=False)
    except Exception:
        pass
        
    # 2. Delete existing excel file & temp lock files from disk
    for file_to_del in [filename, f"~${filename}"]:
        if os.path.exists(file_to_del):
            try:
                os.remove(file_to_del)
                print(f"[INFO] Deleted existing '{file_to_del}' successfully.")
            except Exception as e:
                print(f"[WARNING] Could not delete '{file_to_del}': {e}")
                
    print(f"[INFO] Creating newly designed clean Excel vertical spread sheets in '{filename}'...")
    wb = Workbook()
    
    # 1. References (Lists) Sheet
    ws_lists = wb.active
    ws_lists.title = "Lists"
    
    # NFO Expiries in Column A
    sorted_nfo_expiries = lookup_engine.sorted_nfo_expiries if (lookup_engine and hasattr(lookup_engine, 'sorted_nfo_expiries')) else ["26MAY2026"]
    ws_lists.cell(row=1, column=1).value = "NFOExpiries"
    for idx, exp in enumerate(sorted_nfo_expiries, 2):
        try:
            dt = datetime.strptime(exp, "%d%b%Y")
            formatted_exp = dt.strftime("%d-%b-%Y")
        except Exception:
            formatted_exp = exp
        ws_lists.cell(row=idx, column=1).value = formatted_exp
        
    # Option Types
    ws_lists.cell(row=1, column=2).value = "OptionTypes"
    ws_lists.cell(row=2, column=2).value = "CE"
    ws_lists.cell(row=3, column=2).value = "PE"
    
    # Actions
    ws_lists.cell(row=1, column=3).value = "Actions"
    ws_lists.cell(row=2, column=3).value = "BUY"
    ws_lists.cell(row=3, column=3).value = "SELL"
    
    # Symbols
    ws_lists.cell(row=1, column=4).value = "Symbols"
    ws_lists.cell(row=2, column=4).value = "NIFTY"
    ws_lists.cell(row=3, column=4).value = "BANKNIFTY"
    ws_lists.cell(row=4, column=4).value = "FINNIFTY"
    ws_lists.cell(row=5, column=4).value = "MIDCPNIFTY"
    
    # Trade Actions
    ws_lists.cell(row=1, column=5).value = "TradeActions"
    ws_lists.cell(row=2, column=5).value = ""
    ws_lists.cell(row=3, column=5).value = "BUY NOW"
    ws_lists.cell(row=4, column=5).value = "SELL NOW"
    ws_lists.cell(row=5, column=5).value = "SET TARGET BUY"
    ws_lists.cell(row=6, column=5).value = "SET TARGET SELL"
    ws_lists.cell(row=7, column=5).value = "CANCEL"
    
    # Execute Actions
    ws_lists.cell(row=1, column=6).value = "ExecuteActions"
    ws_lists.cell(row=2, column=6).value = ""
    ws_lists.cell(row=3, column=6).value = "GO"
    
    # MCX Expiries in Column G (Column 7)
    sorted_mcx_expiries = lookup_engine.sorted_mcx_expiries if (lookup_engine and hasattr(lookup_engine, 'sorted_mcx_expiries')) else ["26MAY2026"]
    ws_lists.cell(row=1, column=7).value = "MCXExpiries"
    for idx, exp in enumerate(sorted_mcx_expiries, 2):
        try:
            dt = datetime.strptime(exp, "%d%b%Y")
            formatted_exp = dt.strftime("%d-%b-%Y")
        except Exception:
            formatted_exp = exp
        ws_lists.cell(row=idx, column=7).value = formatted_exp
        
    # Hide Lists sheet
    ws_lists.sheet_state = 'hidden'
    
    # 2. Spread Control (NFO Options) Sheet
    ws = wb.create_sheet("Spread Control")
    sample_data_nfo = [
        # Row 2: GODFRYPHLP Strategy Header
        ["GODFRYPHLP", 2, "30-Jun-2026", "", "", "", "", "", "", "", "1", "5.0", "", "SET TARGET BUY", "GO", "Strategy initialized."],
        # Row 3-4: GODFRYPHLP Legs
        ["2400", "PE", "30-Jun-2026", "BUY", "1LOT", "", "", "", "", "", "", "", "", "", "", "Waiting for live quotes..."],
        ["2100", "PE", "30-Jun-2026", "SELL", "3LOT", "", "", "", "", "", "", "", "", "", "", "Waiting for live quotes..."],
        # Row 5-6: Empty separator rows
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        # Row 7: DLF Strategy Header
        ["DLF", 2, "26-May-2026", "", "", "", "", "", "", "", "1", "", "", "", "", "Strategy initialized."],
        # Row 8-9: DLF Legs
        ["580", "CE", "26-May-2026", "BUY", "1LOT", "", "", "", "", "", "", "", "", "", "", "Waiting for live quotes..."],
        ["600", "CE", "26-May-2026", "SELL", "3LOT", "", "", "", "", "", "", "", "", "", "", "Waiting for live quotes..."],
        # Row 10-11: Empty separator rows
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        # Row 12: KAYNES Strategy Header
        ["KAYNES", 2, "30-Jun-2026", "", "", "", "", "", "", "", "1", "-80.0", "", "SET TARGET BUY", "GO", "Strategy initialized."],
        # Row 13-14: KAYNES Legs
        ["3500", "CE", "30-Jun-2026", "BUY", "1LOT", "", "", "", "", "", "", "", "", "", "", "Waiting for live quotes..."],
        ["3600", "CE", "30-Jun-2026", "SELL", "2LOT", "", "", "", "", "", "", "", "", "", "", "Waiting for live quotes..."],
    ]
    setup_worksheet_layout(ws, sample_data_nfo, sorted_nfo_expiries, reference_col="A")
    
    # 3. MCX (Commodity Options) Sheet
    ws_mcx = wb.create_sheet("MCX")
    
    # Each commodity has completely different dynamic expiry cycles.
    # We will search the loaded index for the first upcoming expiry for each specific commodity dynamically!
    def get_first_expiry_for_name(name, default):
        matched_dates = []
        for key in lookup_engine.index:
            if key[0] == name:
                try:
                    dt = datetime.strptime(key[1], "%d%b%Y").date()
                    if dt > date.today():
                        matched_dates.append((dt, key[1]))
                except Exception:
                    pass
        if matched_dates:
            matched_dates.sort(key=lambda item: item[0])
            try:
                best_exp = matched_dates[0][1]
                dt = datetime.strptime(best_exp, "%d%b%Y")
                return dt.strftime("%d-%b-%Y")
            except Exception:
                pass
        return default

    gold_exp = get_first_expiry_for_name("GOLD", "27-May-2026")
    crude_exp = get_first_expiry_for_name("CRUDEOIL", "16-Jun-2026")
    silver_exp = get_first_expiry_for_name("SILVER", "24-Jun-2026")
        
    sample_data_mcx = [
        # Row 2: GOLD Strategy Header
        ["GOLD", 2, gold_exp, "", "", "", "", "", "", "", "1", "100.0", "", "SET TARGET BUY", "GO", "Strategy initialized."],
        # Row 3-4: GOLD Legs
        ["72000", "CE", gold_exp, "BUY", "1LOT", "", "", "", "", "", "", "", "", "", "", "Waiting for live quotes..."],
        ["73000", "CE", gold_exp, "SELL", "1LOT", "", "", "", "", "", "", "", "", "", "", "Waiting for live quotes..."],
        # Row 5-6: Empty separator rows
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        # Row 7: CRUDEOIL Strategy Header
        ["CRUDEOIL", 2, crude_exp, "", "", "", "", "", "", "", "1", "", "", "", "", "Strategy initialized."],
        # Row 8-9: CRUDEOIL Legs
        ["6400", "PE", crude_exp, "BUY", "1LOT", "", "", "", "", "", "", "", "", "", "", "Waiting for live quotes..."],
        ["6200", "PE", crude_exp, "SELL", "1LOT", "", "", "", "", "", "", "", "", "", "", "Waiting for live quotes..."],
        # Row 10-11: Empty separator rows
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        # Row 12: SILVER Strategy Header
        ["SILVER", 2, silver_exp, "", "", "", "", "", "", "", "1", "-500.0", "", "SET TARGET BUY", "GO", "Strategy initialized."],
        # Row 13-14: SILVER Legs
        ["75000", "CE", silver_exp, "BUY", "1LOT", "", "", "", "", "", "", "", "", "", "", "Waiting for live quotes..."],
        ["76000", "CE", silver_exp, "SELL", "1LOT", "", "", "", "", "", "", "", "", "", "", "Waiting for live quotes..."],
    ]
    setup_worksheet_layout(ws_mcx, sample_data_mcx, sorted_mcx_expiries, reference_col="G")
    
    save_success = False
    retries = 0
    while not save_success and retries < 5:
        try:
            wb.save(filename)
            save_success = True
            print(f"[SUCCESS] Clean control sheets in '{filename}' initialized successfully!")
        except PermissionError:
            retries += 1
            print(f"\r[WARNING] Permission denied! Retrying to save '{filename}' ({retries}/5)...", end="")
            sys.stdout.flush()
            time.sleep(1.0)
            
    if not save_success:
        print(f"\n[CRITICAL] Could not save Excel file '{filename}'. Please close Excel manually and restart the script.")
        sys.exit(1)


# ==========================================
# 4. UTILITIES & EXPIRY NORMALIZER
# ==========================================
def safe_write_cell(ws, row, col, val, grid=None):
    """
    Writes value to Excel cell ONLY if it is different from current value,
    dramatically reducing win32com overhead and preventing Excel hangs.
    Uses the in-memory grid if provided to avoid COM reads entirely.
    """
    try:
        if grid is not None:
            try:
                curr = grid[row - 1][col - 1]
            except Exception:
                curr = None
        else:
            curr = ws.Cells(row, col).Value
            
        if curr is None:
            curr = ""
        if val is None:
            val = ""
            
        curr_str = str(curr).strip()
        val_str = str(val).strip()
        
        # If float, check with small threshold to prevent endless float writes
        try:
            curr_float = float(curr_str)
            val_float = float(val_str)
            if abs(curr_float - val_float) < 0.001:
                return
        except ValueError:
            pass
            
        if curr_str == val_str:
            return
            
        ws.Cells(row, col).Value = val
    except Exception:
        pass

def safe_write_range(ws, row, start_col, values, grid=None):
    """
    Writes a tuple/list of values to adjacent columns starting at start_col in a single COM call.
    Compares with the in-memory grid if provided to avoid redundant writes.
    """
    try:
        num_vals = len(values)
        changed = False
        
        for i, val in enumerate(values):
            col = start_col + i
            if grid is not None:
                try:
                    curr = grid[row - 1][col - 1]
                except Exception:
                    curr = None
            else:
                try:
                    curr = ws.Cells(row, col).Value
                except Exception:
                    curr = None
                    
            if curr is None:
                curr = ""
            if val is None:
                val = ""
                
            curr_str = str(curr).strip()
            val_str = str(val).strip()
            
            is_float_match = False
            try:
                curr_float = float(curr_str)
                val_float = float(val_str)
                if abs(curr_float - val_float) < 0.001:
                    is_float_match = True
            except ValueError:
                pass
                
            if not is_float_match and curr_str != val_str:
                changed = True
                break
                
        if not changed:
            return
            
        if num_vals == 1:
            ws.Cells(row, start_col).Value = values[0]
        else:
            ws.Range(ws.Cells(row, start_col), ws.Cells(row, start_col + num_vals - 1)).Value = values
    except Exception:
        pass

def parse_strike_cell(val):
    if val is None:
        return None, None
    val_str = str(val).strip().upper()
    if not val_str:
        return None, None
        
    opt_type = "CE"  # default option type
    if val_str.endswith("PE") or " PE" in val_str or "PE" in val_str:
        opt_type = "PE"
        val_str = val_str.replace("PE", "").strip()
    elif val_str.endswith("CE") or " CE" in val_str or "CE" in val_str:
        opt_type = "CE"
        val_str = val_str.replace("CE", "").strip()
        
    try:
        strike = int(round(float(val_str)))
        return strike, opt_type
    except ValueError:
        return None, None

def format_excel_row(ws, row_idx, is_header=False):
    """
    Applies standard steel/soft styling in bulk to eliminate win32com overhead and prevent lag.
    """
    try:
        # Set row height
        ws.Rows(row_idx).RowHeight = 28 if is_header else 22
        
        # Format the entire 16-column range in one go
        rng = ws.Range(ws.Cells(row_idx, 1), ws.Cells(row_idx, 16))
        rng.Font.Name = "Segoe UI"
        rng.Font.Size = 11 if is_header else 10
        rng.Font.Bold = True if is_header else False
        rng.HorizontalAlignment = -4108  # xlCenter
        rng.VerticalAlignment = -4108    # xlCenter
        
        try:
            rng.Borders.LineStyle = 1  # xlContinuous
            rng.Borders.Color = 0xD9D9D9
            rng.Borders.Weight = 2     # xlThin
        except Exception:
            pass
            
        color_strat_header = 0xEDEDEA  # EAEDED in BGR (light gray-blue)
        color_buy_diff = 0xDAEFE2      # E2EFDA in BGR (soft green)
        color_sell_diff = 0xD6E4FC     # FCE4D6 in BGR (soft orange)
        color_even = 0xFAFAF9          # F9FAFA in BGR
        color_odd = 0xFFFFFF           # FFFFFF in BGR

        if is_header:
            rng.Interior.Color = color_strat_header
            rng.Font.Color = 0x000000
        else:
            # Columns 1 to 5 (Strike, CE/PE, Expiry, BUY/SELL, LOT)
            rng_1_5 = ws.Range(ws.Cells(row_idx, 1), ws.Cells(row_idx, 5))
            rng_1_5.Interior.Color = color_even if row_idx % 2 == 0 else color_odd
            rng_1_5.Font.Color = 0x000000
            
            # Column 6 (BUY DIFF)
            c6 = ws.Cells(row_idx, 6)
            c6.Interior.Color = color_buy_diff
            c6.Font.Bold = True
            c6.Font.Color = 0x235637  # dark green
            
            # Column 7 (SELL DIFF)
            c7 = ws.Cells(row_idx, 7)
            c7.Interior.Color = color_sell_diff
            c7.Font.Bold = True
            c7.Font.Color = 0x1159C6  # dark orange
            
            # Columns 8 to 16 (LTP, BID, ASK, QTY, Targets, Actions, Status)
            rng_8_16 = ws.Range(ws.Cells(row_idx, 8), ws.Cells(row_idx, 16))
            rng_8_16.Interior.Color = color_even if row_idx % 2 == 0 else color_odd
            rng_8_16.Font.Color = 0x000000
    except Exception:
        pass

def get_strategy_legs_count(ws, header_row, grid=None):
    """
    Counts the current number of leg rows directly below a strategy header.
    A leg row ends when we encounter another strategy header (non-numeric strike in Col A)
    or a completely blank row. Uses the in-memory grid if provided to avoid COM reads.
    """
    check_row = header_row + 1
    count = 0
    while True:
        if grid is not None:
            try:
                val_a = grid[check_row - 1][0]
            except Exception:
                val_a = None
        else:
            val_a = ws.Cells(check_row, 1).Value
            
        if val_a is not None and str(val_a).strip() != "":
            strike, _ = parse_strike_cell(val_a)
            if strike is None:
                break
            else:
                count += 1
        else:
            if grid is not None:
                try:
                    val_b = grid[check_row - 1][1]
                    val_c = grid[check_row - 1][2]
                    val_d = grid[check_row - 1][3]
                    val_e = grid[check_row - 1][4]
                except Exception:
                    val_b = val_c = val_d = val_e = None
            else:
                val_b = ws.Cells(check_row, 2).Value
                val_c = ws.Cells(check_row, 3).Value
                val_d = ws.Cells(check_row, 4).Value
                val_e = ws.Cells(check_row, 5).Value
            
            if (val_b is None or str(val_b).strip() == "") and \
               (val_c is None or str(val_c).strip() == "") and \
               (val_d is None or str(val_d).strip() == "") and \
               (val_e is None or str(val_e).strip() == ""):
                break
            else:
                count += 1
        check_row += 1
    return count

def sync_strategy_legs(ws, header_row, num_legs, grid=None):
    """
    Dynamically adjusts rows in Excel to match the requested number of legs for a strategy.
    """
    import win32com.client
    excel = None
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
        excel.ScreenUpdating = False
        excel.Calculation = -4135  # xlCalculationManual
    except Exception:
        pass

    try:
        current_legs = get_strategy_legs_count(ws, header_row, grid)
        if current_legs == num_legs:
            return
            
        print(f"[DYNAMIC] Syncing strategy legs at row {header_row}. Current legs: {current_legs}, Target: {num_legs}")
        
        # Format the strategy header row itself to ensure standard styling is applied
        try:
            format_excel_row(ws, header_row, is_header=True)
        except Exception:
            pass
        
        if current_legs < num_legs:
            rows_to_add = num_legs - current_legs
            insert_at = header_row + current_legs + 1
            for _ in range(rows_to_add):
                ws.Rows(insert_at).Insert()
                
            for i in range(rows_to_add):
                row_idx = insert_at + i
                default_action = "BUY" if (current_legs + i) % 2 == 0 else "SELL"
                
                ws.Cells(row_idx, 1).Value = ""       # Strike
                ws.Cells(row_idx, 2).Value = "CE"     # Option Type
                ws.Cells(row_idx, 3).Value = ""       # Expiry
                ws.Cells(row_idx, 4).Value = default_action
                ws.Cells(row_idx, 5).Value = "1LOT"   # Default lot weight
                ws.Cells(row_idx, 16).Value = "Enter strike in Col A."  # Col 16 is Status
                
                format_excel_row(ws, row_idx, is_header=False)
                
        elif current_legs > num_legs:
            rows_to_del = current_legs - num_legs
            delete_at = header_row + num_legs + 1
            for _ in range(rows_to_del):
                ws.Rows(delete_at).Delete()
                
        for i in range(1, num_legs + 1):
            row_idx = header_row + i
            format_excel_row(ws, row_idx, is_header=False)
    finally:
        if excel is not None:
            try:
                excel.ScreenUpdating = True
                excel.Calculation = -4105  # xlCalculationAutomatic
            except Exception:
                pass


def parse_lot_cell(val):
    if val is None:
        return 1.0
    val_str = str(val).strip().upper()
    if not val_str:
        return 1.0
        
    val_str = val_str.replace("LOTS", "").replace("LOT", "").strip()
    try:
        return float(val_str)
    except ValueError:
        return 1.0

def normalize_expiry(expiry_val):
    if not expiry_val:
        return ""
    if isinstance(expiry_val, (datetime, date)) or hasattr(expiry_val, 'strftime'):
        return expiry_val.strftime("%d%b%Y").upper()
        
    val = str(expiry_val).strip().upper()
    val = val.replace("-", "").replace("/", "").replace(" ", "")
    
    # Robust regular expression matching for dynamic formats
    match = re.match(r"^(\d{1,2})([A-Z]{3})(\d{1,4})$", val)
    if match:
        day_str = match.group(1)
        month_str = match.group(2)
        year_str = match.group(3)
        
        if len(day_str) == 1:
            day_str = "0" + day_str
            
        if len(year_str) == 1:
            year_str = "202" + year_str
        elif len(year_str) == 2:
            year_str = "20" + year_str
        elif len(year_str) == 3:
            if year_str.startswith("20"):
                year_str = "202" + year_str[2:]  # '206' -> '2026'
            else:
                year_str = "20" + year_str[1:]
                
        return f"{day_str}{month_str}{year_str}"
        
    return val

def extract_market_data(api_response):
    market_data = {}
    if not api_response:
        return market_data
        
    # Self-healing token detection: check if response failed due to an expired/invalid token
    status = api_response.get("status")
    success = api_response.get("success")
    msg = api_response.get("message", "")
    err_code = api_response.get("errorCode") or api_response.get("errorcode", "")
    
    if (status is False or success is False or "Invalid Token" in msg or "AG8001" in err_code):
        if "Invalid Token" in msg or "AG8001" in err_code or "expired" in msg.lower():
            raise Exception(f"Angel One session expired or token is invalid: {msg} (Code: {err_code})")
            
    if not status and not success:
        return market_data
        
    data = api_response.get("data")
    if not data or "fetched" not in data:
        return market_data
        
    for item in data["fetched"]:
        token = item.get("symbolToken")
        ltp = float(item.get("ltp", 0.0))
        
        bid = 0.0
        ask = 0.0
        depth = item.get("depth", {})
        
        buy_list = depth.get("buy", [])
        if buy_list and len(buy_list) > 0:
            bid = float(buy_list[0].get("price", 0.0))
            
        sell_list = depth.get("sell", [])
        if sell_list and len(sell_list) > 0:
            ask = float(sell_list[0].get("price", 0.0))
            
        if bid == 0.0:
            bid = ltp
        if ask == 0.0:
            ask = ltp
            
        market_data[token] = {
            "ltp": ltp,
            "bid": bid,
            "ask": ask
        }
    return market_data


# ==========================================
# 5. ORDER PLACEMENT ENGINE (TRADE AUTOMATION)
# ==========================================
def execute_strategy_trade(obj, lookup_engine, strategy, action_type, ws):
    """
    Executes standard market orders for all legs in the strategy.
    action_type: "BUY" or "SELL"
    """
    legs = strategy["legs"]
    header_row = strategy["header_row"]
    
    if not legs:
        print(f"[ERROR] Strategy at row {header_row} has no legs configured.")
        safe_write_cell(ws, header_row, 16, "Error: No legs configured.")
        return False
        
    order_ids = []
    error_msg = None
    
    print(f"\n[TRADE] Executing Strategy {action_type} at row {header_row}...")
    
    for leg in legs:
        # Determine leg action based on Strategy Action
        if action_type == "BUY":
            leg_action = leg["action"]
        else: # "SELL"
            leg_action = "SELL" if leg["action"] == "BUY" else "BUY"
            
        token = leg["token"]
        symbol = leg["symbol"]
        
        # Calculate quantity based on standard lotsize * leg weight * strategy multiplier
        lotsize = leg.get("lotsize", 1)
        strategy_mult = strategy.get("strategy_lot", 1.0)
        quantity = int(lotsize * leg["lot"] * strategy_mult)
        
        exch = leg.get("exch_seg", "NFO")
        orderparams = {
            "variety": "NORMAL",
            "tradingsymbol": symbol,
            "symboltoken": token,
            "transactiontype": leg_action,
            "exchange": exch,
            "ordertype": "MARKET",
            "producttype": "CARRYFORWARD",
            "duration": "DAY",
            "price": "0",
            "quantity": str(quantity)
        }
        
        try:
            print(f"[TRADE] Placing order: {leg_action} {quantity} {symbol} ({token})")
            orderId = obj.placeOrder(orderparams)
            if orderId:
                order_ids.append(orderId)
                # Fetch order book to log the status of this order
                order_status = "SUBMITTED"
                try:
                    book_res = obj.orderBook()
                    if book_res and book_res.get("status") is True:
                        orders = book_res.get("data", [])
                        for o in orders:
                            if o.get("orderid") == orderId:
                                order_status = o.get("status", "SUBMITTED").upper()
                                if order_status == "REJECTED" and o.get("text"):
                                    order_status += f" ({o.get('text')})"
                                break
                except Exception as e:
                    print(f"[WARNING] Could not fetch order status: {e}")
                
                safe_write_cell(ws, leg["row"], 16, f"Order Placed: {orderId} | Status: {order_status}")
            else:
                error_msg = f"Order failed for leg strike {leg['strike']}"
                safe_write_cell(ws, leg["row"], 16, f"Order Failed: No ID returned")
        except Exception as e:
            error_msg = f"Exception: {str(e)}"
            safe_write_cell(ws, leg["row"], 16, f"Order Exception: {str(e)}")
            print(f"[ERROR] Leg Order Exception: {e}")
            
    # Clean Excel inputs across ALL rows of the strategy block to prevent loops
    for r in [header_row] + [leg["row"] for leg in legs]:
        safe_write_range(ws, r, 12, ("", "", "", ""), grid=None)
        
    if order_ids:
        success_log = f"[SUCCESS] {action_type} executed! IDs: {', '.join(order_ids)}"
        safe_write_cell(ws, header_row, 16, success_log)
        print(f"[TRADE] Strategy Trade Success: {success_log}")
        return True
    else:
        fail_log = f"[ERROR] Execution failed: {error_msg}"
        safe_write_cell(ws, header_row, 16, fail_log)
        print(f"[TRADE] Strategy Trade Failed: {fail_log}")
        return False


# ==========================================
# 6. ENGINE MAIN LOOP
# ==========================================
def run_trading_engine():
    filename = "hannan.xlsx"
    
    # Delete old legacy files to keep workspace clean
    for old_file in ["algo_trading.xlsx", "~$algo_trading.xlsx"]:
        if os.path.exists(old_file):
            try:
                os.remove(old_file)
                print(f"[INFO] Deleted legacy file '{old_file}' successfully.")
            except Exception:
                pass

    # 1. Fast Scrip Master lookup
    lookup_engine = ScripMasterLookup("OpenAPIScripMaster.json")
    
    # 2. Init sheet with dynamic expiries only if not present!
    if not os.path.exists(filename):
        init_excel_file(filename, lookup_engine)
    
    # 3. Connection Setup
    obj = get_authenticated_client()
    if not obj:
        print("[CRITICAL] Authentication failed. Exiting.")
        return
        
    print("\n" + "="*50)
    print("  ANGEL ONE LIVE OPTIONS BADLA ENGINE RUNNING (REAL-TIME EXCEL)")
    print(f"  Open '{filename}' to configure/view spreads.")
    print("  Feel free to change strikes or parameters inside Excel!")
    print("  Press Ctrl+C to terminate.")
    print("="*50 + "\n")
    
    # 4. Connection Setup to Excel via COM (win32com)
    import win32com.client
    print("[INFO] Connecting to Excel Application...")
    
    excel = None
    wb = None
    ws_nfo = None
    ws_mcx = None
    target_name = "hannan.xlsx"
    abs_path = os.path.abspath(target_name)
    
    def get_excel_sheets():
        nonlocal excel, wb, ws_nfo, ws_mcx
        if ws_nfo is not None and ws_mcx is not None:
            return ws_nfo, ws_mcx
            
        while True:
            try:
                try:
                    excel = win32com.client.GetActiveObject("Excel.Application")
                except Exception:
                    excel = win32com.client.Dispatch("Excel.Application")
                    excel.Visible = True
                
                excel.Visible = True
                excel.DisplayAlerts = False
                
                wb = None
                for open_wb in excel.Workbooks:
                    if open_wb.Name == target_name:
                        wb = open_wb
                        break
                        
                if wb is None:
                    if os.path.exists(abs_path):
                        wb = excel.Workbooks.Open(abs_path)
                    else:
                        init_excel_file(target_name, lookup_engine)
                        wb = excel.Workbooks.Open(abs_path)
                        
                # Ensure BOTH sheets exist
                try:
                    ws_nfo = wb.Sheets("Spread Control")
                except Exception:
                    init_excel_file(target_name, lookup_engine)
                    wb = excel.Workbooks.Open(abs_path)
                    ws_nfo = wb.Sheets("Spread Control")
                    
                try:
                    ws_mcx = wb.Sheets("MCX")
                except Exception:
                    init_excel_file(target_name, lookup_engine)
                    wb = excel.Workbooks.Open(abs_path)
                    ws_mcx = wb.Sheets("MCX")
                    
                # Validate layouts for both
                for ws_to_val in (ws_nfo, ws_mcx):
                    try:
                        val_6 = ws_to_val.Cells(1, 6).Value
                        val_11 = ws_to_val.Cells(1, 11).Value
                        val_12 = ws_to_val.Cells(1, 12).Value
                        is_old = False
                        if val_12 is not None and "TARGET BADLA" in str(val_12).upper():
                            is_old = True
                        elif val_6 is not None and "QTY" in str(val_6).upper():
                            is_old = True
                        elif val_11 is not None and "ASK" in str(val_11).upper():
                            is_old = True
                            
                        if is_old:
                            print(f"[INFO] Old column layout detected in sheet '{ws_to_val.Name}'. Re-initializing...")
                            wb.Close(SaveChanges=False)
                            if os.path.exists(abs_path):
                                try:
                                    os.remove(abs_path)
                                except Exception:
                                    pass
                            init_excel_file(target_name, lookup_engine)
                            wb = excel.Workbooks.Open(abs_path)
                            ws_nfo = wb.Sheets("Spread Control")
                            ws_mcx = wb.Sheets("MCX")
                            break
                    except Exception as e:
                        print(f"[WARNING] Layout validation failed for {ws_to_val.Name}: {e}")
                        
                return ws_nfo, ws_mcx
            except Exception as e:
                time.sleep(1.0)
                
    # Initial connection
    ws_nfo, ws_mcx = get_excel_sheets()
    print("[SUCCESS] Connected to Excel Spread Control and MCX sheets successfully!")
    
    last_seen_col_a = {}
    
    while True:
        try:
            ws_nfo, ws_mcx = get_excel_sheets()
            
            sheets_data = [] # List of tuples: (ws, grid, strategies_dict)
            tokens_to_fetch = {} # Mapping token -> exch_seg
            
            for ws_to_scan in (ws_nfo, ws_mcx):
                # Fetch entire active sheet in bulk to avoid COM overhead and prevent hangs!
                grid = None
                try:
                    grid = ws_to_scan.Range("A1:P40").Value
                except Exception as e:
                    # If Excel is busy (user editing cell or RPC busy), back off heavily to let the user type!
                    if "0x800ac472" in str(e) or "-2146777998" in str(e) or "0x8001010a" in str(e):
                        time.sleep(1.5)
                        raise e
                    else:
                        # Connection is dead (workbook closed), trigger clean reset
                        ws_nfo = ws_mcx = None
                        wb = None
                        excel = None
                        raise e
                        
                def get_grid_value(r, c):
                    try:
                        val = grid[r - 1][c - 1]
                        return val
                    except Exception:
                        return None
                        
                # Change detection & instant formatting/clearing (Rows 2 to 40)
                sheet_name = ws_to_scan.Name
                for r in range(2, 41):
                    val_a = get_grid_value(r, 1)
                    key = (sheet_name, r)
                    prev_val_a = last_seen_col_a.get(key)
                    
                    val_a_str = "" if val_a is None else str(val_a).strip()
                    prev_val_a_str = "" if prev_val_a is None else str(prev_val_a).strip()
                    
                    if val_a_str != prev_val_a_str:
                        if val_a_str == "":
                            # Deleted! Clear columns 6 to 16 and reset styling to a clean blank formatting
                            safe_write_range(ws_to_scan, r, 6, ("", "", "", "", "", "", "", "", "", "", ""), grid)
                            try:
                                # Clean blank row formatting
                                rng = ws_to_scan.Range(ws_to_scan.Cells(r, 1), ws_to_scan.Cells(r, 16))
                                rng.Interior.Color = 0xFFFFFF  # White background
                                rng.Font.Color = 0x000000
                                rng.Font.Bold = False
                                rng.Font.Size = 10
                                rng.Font.Name = "Segoe UI"
                                rng.Borders.LineStyle = 1
                                rng.Borders.Color = 0xD9D9D9
                                rng.Borders.Weight = 2
                                ws_to_scan.Rows(r).RowHeight = 22
                            except Exception:
                                pass
                        else:
                            # Added or modified strike or symbol!
                            strike, _ = parse_strike_cell(val_a_str)
                            if strike is not None:
                                # Leg Row - Apply soft layout formatting bulk
                                try:
                                    format_excel_row(ws_to_scan, r, is_header=False)
                                except Exception:
                                    pass
                                safe_write_cell(ws_to_scan, r, 16, "Pending live quotes...", grid)
                            else:
                                # Strategy Header Row - Apply steel layout formatting bulk
                                try:
                                    format_excel_row(ws_to_scan, r, is_header=True)
                                except Exception:
                                    pass
                                safe_write_cell(ws_to_scan, r, 16, "Strategy active.", grid)
                                
                        last_seen_col_a[key] = val_a_str
                        
                # Scan sheet vertically from row 2 (up to row 40)
                row_idx = 2
                
                active_strat_row = None
                active_strat_symbol = None
                active_strat_expiry = None
                
                strategies = {}
                
                # First pass: parse strategy headers and legs
                while row_idx <= 40:
                    val_a = get_grid_value(row_idx, 1)
                    if val_a is None or str(val_a).strip() == "":
                        # Check if entire row (A to E) is empty
                        val_b = get_grid_value(row_idx, 2)
                        val_c = get_grid_value(row_idx, 3)
                        val_d = get_grid_value(row_idx, 4)
                        val_e = get_grid_value(row_idx, 5)
                        
                        if (val_b is None or str(val_b).strip() == "") and \
                           (val_c is None or str(val_c).strip() == "") and \
                           (val_d is None or str(val_d).strip() == "") and \
                           (val_e is None or str(val_e).strip() == ""):
                            
                            row_idx += 1
                            continue
                        else:
                            if active_strat_row is not None:
                                safe_write_cell(ws_to_scan, row_idx, 16, "Enter strike in Col A.", grid)
                            row_idx += 1
                            continue
                            
                    # Check if A is strike or strategy name
                    strike, parsed_opt = parse_strike_cell(val_a)
                    
                    if strike is not None:
                        # Leg Row
                        if active_strat_row is None:
                            safe_write_cell(ws_to_scan, row_idx, 16, "Error: Leg defined before any Strategy Header.", grid)
                            row_idx += 1
                            continue
                            
                        ce_pe_val = get_grid_value(row_idx, 2)
                        expiry_val = get_grid_value(row_idx, 3)
                        action_val = get_grid_value(row_idx, 4)
                        lot_val = get_grid_value(row_idx, 5)
                        
                        # Accumulate TARGET BUY, TARGET SELL, TRADE ACTION, and EXECUTE (GO) from leg rows if entered!
                        leg_target_buy = get_grid_value(row_idx, 12)
                        if leg_target_buy is not None and str(leg_target_buy).strip() != "":
                            try:
                                strategies[active_strat_row]["target_buy"] = float(leg_target_buy)
                            except ValueError:
                                pass
                                
                        leg_target_sell = get_grid_value(row_idx, 13)
                        if leg_target_sell is not None and str(leg_target_sell).strip() != "":
                            try:
                                strategies[active_strat_row]["target_sell"] = float(leg_target_sell)
                            except ValueError:
                                pass
                                
                        leg_action_val = get_grid_value(row_idx, 14)
                        if leg_action_val is not None and str(leg_action_val).strip() != "":
                            strategies[active_strat_row]["trade_action"] = str(leg_action_val).strip().upper()
                            
                        leg_execute_val = get_grid_value(row_idx, 15)
                        if leg_execute_val is not None and str(leg_execute_val).strip() != "":
                            strategies[active_strat_row]["execute_trigger"] = str(leg_execute_val).strip().upper()
                            
                        opt_type = str(ce_pe_val).strip().upper() if ce_pe_val else parsed_opt
                        if opt_type not in ("CE", "PE"):
                            opt_type = "CE"
                            
                        action_str = str(action_val).strip().upper() if action_val else ""
                        if action_str in ("BUY", "B", "LENE", "L", "1"):
                            action = "BUY"
                        elif action_str in ("SELL", "S", "BECHNE", "BECH", "BNC", "-1"):
                            action = "SELL"
                        else:
                            action = None
                            safe_write_cell(ws_to_scan, row_idx, 16, f"Invalid action '{action_val}'.", grid)
                            
                        lot = parse_lot_cell(lot_val)
                        
                        if expiry_val is None or str(expiry_val).strip() == "":
                            leg_expiry = active_strat_expiry
                        else:
                            leg_expiry = normalize_expiry(expiry_val)
                            
                        if not leg_expiry:
                            safe_write_cell(ws_to_scan, row_idx, 16, "Error: Missing Expiry date.", grid)
                            row_idx += 1
                            continue
                            
                        if not action:
                            row_idx += 1
                            continue
                            
                        contract = lookup_engine.lookup(active_strat_symbol, leg_expiry, strike, opt_type)
                        if not contract:
                            safe_write_cell(ws_to_scan, row_idx, 16, f"Contract {active_strat_symbol} {leg_expiry} {strike} {opt_type} not found!", grid)
                            row_idx += 1
                            continue
                            
                        leg_info = {
                            "row": row_idx,
                            "strike": strike,
                            "opt_type": opt_type,
                            "action": action,
                            "lot": lot,
                            "token": contract["token"],
                            "symbol": contract["symbol"],
                            "lotsize": contract["lotsize"],
                            "exch_seg": contract.get("exch_seg", "NFO")
                        }
                        strategies[active_strat_row]["legs"].append(leg_info)
                        tokens_to_fetch[contract["token"]] = contract.get("exch_seg", "NFO")
                        
                        # Only write status if current status is empty to prevent oscillations
                        curr_status = get_grid_value(row_idx, 16)
                        if curr_status is None or str(curr_status).strip() == "":
                            safe_write_cell(ws_to_scan, row_idx, 16, "Pending live quotes...", grid)
                            
                    else:
                        # Strategy Header Row
                        symbol_str = str(val_a).strip().upper()
                        expiry_val = get_grid_value(row_idx, 3)
                        normalized_exp = normalize_expiry(expiry_val)
                        
                        target_buy_val = get_grid_value(row_idx, 12)
                        target_sell_val = get_grid_value(row_idx, 13)
                        trade_action_val = get_grid_value(row_idx, 14)
                        execute_trigger_val = get_grid_value(row_idx, 15)
                        
                        target_buy = None
                        if target_buy_val is not None and str(target_buy_val).strip() != "":
                            try:
                                target_buy = float(target_buy_val)
                            except ValueError:
                                pass
                                
                        target_sell = None
                        if target_sell_val is not None and str(target_sell_val).strip() != "":
                            try:
                                target_sell = float(target_sell_val)
                            except ValueError:
                                pass
                                
                        trade_action = str(trade_action_val).strip().upper() if trade_action_val else ""
                        execute_trigger = str(execute_trigger_val).strip().upper() if execute_trigger_val else ""
                        
                        # Read strategy-level lot multiplier from QTY column of Strategy Header Row (Col 11 / K)
                        strat_lot_val = get_grid_value(row_idx, 11)
                        strategy_lot = parse_lot_cell(strat_lot_val)
                        if strategy_lot <= 0:
                            strategy_lot = 1.0
                            
                        active_strat_row = row_idx
                        active_strat_symbol = symbol_str
                        active_strat_expiry = normalized_exp
                        
                        strategies[row_idx] = {
                            "header_row": row_idx,
                            "symbol": symbol_str,
                            "expiry": normalized_exp,
                            "target_buy": target_buy,
                            "target_sell": target_sell,
                            "trade_action": trade_action,
                            "execute_trigger": execute_trigger,
                            "strategy_lot": strategy_lot,
                            "legs": []
                        }
                        
                        # Sync strategy legs if specified in Column B
                        legs_val = get_grid_value(row_idx, 2)
                        if legs_val is not None:
                            try:
                                num_legs = int(float(legs_val))
                                if num_legs > 0:
                                    sync_strategy_legs(ws_to_scan, row_idx, num_legs, grid)
                            except ValueError:
                                pass
                                
                        # Clear LTP, BID, ASK on header row (Cols 8, 9, 10)
                        safe_write_range(ws_to_scan, row_idx, 8, ("", "", ""), grid)
                        
                        current_status = get_grid_value(row_idx, 16)
                        if not current_status or "Waiting" in str(current_status) or "initialized" in str(current_status).lower():
                            safe_write_cell(ws_to_scan, row_idx, 16, "Strategy active.", grid)
                            
                    row_idx += 1
                    
                sheets_data.append((ws_to_scan, grid, strategies))
                
            # 5. Fetch quotes in dynamic combined chunks grouped by exchange segment
            market_data = {}
            if tokens_to_fetch:
                # Group by exchange
                by_exchange = {}
                for token, exch in tokens_to_fetch.items():
                    if exch not in by_exchange:
                        by_exchange[exch] = []
                    by_exchange[exch].append(token)
                    
                chunk_size = 45
                try:
                    for exch, tokens in by_exchange.items():
                        for i in range(0, len(tokens), chunk_size):
                            chunk = tokens[i:i+chunk_size]
                            res = obj.getMarketData(mode="FULL", exchangeTokens={exch: chunk})
                            chunk_data = extract_market_data(res)
                            market_data.update(chunk_data)
                except Exception as e:
                    print(f"\n[WARNING] Feed API Exception: {e}. Reconnecting session...")
                    obj = get_authenticated_client()
                    
            # 6. Process calculations, write to worksheets, and execute order triggers
            for ws_to_scan, grid, strategies in sheets_data:
                for h_row, strat in strategies.items():
                    legs = strat["legs"]
                    if not legs:
                        # Clear BUY DIFF, SELL DIFF (Cols 6, 7)
                        safe_write_range(ws_to_scan, h_row, 6, ("", ""), grid)
                        safe_write_cell(ws_to_scan, h_row, 16, "Configure leg strikes below.", grid)
                        continue
                        
                    missing_tokens = [leg["row"] for leg in legs if leg["token"] not in market_data]
                    if missing_tokens:
                        safe_write_cell(ws_to_scan, h_row, 16, "Waiting for live quotes...", grid)
                        for leg in legs:
                            safe_write_cell(ws_to_scan, leg["row"], 16, "Waiting for live quotes...", grid)
                        continue
                        
                    buy_diff = 0.0
                    sell_diff = 0.0
                    
                    for leg in legs:
                        token = leg["token"]
                        q = market_data[token]
                        ltp, bid, ask = q["ltp"], q["bid"], q["ask"]
                        
                        # Calculate quantity based on standard lotsize * leg weight * strategy multiplier
                        lotsize = leg.get("lotsize", 1)
                        strategy_mult = strat.get("strategy_lot", 1.0)
                        quantity = int(lotsize * leg["lot"] * strategy_mult)
                        
                        # Write LTP (Col 8), BID (Col 9), ASK (Col 10), and QTY (Col 11) in a single range write
                        safe_write_range(ws_to_scan, leg["row"], 8, (ltp, bid, ask, quantity), grid)
                        safe_write_cell(ws_to_scan, leg["row"], 16, "Live update active.", grid)
                        
                        lot = leg["lot"]
                        if leg["action"] == "BUY":
                            buy_diff += lot * ask
                            sell_diff += lot * bid
                        elif leg["action"] == "SELL":
                            buy_diff -= lot * bid
                            sell_diff -= lot * ask
                            
                    rounded_buy = round(buy_diff, 2)
                    rounded_sell = round(sell_diff, 2)
                    
                    # Write badla to header row (Cols 6, 7)
                    safe_write_range(ws_to_scan, h_row, 6, (rounded_buy, rounded_sell), grid)
                    
                    # Write badla to leg rows (Cols 6, 7)
                    for leg in legs:
                        safe_write_range(ws_to_scan, leg["row"], 6, (rounded_buy, rounded_sell), grid)
                        
                    # 7. Evaluate Trade Actions & Triggers
                    trade_action = strat["trade_action"]
                    execute_trigger = strat["execute_trigger"]
                    target_buy = strat["target_buy"]
                    target_sell = strat["target_sell"]
                    
                    if trade_action == "BUY NOW":
                        if execute_trigger != "GO":
                            safe_write_cell(ws_to_scan, h_row, 16, "[CONFIRM REQUIRED] Select GO in EXECUTE (GO) (Col O) to buy.", grid)
                        else:
                            safe_write_cell(ws_to_scan, h_row, 16, "[PROCESSING] Placing Buy Market Orders...", grid)
                            execute_strategy_trade(obj, lookup_engine, strat, "BUY", ws_to_scan)
                            
                    elif trade_action == "SELL NOW":
                        if execute_trigger != "GO":
                            safe_write_cell(ws_to_scan, h_row, 16, "[CONFIRM REQUIRED] Select GO in EXECUTE (GO) (Col O) to sell.", grid)
                        else:
                            safe_write_cell(ws_to_scan, h_row, 16, "[PROCESSING] Placing Sell Market Orders...", grid)
                            execute_strategy_trade(obj, lookup_engine, strat, "SELL", ws_to_scan)
                            
                    elif trade_action == "SET TARGET BUY":
                        if target_buy is None:
                            safe_write_cell(ws_to_scan, h_row, 16, "[ERROR] Enter TARGET BUY (Col L) first!", grid)
                        else:
                            if execute_trigger != "GO":
                                safe_write_cell(ws_to_scan, h_row, 16, f"[WAITING] Activate target with GO in Col O | Target Buy: {target_buy}", grid)
                            else:
                                if rounded_buy <= target_buy:
                                    safe_write_cell(ws_to_scan, h_row, 16, f"[TRIGGERED] Buy Diff {rounded_buy} <= Target {target_buy}. Executing...", grid)
                                    execute_strategy_trade(obj, lookup_engine, strat, "BUY", ws_to_scan)
                                else:
                                    safe_write_cell(ws_to_scan, h_row, 16, f"[ACTIVE] Target Buy: {target_buy} | Current Buy Diff: {rounded_buy} | Waiting...", grid)
                                    
                    elif trade_action == "SET TARGET SELL":
                        if target_sell is None:
                            safe_write_cell(ws_to_scan, h_row, 16, "[ERROR] Enter TARGET SELL (Col M) first!", grid)
                        else:
                            if execute_trigger != "GO":
                                safe_write_cell(ws_to_scan, h_row, 16, f"[WAITING] Activate target with GO in Col O | Target Sell: {target_sell}", grid)
                            else:
                                if rounded_sell >= target_sell:
                                    safe_write_cell(ws_to_scan, h_row, 16, f"[TRIGGERED] Sell Diff {rounded_sell} >= Target {target_sell}. Executing...", grid)
                                    execute_strategy_trade(obj, lookup_engine, strat, "SELL", ws_to_scan)
                                else:
                                    safe_write_cell(ws_to_scan, h_row, 16, f"[ACTIVE] Target Sell: {target_sell} | Current Sell Diff: {rounded_sell} | Waiting...", grid)
                                    
                    elif trade_action == "CANCEL":
                        for r in [h_row] + [leg["row"] for leg in legs]:
                            # Clear target buy, target sell, trade action, execute in a single range call (Cols 12-15)
                            safe_write_range(ws_to_scan, r, 12, ("", "", "", ""), grid)
                        safe_write_cell(ws_to_scan, h_row, 16, "Trigger cancelled.", grid)
                        
                    else:
                        safe_write_cell(ws_to_scan, h_row, 16, "Live update active.", grid)
                        
            print(f"\r[INFO] win32 Live Update: {datetime.now().strftime('%H:%M:%S')} | Spreads streaming successfully.   ", end="")
            sys.stdout.flush()
            time.sleep(1.0)
            
        except KeyboardInterrupt:
            print("\n[INFO] Stopping Live Badla Engine gracefully.")
            break
        except Exception as e:
            err_str = str(e)
            if "0x800ac472" in err_str or "-2146777998" in err_str or "0x8001010a" in err_str:
                time.sleep(1.5)
                continue
            else:
                print(f"\n[ERROR] win32 Engine Loop Exception: {e}")
                # Reset connection to trigger clean healing in the next iteration
                ws_nfo = ws_mcx = None
                wb = None
                excel = None
                last_seen_col_a.clear()
                time.sleep(2.0)

    # Cleanup phase when loop exits
    print("\n[INFO] Starting Excel cleanup phase...")
    if wb is not None:
        try:
            print(f"[INFO] Saving '{target_name}'...")
            wb.Save()
        except Exception as e:
            print(f"[WARNING] Could not save workbook: {e}")
            
    if excel is not None:
        try:
            # Explicitly restore Excel settings to ensure Excel remains completely interactive and healthy!
            excel.ScreenUpdating = True
            excel.Calculation = -4105  # xlCalculationAutomatic
            excel.EnableEvents = True
            print("[INFO] Excel interface settings restored successfully.")
        except Exception as e:
            print(f"[WARNING] Could not restore Excel settings cleanly: {e}")

    # Cleanup phase when loop exits
    print("\n[INFO] Starting Excel cleanup phase...")
    if wb is not None:
        try:
            print(f"[INFO] Saving '{target_name}'...")
            wb.Save()
        except Exception as e:
            print(f"[WARNING] Could not save workbook: {e}")
            
    if excel is not None:
        try:
            # Explicitly restore Excel settings to ensure Excel remains completely interactive and healthy!
            excel.ScreenUpdating = True
            excel.Calculation = -4105  # xlCalculationAutomatic
            excel.EnableEvents = True
            print("[INFO] Excel interface settings restored successfully.")
        except Exception as e:
            print(f"[WARNING] Could not restore Excel settings cleanly: {e}")

if __name__ == "__main__":
    run_trading_engine()


