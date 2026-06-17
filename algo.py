import os
import sys
import time
import json
import pyotp
import re
import datetime
from datetime import datetime, date
import threading
import webbrowser
from flask import Flask, jsonify, request, send_from_directory

# Import SmartApi from AngelOne
try:
    from SmartApi import SmartConnect
except ImportError:
    print("[ERROR] SmartApi module not found! Please run 'pip install smartapi-python'")
    sys.exit(1)

# ==========================================
# 1. CORE CONFIGURATION & PERSISTENCE
# ==========================================
STRATEGIES_FILE = "strategies.json"
TOKENS_FILE = "tokens.json"

# Thread safety locks
state_lock = threading.Lock()

# App State Globals
active_strategies = {}
app_logs = []
client_profile = {"name": "Not Logged In", "client_code": "----"}
lookup_engine = None
api_connected = False
smart_api_client = None

def log_message(level, message):
    """
    Appends a log message with level and timestamp, both printing to terminal
    and feeding the web UI console.
    """
    ts = datetime.now().strftime("%H:%M:%S")
    full_msg = f"[{ts}] [{level}] {message}"
    print(full_msg)
    
    with state_lock:
        app_logs.append(full_msg)
        if len(app_logs) > 300:
            app_logs.pop(0)

# ==========================================
# 2. SCRIP MASTER LOOKUP ENGINE
# ==========================================
def download_scrip_master(filename="OpenAPIScripMaster.json"):
    url = "https://margincalculator.angelbroking.com/OpenAPI_File/files/OpenAPIScripMaster.json"
    log_message("INFO", "Downloading latest Scrip Master from Angel One...")
    try:
        import urllib.request
        urllib.request.urlretrieve(url, filename)
        log_message("SUCCESS", "Scrip Master downloaded successfully!")
        return True
    except Exception as e:
        log_message("ERROR", f"Failed to download Scrip Master: {e}")
        return False

class ScripMasterLookup:
    def __init__(self, filename="OpenAPIScripMaster.json"):
        self.filename = filename
        self.index = {}
        self.sorted_nfo_expiries = []
        self.sorted_mcx_expiries = []
        self.nfo_symbols = []
        self.mcx_symbols = []
        self.load_and_index()
        
    def load_and_index(self):
        download_needed = False
        if not os.path.exists(self.filename):
            download_needed = True
        else:
            file_time = os.path.getmtime(self.filename)
            # 24 hours = 86400 seconds
            if time.time() - file_time > 86400:
                download_needed = True
                
        if download_needed:
            download_scrip_master(self.filename)
            
        log_message("INFO", f"Loading Scrip Master file '{self.filename}'...")
        t0 = time.time()
        if not os.path.exists(self.filename):
            log_message("CRITICAL", f"Scrip Master file '{self.filename}' not found! Please place it in the same directory.")
            # We don't crash, but wait for it.
            return
            
        try:
            with open(self.filename, 'r') as f:
                data = json.load(f)
            log_message("SUCCESS", f"Loaded {len(data)} scrips in {time.time()-t0:.2f} seconds. Building index...")
            
            t1 = time.time()
            nfo_expiries_set = set()
            mcx_expiries_set = set()
            nfo_symbols_set = set()
            mcx_symbols_set = set()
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
                        if exch_seg == 'NFO':
                            nfo_symbols_set.add(name)
                            if name in ('NIFTY', 'BANKNIFTY', 'FINNIFTY', 'MIDCPNIFTY'):
                                nfo_expiries_set.add(expiry)
                        elif exch_seg == 'MCX':
                            mcx_symbols_set.add(name)
                            if name in ('GOLD', 'SILVER', 'CRUDEOIL', 'NATURALGAS', 'GOLDM', 'SILVERM', 'CRUDEOILM', 'NATGASMINI'):
                                mcx_expiries_set.add(expiry)
                        
            # Sort NFO expiries chronologically
            parsed_nfo_dates = []
            for exp in nfo_expiries_set:
                try:
                    dt = datetime.strptime(exp, "%d%b%Y").date()
                    if dt >= date.today():
                        parsed_nfo_dates.append((dt, exp))
                except Exception:
                    continue
            parsed_nfo_dates.sort(key=lambda item: item[0])
            
            # Format sorted NFO expiries for the dropdowns (e.g. 25-Jun-2026)
            self.sorted_nfo_expiries = []
            for item in parsed_nfo_dates[:35]:
                dt, exp = item
                self.sorted_nfo_expiries.append(dt.strftime("%d-%b-%Y"))
    
            # Sort MCX expiries chronologically
            parsed_mcx_dates = []
            for exp in mcx_expiries_set:
                try:
                    dt = datetime.strptime(exp, "%d%b%Y").date()
                    if dt >= date.today():
                        parsed_mcx_dates.append((dt, exp))
                except Exception:
                    continue
            parsed_mcx_dates.sort(key=lambda item: item[0])
            
            # Format sorted MCX expiries for the dropdowns (e.g. 16-Jun-2026)
            self.sorted_mcx_expiries = []
            for item in parsed_mcx_dates[:35]:
                dt, exp = item
                self.sorted_mcx_expiries.append(dt.strftime("%d-%b-%Y"))
                
            self.nfo_symbols = sorted(list(nfo_symbols_set))
            self.mcx_symbols = sorted(list(mcx_symbols_set))
    
            log_message("SUCCESS", f"Indexed {len(self.index)} contracts in {time.time()-t1:.2f} seconds.")
            log_message("INFO", f"Loaded {len(self.sorted_nfo_expiries)} NFO expiries and {len(self.sorted_mcx_expiries)} MCX expiries dynamically.")
            log_message("INFO", f"Gathered {len(self.nfo_symbols)} NFO symbols and {len(self.mcx_symbols)} MCX symbols successfully.")
        except Exception as e:
            log_message("ERROR", f"Exception reading Scrip Master: {e}")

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
# 3. SELF-HEALING LOGIN & AUTHENTICATION
# ==========================================
# ==========================================
# 3. SELF-HEALING LOGIN & AUTHENTICATION
# ==========================================
def get_authenticated_client():
    global api_connected, client_profile
    try:
        import credentials as cr
    except ImportError:
        log_message("CRITICAL", "'credentials.py' file not found in current directory!")
        return None
        
    obj = SmartConnect(api_key=cr.api_key)
    
    if os.path.exists(TOKENS_FILE):
        try:
            with open(TOKENS_FILE, "r") as f:
                tokens = json.load(f)
            
            raw_jwt = tokens["jwtToken"].replace("Bearer ", "")
            obj.setAccessToken(raw_jwt)
            obj.setRefreshToken(tokens["refreshToken"])
            if tokens.get("feedToken"):
                obj.setFeedToken(tokens["feedToken"])
            
            profile = obj.getProfile(raw_jwt)
            if profile and profile.get("status") is True:
                log_message("SUCCESS", f"Resumed API session for {profile['data']['name']} ({profile['data']['clientcode']})")
                client_profile = {
                    "name": profile['data']['name'],
                    "client_code": profile['data']['clientcode']
                }
                api_connected = True
                return obj
            else:
                log_message("WARNING", "Cached tokens expired. Performing fresh login...")
        except Exception as e:
            log_message("WARNING", f"Error reading tokens.json: {e}")
            
    try:
        log_message("INFO", "Logging in with PyOTP...")
        totp_now = pyotp.TOTP(cr.token).now()
        data = obj.generateSession(cr.username, cr.pwd, totp_now)
        
        if data and data.get("status"):
            log_message("SUCCESS", "Login Successful!")
            tokens = {
                "jwtToken": data['data']['jwtToken'],
                "refreshToken": data['data']['refreshToken'],
                "feedToken": data['data'].get('feedToken') or obj.getfeedToken()
            }
            with open(TOKENS_FILE, "w") as f:
                json.dump(tokens, f, indent=4)
                
            raw_jwt = tokens["jwtToken"].replace("Bearer ", "")
            obj.setAccessToken(raw_jwt)
            obj.setRefreshToken(tokens["refreshToken"])
            
            profile = obj.getProfile(raw_jwt)
            if profile and profile.get("status") is True:
                client_profile = {
                    "name": profile['data']['name'],
                    "client_code": profile['data']['clientcode']
                }
            api_connected = True
            return obj
        else:
            log_message("ERROR", f"Authentication failed: {data}")
            api_connected = False
            return None
    except Exception as e:
        log_message("ERROR", f"Exception during Authentication: {e}")
        api_connected = False
        return None

# ==========================================
# 4. UTILITIES & EXPIRY NORMALIZER
# ==========================================
def normalize_expiry(expiry_val):
    if not expiry_val:
        return ""
    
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
def execute_strategy_trade(obj, strategy, action_type):
    """
    Executes standard market orders for all legs in the strategy.
    action_type: "BUY" or "SELL"
    """
    legs = strategy["legs"]
    symbol = strategy["symbol"]
    
    if not legs:
        log_message("ERROR", f"Strategy {symbol} has no legs configured.")
        strategy["status"] = "Error: No legs configured."
        return False
        
    order_ids = []
    error_msg = None
    
    log_message("INFO", f"[TRADE] Executing Strategy {action_type} for {symbol}...")
    strategy["status"] = f"[PROCESSING] Placing {action_type} orders..."
    
    for leg in legs:
        if action_type == "BUY":
            leg_action = leg["action"]
        else: # "SELL"
            leg_action = "SELL" if leg["action"] == "BUY" else "BUY"
            
        token = leg["token"]
        trading_symbol = leg["symbol"]
        
        # Calculate quantity based on standard lotsize * leg weight * strategy multiplier
        lotsize = leg.get("lotsize", 1)
        strategy_mult = strategy.get("strategy_lot", 1.0)
        quantity = int(lotsize * leg["lot"] * strategy_mult)
        
        exch = leg.get("exch_seg", "NFO")
        orderparams = {
            "variety": "NORMAL",
            "tradingsymbol": trading_symbol,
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
            log_message("INFO", f"[TRADE] Placing order: {leg_action} {quantity} {trading_symbol} ({token})")
            orderId = obj.placeOrder(orderparams)
            if orderId:
                order_ids.append(orderId)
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
                    log_message("WARNING", f"Could not fetch order status: {e}")
                
                leg["status"] = f"Order Placed: {orderId} | Status: {order_status}"
            else:
                error_msg = f"Order failed for leg strike {leg['strike']}"
                leg["status"] = "Order Failed: No ID returned"
        except Exception as e:
            error_msg = f"Exception: {str(e)}"
            leg["status"] = f"Order Exception: {str(e)}"
            log_message("ERROR", f"Leg Order Exception: {e}")
            
    # Reset triggers to prevent double executing orders
    strategy["trade_action"] = ""
    strategy["execute_trigger"] = ""
    save_strategies_to_disk()
        
    if order_ids:
        success_log = f"[SUCCESS] {action_type} executed! IDs: {', '.join(order_ids)}"
        strategy["status"] = success_log
        log_message("SUCCESS", f"Strategy Trade Success: {success_log}")
        return True
    else:
        fail_log = f"[ERROR] Execution failed: {error_msg}"
        strategy["status"] = fail_log
        log_message("ERROR", f"Strategy Trade Failed: {fail_log}")
        return False

# ==========================================
# 6. LOCAL PERSISTENCE HELPERS
# ==========================================
def save_strategies_to_disk():
    try:
        with open(STRATEGIES_FILE, "w") as f:
            json.dump(active_strategies, f, indent=4)
    except Exception as e:
        print(f"[ERROR] Failed to save strategies to file: {e}")

def load_strategies_from_disk():
    global active_strategies
    if os.path.exists(STRATEGIES_FILE):
        try:
            with open(STRATEGIES_FILE, "r") as f:
                active_strategies = json.load(f)
            log_message("SUCCESS", f"Loaded {len(active_strategies)} strategies from '{STRATEGIES_FILE}'")
        except Exception as e:
            log_message("ERROR", f"Failed to load '{STRATEGIES_FILE}': {e}. Starting fresh.")
            active_strategies = {}
    else:
        active_strategies = {}

def seed_sample_strategies():
    """
    Seeds a couple of demo strategies dynamically using currently valid expiries so the user
    sees pricing active out-of-the-box.
    """
    global active_strategies
    if active_strategies:
        return
        
    log_message("INFO", "Seeding template multi-leg strategies...")
    
    # 1. DLF CE Spread (NFO)
    nfo_expiry = lookup_engine.sorted_nfo_expiries[0] if lookup_engine.sorted_nfo_expiries else "25-Jun-2026"
    norm_nfo = normalize_expiry(nfo_expiry)
    
    leg1 = lookup_engine.lookup("DLF", norm_nfo, 800, "CE")
    leg2 = lookup_engine.lookup("DLF", norm_nfo, 820, "CE")
    
    if leg1 and leg2:
        active_strategies["1001"] = {
            "symbol": "DLF",
            "expiry": nfo_expiry,
            "strategy_lot": 1.0,
            "target_buy": 5.0,
            "target_sell": -15.0,
            "trade_action": "SET TARGET BUY",
            "execute_trigger": "",
            "buy_diff": None,
            "sell_diff": None,
            "status": "Strategy active.",
            "legs": [
                {
                    "strike": 800,
                    "opt_type": "CE",
                    "expiry": nfo_expiry,
                    "action": "BUY",
                    "lot": 1.0,
                    "token": leg1["token"],
                    "symbol": leg1["symbol"],
                    "lotsize": leg1["lotsize"],
                    "exch_seg": "NFO",
                    "status": "Pending live quotes..."
                },
                {
                    "strike": 820,
                    "opt_type": "CE",
                    "expiry": nfo_expiry,
                    "action": "SELL",
                    "lot": 1.0,
                    "token": leg2["token"],
                    "symbol": leg2["symbol"],
                    "lotsize": leg2["lotsize"],
                    "exch_seg": "NFO",
                    "status": "Pending live quotes..."
                }
            ]
        }
        
    # 2. GOLD Option Spread (MCX)
    mcx_expiry = lookup_engine.sorted_mcx_expiries[0] if lookup_engine.sorted_mcx_expiries else "26-May-2026"
    norm_mcx = normalize_expiry(mcx_expiry)
    
    mleg1 = lookup_engine.lookup("GOLD", norm_mcx, 72000, "CE")
    mleg2 = lookup_engine.lookup("GOLD", norm_mcx, 73000, "CE")
    
    if mleg1 and mleg2:
        active_strategies["1002"] = {
            "symbol": "GOLD",
            "expiry": mcx_expiry,
            "strategy_lot": 1.0,
            "target_buy": 100.0,
            "target_sell": -200.0,
            "trade_action": "",
            "execute_trigger": "",
            "buy_diff": None,
            "sell_diff": None,
            "status": "Strategy active.",
            "legs": [
                {
                    "strike": 72000,
                    "opt_type": "CE",
                    "expiry": mcx_expiry,
                    "action": "BUY",
                    "lot": 1.0,
                    "token": mleg1["token"],
                    "symbol": mleg1["symbol"],
                    "lotsize": mleg1["lotsize"],
                    "exch_seg": "MCX",
                    "status": "Pending live quotes..."
                },
                {
                    "strike": 73000,
                    "opt_type": "CE",
                    "expiry": mcx_expiry,
                    "action": "SELL",
                    "lot": 1.0,
                    "token": mleg2["token"],
                    "symbol": mleg2["symbol"],
                    "lotsize": mleg2["lotsize"],
                    "exch_seg": "MCX",
                    "status": "Pending live quotes..."
                }
            ]
        }
        
    save_strategies_to_disk()
    log_message("SUCCESS", "Template strategies successfully seeded on first launch!")

# ==========================================
# 7. TRADING ENGINE BACKGROUND LOOP
# ==========================================
def run_trading_engine_thread():
    global smart_api_client, api_connected
    
    log_message("INFO", "Starting AngelOne trading loop background process...")
    
    smart_api_client = get_authenticated_client()
    if not smart_api_client:
        log_message("CRITICAL", "Background engine authentication failed. Retrying in 10s...")
        time.sleep(10.0)
        # We start loop anyway to self-heal
    
    while True:
        try:
            # 1. Self-healing token check and verification
            if not smart_api_client or not api_connected:
                log_message("WARNING", "Reconnecting session to AngelOne API...")
                smart_api_client = get_authenticated_client()
                if not smart_api_client:
                    log_message("ERROR", "Reconnection failed. Retrying in 10s...")
                    time.sleep(10.0)
                    continue
                    
            # 2. Gather active tokens
            tokens_to_fetch = {} # Mapping token -> exch_seg
            
            with state_lock:
                for strat in active_strategies.values():
                    for leg in strat["legs"]:
                        if leg.get("token"): # ONLY fetch if token is resolved
                            tokens_to_fetch[leg["token"]] = leg.get("exch_seg", "NFO")
            
            # 3. Pull real-time quotes in grouped chunks
            market_data = {}
            if tokens_to_fetch:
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
                            res = smart_api_client.getMarketData(mode="FULL", exchangeTokens={exch: chunk})
                            chunk_data = extract_market_data(res)
                            market_data.update(chunk_data)
                            time.sleep(0.4)  # Robust cooldown between rapid chunk requests to prevent rate limits!
                except Exception as e:
                    err_msg = str(e)
                    if "exceeding access rate" in err_msg.lower() or "access denied" in err_msg.lower() or "too many requests" in err_msg.lower():
                        log_message("WARNING", f"Rate limit exceeded (Access Rate Exceeded). Sleeping for 5s to cool down...")
                        time.sleep(5.0)
                    else:
                        log_message("WARNING", f"Feed API Exception: {e}. Authenticating a fresh token...")
                        smart_api_client = get_authenticated_client()
                        time.sleep(2.0)
                    continue
            
            # 4. Perform Badla Spread Calculations & Evaluate Triggers
            with state_lock:
                for strat_id, strat in list(active_strategies.items()):
                    legs = strat["legs"]
                    if not legs:
                        strat["buy_diff"] = None
                        strat["sell_diff"] = None
                        strat["status"] = "Configure leg strikes below."
                        continue
                        
                    unconfigured_legs = [leg for leg in legs if not leg.get("token")]
                    if unconfigured_legs:
                        strat["buy_diff"] = None
                        strat["sell_diff"] = None
                        strat["status"] = "Configure all leg strikes to stream spreads."
                        for leg in legs:
                            if not leg.get("token"):
                                leg["status"] = leg.get("status") or "Strike not configured."
                        continue
                        
                    missing_tokens = [leg for leg in legs if leg.get("token") and leg["token"] not in market_data]
                    if missing_tokens:
                        strat["status"] = "Waiting for live quotes..."
                        for leg in legs:
                            if leg.get("token") and leg["token"] not in market_data:
                                leg["status"] = "Waiting for live quotes..."
                        continue
                        
                    buy_diff = 0.0
                    sell_diff = 0.0
                    
                    for leg in legs:
                        token = leg["token"]
                        q = market_data[token]
                        ltp, bid, ask = q["ltp"], q["bid"], q["ask"]
                        
                        leg["ltp"] = ltp
                        leg["bid"] = bid
                        leg["ask"] = ask
                        
                        # Calculate quantity based on standard lotsize * leg weight * strategy multiplier
                        lotsize = leg.get("lotsize", 1)
                        strategy_mult = strat.get("strategy_lot", 1.0)
                        leg["qty"] = int(lotsize * leg["lot"] * strategy_mult)
                        
                        leg["status"] = "Live update active."
                        
                        lot = leg["lot"]
                        if leg["action"] == "BUY":
                            buy_diff += lot * ask
                            sell_diff += lot * bid
                        elif leg["action"] == "SELL":
                            buy_diff -= lot * bid
                            sell_diff -= lot * ask
                            
                    strat["buy_diff"] = round(buy_diff, 2)
                    strat["sell_diff"] = round(sell_diff, 2)
                    
                    # 5. Check order triggers
                    trade_action = strat.get("trade_action", "")
                    execute_trigger = strat.get("execute_trigger", "")
                    target_buy = strat.get("target_buy")
                    target_sell = strat.get("target_sell")
                    rounded_buy = strat["buy_diff"]
                    rounded_sell = strat["sell_diff"]
                    
                    if trade_action == "BUY NOW":
                        if execute_trigger != "GO":
                            strat["status"] = "[CONFIRM REQUIRED] Click GO to trigger BUY."
                        else:
                            execute_strategy_trade(smart_api_client, strat, "BUY")
                            
                    elif trade_action == "SELL NOW":
                        if execute_trigger != "GO":
                            strat["status"] = "[CONFIRM REQUIRED] Click GO to trigger SELL."
                        else:
                            execute_strategy_trade(smart_api_client, strat, "SELL")
                            
                    elif trade_action == "SET TARGET BUY":
                        if target_buy is None:
                            strat["status"] = "[ERROR] Enter Target Buy parameter."
                        else:
                            if execute_trigger != "GO":
                                strat["status"] = f"[WAITING] Activate with GO | Target Buy: {target_buy}"
                            else:
                                if rounded_buy <= target_buy:
                                    log_message("SUCCESS", f"[TRIGGER] {strat['symbol']} Buy Diff {rounded_buy} <= Target {target_buy}!")
                                    execute_strategy_trade(smart_api_client, strat, "BUY")
                                else:
                                    strat["status"] = f"[ACTIVE] Target Buy: {target_buy} | Current Buy: {rounded_buy} | Waiting..."
                                    
                    elif trade_action == "SET TARGET SELL":
                        if target_sell is None:
                            strat["status"] = "[ERROR] Enter Target Sell parameter."
                        else:
                            if execute_trigger != "GO":
                                strat["status"] = f"[WAITING] Activate with GO | Target Sell: {target_sell}"
                            else:
                                if rounded_sell >= target_sell:
                                    log_message("SUCCESS", f"[TRIGGER] {strat['symbol']} Sell Diff {rounded_sell} >= Target {target_sell}!")
                                    execute_strategy_trade(smart_api_client, strat, "SELL")
                                else:
                                    strat["status"] = f"[ACTIVE] Target Sell: {target_sell} | Current Sell: {rounded_sell} | Waiting..."
                                    
                    elif trade_action == "CANCEL":
                        strat["target_buy"] = null = None
                        strat["target_sell"] = null = None
                        strat["trade_action"] = ""
                        strat["execute_trigger"] = ""
                        strat["status"] = "Trigger cancelled."
                        save_strategies_to_disk()
                        
                    else:
                        strat["status"] = "Live update active."
            
            time.sleep(1.5)
            
        except Exception as e:
            log_message("ERROR", f"Trading Engine loop caught exception: {e}")
            time.sleep(3.0)

# ==========================================
# 8. FLASK SERVER ENDPOINTS
# ==========================================
app = Flask(__name__, template_folder='templates')

@app.route('/')
def home():
    return send_from_directory('templates', 'index.html')

@app.route('/api/state', methods=['GET'])
def get_state():
    with state_lock:
        state = {
            "profile_name": client_profile["name"],
            "client_code": client_profile["client_code"],
            "connected": api_connected,
            "strategies": active_strategies,
            "logs": app_logs,
            "nfo_expiries": lookup_engine.sorted_nfo_expiries,
            "mcx_expiries": lookup_engine.sorted_mcx_expiries,
            "nfo_symbols": lookup_engine.nfo_symbols if lookup_engine else [],
            "mcx_symbols": lookup_engine.mcx_symbols if lookup_engine else []
        }
    return jsonify(state)

@app.route('/api/engine/panic-stop', methods=['POST'])
def panic_stop():
    global active_strategies
    log_message("CRITICAL", "[EMERGENCY STOP] All strategies have been cancelled and triggers deactivated!")
    
    with state_lock:
        for strat in active_strategies.values():
            strat["target_buy"] = None
            strat["target_sell"] = None
            strat["trade_action"] = ""
            strat["execute_trigger"] = ""
            strat["status"] = "[EMERGENCY STOPPED] Strategy cancelled."
            for leg in strat["legs"]:
                leg["status"] = "Emergency cancelled."
        save_strategies_to_disk()
        
    return jsonify({"status": "success"})

@app.route('/api/strategy/add', methods=['POST'])
def add_strategy():
    global active_strategies
    req = request.json
    
    symbol = req.get("symbol", "").upper().strip()
    expiry = req.get("expiry", "").strip()
    strategy_lot = float(req.get("strategy_lot", 1.0))
    target_buy = req.get("target_buy")
    target_sell = req.get("target_sell")
    exch_seg = req.get("exch_seg", "NFO").upper().strip()
    legs_count = int(req.get("legs_count", 2))
    req_legs = req.get("legs", [])
    
    if target_buy is not None: target_buy = float(target_buy)
    if target_sell is not None: target_sell = float(target_sell)
    
    if not symbol or not expiry:
        return jsonify({"status": "error", "message": "Missing required parameters (Symbol, Expiry)"}), 400
        
    legs = []
    if not req_legs:
        # Create N default blank legs
        for i in range(legs_count):
            legs.append({
                "strike": "",
                "opt_type": "CE",
                "expiry": expiry,
                "action": "BUY" if i % 2 == 0 else "SELL",
                "lot": 1.0,
                "token": "",
                "symbol": "",
                "lotsize": 1,
                "exch_seg": exch_seg,
                "status": "Strike not configured."
            })
    else:
        # Legacy/Modal structured legs parsing
        for rl in req_legs:
            strike_raw = rl.get("strike")
            opt_type = rl.get("opt_type", "CE").upper().strip()
            leg_expiry = rl.get("expiry") or expiry
            action = rl.get("action", "BUY").upper().strip()
            lot = float(rl.get("lot", 1.0))
            
            try:
                strike = int(round(float(strike_raw)))
            except Exception:
                return jsonify({"status": "error", "message": f"Invalid leg strike value: '{strike_raw}'"}), 400
                
            norm_expiry = normalize_expiry(leg_expiry)
            
            contract = lookup_engine.lookup(symbol, norm_expiry, strike, opt_type)
            if not contract:
                return jsonify({
                    "status": "error", 
                    "message": f"Contract for {symbol} {leg_expiry} {strike} {opt_type} not found in Scrip Master!"
                }), 400
                
            legs.append({
                "strike": str(strike),
                "opt_type": opt_type,
                "expiry": leg_expiry,
                "action": action,
                "lot": lot,
                "token": contract["token"],
                "symbol": contract["symbol"],
                "lotsize": contract["lotsize"],
                "exch_seg": contract.get("exch_seg", "NFO"),
                "status": "Pending live quotes..."
            })
        
    # Generate unique header ID
    with state_lock:
        new_id = str(max([int(k) for k in active_strategies.keys()] + [1000]) + 1)
        active_strategies[new_id] = {
            "symbol": symbol,
            "expiry": expiry,
            "strategy_lot": strategy_lot,
            "target_buy": target_buy,
            "target_sell": target_sell,
            "trade_action": "",
            "execute_trigger": "",
            "buy_diff": None,
            "sell_diff": None,
            "status": "Strategy active.",
            "legs": legs
        }
        save_strategies_to_disk()
        
    log_message("SUCCESS", f"Added new spread strategy {symbol} ({expiry}) with {len(legs)} legs. Assigned ID: {new_id}")
    return jsonify({"status": "success", "id": new_id})

@app.route('/api/strategy/update', methods=['POST'])
def update_strategy():
    global active_strategies
    req = request.json
    
    h_row = str(req.get("header_row"))
    field = req.get("field")
    value = req.get("value")
    
    with state_lock:
        if h_row not in active_strategies:
            return jsonify({"status": "error", "message": "Strategy ID not found"}), 404
            
        strat = active_strategies[h_row]
        
        if field == "target_buy":
            strat["target_buy"] = float(value) if (value is not None and str(value).strip() != "") else None
        elif field == "target_sell":
            strat["target_sell"] = float(value) if (value is not None and str(value).strip() != "") else None
        elif field == "strategy_lot":
            strat["strategy_lot"] = float(value) if (value is not None and str(value).strip() != "") else 1.0
        elif field == "trade_action":
            strat["trade_action"] = str(value).strip().upper()
        elif field == "execute_trigger":
            strat["execute_trigger"] = str(value).strip().upper()
            
        save_strategies_to_disk()
        
    return jsonify({"status": "success"})

@app.route('/api/strategy/leg/update', methods=['POST'])
def update_leg():
    global active_strategies
    req = request.json
    
    h_row = str(req.get("header_row"))
    leg_idx = int(req.get("leg_index"))
    field = req.get("field")
    value = req.get("value")
    
    with state_lock:
        if h_row not in active_strategies:
            return jsonify({"status": "error", "message": "Strategy ID not found"}), 404
            
        strat = active_strategies[h_row]
        if leg_idx < 0 or leg_idx >= len(strat["legs"]):
            return jsonify({"status": "error", "message": "Leg index out of range"}), 400
            
        leg = strat["legs"][leg_idx]
        
        if field == "strike":
            leg["strike"] = str(value).strip()
        elif field == "opt_type":
            leg["opt_type"] = str(value).strip().upper()
        elif field == "expiry":
            leg["expiry"] = str(value).strip()
        elif field == "action":
            leg["action"] = str(value).strip().upper()
        elif field == "lot":
            try:
                leg["lot"] = float(value)
            except ValueError:
                leg["lot"] = 1.0
                
        # Perform Scrip Master Lookup if strike is present
        strike_raw = leg.get("strike", "").strip()
        if strike_raw:
            try:
                strike = int(round(float(strike_raw)))
                norm_expiry = normalize_expiry(leg["expiry"])
                symbol = strat["symbol"]
                
                # Perform lookup
                contract = lookup_engine.lookup(symbol, norm_expiry, strike, leg["opt_type"])
                if contract:
                    leg["token"] = contract["token"]
                    leg["symbol"] = contract["symbol"]
                    leg["lotsize"] = contract["lotsize"]
                    leg["exch_seg"] = contract.get("exch_seg", "NFO")
                    leg["status"] = "Pending quotes..."
                else:
                    leg["token"] = ""
                    leg["symbol"] = ""
                    leg["lotsize"] = 1
                    leg["status"] = f"Contract not found in Scrip Master!"
            except Exception as e:
                leg["token"] = ""
                leg["symbol"] = ""
                leg["status"] = f"Error: {str(e)}"
        else:
            leg["token"] = ""
            leg["symbol"] = ""
            leg["status"] = "Strike not configured."
            
        save_strategies_to_disk()
        
    return jsonify({"status": "success"})

@app.route('/api/strategy/leg/add', methods=['POST'])
def add_leg():
    global active_strategies
    req = request.json
    
    h_row = str(req.get("header_row"))
    
    with state_lock:
        if h_row not in active_strategies:
            return jsonify({"status": "error", "message": "Strategy ID not found"}), 404
            
        strat = active_strategies[h_row]
        exch_seg = "NFO"
        if strat["legs"]:
            exch_seg = strat["legs"][0].get("exch_seg", "NFO")
            
        strat["legs"].append({
            "strike": "",
            "opt_type": "CE",
            "expiry": strat["expiry"],
            "action": "BUY" if len(strat["legs"]) % 2 == 0 else "SELL",
            "lot": 1.0,
            "token": "",
            "symbol": "",
            "lotsize": 1,
            "exch_seg": exch_seg,
            "status": "Strike not configured."
        })
        save_strategies_to_disk()
        
    return jsonify({"status": "success"})

@app.route('/api/strategy/leg/delete', methods=['POST'])
def delete_leg():
    global active_strategies
    req = request.json
    
    h_row = str(req.get("header_row"))
    leg_idx = int(req.get("leg_index"))
    
    with state_lock:
        if h_row not in active_strategies:
            return jsonify({"status": "error", "message": "Strategy ID not found"}), 404
            
        strat = active_strategies[h_row]
        if leg_idx < 0 or leg_idx >= len(strat["legs"]):
            return jsonify({"status": "error", "message": "Leg index out of range"}), 400
            
        strat["legs"].pop(leg_idx)
        save_strategies_to_disk()
        
    return jsonify({"status": "success"})

@app.route('/api/strategy/delete', methods=['POST'])
def delete_strategy():
    global active_strategies
    req = request.json
    h_row = str(req.get("header_row"))
    
    with state_lock:
        if h_row in active_strategies:
            symbol = active_strategies[h_row]["symbol"]
            del active_strategies[h_row]
            save_strategies_to_disk()
            log_message("SUCCESS", f"Deleted Strategy ID: {h_row} ({symbol})")
            return jsonify({"status": "success"})
        else:
            return jsonify({"status": "error", "message": "Strategy ID not found"}), 404

@app.route('/api/logs/clear', methods=['POST'])
def clear_logs():
    global app_logs
    with state_lock:
        app_logs = []
    return jsonify({"status": "success"})

# ==========================================
# 9. MAIN RUNNER & AUTO-LAUNCHER
# ==========================================
def launch_web_browser():
    """Waiting for Flask thread to initialize before launching the web browser."""
    time.sleep(1.5)
    log_message("INFO", "Auto-launching local Badla Soft Dashboard in your browser...")
    webbrowser.open("http://127.0.0.1:5000")

def main():
    global lookup_engine
    
    print("\n" + "="*70)
    print("  ANGEL ONE LIVE OPTIONS BADLA ENGINE RUNNING (PREMIUM WEB UI DASHBOARD)")
    print("="*70 + "\n")
    
    # 1. Fast Scrip Master lookup engine initialization
    lookup_engine = ScripMasterLookup("OpenAPIScripMaster.json")
    
    # 2. Local persistence - Load saved strategies
    load_strategies_from_disk()
    
    # 3. Dynamic seed logic if database is clean
    if not active_strategies:
        seed_sample_strategies()
        
    # 4. Initialize trading loop background thread
    trading_thread = threading.Thread(target=run_trading_engine_thread, daemon=True)
    trading_thread.start()
    
    # 5. Start browser auto-launcher
    launcher_thread = threading.Thread(target=launch_web_browser, daemon=True)
    launcher_thread.start()
    
    # 6. Initialize Flask local server
    log_message("INFO", "Starting Flask application local Web Server on port 5000...")
    try:
        app.run(host="127.0.0.1", port=5000, debug=False, use_reloader=False)
    except OSError as e:
        if "Address already in use" in str(e) or "10048" in str(e):
            print("\n" + "="*80)
            print(" [CRITICAL] PORT 5000 IS ALREADY IN USE BY ANOTHER PROCESS!")
            print(" Please close any other running python or terminal windows of Badla Soft.")
            print(" If the error persists, restart your computer or kill zombie python processes.")
            print("="*80 + "\n")
            log_message("CRITICAL", "Port 5000 in use. Flask crashed.")
            sys.exit(1)
        else:
            raise e

if __name__ == "__main__":
    main()
