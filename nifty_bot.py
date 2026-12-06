import os
import csv
import time
import math
import pyotp
import requests
import datetime as dt
from zoneinfo import ZoneInfo
from SmartApi import SmartConnect

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ==========================================
# 1. USER CONFIGURATION (GITHUB SECRETS)
# ==========================================
PAPER_MODE = True  # True = Safe Testing | False = REAL MONEY LIVE ORDERS

API_KEY = os.environ.get("API_KEY", "").strip()
CLIENT_ID = os.environ.get("CLIENT_ID", "").strip()
PIN = os.environ.get("PASSWORD", "").strip()
TOTP_SECRET = os.environ.get("TOTP_SECRET", "").strip()

# Telegram Alerts
TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_TOKEN", "").strip()
TELEGRAM_CHAT_ID = os.environ.get("CHAT_ID", "").strip()

# Strategy Settings
IST = ZoneInfo("Asia/Kolkata")
MIN_PREMIUM = 200.0           # Rule 1: Pick first CE & PE strike with LTP > 200
TRAIL_PROFIT_PCT = 1.15       # Rule 2: Move SL to Cost-to-Cost at +15% profit
MIN_TRADE_CAPITAL = 25000.0   # Rule 3: Never deploy less than Rs 25,000
MAX_TRADE_CAPITAL = 40000.0   # Rule 3: Target cap Rs 40,000
DEFAULT_PAPER_CAPITAL = 100000.0
SL_LIMIT_BUFFER = 2.0
LOG_FILE = "nifty_trade_log.csv"

# ==========================================
# 2. HELPER FUNCTIONS
# ==========================================
def now_ist():
    return dt.datetime.now(IST)

def send_telegram(msg):
    print(f"[{now_ist().strftime('%H:%M:%S')}] {msg}")
    if TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID:
        try:
            url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
            requests.post(url, data={"chat_id": TELEGRAM_CHAT_ID, "text": msg}, timeout=5)
        except Exception:
            pass

def send_telegram_document(file_path, caption=""):
    if not (TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID and os.path.isfile(file_path)):
        return
    try:
        url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
        with open(file_path, "rb") as f:
            requests.post(
                url,
                data={"chat_id": TELEGRAM_CHAT_ID, "caption": caption},
                files={"document": f},
                timeout=15
            )
    except Exception as e:
        print(f"Telegram Document Error: {e}")

def log_trade(session_name, symbol, qty, entry_price, exit_price, pnl, reason):
    file_exists = os.path.isfile(LOG_FILE)
    mode = "PAPER" if PAPER_MODE else "LIVE"
    today_str = now_ist().strftime("%Y-%m-%d")
    time_str = now_ist().strftime("%H:%M:%S")
    try:
        with open(LOG_FILE, mode="a", newline="") as f:
            writer = csv.writer(f)
            if not file_exists:
                writer.writerow(["Date", "Time", "Mode", "Session", "Symbol", "Qty", "Entry", "Exit", "PnL", "Reason"])
            writer.writerow([
                today_str, time_str, mode, session_name, symbol, qty,
                round(entry_price, 2), round(exit_price, 2), round(pnl, 2), reason
            ])
    except Exception as e:
        print(f"CSV Log Error: {e}")

def is_last_trading_day_of_month(today_date):
    next_day = today_date + dt.timedelta(days=1)
    while next_day.month == today_date.month:
        if next_day.weekday() < 5:  # Monday (0) to Friday (4)
            return False
        next_day += dt.timedelta(days=1)
    return True

def send_monthly_excel_report():
    today_date = now_ist().date()
    if not is_last_trading_day_of_month(today_date):
        return
    if not os.path.isfile(LOG_FILE):
        return

    current_month = today_date.strftime("%Y-%m")
    mode = "PAPER" if PAPER_MODE else "LIVE"
    rows = []
    total_pnl = 0.0
    wins = 0
    losses = 0
    breakevens = 0

    try:
        with open(LOG_FILE, mode="r") as f:
            reader = csv.DictReader(f)
            for row in reader:
                if row["Date"].startswith(current_month) and row["Mode"] == mode:
                    pnl = float(row["PnL"])
                    total_pnl += pnl
                    if pnl > 0:
                        wins += 1
                    elif pnl < 0:
                        losses += 1
                    else:
                        breakevens += 1
                    rows.append(row)

        total_trades = len(rows)
        if total_trades == 0:
            return

        win_rate = (wins / total_trades) * 100
        sign = "+" if total_pnl >= 0 else ""
        caption = (
            f"📊 [Morning 9:20AM Bot] Monthly Excel Report ({current_month} | {mode})\n"
            f"Trades: {total_trades} (✅ {wins}W | 🔒 {breakevens}BE | ❌ {losses}L)\n"
            f"Win Rate: {win_rate:.1f}% | Net P&L: {sign}₹{total_pnl:.2f}"
        )

        if HAS_OPENPYXL:
            excel_filename = f"Morning_920AM_PnL_{current_month}.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = f"PnL_{current_month}"

            headers = ["Date", "Time", "Mode", "Session", "Symbol", "Qty", "Entry", "Exit", "PnL", "Reason"]
            ws.append(headers)

            header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            header_font = Font(color="FFFFFF", bold=True)
            for col_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")

            for r in rows:
                ws.append([
                    r["Date"], r["Time"], r["Mode"], r["Session"], r["Symbol"],
                    int(r["Qty"]), float(r["Entry"]), float(r["Exit"]), float(r["PnL"]), r["Reason"]
                ])

            ws.append([])
            ws.append(["SUMMARY", "", "", "", "", "", "", "", "", ""])
            ws.append(["Total Trades", total_trades, "Wins", wins, "Cost-to-Cost", breakevens, "Losses", losses, "Net PnL", round(total_pnl, 2)])
            ws.cell(row=ws.max_row, column=10).font = Font(bold=True)

            for col in ws.columns:
                max_len = max((len(str(cell.value or "")) for cell in col), default=10)
                ws.column_dimensions[col[0].column_letter].width = max_len + 4

            wb.save(excel_filename)
            send_telegram_document(excel_filename, caption)
            os.remove(excel_filename)
        else:
            send_telegram_document(LOG_FILE, caption + "\n(Note: Add 'openpyxl' in workflow for .xlsx format)")
    except Exception as e:
        print(f"Monthly Excel Report Error: {e}")

def round_tick(price, tick=0.05):
    return round(round(price / tick) * tick, 2)

def login_angel():
    obj = SmartConnect(api_key=API_KEY)
    totp = pyotp.TOTP(TOTP_SECRET).now()
    data = obj.generateSession(CLIENT_ID, PIN, totp)
    if not data.get("status"):
        raise Exception(f"Login Failed: {data}")
    send_telegram("🌅 [Morning 9:20AM Bot] Angel One SmartAPI Login Successful!")
    return obj

def get_scrip_master():
    url = "https://margincalculator.angelbroking.com/OpenAPI_File/files/OpenAPIScripMaster.json"
    resp = requests.get(url, timeout=15)
    resp.raise_for_status()
    return resp.json()

def get_nifty_spot(obj):
    ltp_data = obj.ltpData("NSE", "Nifty 50", "99926000")
    return float(ltp_data["data"]["ltp"])

def get_ltp_safe(obj, symbol, token):
    try:
        ltp_data = obj.ltpData("NFO", symbol, token)
        if ltp_data and ltp_data.get("status") and ltp_data.get("data"):
            return float(ltp_data["data"]["ltp"])
    except Exception as e:
        print(f"LTP fetch error ({symbol}): {e}")
    return None

def get_available_capital(obj):
    if PAPER_MODE:
        return DEFAULT_PAPER_CAPITAL
    rms = obj.rmsLimit()
    return float(rms["data"]["availablecash"])

def find_contracts_above_200(obj, scrip_master, spot_price):
    atm = round(spot_price / 50) * 50
    today = now_ist().date()

    nifty_opts = [
        s for s in scrip_master
        if s["name"] == "NIFTY" and s["exch_seg"] == "NFO" and s["instrumenttype"] == "OPTIDX"
    ]

    expiries = sorted(
        list(set(dt.datetime.strptime(s["expiry"], "%d%b%Y").date() for s in nifty_opts if s["expiry"]))
    )
    nearest_expiry = next(e for e in expiries if e >= today).strftime("%d%b%Y").upper()

    ce_map = {
        float(s["strike"]): s for s in nifty_opts
        if s["expiry"] == nearest_expiry and s["symbol"].endswith("CE")
    }
    pe_map = {
        float(s["strike"]): s for s in nifty_opts
        if s["expiry"] == nearest_expiry and s["symbol"].endswith("PE")
    }

    selected_ce, ce_ltp = None, None
    selected_pe, pe_ltp = None, None

    # Step from ATM into ITM strikes until first LTP > 200 is found
    for step in range(0, 16):
        ce_strike = float((atm - step * 50) * 100)
        if ce_strike in ce_map:
            cand = ce_map[ce_strike]
            ltp = get_ltp_safe(obj, cand["symbol"], cand["token"])
            if ltp is not None and ltp > MIN_PREMIUM:
                selected_ce, ce_ltp = cand, ltp
                break
            time.sleep(0.15)

    for step in range(0, 16):
        pe_strike = float((atm + step * 50) * 100)
        if pe_strike in pe_map:
            cand = pe_map[pe_strike]
            ltp = get_ltp_safe(obj, cand["symbol"], cand["token"])
            if ltp is not None and ltp > MIN_PREMIUM:
                selected_pe, pe_ltp = cand, ltp
                break
            time.sleep(0.15)

    return selected_ce, ce_ltp, selected_pe, pe_ltp

def calculate_lots_and_qty(trigger_price, lot_size):
    one_lot_cost = trigger_price * lot_size
    lots = max(1, math.ceil(MIN_TRADE_CAPITAL / one_lot_cost))
    if (lots * one_lot_cost > MAX_TRADE_CAPITAL) and ((lots - 1) * one_lot_cost >= MIN_TRADE_CAPITAL):
        lots -= 1
    qty = lots * lot_size
    deployed_capital = lots * one_lot_cost
    return lots, qty, deployed_capital

# ==========================================
# 3. ORDER WRAPPERS (PAPER + LIVE)
# ==========================================
def place_sl_limit_order(obj, symbol, token, side, qty, trigger_price, limit_price):
    if PAPER_MODE:
        return f"PAPER_{side}_{symbol}_{int(time.time())}"
    params = {
        "variety": "STOPLOSS",
        "tradingsymbol": symbol,
        "symboltoken": token,
        "transactiontype": side,
        "exchange": "NFO",
        "ordertype": "STOPLOSS_LIMIT",
        "producttype": "INTRADAY",
        "duration": "DAY",
        "triggerprice": str(round_tick(trigger_price)),
        "price": str(round_tick(limit_price)),
        "quantity": str(qty)
    }
    return obj.placeOrder(params)

def place_market_exit(obj, symbol, token, qty):
    if PAPER_MODE:
        return f"PAPER_MKT_EXIT_{symbol}"
    params = {
        "variety": "NORMAL",
        "tradingsymbol": symbol,
        "symboltoken": token,
        "transactiontype": "SELL",
        "exchange": "NFO",
        "ordertype": "MARKET",
        "producttype": "INTRADAY",
        "duration": "DAY",
        "quantity": str(qty)
    }
    return obj.placeOrder(params)

def cancel_order(obj, order_id, variety="STOPLOSS"):
    if PAPER_MODE or not order_id:
        return
    try:
        obj.cancelOrder(order_id, variety)
    except Exception as e:
        print(f"Cancel order error ({order_id}): {e}")

def fetch_order_book_safe(obj):
    try:
        resp = obj.orderBook()
        if resp and resp.get("status"):
            return resp.get("data") or []
    except Exception as e:
        print(f"OrderBook fetch error: {e}")
    return None

def parse_order_status(orders, order_id):
    if not orders:
        return "unknown", 0.0
    for o in orders:
        if o["orderid"] == order_id:
            return o["status"].lower(), float(o.get("averageprice", 0))
    return "unknown", 0.0

# ==========================================
# 4. CORE TRADE EXECUTION ENGINE (3:08 PM EXIT)
# ==========================================
def run_trade_cycle(obj, scrip_master, session_name):
    spot = get_nifty_spot(obj)
    ce, ce_ltp, pe, pe_ltp = find_contracts_above_200(obj, scrip_master, spot)

    if ce is None or pe is None or ce_ltp is None or pe_ltp is None:
        send_telegram(f"⚠️ {session_name}: Could not find CE/PE strike with LTP > ₹{MIN_PREMIUM:.0f}. Skipping session.")
        return False

    ce_trigger = round_tick(ce_ltp * 1.2)
    pe_trigger = round_tick(pe_ltp * 1.2)
    lot_size = int(ce["lotsize"])

    ce_lots, ce_qty, ce_cap = calculate_lots_and_qty(ce_trigger, lot_size)
    pe_lots, pe_qty, pe_cap = calculate_lots_and_qty(pe_trigger, lot_size)

    if not PAPER_MODE:
        avail_cap = get_available_capital(obj)
        if max(ce_cap, pe_cap) > avail_cap:
            send_telegram(f"⚠️ {session_name}: Available cash ₹{avail_cap:.0f} is below required ₹{max(ce_cap, pe_cap):.0f}. Skipping.")
            return False

    send_telegram(
        f"🚀 {session_name} Setup | Spot: {spot}\n"
        f"CE: {ce['symbol']} | LTP: ₹{ce_ltp} -> Buy @ ₹{ce_trigger} ({ce_lots} lots | ₹{ce_cap:,.0f})\n"
        f"PE: {pe['symbol']} | LTP: ₹{pe_ltp} -> Buy @ ₹{pe_trigger} ({pe_lots} lots | ₹{pe_cap:,.0f})"
    )

    ce_order_id = place_sl_limit_order(obj, ce["symbol"], ce["token"], "BUY", ce_qty, ce_trigger, ce_trigger + SL_LIMIT_BUFFER)
    pe_order_id = place_sl_limit_order(obj, pe["symbol"], pe["token"], "BUY", pe_qty, pe_trigger, pe_trigger + SL_LIMIT_BUFFER)

    active_leg = None
    entry_price = 0.0
    active_qty = 0

    while now_ist().time() < dt.time(15, 8):
        if PAPER_MODE:
            cur_ce = get_ltp_safe(obj, ce["symbol"], ce["token"])
            cur_pe = get_ltp_safe(obj, pe["symbol"], pe["token"])
            if cur_ce is not None and cur_ce >= ce_trigger:
                active_leg, entry_price, active_qty = ce, ce_trigger, ce_qty
                send_telegram(f"✅ [PAPER - 9:20AM] CE Triggered @ ₹{entry_price}. PE Cancelled.")
                break
            elif cur_pe is not None and cur_pe >= pe_trigger:
                active_leg, entry_price, active_qty = pe, pe_trigger, pe_qty
                send_telegram(f"✅ [PAPER - 9:20AM] PE Triggered @ ₹{entry_price}. CE Cancelled.")
                break
        else:
            orders = fetch_order_book_safe(obj)
            if orders is not None:
                ce_status, ce_avg = parse_order_status(orders, ce_order_id)
                pe_status, pe_avg = parse_order_status(orders, pe_order_id)

                if ce_status == "complete" and pe_status == "complete":
                    place_market_exit(obj, pe["symbol"], pe["token"], pe_qty)
                    active_leg, entry_price, active_qty = ce, ce_avg, ce_qty
                    send_telegram(f"⚠️ [9:20AM] Both legs triggered simultaneously! Kept CE @ ₹{entry_price}, Market-Exited PE.")
                    break
                elif ce_status == "complete":
                    cancel_order(obj, pe_order_id, "STOPLOSS")
                    active_leg, entry_price, active_qty = ce, ce_avg, ce_qty
                    send_telegram(f"✅ [9:20AM] CE Executed @ ₹{entry_price}. PE Cancelled.")
                    break
                elif pe_status == "complete":
                    cancel_order(obj, ce_order_id, "STOPLOSS")
                    active_leg, entry_price, active_qty = pe, pe_avg, pe_qty
                    send_telegram(f"✅ [9:20AM] PE Executed @ ₹{entry_price}. CE Cancelled.")
                    break
                elif ce_status in ("rejected", "cancelled") and pe_status in ("rejected", "cancelled"):
                    send_telegram(f"❌ {session_name}: Both entry orders rejected/cancelled. Aborting cycle.")
                    return False
        time.sleep(1)

    if not active_leg:
        cancel_order(obj, ce_order_id, "STOPLOSS")
        cancel_order(obj, pe_order_id, "STOPLOSS")
        send_telegram(f"⏹ {session_name}: No trigger before 3:08 PM. Pending orders cancelled.")
        return True

    sl_price = round_tick(entry_price * 0.90)
    trail_trigger = round_tick(entry_price * TRAIL_PROFIT_PCT)
    tgt_price = round_tick(entry_price * 1.20)
    sl_trailed_to_cost = False

    sl_order_id = place_sl_limit_order(
        obj, active_leg["symbol"], active_leg["token"], "SELL", active_qty, sl_price, sl_price - SL_LIMIT_BUFFER
    )
    send_telegram(
        f"🛡 [9:20AM] Initial SL @ ₹{sl_price} (-10%) | 🔒 Cost-Trail @ ₹{trail_trigger} (+15%) | 🎯 Target @ ₹{tgt_price} (+20%)"
    )

    while True:
        now = now_ist().time()
        ltp = get_ltp_safe(obj, active_leg["symbol"], active_leg["token"])

        if now >= dt.time(15, 8):
            cancel_order(obj, sl_order_id, "STOPLOSS")
            place_market_exit(obj, active_leg["symbol"], active_leg["token"], active_qty)
            exit_p = ltp if ltp is not None else entry_price
            pnl = (exit_p - entry_price) * active_qty
            log_trade(session_name, active_leg["symbol"], active_qty, entry_price, exit_p, pnl, "3:08 PM Exit")
            send_telegram(f"⏰ [9:20AM] 3:08 PM Auto Exit @ ₹{exit_p} | Est P&L: ₹{pnl:.2f}")
            return True

        # Rule 2: Move SL to Cost-to-Cost once +15% profit is reached
        if ltp is not None and not sl_trailed_to_cost and ltp >= trail_trigger:
            new_sl = round_tick(entry_price)
            if not PAPER_MODE:
                cancel_order(obj, sl_order_id, "STOPLOSS")
                sl_order_id = place_sl_limit_order(
                    obj, active_leg["symbol"], active_leg["token"], "SELL", active_qty, new_sl, new_sl - SL_LIMIT_BUFFER
                )
            sl_price = new_sl
            sl_trailed_to_cost = True
            send_telegram(f"🔒 [9:20AM] +15% Profit Hit (LTP: ₹{ltp})! SL moved to Cost-to-Cost @ ₹{sl_price}")

        if PAPER_MODE:
            if ltp is not None:
                if ltp >= tgt_price:
                    pnl = (tgt_price - entry_price) * active_qty
                    log_trade(session_name, active_leg["symbol"], active_qty, entry_price, tgt_price, pnl, "Target Hit")
                    send_telegram(f"🎯 [PAPER - 9:20AM] TARGET HIT @ ₹{tgt_price} | P&L: +₹{pnl:.2f}")
                    return True
                elif ltp <= sl_price:
                    pnl = (sl_price - entry_price) * active_qty
                    exit_reason = "Cost-to-Cost SL Hit" if sl_trailed_to_cost else "SL Hit"
                    log_trade(session_name, active_leg["symbol"], active_qty, entry_price, sl_price, pnl, exit_reason)
                    send_telegram(f"🛑 [PAPER - 9:20AM] {exit_reason} @ ₹{sl_price} | P&L: ₹{pnl:.2f}")
                    return True
        else:
            orders = fetch_order_book_safe(obj)
            sl_stat, sl_avg = parse_order_status(orders, sl_order_id)

            if sl_stat == "complete":
                pnl = (sl_avg - entry_price) * active_qty
                exit_reason = "Cost-to-Cost SL Hit" if sl_trailed_to_cost else "SL Hit"
                log_trade(session_name, active_leg["symbol"], active_qty, entry_price, sl_avg, pnl, exit_reason)
                send_telegram(f"🛑 [9:20AM] {exit_reason} on {active_leg['symbol']} @ ₹{sl_avg} | P&L: ₹{pnl:.2f}")
                return True

            if sl_stat == "rejected":
                send_telegram(f"🚨 [9:20AM] CRITICAL: SL Order REJECTED for {active_leg['symbol']}! Executing Market Exit.")
                place_market_exit(obj, active_leg["symbol"], active_leg["token"], active_qty)
                exit_p = ltp if ltp is not None else entry_price
                pnl = (exit_p - entry_price) * active_qty
                log_trade(session_name, active_leg["symbol"], active_qty, entry_price, exit_p, pnl, "SL Rejected Exit")
                return True
            if ltp is not None:
                if ltp >= tgt_price:
                    cancel_order(obj, sl_order_id, "STOPLOSS")
                    place_market_exit(obj, active_leg["symbol"], active_leg["token"], active_qty)
                    pnl = (ltp - entry_price) * active_qty
                    log_trade(session_name, active_leg["symbol"], active_qty, entry_price, ltp, pnl, "Target Hit")
                    send_telegram(f"🎯 [9:20AM] TARGET HIT on {active_leg['symbol']} @ ₹{ltp} | Est P&L: +₹{pnl:.2f}")
                    return True
                    if ltp <= (sl_price - 1.5):
                    cancel_order(obj, sl_order_id, "STOPLOSS")
                    place_market_exit(obj, active_leg["symbol"], active_leg["token"], active_qty)
                    pnl = (ltp - entry_price) * active_qty
                    log_trade(session_name, active_leg["symbol"], active_qty, entry_price, ltp, pnl, "Watchdog Exit")
                    send_telegram(f"🚨 [9:20AM] Watchdog Triggered! Emergency Market Exit @ ₹{ltp}")
                    return True
                    

        time.sleep(1)

# ==========================================
# 5. MAIN SCHEDULER (9:20 AM MORNING SESSION)
# ==========================================
def main():
    obj = login_angel()
    scrip_master = get_scrip_master()

    send_telegram("⏳ [Morning 9:20AM Bot] Waiting for 9:20 AM IST setup...")
    while now_ist().time() < dt.time(9, 20):
        time.sleep(1)

    run_trade_cycle(obj, scrip_master, "9:20 AM Morning Trade")

    send_monthly_excel_report()
    send_telegram("🏁 [Morning 9:20AM Bot] Session complete. Shutting down until tomorrow.")

if __name__ == "__main__":
    main()
    
  
