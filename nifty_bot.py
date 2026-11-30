import os
import csv
import time
import math
import pyotp
import requests
import datetime as dt
from zoneinfo import ZoneInfo
from SmartApi import SmartConnect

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
CAPITAL_RISK_PCT = 0.25  # Rule 7: Use 25% of available capital per trade
DEFAULT_PAPER_CAPITAL = 100000.0  # Used only in PAPER_MODE
SL_LIMIT_BUFFER = 2.0  # Rs 2 buffer for SL-Limit orders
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

def send_monthly_summary():
    if not os.path.isfile(LOG_FILE):
        return
    current_month = now_ist().strftime("%Y-%m")
    mode = "PAPER" if PAPER_MODE else "LIVE"
    total_pnl = 0.0
    wins = 0
    losses = 0
    total_trades = 0

    try:
        with open(LOG_FILE, mode="r") as f:
            reader = csv.DictReader(f)
            for row in reader:
                if row["Date"].startswith(current_month) and row["Mode"] == mode:
                    pnl = float(row["PnL"])
                    total_pnl += pnl
                    total_trades += 1
                    if pnl > 0:
                        wins += 1
                    elif pnl < 0:
                        losses += 1

        if total_trades > 0:
            sign = "+" if total_pnl >= 0 else ""
            send_telegram(
                f"📊 Monthly P&L Summary ({current_month} | {mode})\n"
                f"Total Trades: {total_trades} (✅ {wins}W / ❌ {losses}L)\n"
                f"Net Monthly P&L: {sign}₹{total_pnl:.2f}"
            )
    except Exception as e:
        print(f"Monthly Summary Error: {e}")

def round_tick(price, tick=0.05):
    return round(round(price / tick) * tick, 2)

def login_angel():
    obj = SmartConnect(api_key=API_KEY)
    totp = pyotp.TOTP(TOTP_SECRET).now()
    data = obj.generateSession(CLIENT_ID, PIN, totp)
    if not data.get("status"):
        raise Exception(f"Login Failed: {data}")
    send_telegram("Angel One SmartAPI Login Successful!")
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

def find_first_itm_contracts(scrip_master, spot_price):
    atm = round(spot_price / 50) * 50
    ce_strike = (atm - 50) * 100
    pe_strike = (atm + 50) * 100

    today = now_ist().date()
    nifty_opts = [
        s for s in scrip_master
        if s["name"] == "NIFTY" and s["exch_seg"] == "NFO" and s["instrumenttype"] == "OPTIDX"
    ]

    expiries = sorted(
        list(set(dt.datetime.strptime(s["expiry"], "%d%b%Y").date() for s in nifty_opts if s["expiry"]))
    )
    nearest_expiry = next(e for e in expiries if e >= today).strftime("%d%b%Y").upper()

    ce = next(s for s in nifty_opts if s["expiry"] == nearest_expiry and float(s["strike"]) == ce_strike and s["symbol"].endswith("CE"))
    pe = next(s for s in nifty_opts if s["expiry"] == nearest_expiry and float(s["strike"]) == pe_strike and s["symbol"].endswith("PE"))
    return ce, pe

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
# 4. CORE TRADE EXECUTION ENGINE
# ==========================================
def run_trade_cycle(obj, scrip_master, session_name):
    spot = get_nifty_spot(obj)
    ce, pe = find_first_itm_contracts(scrip_master, spot)

    ce_ltp = get_ltp_safe(obj, ce["symbol"], ce["token"])
    pe_ltp = get_ltp_safe(obj, pe["symbol"], pe["token"])
    if ce_ltp is None or pe_ltp is None:
        send_telegram(f"⚠️ {session_name}: Failed to fetch initial LTP. Skipping session.")
        return False

    ce_trigger = round_tick(ce_ltp * 1.2)
    pe_trigger = round_tick(pe_ltp * 1.2)

    capital = get_available_capital(obj)
    alloc_capital = capital * CAPITAL_RISK_PCT
    lot_size = int(ce["lotsize"])

    ce_lots = int(alloc_capital // (ce_trigger * lot_size))
    pe_lots = int(alloc_capital // (pe_trigger * lot_size))

    if ce_lots < 1 or pe_lots < 1:
        send_telegram(
            f"⚠️ {session_name}: Insufficient allocated capital (₹{alloc_capital:.0f}) for 1 lot. "
            f"CE needs ₹{ce_trigger * lot_size:.0f}, PE needs ₹{pe_trigger * lot_size:.0f}. Skipping."
        )
        return False

    ce_qty = ce_lots * lot_size
    pe_qty = pe_lots * lot_size

    send_telegram(
        f"🚀 {session_name} Setup | Spot: {spot}\n"
        f"CE: {ce['symbol']} | LTP: {ce_ltp} -> Buy @ {ce_trigger} ({ce_lots} lots)\n"
        f"PE: {pe['symbol']} | LTP: {pe_ltp} -> Buy @ {pe_trigger} ({pe_lots} lots)"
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
                send_telegram(f"✅ [PAPER] CE Triggered @ {entry_price}. PE Cancelled (Rule 2).")
                break
            elif cur_pe is not None and cur_pe >= pe_trigger:
                active_leg, entry_price, active_qty = pe, pe_trigger, pe_qty
                send_telegram(f"✅ [PAPER] PE Triggered @ {entry_price}. CE Cancelled (Rule 2).")
                break
        else:
            orders = fetch_order_book_safe(obj)
            if orders is not None:
                ce_status, ce_avg = parse_order_status(orders, ce_order_id)
                pe_status, pe_avg = parse_order_status(orders, pe_order_id)

                if ce_status == "complete" and pe_status == "complete":
                    place_market_exit(obj, pe["symbol"], pe["token"], pe_qty)
                    active_leg, entry_price, active_qty = ce, ce_avg, ce_qty
                    send_telegram(f"⚠️ Both legs triggered simultaneously! Kept CE @ {entry_price}, Market-Exited PE.")
                    break
                elif ce_status == "complete":
                    cancel_order(obj, pe_order_id, "STOPLOSS")
                    active_leg, entry_price, active_qty = ce, ce_avg, ce_qty
                    send_telegram(f"✅ CE Executed @ {entry_price}. PE Cancelled.")
                    break
                elif pe_status == "complete":
                    cancel_order(obj, ce_order_id, "STOPLOSS")
                    active_leg, entry_price, active_qty = pe, pe_avg, pe_qty
                    send_telegram(f"✅ PE Executed @ {entry_price}. CE Cancelled.")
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

    sl_price = round_tick(entry_price * 0.9)
    tgt_price = round_tick(entry_price * 1.2)

    sl_order_id = place_sl_limit_order(
        obj, active_leg["symbol"], active_leg["token"], "SELL", active_qty, sl_price, sl_price - SL_LIMIT_BUFFER
    )
    send_telegram(f"🛡 Broker SL set @ {sl_price} | 🎯 Virtual Target set @ {tgt_price}")

    while True:
        now = now_ist().time()
        ltp = get_ltp_safe(obj, active_leg["symbol"], active_leg["token"])

        if now >= dt.time(15, 8):
            cancel_order(obj, sl_order_id, "STOPLOSS")
            place_market_exit(obj, active_leg["symbol"], active_leg["token"], active_qty)
            exit_p = ltp if ltp is not None else entry_price
            pnl = (exit_p - entry_price) * active_qty
            log_trade(session_name, active_leg["symbol"], active_qty, entry_price, exit_p, pnl, "3:08 PM Exit")
            send_telegram(f"⏰ 3:08 PM Auto Exit @ {exit_p} | Est P&L: ₹{pnl:.2f}")
            return True

        if PAPER_MODE:
            if ltp is not None:
                if ltp >= tgt_price:
                    pnl = (tgt_price - entry_price) * active_qty
                    log_trade(session_name, active_leg["symbol"], active_qty, entry_price, tgt_price, pnl, "Target Hit")
                    send_telegram(f"🎯 [PAPER] TARGET HIT @ {tgt_price} | P&L: +₹{pnl:.2f}")
                    return True
                elif ltp <= sl_price:
                    pnl = (sl_price - entry_price) * active_qty
                    log_trade(session_name, active_leg["symbol"], active_qty, entry_price, sl_price, pnl, "SL Hit")
                    send_telegram(f"🛑 [PAPER] SL HIT @ {sl_price} | P&L: ₹{pnl:.2f}")
                    return True
        else:
            orders = fetch_order_book_safe(obj)
            sl_stat, sl_avg = parse_order_status(orders, sl_order_id)

            if sl_stat == "complete":
                pnl = (sl_avg - entry_price) * active_qty
                log_trade(session_name, active_leg["symbol"], active_qty, entry_price, sl_avg, pnl, "SL Hit")
                send_telegram(f"🛑 SL HIT on {active_leg['symbol']} @ {sl_avg} | P&L: ₹{pnl:.2f}")
                return True

            if sl_stat == "rejected":
                send_telegram(f"🚨 CRITICAL: SL Order REJECTED for {active_leg['symbol']}! Executing Market Exit.")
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
                    send_telegram(f"🎯 TARGET HIT on {active_leg['symbol']} @ {ltp} | Est P&L: +₹{pnl:.2f}")
                    return True

                if ltp <= (sl_price - 1.5):
                    cancel_order(obj, sl_order_id, "STOPLOSS")
                    place_market_exit(obj, active_leg["symbol"], active_leg["token"], active_qty)
                    pnl = (ltp - entry_price) * active_qty
                    log_trade(session_name, active_leg["symbol"], active_qty, entry_price, ltp, pnl, "Watchdog Exit")
                    send_telegram(f"🚨 Rule 6 Watchdog Triggered! Emergency Market Exit @ {ltp}")
                    return True

        time.sleep(1)

# ==========================================
# 5. MAIN DAILY SCHEDULER (9:20 AM & 2:00 PM)
# ==========================================
def main():
    obj = login_angel()
    scrip_master = get_scrip_master()

    send_telegram("⏳ Waiting for 9:20 AM IST setup...")
    while now_ist().time() < dt.time(9, 20):
        time.sleep(1)

    run_trade_cycle(obj, scrip_master, "9:20 AM Morning Trade")

    if now_ist().time() < dt.time(14, 0):
        send_telegram("⏳ Morning trade closed! Waiting for 2:00 PM IST setup...")
        while now_ist().time() < dt.time(14, 0):
            time.sleep(1)
        run_trade_cycle(obj, scrip_master, "2:00 PM Afternoon Trade")
    else:
        send_telegram("⏭ Rule 8: Morning trade closed after 2:00 PM. Skipping 2nd trade today.")

    send_monthly_summary()
    send_telegram("🏁 Trading day complete. Shutting down until tomorrow.")

if __name__ == "__main__":
    main()
  
