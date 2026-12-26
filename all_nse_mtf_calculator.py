import os
import streamlit as st
import pandas as pd
import yfinance as yf

st.set_page_config(page_title="All-NSE MTF & MIS Calculator", page_icon="🧮", layout="wide")

MARGIN_FILE = "Zerodha_Dhan Margin Calculator.xlsx"

@st.cache_data(ttl=3600)
def load_all_nse_margins():
    dhan_margins = {}
    zerodha_margins = {}
    all_symbols = set()

    if not os.path.exists(MARGIN_FILE):
        return [], {}, {}

    xl_margin = pd.ExcelFile(MARGIN_FILE)
    for s in xl_margin.sheet_names:
        raw_df = pd.read_excel(xl_margin, sheet_name=s, header=None, dtype=str)
        for idx, row in raw_df.iterrows():
            vals = [str(x).strip() if pd.notna(x) else "" for x in row.tolist()]

            # Dhan MTF Margin वाचणे
            if "Symbol / Scrip Name" in vals and "Margin Requirement User's Funds (in %)" in vals:
                sym_i = vals.index("Symbol / Scrip Name")
                mar_i = vals.index("Margin Requirement User's Funds (in %)")
                for _, r in raw_df.iloc[idx + 1:].iterrows():
                    r_vals = [str(x).strip() if pd.notna(x) else "" for x in r.tolist()]
                    if len(r_vals) > max(sym_i, mar_i) and r_vals[sym_i]:
                        sym = r_vals[sym_i].upper().replace("-EQ", "").strip()
                        try:
                            m_val = float(r_vals[mar_i])
                            if sym not in dhan_margins:
                                dhan_margins[sym] = m_val
                                all_symbols.add(sym)
                        except ValueError:
                            pass

            # Zerodha MTF Margin वाचणे
            elif "tradingsymbol" in vals and "margin" in vals:
                sym_i = vals.index("tradingsymbol")
                mar_i = vals.index("margin")
                for _, r in raw_df.iloc[idx + 1:].iterrows():
                    r_vals = [str(x).strip() if pd.notna(x) else "" for x in r.tolist()]
                    if len(r_vals) > max(sym_i, mar_i) and r_vals[sym_i]:
                        sym = r_vals[sym_i].upper().replace("-EQ", "").strip()
                        try:
                            m_val = float(r_vals[mar_i])
                            zerodha_margins[sym] = m_val
                            all_symbols.add(sym)
                        except ValueError:
                            pass

    return sorted(list(all_symbols)), dhan_margins, zerodha_margins

@st.cache_data(ttl=300)
def get_live_stock_info(symbol):
    """निवडलेल्या शेअरचे पूर्ण नाव आणि लाइव्ह भाव (CMP) आणणे"""
    try:
        ticker = yf.Ticker(f"{symbol}.NS")
        hist = ticker.history(period="2d")
        cmp_val = round(float(hist["Close"].iloc[-1]), 2) if not hist.empty else 0.0
        info = ticker.info or {}
        comp_name = info.get("longName") or info.get("shortName") or symbol
        sector = info.get("sector") or info.get("industry") or "NSE Equity"
        return cmp_val, comp_name, sector
    except Exception:
        return 0.0, symbol, "NSE Equity"

# ================= UI Layout =================
st.title("🧮 All-NSE MTF (Swing) & MIS (Intraday) पोझिशन सायझिंग कॅल्क्युलेटर")
st.caption("Nifty 500 बाहेरील सर्व स्मॉलकॅप, मिडकॅप आणि इतर NSE शेअर्ससाठी खास कॅल्क्युलेटर")

symbols, dhan_mar, zerodha_mar = load_all_nse_margins()

if not symbols:
    st.error(f"⚠️ '{MARGIN_FILE}' फाईल सापडली नाही! कृपया ती तुमच्या GitHub रिपॉझिटरीमध्ये ठेवा.")
    st.stop()

col1, col2 = st.columns(2)
with col1:
    broker = st.selectbox("ब्रोकर निवडा (Broker)", ["Dhan", "Zerodha"])
with col2:
    product = st.selectbox("प्रॉडक्ट प्रकार (Product)", ["MTF Swing", "MIS Intraday"])

# शेअर निवडणे किंवा स्वतः टाईप करणे
c_sym1, c_sym2 = st.columns([3, 1])
with c_sym1:
    selected_sym = st.selectbox(
        f"🔍 सर्व NSE शेअर्समधून निवडा ({len(symbols)} शेअर्स उपलब्ध)",
        options=symbols,
        index=symbols.index("CDSL") if "CDSL" in symbols else 0
    )
with c_sym2:
    custom_sym = st.text_input("किंवा नवीन NSE Symbol टाईप करा", value="").strip().upper()

active_sym = custom_sym if custom_sym else selected_sym
live_cmp, comp_name, sector = get_live_stock_info(active_sym)

# लागू मार्जिन % ठरवणे
if product == "MIS Intraday":
    req_margin_pct = 20.0
    d_m_pct, z_m_pct = 20.0, 20.0
else:
    d_m_pct = dhan_mar.get(active_sym, 35.0)     # नसल्यास सुरक्षित 35% गृहीत धरणे
    z_m_pct = zerodha_mar.get(active_sym, 35.0)
    req_margin_pct = d_m_pct if broker == "Dhan" else z_m_pct

st.info(f"**{comp_name}** ({sector}) | **लाइव्ह भाव (Live CMP):** ₹{live_cmp:,.2f} | **Dhan MTF Margin:** {d_m_pct}% | **Zerodha MTF Margin:** {z_m_pct}%")

# इनपुट रकाने
in1, in2 = st.columns(2)
with in1:
    capital = st.number_input("तुमचे एकूण भांडवल (Capital ₹)", min_value=1000.0, value=30000.0, step=1000.0)
    default_entry = live_cmp if live_cmp > 0 else 500.0
    entry_price = st.number_input("खरेदी किंमत (Entry Price ₹)", min_value=1.0, value=float(default_entry), step=1.0)
with in2:
    risk_pct = st.number_input("प्रति ट्रेड कमाल जोखीम (Risk %)", min_value=0.1, max_value=10.0, value=2.0, step=0.5)
    stop_loss = st.number_input("स्टॉप लॉस किंमत (Stop Loss ₹)", min_value=0.5, value=round(float(default_entry) * 0.96, 2), step=1.0)

t1, t2, t3 = st.columns(3)
with t1:
    target_1 = st.number_input("Target 1 (50% Book ₹)", min_value=1.0, value=round(float(default_entry) * 1.06, 2), step=1.0)
with t2:
    target_2 = st.number_input("Target 2 (Final ₹)", min_value=1.0, value=round(float(default_entry) * 1.12, 2), step=1.0)
with t3:
    hold_days = st.number_input("होल्डिंग दिवस (Holding Days)", min_value=0, value=10 if product == "MTF Swing" else 0, step=1)

# ================= गणितीय आकडेमोड =================
margin_frac = req_margin_pct / 100.0
leverage = round(1.0 / margin_frac, 2) if margin_frac > 0 else 1.0
buying_power = capital / margin_frac if margin_frac > 0 else capital
max_qty = int(buying_power // entry_price) if entry_price > 0 else 0

risk_per_share = abs(entry_price - stop_loss)
max_risk_rs = capital * (risk_pct / 100.0)
safe_qty = int(max_risk_rs // risk_per_share) if risk_per_share > 0 else 0
safe_qty = min(safe_qty, max_qty)  # मार्जिन मर्यादेत ठेवण्यासाठी

trade_val = safe_qty * entry_price
margin_used = trade_val * margin_frac
funded_amt = max(0.0, trade_val - margin_used) if product == "MTF Swing" else 0.0
danger_price = round(entry_price * (1 - (margin_frac * 0.5)), 2) if product == "MTF Swing" else round(entry_price * (1 - (margin_frac * 0.6)), 2)

# चार्जेस व व्याज (Dhan vs Zerodha)
def calc_charges(b_name, qty, ent, tgt, f_amt, days, prod):
    if qty == 0:
        return 0.0
    t_val = qty * ent
    s_val = qty * tgt
    if prod == "MTF Swing":
        brok = (min(20.0, t_val * 0.0003) + min(20.0, s_val * 0.0003)) if b_name == "Dhan" else (min(20.0, t_val * 0.003) + min(20.0, s_val * 0.003))
        interest = round(f_amt * (0.000342 if b_name == "Dhan" else 0.0004) * days, 2)
        dp_pledge = 14.75 + 35.40 if b_name == "Dhan" else 15.34 + 35.40
        stt_stamp = round(t_val * 0.001) + round(s_val * 0.001) + round(t_val * 0.00015)
    else:
        brok = min(20.0, t_val * 0.0003) + min(20.0, s_val * 0.0003)
        interest = 0.0
        dp_pledge = 0.0
        stt_stamp = round(s_val * 0.00025) + round(t_val * 0.00003)

    exch_gst = round(((t_val + s_val) * 0.0000317 + brok) * 1.18 - brok, 2)
    return round(brok + interest + dp_pledge + stt_stamp + exch_gst, 2)

dhan_chg = calc_charges("Dhan", safe_qty, entry_price, target_2, funded_amt, hold_days, product)
zerodha_chg = calc_charges("Zerodha", safe_qty, entry_price, target_2, funded_amt, hold_days, product)
active_chg = dhan_chg if broker == "Dhan" else zerodha_chg

net_profit_t2 = ((target_2 - entry_price) * safe_qty) - active_chg if safe_qty > 0 else 0.0
net_loss_sl = ((stop_loss - entry_price) * safe_qty) - active_chg if safe_qty > 0 else 0.0
breakeven = entry_price + (active_chg / safe_qty) if safe_qty > 0 else entry_price

st.divider()
st.subheader(f"📊 {broker} ({product}) निकाल — {active_sym}")

m1, m2, m3 = st.columns(3)
m1.metric("Safe Qty (शिफारस केलेले)", f"{safe_qty} शेअर्स", f"Max Qty: {max_qty}")
m2.metric("लीव्हरेज / मार्जिन", f"{leverage}x", f"Margin: {req_margin_pct}%")
m3.metric("तुमचे वापरलेले भांडवल", f"₹{margin_used:,.2f}", f"खरेदी मूल्य: ₹{trade_val:,.2f}")

m4, m5, m6 = st.columns(3)
m4.metric("Target 2 निव्वळ नफा", f"₹{net_profit_t2:,.2f}", f"Target: ₹{target_2:,.2f}")
m5.metric("SL वर निव्वळ तोटा", f"₹{net_loss_sl:,.2f}", f"Breakeven: ₹{breakeven:,.2f}")
m6.metric("एकूण कर व व्याज", f"₹{active_chg:,.2f}", f"ब्रोकर फंडिंग: ₹{funded_amt:,.2f}")

if product == "MTF Swing":
    st.warning(f"🚨 **MTF Margin Call धोक्याची किंमत:** ₹{danger_price:,.2f} (या किमतीखाली शेअर गेल्यास Margin Call येऊ शकतो)")
