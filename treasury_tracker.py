import os
import re
from datetime import datetime, timezone
import requests
from bs4 import BeautifulSoup
import openpyxl
import matplotlib.pyplot as plt

TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
# آیدی کانال تلگرام جدید (عدد منفی مثل -1001234567890) از طریق GitHub Secrets خوانده می‌شود
TREASURY_CHANNEL_ID = os.environ.get("TREASURY_CHANNEL_ID", "").strip()

EXCEL_FILE = "US_Treasury_10Y_2Y_Tracker.xlsx"
CHART_FILE = "us10y_us2y_trend.png"

HEADERS = {
"User-Agent": (
"Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
"AppleWebKit/537.36 (KHTML, like Gecko) "
"Chrome/124.0.0.0 Safari/537.36"
),
"Accept-Language": "en-US,en;q=0.9",
}

def fetch_cnbc_yield(symbol: str) -> float:
"""دریافت بازده لحظه‌ای US10Y یا US2Y از CNBC (ابتدا JSON API و سپس HTML)."""
api_url = (
f"https://quote.cnbc.com/quote-html-webservice/restQuote/symbolType/symbol"
f"?symbols={symbol}&output=json"
)
try:
resp = requests.get(api_url, headers=HEADERS, timeout=20)
if resp.status_code == 200:
data = resp.json()
quotes = data.get("FormattedQuoteResult", {}).get("FormattedQuote", [])
if quotes:
last_str = str(quotes[0].get("last", "")).replace("%", "").strip()
if last_str:
return float(last_str)
except Exception as exc:
print(f"[Warn] JSON API failed for {symbol}: {exc}")

# روش پشتیبان از صفحه وب CNBC
web_url = f"https://www.cnbc.com/quotes/{symbol}"
resp = requests.get(web_url, headers=HEADERS, timeout=20)
resp.raise_for_status()
soup = BeautifulSoup(resp.text, "html.parser")
span = soup.find("span", class_="QuoteStrip-lastPrice")
if span:
cleaned = re.sub(r"[^\d.]", "", span.get_text(strip=True))
if cleaned:
return float(cleaned)

raise ValueError(f"Could not extract yield value for {symbol}")

def update_treasury_workbook(filepath: str):
y10_pct = fetch_cnbc_yield("US10Y") # مثلا 4.250
y2_pct = fetch_cnbc_yield("US2Y") # مثلا 3.850

y10_dec = y10_pct / 100.0
y2_dec = y2_pct / 100.0
ratio = y10_pct / y2_pct if y2_pct > 0 else 0.0
spread_pct = y10_pct - y2_pct

wb = openpyxl.load_workbook(filepath)
ws = wb["Yield_Tracker"]

now_utc = datetime.now(timezone.utc)
stamp_str = now_utc.strftime("%Y-%m-%d %H:%M")

# پیدا کردن آخرین سطر دارای داده در جدول (از ردیف 10 به بعد)
last_row = 9
for r in range(10, ws.max_row + 1):
val = ws.cell(r, 2).value
if val is not None and str(val).strip() != "":
last_row = r

new_r = last_row + 1
ws.cell(new_r, 2).value = stamp_str
ws.cell(new_r, 3).value = round(y10_dec, 6)
ws.cell(new_r, 4).value = round(y2_dec, 6)
ws.cell(new_r, 5).value = f"=IF(D{new_r}>0,C{new_r}/D{new_r},0)"
ws.cell(new_r, 6).value = f"=C{new_r}-D{new_r}"
ws.cell(new_r, 7).value = (
f'=IF(E{new_r}>1,"Normal (>1.00)",IF(E{new_r}=1,"Flat (=1.00)","Inverted (<1.00)"))'
)
ws.cell(new_r, 8).value = "Auto-Log (CNBC US10Y & US2Y)"

if "tbl_Yield_Series" in ws.tables:
ws.tables["tbl_Yield_Series"].ref = f"B9:H{new_r}"

# استخراج تاریخچه برای رسم نمودار
timestamps, ratios, spreads = [], [], []
for r in range(10, new_r + 1):
ts_v = str(ws.cell(r, 2).value or "").strip()
v10 = ws.cell(r, 3).value
v2 = ws.cell(r, 4).value
if ts_v and isinstance(v10, (int, float)) and isinstance(v2, (int, float)) and v2 > 0:
timestamps.append(ts_v)
ratios.append(float(v10) / float(v2))
spreads.append((float(v10) - float(v2)) * 100.0)

wb.save(filepath)

return {
"timestamp": stamp_str,
"us10y": y10_pct,
"us2y": y2_pct,
"ratio": ratio,
"spread": spread_pct,
"timestamps": timestamps,
"ratios": ratios,
"spreads": spreads,
}

def build_chart(summary: dict, out_png: str) -> bool:
if not summary["timestamps"]:
return False

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9, 6), sharex=True)
x_idx = range(len(summary["timestamps"]))

ax1.plot(x_idx, summary["ratios"], marker="o", linewidth=2, color="#1B365D", label="Ratio (US10Y / US2Y)")
ax1.axhline(1.0, color="#DC2626", linestyle="--", linewidth=1.3, label="Inversion Threshold (1.00)")
ax1.set_ylabel("Ratio (10Y / 2Y)")
ax1.set_title("U.S. Treasury Yield Curve: 10Y/2Y Ratio & Spread")
ax1.grid(True, linestyle=":", alpha=0.6)
ax1.legend(loc="best")

ax2.plot(x_idx, summary["spreads"], marker="s", linewidth=2, color="#0D9488", label="Spread (10Y - 2Y %)")
ax2.axhline(0.0, color="#64748B", linestyle="--", linewidth=1.2, label="Zero Spread (0.00%)")
ax2.set_ylabel("Spread (%)")
ax2.set_xticks(list(x_idx))
ax2.set_xticklabels(summary["timestamps"], rotation=30, ha="right", fontsize=8)
ax2.grid(True, linestyle=":", alpha=0.6)
ax2.legend(loc="best")

plt.tight_layout()
plt.savefig(out_png, dpi=150)
plt.close(fig)
return True

def send_telegram(summary: dict, excel_path: str, chart_path: str):
if not TELEGRAM_BOT_TOKEN or not TREASURY_CHANNEL_ID:
print("[Info] Missing TELEGRAM_BOT_TOKEN or TREASURY_CHANNEL_ID.")
return

regime = (
"🟢 نرمال (Normal > 1.00)"
if summary["ratio"] > 1.0
else ("🟡 تخت (Flat = 1.00)" if summary["ratio"] == 1.0 else "🔴 معکوس (Inverted < 1.00)")
)

msg = (
f"🇺🇸 گزارش بازده اوراق خزانه آمریکا (US10Y / US2Y)\n"
f"🕒 زمان ثبت (UTC): {summary['timestamp']}\n\n"
f"📈 بازده ۱۰ ساله (US10Y): {summary['us10y']:.3f}%\n"
f"📉 بازده ۲ ساله (US2Y): {summary['us2y']:.3f}%\n\n"
f"⚖️ نسبت (10Y / 2Y):{summary['ratio']:.3f}\n"
f"📐 اختلاف بازده (10Y - 2Y):{summary['spread']:+.3f}%\n"
f"🧭 وضعیت منحنی بازده: {regime}"
)

requests.post(
f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage",
json={"chat_id": TREASURY_CHANNEL_ID, "text": msg, "parse_mode": "Markdown"},
timeout=20,
)

if os.path.exists(chart_path):
with open(chart_path, "rb") as img_f:
requests.post(
f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto",
data={"chat_id": TREASURY_CHANNEL_ID, "caption": "📊 نمودار روند نسبت 10Y/2Y و اختلاف بازده"},
files={"photo": img_f},
timeout=30,
)

if os.path.exists(excel_path):
with open(excel_path, "rb") as xl_f:
requests.post(
f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument",
data={"chat_id": TREASURY_CHANNEL_ID, "caption": "📁 فایل اکسل به‌روزشده اوراق خزانه"},
files={"document": xl_f},
timeout=30,
)

if name == "main":
res = update_treasury_workbook(EXCEL_FILE)
has_chart = build_chart(res, CHART_FILE)
send_telegram(res, EXCEL_FILE, CHART_FILE if has_chart else "")
print("Done:", res["timestamp"], f"Ratio={res['ratio']:.3f}")
