import os
import re
from datetime import datetime, timezone
import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import matplotlib.pyplot as plt

TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
TREASURY_CHANNEL_ID = os.environ.get("TREASURY_CHANNEL_ID", "").strip()

EXCEL_FILENAME = "US_Treasury_10Y_2Y_Tracker.xlsx"
CHART_FILENAME = "treasury_10y_2y_chart.png"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/html, */*;q=0.8",
}


def _parse_float(value) -> float | None:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        num = float(value)
        return num if 0 < num < 50 else None
    text = str(value).strip().replace("%", "").replace(",", "")
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    if not match:
        return None
    num = float(match.group(0))
    return num if 0 < num < 50 else None


def fetch_cnbc_yield(symbol: str) -> float | None:
    """دریافت بازده لحظه‌ای US10Y یا US2Y از CNBC (ابتدا JSON API و سپس HTML)."""
    quote_url = f"https://quote.cnbc.com/quote-html-webservice/restQuote/symbolType/symbol?symbols={symbol}&requestMethod=itv&noCache=1&partnerId=2&fund=1&exthrs=1&output=json&events=1"
    try:
        resp = requests.get(quote_url, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        data = resp.json()
        quotes = (
            data.get("FormattedQuoteResult", {})
            .get("FormattedQuote", [])
        )
        if isinstance(quotes, dict):
            quotes = [quotes]
        for q in quotes:
            for key in ("last", "last_price", "price", "previous_day_closing"):
                val = _parse_float(q.get(key))
                if val is not None:
                    return val
    except Exception:
        pass

    page_url = f"https://www.cnbc.com/quotes/{symbol}"
    try:
        resp = requests.get(page_url, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        for selector in [
            "span.QuoteStrip-lastPrice",
            "[data-testid='last-price']",
            ".QuoteStrip-lastTimeAndPrice span",
        ]:
            el = soup.select_one(selector)
            if el:
                val = _parse_float(el.get_text(" ", strip=True))
                if val is not None:
                    return val
    except Exception:
        pass

    return None


def fetch_stooq_yield(symbol: str) -> float | None:
    """منبع پشتیبان دریافت بازده اوراق خزانه آمریکا از Stooq."""
    stooq_map = {
        "US10Y": "10usy.b",
        "US2Y": "2usy.b",
    }
    stooq_sym = stooq_map.get(symbol.upper())
    if not stooq_sym:
        return None

    url = f"https://stooq.com/q/l/?s={stooq_sym}&f=sd2t2ohlcv&h&e=csv"
    try:
        resp = requests.get(url, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        lines = [line.strip() for line in resp.text.splitlines() if line.strip()]
        if len(lines) >= 2:
            parts = lines[1].split(",")
            # فرمت معمول: Symbol,Date,Time,Open,High,Low,Close,Volume
            for idx in (6, 4, 3):
                if idx < len(parts):
                    val = _parse_float(parts[idx])
                    if val is not None:
                        return val
    except Exception:
        pass

    return None


def get_treasury_yields() -> tuple[float, float, str]:
    """دریافت نرخ‌های US10Y و US2Y همراه با نام منبع."""
    us10y = fetch_cnbc_yield("US10Y")
    us2y = fetch_cnbc_yield("US2Y")
    source = "CNBC"

    if us10y is None:
        us10y = fetch_stooq_yield("US10Y")
        source = "CNBC/Stooq"
    if us2y is None:
        us2y = fetch_stooq_yield("US2Y")
        source = "CNBC/Stooq"

    if us10y is None or us2y is None:
        raise RuntimeError(f"امکان دریافت نرخ‌ها وجود نداشت (US10Y={us10y}, US2Y={us2y}).")

    return round(us10y, 4), round(us2y, 4), source


def ensure_workbook(path: str) -> openpyxl.Workbook:
    """باز کردن فایل اکسل موجود یا ساخت ساختار استاندارد در صورت نبودن."""
    if os.path.exists(path):
        wb = openpyxl.load_workbook(path)
        ws = wb.active
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "US10Y_US2Y"
        headers = [
            "Timestamp (UTC)",
            "Date (UTC)",
            "US10Y (%)",
            "US2Y (%)",
            "Spread 10Y-2Y (%)",
            "Ratio 10Y/2Y",
            "Curve Status",
            "Source",
        ]
        ws.append(headers)
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        wb.save(path)

    return wb


def update_excel(
    path: str,
    now_utc: datetime,
    us10y: float,
    us2y: float,
    source: str,
) -> tuple[float, float, str, bool]:
    """ثبت رکورد جدید بدون ایجاد ردیف تکراری یکسان و بازگرداندن (spread, ratio, status, added)."""
    wb = ensure_workbook(path)
    ws = wb.active

    spread = round(us10y - us2y, 4)
    ratio = round(us10y / us2y, 4) if us2y != 0 else 0.0
    if spread > 0.05:
        status = "Normal (Positive)"
    elif spread < -0.05:
        status = "Inverted (Negative)"
    else:
        status = "Flat / Near Zero"

    ts_str = now_utc.strftime("%Y-%m-%d %H:%M:%S")
    date_str = now_utc.strftime("%Y-%m-%d")

    is_duplicate = False
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or len(row) < 6:
            continue
        prev_date = str(row[1] or "").strip()
        prev_10y = _parse_float(row[2])
        prev_2y = _parse_float(row[3])
        prev_spread = _parse_float(row[4])
        if (
            prev_date == date_str
            and prev_10y is not None
            and prev_2y is not None
            and prev_spread is not None
            and abs(prev_10y - us10y) < 1e-6
            and abs(prev_2y - us2y) < 1e-6
            and abs(prev_spread - spread) < 1e-6
        ):
            is_duplicate = True
            break

    if not is_duplicate:
        ws.append([ts_str, date_str, us10y, us2y, spread, ratio, status, source])
        wb.save(path)

    return spread, ratio, status, (not is_duplicate)


def generate_chart(path: str, output_img: str) -> str | None:
    """تولید نمودار روند US10Y، US2Y و Spread 10Y-2Y از داده‌های اکسل."""
    if not os.path.exists(path):
        return None

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active

    labels = []
    y10_vals = []
    y2_vals = []
    spread_vals = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or len(row) < 5:
            continue
        ts = str(row[0] or "")[:16]
        v10 = _parse_float(row[2])
        v2 = _parse_float(row[3])
        sp = _parse_float(row[4])
        if v10 is not None and v2 is not None and sp is not None:
            labels.append(ts)
            y10_vals.append(v10)
            y2_vals.append(v2)
            spread_vals.append(sp)

    if not labels:
        return None

    # نمایش حداکثر ۳۰ نقطه آخر برای خوانایی بهتر
    labels = labels[-30:]
    y10_vals = y10_vals[-30:]
    y2_vals = y2_vals[-30:]
    spread_vals = spread_vals[-30:]

    plt.figure(figsize=(10, 5.5))
    plt.plot(labels, y10_vals, marker="o", linewidth=2, label="US 10Y (%)")
    plt.plot(labels, y2_vals, marker="s", linewidth=2, label="US 2Y (%)")
    plt.plot(labels, spread_vals, marker="^", linestyle="--", linewidth=2, label="Spread 10Y-2Y (%)")
    plt.axhline(0, color="gray", linestyle=":", linewidth=1)

    plt.title("U.S. Treasury Yields (10Y vs 2Y) & Spread")
    plt.xlabel("Timestamp (UTC)")
    plt.ylabel("Yield / Spread (%)")
    plt.xticks(rotation=35, ha="right", fontsize=8)
    plt.grid(True, alpha=0.3)
    plt.legend()
    plt.tight_layout()
    plt.savefig(output_img, dpi=150)
    plt.close()
    return output_img


def send_telegram_message(text: str) -> None:
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id": TREASURY_CHANNEL_ID,
        "text": text,
    }
    resp = requests.post(url, json=payload, timeout=20)
    resp.raise_for_status()


def send_telegram_photo(photo_path: str, caption: str = "") -> None:
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto"
    with open(photo_path, "rb") as f:
        resp = requests.post(
            url,
            data={"chat_id": TREASURY_CHANNEL_ID, "caption": caption},
            files={"photo": f},
            timeout=30,
        )
    resp.raise_for_status()


def send_telegram_document(doc_path: str, caption: str = "") -> None:
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    with open(doc_path, "rb") as f:
        resp = requests.post(
            url,
            data={"chat_id": TREASURY_CHANNEL_ID, "caption": caption},
            files={"document": f},
            timeout=30,
        )
    resp.raise_for_status()


def main() -> None:
    if not TELEGRAM_BOT_TOKEN or not TREASURY_CHANNEL_ID:
        raise ValueError("متغیرهای TELEGRAM_BOT_TOKEN یا TREASURY_CHANNEL_ID تنظیم نشده‌اند.")

    now_utc = datetime.now(timezone.utc)
    us10y, us2y, source = get_treasury_yields()
    spread, ratio, status, added = update_excel(EXCEL_FILENAME, now_utc, us10y, us2y, source)
    chart_path = generate_chart(EXCEL_FILENAME, CHART_FILENAME)

    log_note = "ثبت جدید در اکسل انجام شد" if added else "مقدار مشابه امروز از قبل ثبت شده بود"
    report_text = (
        "📊 گزارش بازده اوراق خزانه آمریکا (US10Y / US2Y)\n\n"
        f"• US 10Y: {us10y:.4f}%\n"
        f"• US 2Y: {us2y:.4f}%\n"
        f"• Spread (10Y - 2Y): {spread:+.4f}%\n"
        f"• Ratio (10Y / 2Y): {ratio:.4f}\n"
        f"• وضعیت منحنی: {status}\n"
        f"• منبع داده: {source}\n"
        f"• وضعیت ثبت: {log_note}\n"
        f"• زمان (UTC): {now_utc.strftime('%Y-%m-%d %H:%M')}"
    )

    send_telegram_message(report_text)

    if chart_path and os.path.exists(chart_path):
        send_telegram_photo(chart_path, caption="نمودار روند US10Y، US2Y و Spread")

    if os.path.exists(EXCEL_FILENAME):
        send_telegram_document(EXCEL_FILENAME, caption="فایل به‌روزرسانی‌شده US Treasury Tracker")


if __name__ == "__main__":
    main()
