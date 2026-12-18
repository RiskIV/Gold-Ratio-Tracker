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


def _is_valid_date_str(val) -> bool:
    if not val:
        return False
    s = str(val).strip()
    return bool(re.match(r"^\d{4}-\d{2}-\d{2}", s))


def fetch_cnbc_yield(symbol: str) -> float | None:
    """دریافت بازده لحظه‌ای US10Y یا US2Y از CNBC (ابتدا JSON API و سپس HTML)."""
    quote_url = (
        f"https://quote.cnbc.com/quote-html-webservice/restQuote/symbolType/symbol"
        f"?symbols={symbol}&requestMethod=itv&noCache=1&partnerId=2&fund=1&exthrs=1&output=json&events=1"
    )
    try:
        resp = requests.get(quote_url, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        data = resp.json()
        quotes = data.get("FormattedQuoteResult", {}).get("FormattedQuote", [])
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


def interpret_ratio_10y_2y(ratio: float, spread: float) -> dict:
    """تحلیل وضعیت نسبت 10Y/2Y و تولید متن هشدار در صورت زیر ۱ بودن."""
    if ratio < 1.0:
        return {
            "is_below_one": True,
            "badge": "🔴 هشدار انقباض و رکود آتی",
            "curve_status": f"Inverted / Contraction Warning (Ratio < 1 | Spread {spread:+.4f}%)",
            "analysis": (
                "🔴 **هشدار انقباض و رکود آتی:** نسبت 10Y/2Y به زیر ۱.۰۰ رسیده است "
                "(بازده کوتاه‌مدت ۲ ساله بالاتر از بازده بلندمدت ۱۰ ساله قرار دارد). "
                "این وضعیت نشانه تشدید انقباض پولی/اعتباری و ریسک بالای رکود اقتصادی در افق آتی است."
            ),
        }
    elif ratio < 1.03:
        return {
            "is_below_one": False,
            "badge": "🟡 نزدیک به آستانه هشدار (حالت خنثی/مسطح)",
            "curve_status": f"Near Inversion / Flat (Spread {spread:+.4f}%)",
            "analysis": (
                "🟡 **وضعیت حساس (نزدیک به ۱.۰۰):** نسبت 10Y/2Y بالاتر از ۱ است اما فاصله ایمنی محدودی دارد. "
                "نیاز به پایش دقیق تغییرات بازده ۲ ساله و ۱۰ ساله وجود دارد."
            ),
        }
    else:
        return {
            "is_below_one": False,
            "badge": "🟢 عادی / بدون هشدار رکود",
            "curve_status": f"Normal Expansion (Spread {spread:+.4f}%)",
            "analysis": (
                "🟢 **وضعیت عادی:** نسبت 10Y/2Y بالاتر از ۱.۰۰ قرار دارد و بازده بلندمدت بالاتر از کوتاه‌مدت است؛ "
                "سیگنال معکوس‌شدگی منحنی بازده فعال نیست."
            ),
        }


def ensure_workbook(path: str) -> openpyxl.Workbook:
    """باز کردن فایل اکسل موجود یا ساخت ساختار استاندارد در صورت نبودن."""
    if os.path.exists(path):
        wb = openpyxl.load_workbook(path)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Treasury_Dashboard"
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
    ws = wb["Treasury_Dashboard"] if "Treasury_Dashboard" in wb.sheetnames else wb.active

    spread = round(us10y - us2y, 4)
    ratio = round(us10y / us2y, 4) if us2y != 0 else 0.0
    interp = interpret_ratio_10y_2y(ratio, spread)
    status = interp["curve_status"]

    ts_str = now_utc.strftime("%Y-%m-%d %H:%M:%S")
    date_str = now_utc.strftime("%Y-%m-%d")

    is_duplicate = False
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or len(row) < 5 or not _is_valid_date_str(row[0]):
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
    """تولید نمودار زوم‌شده نسبت 10Y/2Y و بازده‌ها فقط از ردیف‌های داده‌ای معتبر."""
    if not os.path.exists(path):
        return None

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Treasury_Dashboard"] if "Treasury_Dashboard" in wb.sheetnames else wb.active

    labels = []
    y10_vals = []
    y2_vals = []
    ratio_vals = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or len(row) < 4:
            continue
        if not _is_valid_date_str(row[0]):
            continue

        ts = str(row[0]).strip()[:16]
        v10 = _parse_float(row[2])
        v2 = _parse_float(row[3])

        if v10 is None or v2 is None or v2 == 0:
            continue

        # محاسبه مستقیم نسبت 10Y / 2Y بدون وابستگی به متن ستون وضعیت
        rt = round(v10 / v2, 4)

        labels.append(ts)
        y10_vals.append(v10)
        y2_vals.append(v2)
        ratio_vals.append(rt)

    if not labels:
        return None

    labels = labels[-30:]
    y10_vals = y10_vals[-30:]
    y2_vals = y2_vals[-30:]
    ratio_vals = ratio_vals[-30:]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(10, 7.5), sharex=True)

    # پنل بالا: نسبت 10Y/2Y با زوم هوشمند روی بازه واقعی تغییرات
    ax1.plot(labels, ratio_vals, marker="o", markersize=4, color="#1D4ED8", linewidth=2, label="Ratio 10Y / 2Y")

    r_min, r_max = min(ratio_vals), max(ratio_vals)
    r_pad = max((r_max - r_min) * 0.25, 0.005)
    y1_low, y1_high = r_min - r_pad, r_max + r_pad
    if y1_low <= 1.0 <= y1_high:
        ax1.axhline(1.0, color="#D92D20", linestyle="--", linewidth=1.6, label="Threshold = 1.00")
    ax1.set_ylim(y1_low, y1_high)
    ax1.yaxis.set_major_formatter(plt.FormatStrFormatter("%.4f"))

    red_x = [lbl for lbl, r in zip(labels, ratio_vals) if r < 1.0]
    red_y = [r for r in ratio_vals if r < 1.0]
    if red_x:
        ax1.scatter(red_x, red_y, color="#D92D20", s=55, zorder=5, label="Below 1.00 (Red Alert)")

    ax1.annotate(
        f"{ratio_vals[-1]:.4f}",
        xy=(len(labels) - 1, ratio_vals[-1]),
        xytext=(0, 8),
        textcoords="offset points",
        ha="center",
        fontsize=8.5,
        fontweight="bold",
        color="#D92D20" if ratio_vals[-1] < 1.0 else "#1D4ED8",
    )

    ax1.set_title("U.S. Treasury 10Y/2Y Ratio (Zoomed) & Yields")
    ax1.set_ylabel("Ratio (10Y / 2Y)")
    ax1.grid(True, alpha=0.3)
    ax1.legend(loc="best", fontsize=8)

    # پنل پایین: بازده 10 ساله و 2 ساله با زوم روی بازه واقعی نرخ‌ها
    ax2.plot(labels, y10_vals, marker="o", markersize=4, linewidth=1.8, label="US 10Y (%)")
    ax2.plot(labels, y2_vals, marker="s", markersize=4, linewidth=1.8, label="US 2Y (%)")

    y_all = y10_vals + y2_vals
    y_min, y_max = min(y_all), max(y_all)
    y_pad = max((y_max - y_min) * 0.25, 0.03)
    ax2.set_ylim(y_min - y_pad, y_max + y_pad)
    ax2.yaxis.set_major_formatter(plt.FormatStrFormatter("%.2f%%"))

    ax2.set_xlabel("Timestamp (UTC)")
    ax2.set_ylabel("Yield (%)")
    ax2.grid(True, alpha=0.3)
    ax2.legend(loc="best", fontsize=8)

    plt.xticks(rotation=35, ha="right", fontsize=8)
    plt.tight_layout()
    plt.savefig(output_img, dpi=150)
    plt.close()
    return output_img


def send_telegram_message(text: str) -> None:
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id": TREASURY_CHANNEL_ID,
        "text": text,
        "parse_mode": "Markdown",
    }
    resp = requests.post(url, json=payload, timeout=20)
    if resp.status_code != 200:
        fallback_payload = {
            "chat_id": TREASURY_CHANNEL_ID,
            "text": text.replace("*", ""),
        }
        resp = requests.post(url, json=fallback_payload, timeout=20)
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
    interp = interpret_ratio_10y_2y(ratio, spread)
    chart_path = generate_chart(EXCEL_FILENAME, CHART_FILENAME)

    log_note = "ثبت جدید در اکسل انجام شد" if added else "مقدار مشابه امروز از قبل ثبت شده بود"
    report_text = (
        "📊 *گزارش بازده اوراق خزانه آمریکا (US10Y / US2Y)*\n\n"
        f"• US 10Y: `{us10y:.4f}%`\n"
        f"• US 2Y: `{us2y:.4f}%`\n"
        f"• Spread (10Y - 2Y): `{spread:+.4f}%`\n"
        f"• Ratio (10Y / 2Y): `{ratio:.4f}`\n"
        f"• وضعیت شاخص: {interp['badge']}\n"
        f"• منبع داده: `{source}`\n"
        f"• وضعیت ثبت: {log_note}\n"
        f"• زمان (UTC): `{now_utc.strftime('%Y-%m-%d %H:%M')}`\n\n"
        f"*تفسیر شاخص:*\n{interp['analysis']}"
    )

    send_telegram_message(report_text)

    if chart_path and os.path.exists(chart_path):
        photo_caption = (
            "🔴 هشدار انقباض و رکود آتی (Ratio < 1.00)"
            if interp["is_below_one"]
            else "نمودار روند Ratio 10Y/2Y و بازده‌ها"
        )
        send_telegram_photo(chart_path, caption=photo_caption)

    if os.path.exists(EXCEL_FILENAME):
        send_telegram_document(EXCEL_FILENAME, caption="فایل به‌روزرسانی‌شده US Treasury Tracker")


if __name__ == "__main__":
    main()
