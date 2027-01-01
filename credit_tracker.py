import io
import os
from datetime import datetime, timezone
import matplotlib.pyplot as plt
import openpyxl
import pandas as pd
import requests

TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
CHANNEL_ID = (
    os.environ.get("TREASURY_CHANNEL_ID", "").strip()
    or os.environ.get("TELEGRAM_CHAT_ID", "").strip()
)

SEED_CSV = "data/credit_history_seed.csv"
EXCEL_FILE = "Credit_Risk_OAS_CCC_SOFR_Tracker.xlsx"
CHART_FILE = "credit_radar_chart.png"

HEADERS = {"User-Agent": "Mozilla/5.0 (CreditTrackerBot/1.0)"}

SERIES = {
    "BAMLH0A0HYM2": "https://fred.stlouisfed.org/graph/fredgraph.csv?id=BAMLH0A0HYM2",
    "BAMLH0A3HYC": "https://fred.stlouisfed.org/graph/fredgraph.csv?id=BAMLH0A3HYC",
    "SOFR": "https://fred.stlouisfed.org/graph/fredgraph.csv?id=SOFR",
}


def fetch_fred_series(series_id: str, url: str) -> pd.Series:
    try:
        resp = requests.get(url, headers=HEADERS, timeout=30)
        resp.raise_for_status()
        df = pd.read_csv(io.StringIO(resp.text))
        date_col = df.columns[0]
        val_col = df.columns[1]
        df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
        df[val_col] = pd.to_numeric(df[val_col], errors="coerce")
        df = (
            df.dropna(subset=[date_col])
            .drop_duplicates(subset=[date_col], keep="last")
        )
        s = df.set_index(date_col)[val_col].sort_index()
        s.name = series_id
        return s
    except Exception as exc:
        print(f"Warning: failed to fetch {series_id}: {exc}")
        return pd.Series(dtype="float64", name=series_id)


def load_seed_history() -> pd.DataFrame:
    if os.path.exists(SEED_CSV):
        df = pd.read_csv(SEED_CSV)
        if df.empty:
            return pd.DataFrame(columns=["Date", "BAMLH0A0HYM2", "BAMLH0A3HYC", "SOFR"])
        df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
        for col in ["BAMLH0A0HYM2", "BAMLH0A3HYC", "SOFR"]:
            df[col] = pd.to_numeric(df.get(col), errors="coerce")
        df = (
            df.dropna(subset=["Date"])
            .sort_values("Date")
            .drop_duplicates(subset=["Date"], keep="last")
        )
        return df
    return pd.DataFrame(columns=["Date", "BAMLH0A0HYM2", "BAMLH0A3HYC", "SOFR"])


def merge_hybrid_data() -> tuple[pd.DataFrame, list[str]]:
    warnings = []
    seed_df = load_seed_history()

    fetched = {}
    for code, url in SERIES.items():
        s = fetch_fred_series(code, url)
        if s.empty or s.dropna().empty:
            warnings.append(f"خطای واکشی {code}: استفاده از آخرین مقدار معتبر آرشیو")
            if not seed_df.empty and code in seed_df.columns:
                fetched[code] = seed_df.set_index("Date")[code]
            else:
                fetched[code] = pd.Series(dtype="float64")
        else:
            fetched[code] = s

        fred_df = pd.DataFrame(fetched)
    fred_df.index = pd.to_datetime(fred_df.index, errors="coerce")
    fred_df.index.name = "Date"
    fred_df = fred_df.reset_index()

    if seed_df.empty:
        combined = fred_df
    else:
        combined = pd.concat([seed_df, fred_df], ignore_index=True)


    combined = pd.concat([seed_df, fred_df], ignore_index=True)
    combined = (
        combined.dropna(subset=["Date"])
        .sort_values("Date")
        .drop_duplicates(subset=["Date"], keep="last")
        .reset_index(drop=True)
    )

    for col in ["BAMLH0A0HYM2", "BAMLH0A3HYC", "SOFR"]:
        combined[col] = pd.to_numeric(combined[col], errors="coerce").ffill()

    combined["Gap_CCC"] = combined["BAMLH0A3HYC"] - combined["BAMLH0A0HYM2"]
    combined["Ratio_CCC"] = combined["BAMLH0A3HYC"] / combined["BAMLH0A0HYM2"].replace(0, pd.NA)
    combined["HY_d20"] = combined["BAMLH0A0HYM2"].diff(20)
    combined["HY_d60"] = combined["BAMLH0A0HYM2"].diff(60)
    combined["CCC_d20"] = combined["BAMLH0A3HYC"].diff(20)
    combined["CCC_d60"] = combined["BAMLH0A3HYC"].diff(60)

    os.makedirs(os.path.dirname(SEED_CSV), exist_ok=True)
    seed_out = combined[["Date", "BAMLH0A0HYM2", "BAMLH0A3HYC", "SOFR"]].copy()
    seed_out["Date"] = seed_out["Date"].dt.strftime("%Y-%m-%d")
    seed_out.to_csv(SEED_CSV, index=False)

    return combined, warnings


def classify_regime(df: pd.DataFrame) -> tuple[str, str]:
    last = df.iloc[-1]
    hy_d20 = float(last["HY_d20"]) if pd.notna(last["HY_d20"]) else 0.0
    ccc_d20 = float(last["CCC_d20"]) if pd.notna(last["CCC_d20"]) else 0.0
    ccc_d60 = float(last["CCC_d60"]) if pd.notna(last["CCC_d60"]) else 0.0

    sofr_tail = df["SOFR"].dropna().tail(5)
    sofr_jump = float(sofr_tail.iloc[-1] - sofr_tail.iloc[0]) if len(sofr_tail) >= 2 else 0.0

    if hy_d20 > 0.75 and ccc_d20 > 2.0 and sofr_jump > 0.15:
        phase = "۳. تأیید بحران"
        sofr_status = "انحراف غیرتقویمی / فشار نقدینگی"
    elif ccc_d20 > hy_d20 and (ccc_d20 > 0.8 or ccc_d60 > 1.5):
        phase = "۲. شکنندگی مکانیکی"
        sofr_status = "نوسان / پایش تقویمی" if abs(sofr_jump) > 0.05 else "نزدیک به کریدور"
    else:
        phase = "۱. فرسایش بی‌صدا"
        sofr_status = "آرام (بررسی نویز پایان فصل/سال)"

    return phase, sofr_status


def save_excel(df: pd.DataFrame, phase: str, sofr_status: str) -> None:
    wb = openpyxl.Workbook()
    ws_dash = wb.active
    ws_dash.title = "Dashboard"

    last = df.iloc[-1]
    now_utc = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M")

    ws_dash.append(["شاخص / فیلد", "مقدار"])
    ws_dash.append(["تاریخ آخرین داده", last["Date"].strftime("%Y-%m-%d")])
    ws_dash.append(["فاز عملیاتی", phase])
    ws_dash.append(["وضعیت SOFR", sofr_status])
    ws_dash.append(["BAMLH0A0HYM2 (OAS کل %)", round(float(last["BAMLH0A0HYM2"]), 4)])
    ws_dash.append(["BAMLH0A3HYC (OAS CCC %)", round(float(last["BAMLH0A3HYC"]), 4)])
    ws_dash.append(["Gap_CCC (%)", round(float(last["Gap_CCC"]), 4)])
    ws_dash.append(["Ratio_CCC", round(float(last["Ratio_CCC"]), 4) if pd.notna(last["Ratio_CCC"]) else None])
    ws_dash.append(["SOFR (%)", round(float(last["SOFR"]), 4)])
    ws_dash.append(["به‌روزرسانی UTC", now_utc])

    ws_ts = wb.create_sheet("Time_Series")
    headers = [
        "Date", "BAMLH0A0HYM2", "BAMLH0A3HYC", "SOFR",
        "Gap_CCC", "Ratio_CCC", "HY_d20", "HY_d60", "CCC_d20", "CCC_d60"
    ]
    ws_ts.append(headers)
    for row in df.tail(1500).itertuples(index=False):
        ws_ts.append([
            row.Date.strftime("%Y-%m-%d"),
            None if pd.isna(row.BAMLH0A0HYM2) else float(row.BAMLH0A0HYM2),
            None if pd.isna(row.BAMLH0A3HYC) else float(row.BAMLH0A3HYC),
            None if pd.isna(row.SOFR) else float(row.SOFR),
            None if pd.isna(row.Gap_CCC) else float(row.Gap_CCC),
            None if pd.isna(row.Ratio_CCC) else float(row.Ratio_CCC),
            None if pd.isna(row.HY_d20) else float(row.HY_d20),
            None if pd.isna(row.HY_d60) else float(row.HY_d60),
            None if pd.isna(row.CCC_d20) else float(row.CCC_d20),
            None if pd.isna(row.CCC_d60) else float(row.CCC_d60),
        ])

    ws_meta = wb.create_sheet("Sources_Notes")
    ws_meta.append(["نکته", "توضیح"])
    ws_meta.append(["منبع ترکیبی", "CSV عمومی FRED + فایل بذر data/credit_history_seed.csv"])
    ws_meta.append(["محدودیت FRED", "پنجره غلتان ۳ ساله از آوریل ۲۰۲۶ برای OAS؛ بدهی خصوصی با تأخیر بازقیمت‌گذاری می‌شود"])

    wb.save(EXCEL_FILE)


def make_chart(df: pd.DataFrame) -> None:
    tail = df.tail(252).copy()
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(10, 6), sharex=True)

    ax1.plot(tail["Date"], tail["BAMLH0A3HYC"], label="CCC OAS (BAMLH0A3HYC)", linewidth=1.6)
    ax1.plot(tail["Date"], tail["BAMLH0A0HYM2"], label="HY OAS (BAMLH0A0HYM2)", linewidth=1.6)
    ax1.set_ylabel("Spread (%)")
    ax1.legend(loc="upper left")
    ax1.grid(True, alpha=0.3)

    ax2.plot(tail["Date"], tail["Gap_CCC"], label="Gap_CCC (CCC - HY)", linewidth=1.4)
    ax2.plot(tail["Date"], tail["SOFR"], label="SOFR (%)", linewidth=1.4)
    ax2.set_ylabel("Level / Gap (%)")
    ax2.legend(loc="upper left")
    ax2.grid(True, alpha=0.3)

    plt.tight_layout()
    plt.savefig(CHART_FILE, dpi=150)
    plt.close(fig)


def fmt_delta(val) -> str:
    if pd.isna(val):
        return "N/A"
    sign = "+" if float(val) >= 0 else ""
    return f"{sign}{float(val):.2f}%"


def send_telegram_message(text: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not CHANNEL_ID:
        raise RuntimeError("TELEGRAM_BOT_TOKEN یا آیدی کانال تنظیم نشده است.")
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    r = requests.post(url, json={"chat_id": CHANNEL_ID, "text": text}, timeout=30)
    r.raise_for_status()


def send_telegram_photo(path: str, caption: str) -> None:
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto"
    with open(path, "rb") as f:
        r = requests.post(
            url,
            data={"chat_id": CHANNEL_ID, "caption": caption},
            files={"photo": f},
            timeout=60,
        )
        r.raise_for_status()


def send_telegram_document(path: str, caption: str) -> None:
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    with open(path, "rb") as f:
        r = requests.post(
            url,
            data={"chat_id": CHANNEL_ID, "caption": caption},
            files={"document": f},
            timeout=60,
        )
        r.raise_for_status()


def main() -> None:
    df, warnings = merge_hybrid_data()
    if df.empty:
        raise RuntimeError("هیچ داده‌ای برای ثبت یافت نشد.")

    phase, sofr_status = classify_regime(df)
    save_excel(df, phase, sofr_status)
    make_chart(df)

    last = df.iloc[-1]
    ratio_str = f"{float(last['Ratio_CCC']):.2f}" if pd.notna(last["Ratio_CCC"]) else "N/A"
    warn_block = ("\n⚠️ " + " | ".join(warnings)) if warnings else ""

    msg = (
        f"📡 رادار اعتباری و نقدینگی (OAS / CCC / SOFR)\n"
        f"📅 تاریخ داده: {last['Date'].strftime('%Y-%m-%d')}\n"
        f"فاز فعلی: {phase}\n\n"
        f"• BAMLH0A0HYM2 (OAS کل): {float(last['BAMLH0A0HYM2']):.2f}% | Δ20: {fmt_delta(last['HY_d20'])} | Δ60: {fmt_delta(last['HY_d60'])}\n"
        f"• BAMLH0A3HYC (OAS CCC): {float(last['BAMLH0A3HYC']):.2f}% | Δ20: {fmt_delta(last['CCC_d20'])} | Δ60: {fmt_delta(last['CCC_d60'])}\n"
        f"• Gap_CCC (CCC - HY): {float(last['Gap_CCC']):.2f}% | Ratio_CCC: {ratio_str}\n"
        f"• SOFR: {float(last['SOFR']):.2f}% ({sofr_status})\n\n"
        f"نکته داده: پنجره غلتان ۳ ساله FRED و تأخیر بدهی خصوصی در تفسیر لحاظ شود.{warn_block}"
    )

    send_telegram_message(msg)
    send_telegram_photo(CHART_FILE, "📈 نمودار ترکیبی OAS، شکاف CCC و SOFR")
    send_telegram_document(EXCEL_FILE, "📁 فایل به‌روزرسانی‌شده Credit_Risk_OAS_CCC_SOFR_Tracker.xlsx")


if __name__ == "__main__":
    main()
