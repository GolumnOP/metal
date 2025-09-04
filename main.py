import os
import sys
import logging
import time
import pandas as pd
from datetime import datetime, date
from typing import Dict
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

logging.basicConfig(
    filename='lbma_tool.log',
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s'
)

PRICES_XLSX = 'prices_lbma.xlsx'
PURCHASES_XLSX = 'metal_purchases.xlsx'
CALC_XLSX = 'calculated_purchases.xlsx'

DEFAULT_FROM = '2024-01-01'
DEFAULT_TO = '2025-07-31'

METALS = ["Gold", "Silver", "Platinum", "Palladium"]
YEARS = ["2025", "2024"]

HEADLESS = False


# Cookie accept
def _dismiss_cookie_dialog(page):
    selectors = [
        "button:has-text('Accept')",
        "button:has-text('ACCEPT')",
        "button:has-text('I accept')",
        "button#CybotCookiebotDialogBodyButton",
        "div.CybotCookiebotDialog button",
    ]
    for sel in selectors:
        try:
            loc = page.locator(sel)
            if loc.count() > 0:
                try:
                    loc.first.click(timeout=3000, force=True)
                    time.sleep(0.5)
                except Exception:
                    pass
        except Exception:
            pass
    try:
        exists = page.evaluate(
            "(()=>!!(document.querySelector('[id^=\"CybotCookiebot\"]') || document.querySelector('.CybotCookiebotDialog') ))()"
        )
        if exists:
            page.evaluate("""
                () => {
                    const nodes = document.querySelectorAll('[id^="CybotCookiebot"], .CybotCookiebotDialog, #CybotCookiebotDialog');
                    nodes.forEach(n => { try { n.remove(); } catch(e){} });
                    const under = document.querySelectorAll('#CybotCookiebotDialogBodyUnderlay');
                    under.forEach(u => { try { u.remove(); } catch(e){} });
                    document.body.style.pointerEvents = 'auto';
                }
            """)
            time.sleep(0.5)
    except Exception:
        pass


def _parse_table(page) -> pd.DataFrame:
    """Сбор данных цены PM"""
    page.wait_for_selector("table", timeout=30000)
    html = page.content()
    tables = pd.read_html(html)
    target = None

    for t in tables:
        if isinstance(t.columns, pd.MultiIndex):
            t.columns = [" ".join([str(i) for i in col if str(i) != 'nan']).strip() for col in t.columns.values]
        else:
            t.columns = [str(c).strip() for c in t.columns]
        if any("USD" in str(c) for c in t.columns):
            target = t
            break

    if target is None:
        raise RuntimeError("Таблица цен не найдена")

    df = target.copy()
    date_col = df.columns[0]

    def find_pm_or_fallback(cols, cur):
        for c in cols:
            if cur in str(c) and "PM" in str(c).upper():
                return c
        for c in cols:
            if cur in str(c) and not any(x in str(c).upper() for x in ["AM", "PM"]):
                return c
        return None

    usd_col = find_pm_or_fallback(df.columns, "USD")
    gbp_col = find_pm_or_fallback(df.columns, "GBP")
    eur_col = find_pm_or_fallback(df.columns, "EUR")

    def maybe_series(col):
        if col and col in df.columns:
            return df[col]
        else:
            return pd.Series([None] * len(df))

    df_final = pd.DataFrame({
        "DATE": pd.to_datetime(df[date_col], dayfirst=True, errors="coerce").dt.strftime("%d-%m-%Y"),
        "PRICE_USD": maybe_series(usd_col),
        "PRICE_GBP": maybe_series(gbp_col),
        "PRICE_EUR": maybe_series(eur_col),
    })

    df_final = df_final.dropna(subset=["PRICE_USD"]).reset_index(drop=True)
    return df_final


def _select_from_dropdown(page, dropdown_css: str, option_text: str) -> bool:
    """Выбор из меню"""
    try:
        _dismiss_cookie_dialog(page)
        toggle = page.locator(f"{dropdown_css} li.dropdown-toggle")
        toggle.click(timeout=8000, force=True)
        time.sleep(0.3)

        block = page.locator(dropdown_css)
        if block.count() > 0:
            option = block.locator(f"text={option_text}")
            if option.count() > 0:
                option.first.click(timeout=8000, force=True)
                return True

        global_opt = page.locator(f"text={option_text}")
        if global_opt.count() > 0:
            idx = 0
            if global_opt.count() > 1:
                idx = 1
            global_opt.nth(idx).click(timeout=8000, force=True)
            return True

    except PlaywrightTimeoutError as e:
        logging.warning(f"Timeout при выборе {option_text} в {dropdown_css}: {e}")
    except Exception as e:
        logging.warning(f"Ошибка при выборе {option_text} в {dropdown_css}:  {e}")
    return False


def fetch_prices_for_metal(metal: str, start: date, end: date) -> pd.DataFrame:
    """Получение цен"""
    result_parts = []

    # # указываем Playwright использовать локальный браузер из папки
    # os.environ["PLAYWRIGHT_BROWSERS_PATH"] = os.path.join(os.path.dirname(__file__), "ms-playwright")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS,
                                    args=["--start-maximized", "--disable-blink-features=AutomationControlled"])
        page = browser.new_page()
        page.goto("https://www.lbma.org.uk/prices-and-data/precious-metal-prices#/table",
                  wait_until="load", timeout=120000)
        _dismiss_cookie_dialog(page)

        ok = _select_from_dropdown(page, "div.metals-dropdown", metal)
        if not ok:
            try:
                page.get_by_text(metal, exact=True).click(force=True, timeout=5000)
            except Exception as e:
                logging.warning(f"Ошибка фолбек для металла {metal}: {e}")

        for year in YEARS:
            try:
                prev_table_text = ""
                try:
                    if page.locator("table").count() > 0:
                        prev_table_text = page.locator("table").first.inner_text()
                except Exception:
                    prev_table_text = ""

                ok_year = _select_from_dropdown(page, "div.year-dropdown", year)
                if not ok_year:
                    try:
                        page.get_by_text(year, exact=True).click(force=True, timeout=5000)
                    except Exception:
                        pass

                try:
                    if prev_table_text:
                        page.wait_for_function(
                            "(prev) => { const t=document.querySelector('table'); return t && t.innerText !== prev; }",
                            prev_table_text, timeout=10000
                        )
                    else:
                        page.wait_for_selector("table", timeout=10000)
                except Exception:
                    time.sleep(2)

                df = _parse_table(page)
                if not df.empty:
                    dt = pd.to_datetime(df["DATE"], format="%d-%m-%Y", dayfirst=True, errors="coerce").dt.date
                    mask = (dt >= start) & (dt <= end)
                    df2 = df[mask].reset_index(drop=True)
                    if not df2.empty:
                        result_parts.append(df2)
            except Exception as e:
                logging.warning(f"{metal}: не удалось взять {year}: {e}")

        browser.close()

    if result_parts:
        return pd.concat(result_parts, ignore_index=True)
    else:
        return pd.DataFrame(columns=["DATE", "PRICE_USD", "PRICE_GBP", "PRICE_EUR"])


def cmd_parse():
    f_date = datetime.strptime(DEFAULT_FROM, "%Y-%m-%d").date()
    t_date = datetime.strptime(DEFAULT_TO, "%Y-%m-%d").date()

    result: Dict[str, pd.DataFrame] = {}
    for m in METALS:
        df = fetch_prices_for_metal(m, f_date, t_date)
        result[m] = df
        logging.info(f"{m}: {len(df)} строк")

    with pd.ExcelWriter(PRICES_XLSX, engine="xlsxwriter") as writer:
        for m, df in result.items():
            df.to_excel(writer, sheet_name=m, index=False)

    print(f"Цены сохранены в {PRICES_XLSX}")


def cmd_calc():
    try:
        prices_by_sheet = pd.read_excel(PRICES_XLSX, sheet_name=None)
        purchases = pd.read_excel(PURCHASES_XLSX)
    except Exception as e:
        print("Ошибка при чтении Excel:", e)
        return

    def compute_total(row):
        metal = str(row.get("Metal", "")).strip()
        date_str = str(row.get("Date", "")).strip()
        weight_g = row.get("Weight (g)")

        if metal not in prices_by_sheet:
            return "Цена недоступна"

        df_prices = prices_by_sheet[metal].copy()
        try:
            purchase_date = pd.to_datetime(date_str).date()
        except Exception:
            return "Цена недоступна"

        df_prices["DATE"] = pd.to_datetime(df_prices["DATE"], format="%d-%m-%Y", errors="coerce").dt.date
        hit = df_prices[df_prices["DATE"] == purchase_date]

        if hit.empty:
            return "Цена недоступна"
        try:
            usd_oz = float(hit["PRICE_USD"].values[0])
            usd_g = usd_oz / 31.1035
            return round(float(weight_g) * usd_g, 2)
        except Exception:
            return "Цена недоступна"

    purchases["TotalPriceUSD"] = purchases.apply(compute_total, axis=1)

    with pd.ExcelWriter(CALC_XLSX, engine="xlsxwriter") as writer:
        purchases.to_excel(writer, sheet_name="Purchases", index=False)

    print(f"Итог сохранен в {CALC_XLSX}")


def main():
    if len(sys.argv) < 2:
        print(">>> Запуск программы lbma_tool.exe")
        print(f"Используем даты по умолчанию: {DEFAULT_FROM} → {DEFAULT_TO}\n")

        print("Шаг 1. Сбор цен...")
        cmd_parse()

        print("\nШаг 2. Расчёт покупок...")
        cmd_calc()

        print("\nГотово")
        input("Нажмите Enter, чтобы закрыть программу...")
        return

    cmd = sys.argv[1].strip().lower()
    if cmd == "parse":
        cmd_parse()
    elif cmd == "calc":
        cmd_calc()
    else:
        print("Неизвестная команда")


if __name__ == "__main__":
    main()

# TODO: дополнительно: перевести на async, pytests, поделить на модули, локальный драйвер playwright, выделение цветом,
#  задание диапазона дат, линтеры флейк8+блек
