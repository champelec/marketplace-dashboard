"""
Parsers for marketplace ad report files.
Each parser returns a list of dicts with unified schema.
"""
import re
import pandas as pd
from datetime import date, datetime
from typing import Optional

# ── Unified schema ────────────────────────────────────────────────────────────
# date          date
# marketplace   str   "Ozon" | "Яндекс Маркет" | "Wildberries"
# format        str   "Буст (CPC)" | "Буст (CPM)" | "Полки" | ...
# campaign_id   str
# campaign_name str
# sku           str
# product_name  str
# product_line  str   "Movix" | "Wave" | "Сторонние роутеры"
# impressions   float
# clicks        float
# orders        int
# revenue       float
# spend         float
# drr           float  (spend/revenue) — recalculated
# cpo           float  (spend/orders)
# cpc           float  (spend/clicks)
# cpm           float  (spend/impressions*1000)

UNIFIED_COLS = [
    "date", "marketplace", "format", "campaign_id", "campaign_name",
    "sku", "product_name", "product_line",
    "impressions", "clicks", "orders", "revenue", "spend",
    "drr", "cpo", "cpc", "cpm",
]


# ── Product line classification ───────────────────────────────────────────────

_MOVIX_KW = ["movix", "ктв", "ktv", "смарт-тв", "тв-приставка", "медиаплеер",
             "приставка"]
_WAVE_KW  = ["wave", "dом.ру", "дом.ру", "домру", "gpon wave", "wave ax",
             "wave mesh", "wave plus"]


def classify_product(name: str) -> str:
    if not isinstance(name, str):
        return "Прочее"
    n = name.lower()
    if any(k in n for k in _MOVIX_KW):
        return "Movix"
    if any(k in n for k in _WAVE_KW):
        return "Wave"
    return "Сторонние роутеры"


# ── Helpers ───────────────────────────────────────────────────────────────────

def _safe(v, default=0.0):
    try:
        f = float(v)
        return f if not pd.isna(f) else default
    except Exception:
        return default


def _calc_metrics(spend, revenue, orders, clicks, impressions):
    drr = spend / revenue * 100 if revenue else None
    cpo = spend / orders if orders else None
    cpc = spend / clicks if clicks else None
    cpm = spend / impressions * 1000 if impressions else None
    return drr, cpo, cpc, cpm


def _parse_period_date_ozon(col0_value: str) -> Optional[date]:
    """Extract start date from 'Период: DD.MM.YYYY - DD.MM.YYYY'"""
    m = re.search(r'(\d{2}\.\d{2}\.\d{4})', str(col0_value))
    if m:
        return datetime.strptime(m.group(1), "%d.%m.%Y").date()
    return None


# ── Ozon parser ───────────────────────────────────────────────────────────────

def parse_ozon(path: str) -> tuple[list[dict], list[str]]:
    """Parse Ozon 'Аналитика продвижения' xlsx.
    Returns (rows, warnings).
    """
    rows, warnings = [], []
    try:
        xl = pd.ExcelFile(path)
    except Exception as e:
        return [], [f"Не удалось открыть файл: {e}"]

    if "Statistics" not in xl.sheet_names:
        warnings.append("Лист 'Statistics' не найден")
        return [], warnings

    raw = pd.read_excel(path, sheet_name="Statistics", header=None)

    # Row 0 col 0: "Период: DD.MM.YYYY - DD.MM.YYYY"
    report_date = _parse_period_date_ozon(raw.iloc[0, 0])
    if not report_date:
        warnings.append("Не удалось определить дату из заголовка")
        report_date = date.today()

    # Row 1 is headers
    headers = [str(v).strip() for v in raw.iloc[0].tolist()]
    # Find actual column header row — look for row containing 'SKU'
    header_row = None
    for i, row in raw.iterrows():
        if any("SKU" in str(v) for v in row.values):
            header_row = i
            break
    if header_row is None:
        warnings.append("Не найдена строка заголовков (SKU)")
        return [], warnings

    df = raw.iloc[header_row + 1:].copy()
    df.columns = raw.iloc[header_row].tolist()
    df = df.dropna(how="all")

    # Normalise column names
    col_map = {
        "SKU": "sku",
        "Название товара": "product_name",
        "Инструмент": "instrument",
        "Место размещения": "placement",
        "ID кампании": "campaign_id",
        "Расход, ₽": "spend",
        "ДРР, %": "drr_raw",
        "Продажи, ₽": "revenue",
        "Заказы, шт": "orders",
        "CTR, %": "ctr",
        "Показы": "impressions",
        "Клики": "clicks",
    }

    rename = {}
    for c in df.columns:
        c_str = str(c).strip()
        for orig, mapped in col_map.items():
            if orig in c_str:
                rename[c] = mapped
                break
    df = df.rename(columns=rename)

    required = {"sku", "spend"}
    missing = required - set(df.columns)
    if missing:
        warnings.append(f"Отсутствуют колонки: {missing}")
        return [], warnings

    for _, r in df.iterrows():
        sku = str(_safe(r.get("sku", ""), "")).strip()
        if not sku or sku == "0.0":
            continue

        product_name = str(r.get("product_name", "")).strip()
        instrument = str(r.get("instrument", "")).strip()
        campaign_id = str(int(_safe(r.get("campaign_id", 0)))).strip()
        spend = _safe(r.get("spend", 0))
        revenue = _safe(r.get("revenue", 0))
        orders = int(_safe(r.get("orders", 0)))
        clicks = _safe(r.get("clicks", 0))
        impressions = _safe(r.get("impressions", 0))

        # Format mapping
        if "заказ" in instrument.lower():
            fmt = "Буст (оплата за заказ)"
        elif "клик" in instrument.lower():
            fmt = "Буст (CPC)"
        else:
            fmt = instrument or "Прочее"

        drr, cpo, cpc, cpm = _calc_metrics(spend, revenue, orders, clicks, impressions)
        product_line = classify_product(product_name)

        rows.append({
            "date": report_date,
            "marketplace": "Ozon",
            "format": fmt,
            "campaign_id": campaign_id,
            "campaign_name": instrument,
            "sku": sku,
            "product_name": product_name,
            "product_line": product_line,
            "impressions": impressions,
            "clicks": clicks,
            "orders": orders,
            "revenue": revenue,
            "spend": spend,
            "drr": drr,
            "cpo": cpo,
            "cpc": cpc,
            "cpm": cpm,
        })

    return rows, warnings


# ── Яндекс Маркет: Boost (pay-per-sale) ──────────────────────────────────────

def _parse_ym_date(xl: pd.ExcelFile, sheet: str) -> Optional[date]:
    raw = pd.read_excel(xl, sheet_name=sheet, header=None, nrows=5)
    for _, row in raw.iterrows():
        for v in row.values:
            m = re.search(r'(\d{1,2})\s+апреля\s+(\d{4})', str(v), re.I)
            if m:
                day, year = int(m.group(1)), int(m.group(2))
                return date(year, 4, day)
            m2 = re.search(r'(\d{4}-\d{2}-\d{2})', str(v))
            if m2:
                return datetime.strptime(m2.group(1), "%Y-%m-%d").date()
    return None


def parse_ym_boost(path: str) -> tuple[list[dict], list[str]]:
    """Parse YM advertiser_boost_consolidated xlsx (pay per sale)."""
    rows, warnings = [], []
    try:
        xl = pd.ExcelFile(path)
    except Exception as e:
        return [], [f"Не удалось открыть файл: {e}"]

    sheet = "Сводный отчет" if "Сводный отчет" in xl.sheet_names else xl.sheet_names[0]
    report_date = _parse_ym_date(xl, sheet)
    if not report_date:
        warnings.append("Не удалось определить дату")
        report_date = date.today()

    raw = pd.read_excel(xl, sheet_name=sheet, header=None)

    # Find header row: contains 'SKU на маркете'
    header_row = None
    for i, row in raw.iterrows():
        if any("SKU" in str(v) for v in row.values):
            header_row = i
            break
    if header_row is None:
        warnings.append("Не найдена строка заголовков")
        return [], warnings

    df = raw.iloc[header_row + 1:].copy()
    df.columns = raw.iloc[header_row].tolist()
    df = df.dropna(how="all")

    col_map = {
        "SKU на маркете": "sku",
        "Название товара": "product_name",
        "Показы товара с бустом": "impressions",
        "Клики по товару с бустом": "clicks",
        "Заказанные товары с бустом": "orders",
        "Выручка с бустом": "revenue",
        "Расходы на буст": "spend",
        "ID кампаний": "campaign_id",
        "Названия кампаний": "campaign_name",
    }
    rename = {}
    for c in df.columns:
        cs = str(c).strip()
        for orig, mapped in col_map.items():
            if orig in cs:
                rename[c] = mapped
                break
    df = df.rename(columns=rename)

    for _, r in df.iterrows():
        sku = str(_safe(r.get("sku", ""), "")).replace(".0", "").strip()
        if not sku or sku == "0":
            continue
        product_name = str(r.get("product_name", "")).strip()
        campaign_id = str(r.get("campaign_id", "")).strip()
        campaign_name = str(r.get("campaign_name", "")).strip()
        spend = _safe(r.get("spend", 0))
        revenue = _safe(r.get("revenue", 0))
        orders = int(_safe(r.get("orders", 0)))
        clicks = _safe(r.get("clicks", 0))
        impressions = _safe(r.get("impressions", 0))

        drr, cpo, cpc, cpm = _calc_metrics(spend, revenue, orders, clicks, impressions)
        product_line = classify_product(product_name or campaign_name)

        rows.append({
            "date": report_date,
            "marketplace": "Яндекс Маркет",
            "format": "Буст (оплата за продажи)",
            "campaign_id": campaign_id,
            "campaign_name": campaign_name,
            "sku": sku,
            "product_name": product_name,
            "product_line": product_line,
            "impressions": impressions,
            "clicks": clicks,
            "orders": orders,
            "revenue": revenue,
            "spend": spend,
            "drr": drr,
            "cpo": cpo,
            "cpc": cpc,
            "cpm": cpm,
        })

    return rows, warnings


def parse_ym_cpm(path: str) -> tuple[list[dict], list[str]]:
    """Parse YM advertiser_cpm_boost_statistics xlsx (pay per impression)."""
    rows, warnings = [], []
    try:
        xl = pd.ExcelFile(path)
    except Exception as e:
        return [], [f"Не удалось открыть файл: {e}"]

    # Use 'Отчёт по товарам' sheet — per-SKU data
    if "Отчёт по товарам" in xl.sheet_names:
        df = pd.read_excel(xl, sheet_name="Отчёт по товарам")
        report_date = None
        # Try date from campaign sheet
        if "Отчёт по кампаниям" in xl.sheet_names:
            report_date = _parse_ym_date(xl, "Отчёт по кампаниям")
        if not report_date:
            warnings.append("Не удалось определить дату (CPM)")
            report_date = date.today()

        col_map = {
            "Ваш SKU": "sku",
            "Название товара": "product_name",
            "Показы товаров": "impressions",
            "Клики по товарам": "clicks",
            "Добавления в корзину": "cart_adds",
            "Заказанные товары": "orders",
            "CPM": "cpm_raw",
            "Расчётные расходы": "spend",
            "Выручка": "revenue",
            "ID кампаний": "campaign_id",
            "Названия кампаний": "campaign_name",
        }
        rename = {}
        for c in df.columns:
            cs = str(c).strip()
            for orig, mapped in col_map.items():
                if orig in cs:
                    rename[c] = mapped
                    break
        df = df.rename(columns=rename)

        for _, r in df.iterrows():
            sku = str(r.get("sku", "")).strip()
            if not sku:
                continue
            product_name = str(r.get("product_name", "")).strip()
            campaign_id = str(r.get("campaign_id", "")).strip()
            campaign_name = str(r.get("campaign_name", "")).strip()
            spend = _safe(r.get("spend", 0))
            revenue = _safe(r.get("revenue", 0))
            orders = int(_safe(r.get("orders", 0)))
            clicks = _safe(r.get("clicks", 0))
            impressions = _safe(r.get("impressions", 0))

            drr, cpo, cpc, cpm = _calc_metrics(spend, revenue, orders, clicks, impressions)
            product_line = classify_product(product_name or campaign_name)

            rows.append({
                "date": report_date,
                "marketplace": "Яндекс Маркет",
                "format": "Буст (CPM)",
                "campaign_id": campaign_id,
                "campaign_name": campaign_name,
                "sku": sku,
                "product_name": product_name,
                "product_line": product_line,
                "impressions": impressions,
                "clicks": clicks,
                "orders": orders,
                "revenue": revenue,
                "spend": spend,
                "drr": drr,
                "cpo": cpo,
                "cpc": cpc,
                "cpm": cpm,
            })
    else:
        warnings.append("Лист 'Отчёт по товарам' не найден в CPM файле")

    return rows, warnings


def parse_ym_shelfs(path: str) -> tuple[list[dict], list[str]]:
    """Parse YM shelfs_statistics xlsx (shelf ads)."""
    rows, warnings = [], []
    try:
        xl = pd.ExcelFile(path)
    except Exception as e:
        return [], [f"Не удалось открыть файл: {e}"]

    sheet = xl.sheet_names[0]
    report_date = _parse_ym_date(xl, sheet)
    if not report_date:
        warnings.append("Не удалось определить дату (Полки)")
        report_date = date.today()

    raw = pd.read_excel(xl, sheet_name=sheet, header=None)

    # Find header row
    header_row = None
    for i, row in raw.iterrows():
        vals = [str(v).lower() for v in row.values]
        if any("sku" in v or "расход" in v or "показ" in v for v in vals):
            header_row = i
            break
    if header_row is None:
        # Try reading normally
        df = pd.read_excel(xl, sheet_name=sheet)
        warnings.append("Структура файла Полок нестандартная — прочитан как есть")
    else:
        df = raw.iloc[header_row + 1:].copy()
        df.columns = raw.iloc[header_row].tolist()
        df = df.dropna(how="all")

    col_map = {
        "SKU": "sku",
        "Название": "product_name",
        "Показы": "impressions",
        "Клики": "clicks",
        "Заказы": "orders",
        "Выручка": "revenue",
        "Расход": "spend",
        "ID кампании": "campaign_id",
        "Кампания": "campaign_name",
    }
    rename = {}
    for c in df.columns:
        cs = str(c).strip()
        for orig, mapped in col_map.items():
            if orig.lower() in cs.lower():
                rename[c] = mapped
                break
    df = df.rename(columns=rename)

    for _, r in df.iterrows():
        sku = str(r.get("sku", "")).strip()
        if not sku or sku.lower() in ("nan", ""):
            continue
        product_name = str(r.get("product_name", "")).strip()
        campaign_id = str(r.get("campaign_id", "")).strip()
        campaign_name = str(r.get("campaign_name", "")).strip()
        spend = _safe(r.get("spend", 0))
        revenue = _safe(r.get("revenue", 0))
        orders = int(_safe(r.get("orders", 0)))
        clicks = _safe(r.get("clicks", 0))
        impressions = _safe(r.get("impressions", 0))

        drr, cpo, cpc, cpm = _calc_metrics(spend, revenue, orders, clicks, impressions)
        product_line = classify_product(product_name or campaign_name)

        rows.append({
            "date": report_date,
            "marketplace": "Яндекс Маркет",
            "format": "Полки",
            "campaign_id": campaign_id,
            "campaign_name": campaign_name,
            "sku": sku,
            "product_name": product_name,
            "product_line": product_line,
            "impressions": impressions,
            "clicks": clicks,
            "orders": orders,
            "revenue": revenue,
            "spend": spend,
            "drr": drr,
            "cpo": cpo,
            "cpc": cpc,
            "cpm": cpm,
        })

    return rows, warnings


# ── Wildberries placeholder ───────────────────────────────────────────────────

def parse_wb(path: str) -> tuple[list[dict], list[str]]:
    """Wildberries parser — structure TBD when files are provided."""
    return [], ["WB парсер: структура файла ещё не определена. Загрузите пример файла."]


# ── Auto-detect ───────────────────────────────────────────────────────────────

def detect_and_parse(path: str, filename: str) -> tuple[list[dict], list[str], str]:
    """Detect file type and parse. Returns (rows, warnings, detected_type)."""
    fn = filename.lower()

    # Ozon
    if "аналитика" in fn and "продвижения" in fn:
        rows, warnings = parse_ozon(path)
        return rows, warnings, "Ozon — Аналитика продвижения"

    # YM boost (pay per sale)
    if "advertiser_boost_consolidated" in fn:
        rows, warnings = parse_ym_boost(path)
        return rows, warnings, "Яндекс Маркет — Буст (оплата за продажи)"

    # YM CPM boost
    if "cpm_boost" in fn or "advertiser_cpm" in fn:
        rows, warnings = parse_ym_cpm(path)
        return rows, warnings, "Яндекс Маркет — Буст (CPM)"

    # YM shelfs
    if "shelfs" in fn or "полки" in fn:
        rows, warnings = parse_ym_shelfs(path)
        return rows, warnings, "Яндекс Маркет — Полки"

    # WB
    if "wb" in fn or "wildberries" in fn or "вб" in fn:
        rows, warnings = parse_wb(path)
        return rows, warnings, "Wildberries"

    # Fallback: try all parsers
    for parser, label in [
        (parse_ozon, "Ozon"),
        (parse_ym_boost, "ЯМ Буст"),
        (parse_ym_cpm, "ЯМ CPM"),
        (parse_ym_shelfs, "ЯМ Полки"),
    ]:
        try:
            rows, warnings = parser(path)
            if rows:
                return rows, warnings + ["⚠️ Тип файла определён автоматически"], label
        except Exception:
            pass

    return [], ["❌ Не удалось определить тип файла"], "Неизвестный"
