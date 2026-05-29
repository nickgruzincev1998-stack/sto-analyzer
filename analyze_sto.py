"""
analyze_sto.py — Анализатор выгрузок CRM автосервиса.
Генерирует управленческий PDF-отчёт с AI-выводами через Claude API.

Использование:
    python analyze_sto.py --file "заказы.xlsx" --name "Автосервис Даурская"
    python analyze_sto.py                          # интерактивный режим
"""

import os
import sys
import re
import argparse
import platform
import warnings
from pathlib import Path
from datetime import datetime

# Принудительно UTF-8 для консоли Windows
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

import numpy as np
import pandas as pd
from dotenv import load_dotenv
import anthropic


from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    PageBreak, HRFlowable, KeepTogether,
)
from reportlab.graphics.shapes import Drawing, Circle, String as GString
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

warnings.filterwarnings("ignore")
load_dotenv()

# ── Цвета ───────────────────────────────────────────────────────────
C_ACCENT   = colors.HexColor("#1a2f4e")
C_ACCENT2  = colors.HexColor("#2c4a7c")
C_GRAY_LT  = colors.HexColor("#f5f5f5")
C_GRAY_MD  = colors.HexColor("#cccccc")
C_GRAY_DK  = colors.HexColor("#888888")
C_RED      = colors.HexColor("#c0392b")
C_GREEN    = colors.HexColor("#27ae60")
C_WHITE    = colors.white
C_BLACK    = colors.HexColor("#1a1a1a")
C_BLUE_LT  = colors.HexColor("#eaf0fb")

# ── Ключевые слова для автоопределения колонок ────────────────────────
COLUMN_KEYWORDS = {
    "date":      ["дата", "date", "время", "дт", "created", "открыт", "закрыт"],
    "order_num": ["номер", "№", "заказ", "нарядов", "order", "id"],
    "service":   ["услуга", "работа", "тип", "вид", "наименование", "service", "operation"],
    "revenue":   ["сумма", "выручка", "стоимость", "цена", "итого", "amount", "total", "оплата"],
    "cost":      ["себестоим", "запчасти", "расход", "затрат", "cost", "материал"],
    "client":    ["клиент", "заказчик", "customer", "покупатель", "контакт"],
    "car_brand": ["марка", "автомобиль", "авто", "brand", "машина", "транспорт", "модель"],
    "master":    ["мастер", "исполнитель", "механик", "сотрудник", "worker", "специалист"],
    "status":    ["статус", "status", "состояние"],
}

COMPLETED_KEYWORDS = ["завершён", "закрыт", "выполнен", "оплачен",
                       "completed", "closed", "done", "paid"]


# ── Утилиты ─────────────────────────────────────────────────────────

def setup_fonts():
    """Регистрирует TTF-шрифт с поддержкой кириллицы."""
    candidates = {
        "Windows": [
            ("C:/Windows/Fonts/arial.ttf",   "C:/Windows/Fonts/arialbd.ttf"),
            ("C:/Windows/Fonts/calibri.ttf", "C:/Windows/Fonts/calibrib.ttf"),
        ],
        "Darwin": [
            ("/Library/Fonts/Arial.ttf",             "/Library/Fonts/Arial Bold.ttf"),
            ("/System/Library/Fonts/Supplemental/Arial.ttf",
             "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
        ],
        "Linux": [
            ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
             "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
            ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
             "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
        ],
    }
    for reg, bold in candidates.get(platform.system(), candidates["Linux"]):
        try:
            pdfmetrics.registerFont(TTFont("STO", reg))
            pdfmetrics.registerFont(TTFont("STO-Bold", bold))
            return "STO", "STO-Bold"
        except Exception:
            continue
    print("  ⚠  Кириллический шрифт не найден — текст может отображаться некорректно.")
    return "Helvetica", "Helvetica-Bold"


def detect_column(columns, field: str):
    """Находит название колонки по ключевым словам."""
    kws = COLUMN_KEYWORDS.get(field, [])
    for col in columns:
        low = str(col).lower().strip()
        if any(kw in low for kw in kws):
            return col
    return None


def to_numeric(series: pd.Series) -> pd.Series:
    """Приводит серию к числовому типу, убирая ₽, пробелы, запятые."""
    if pd.api.types.is_numeric_dtype(series):
        return series
    cleaned = (series.astype(str)
               .str.replace(r"[₽\s]", "", regex=True)
               .str.replace(",", ".", regex=False))
    return pd.to_numeric(cleaned, errors="coerce")


def fmt_money(v) -> str:
    """Форматирует число в читаемую сумму с ₽."""
    try:
        v = float(v)
    except (TypeError, ValueError):
        return "—"
    if v >= 1_000_000:
        return f"{v / 1_000_000:.1f} млн ₽"
    if v >= 1_000:
        return f"{v:,.0f} ₽".replace(",", " ")
    return f"{v:.0f} ₽"


def fmt_num(v) -> str:
    """Форматирует целое число с пробелами."""
    try:
        return f"{int(v):,}".replace(",", " ")
    except (TypeError, ValueError):
        return "—"


# ── PDF-стили (создаются после регистрации шрифта) ───────────────────

def make_styles(F: str, FB: str) -> dict:
    def s(name, **kw):
        base = dict(fontName=F, fontSize=10, textColor=C_BLACK, leading=14, spaceAfter=0)
        base.update(kw)
        return ParagraphStyle(name, **base)

    return dict(
        cover_title = s("cover_title", fontName=FB, fontSize=26, textColor=C_WHITE,
                        alignment=TA_CENTER, leading=32),
        cover_sub   = s("cover_sub",   fontName=F,  fontSize=11, textColor=C_ACCENT,
                        alignment=TA_CENTER, leading=16),
        h2          = s("h2",          fontName=FB, fontSize=17, textColor=C_ACCENT, leading=22),
        h3          = s("h3",          fontName=FB, fontSize=12, textColor=C_ACCENT, leading=16),
        body        = s("body"),
        small       = s("small",       fontSize=8,  textColor=C_GRAY_DK, leading=11),
        kpi_num     = s("kpi_num",     fontName=FB, fontSize=28, textColor=C_ACCENT,
                        alignment=TA_CENTER, leading=34),
        kpi_lbl     = s("kpi_lbl",     fontSize=8,  textColor=C_GRAY_DK,
                        alignment=TA_CENTER, leading=11),
        th          = s("th",          fontName=FB, fontSize=9,  textColor=C_WHITE, leading=12),
        th_r        = s("th_r",        fontName=FB, fontSize=9,  textColor=C_WHITE,
                        alignment=TA_RIGHT, leading=12),
        th_c        = s("th_c",        fontName=FB, fontSize=9,  textColor=C_WHITE,
                        alignment=TA_CENTER, leading=12),
        td          = s("td",          fontSize=9,  leading=12),
        td_r        = s("td_r",        fontSize=9,  alignment=TA_RIGHT, leading=12),
        td_c        = s("td_c",        fontSize=9,  alignment=TA_CENTER, leading=12),
        td_bold     = s("td_bold",     fontName=FB, fontSize=9,  textColor=C_ACCENT,
                        alignment=TA_RIGHT, leading=12),
        insight_h   = s("insight_h",   fontName=FB, fontSize=11, textColor=C_WHITE, leading=14),
        insight_lbl = s("insight_lbl", fontName=FB, fontSize=9,  textColor=C_ACCENT, leading=12),
        insight_red = s("insight_red", fontName=FB, fontSize=10, textColor=C_RED, leading=14),
        insight_grn = s("insight_grn", fontName=FB, fontSize=10, textColor=C_GREEN, leading=14),
        meta_lbl    = s("meta_lbl",    fontSize=9,  textColor=C_GRAY_DK, leading=12),
        meta_val    = s("meta_val",    fontName=FB, fontSize=10, textColor=C_ACCENT,
                        alignment=TA_RIGHT, leading=12),
        pareto_lbl  = s("pareto_lbl",  fontName=FB, fontSize=8,  textColor=C_ACCENT, leading=11),
        legend      = s("legend",      fontSize=8,  textColor=C_ACCENT),
        conf        = s("conf",        fontSize=8,  textColor=C_GRAY_DK, alignment=TA_CENTER),
        green_hi    = s("green_hi",    fontName=FB, fontSize=9,  textColor=C_GREEN, leading=12),
        red_lo      = s("red_lo",      fontName=FB, fontSize=9,  textColor=C_RED, leading=12),
        pot_lbl     = s("pot_lbl",     fontName=FB, fontSize=12, textColor=C_WHITE, leading=15),
        pot_val     = s("pot_val",     fontName=FB, fontSize=16, textColor=C_WHITE,
                        alignment=TA_RIGHT, leading=20),
    )


def base_ts(has_header=True):
    """Базовый TableStyle с заголовком."""
    cmds = [
        ("PADDING", (0, 0), (-1, -1), 6),
        ("VALIGN",  (0, 0), (-1, -1), "MIDDLE"),
        ("LINEBELOW", (0, 0), (-1, -1), 0.3, C_GRAY_MD),
        ("ROWBACKGROUNDS", (0, 1 if has_header else 0), (-1, -1), [C_WHITE, C_GRAY_LT]),
    ]
    if has_header:
        cmds += [
            ("BACKGROUND", (0, 0), (-1, 0), C_ACCENT),
            ("TEXTCOLOR",  (0, 0), (-1, 0), C_WHITE),
        ]
    return TableStyle(cmds)


# ── Health Score ─────────────────────────────────────────────────────

def calc_health_score(m: dict) -> dict:
    """Индекс здоровья сервиса 0–100."""
    score = 0
    bd = {}  # name -> (earned, max)

    rp = m.get("repeat_rate", 0)
    s = 30 if rp >= 70 else (20 if rp >= 50 else (10 if rp >= 30 else 0))
    bd["Возврат клиентов"] = (s, 30); score += s

    mp = m.get("margin_pct") or 0
    if mp >= 50: s = 25
    elif mp >= 35: s = 18
    elif mp >= 20: s = 10
    else: s = 15
    bd["Маржа"] = (s, 25); score += s

    lbd = m.get("load_by_day") or {}
    if lbd:
        vals = [v for v in lbd.values() if v > 0]
        if vals and max(vals) > 0:
            mean_v = sum(vals) / len(vals)
            cv = (sum((v - mean_v)**2 for v in vals) / len(vals))**0.5 / mean_v
            s = 20 if cv < 0.3 else (14 if cv < 0.5 else (8 if cv < 0.7 else 4))
        else:
            s = 0
    else:
        s = 0
    bd["Равномерность загрузки"] = (s, 20); score += s

    trend = m.get("avg_check_trend", 0)
    s = 15 if trend > 0 else (10 if trend == 0 else 5)
    bd["Динамика среднего чека"] = (s, 15); score += s

    uc = m.get("unique_clients", 0)
    s = 10 if uc >= 100 else (7 if uc >= 50 else (4 if uc >= 20 else 2))
    bd["База клиентов"] = (s, 10); score += s

    score = min(100, score)

    if score >= 90:   level = "Превосходно — образцовый автосервис"
    elif score >= 75: level = "Отлично — сервис выше среднего по рынку"
    elif score >= 60: level = "Хорошо — бизнес работает стабильно"
    elif score >= 40: level = "Удовлетворительно — есть серьёзные точки роста"
    else:             level = "Критично — бизнес теряет клиентов и прибыль"

    clr = "#DC2626"
    for thr, c in sorted({40:"#D97706", 60:"#2563EB", 75:"#059669", 90:"#7C3AED"}.items()):
        if score >= thr: clr = c

    weak = min(bd.items(), key=lambda x: x[1][0] / x[1][1])[0]
    return {"score": score, "level": level, "breakdown": bd, "weak": weak, "circle_color": clr}


# ── RFM-сегментация ───────────────────────────────────────────────────

def calc_rfm(dfc: pd.DataFrame, cols: dict) -> dict:
    """RFM-сегментация клиентов по предобработанному DataFrame (содержит _dt, _rev)."""
    client_col = cols.get("client")
    if not client_col or "_dt" not in dfc.columns or "_rev" not in dfc.columns:
        return {}
    df = dfc[[client_col, "_dt", "_rev"]].dropna(subset=[client_col, "_dt"])
    if len(df) < 8:
        return {}
    ref = df["_dt"].max()
    rfm = df.groupby(client_col).agg(
        recency  =("_dt",  lambda x: (ref - x.max()).days),
        frequency=("_dt",  "count"),
        monetary =("_rev", "sum"),
    )
    try:
        rfm["r"] = pd.qcut(rfm["recency"].rank(method="first"),  4, labels=[4,3,2,1]).astype(int)
        rfm["f"] = pd.qcut(rfm["frequency"].rank(method="first"),4, labels=[1,2,3,4]).astype(int)
        rfm["m"] = pd.qcut(rfm["monetary"].rank(method="first"), 4, labels=[1,2,3,4]).astype(int)
    except Exception:
        return {}
    rfm["total"] = rfm["r"] + rfm["f"] + rfm["m"]

    def _seg(s):
        if s >= 10: return "champions"
        if s >= 8:  return "loyal"
        if s >= 6:  return "potential"
        if s >= 4:  return "sleeping"
        return "lost"

    rfm["seg"] = rfm["total"].apply(_seg)
    meta = {
        "champions": ("Чемпионы",     "Беречь, давать бонусы"),
        "loyal":     ("Лояльные",      "Upsell, программа лояльности"),
        "potential": ("Перспективные", "Частота визитов, акции"),
        "sleeping":  ("Спящие",        "Реактивация, спецпредложение"),
        "lost":      ("Потерянные",    "Последняя попытка −20%"),
    }
    result = {}
    for key, (name, action) in meta.items():
        grp = rfm[rfm["seg"] == key]
        result[key] = {
            "name":    name,
            "action":  action,
            "count":   len(grp),
            "revenue": float(grp["monetary"].sum()),
            "pct":     round(len(grp) / len(rfm) * 100, 1) if len(rfm) else 0,
        }
    result["top_segment"]    = max(meta.keys(), key=lambda k: result[k]["count"])
    result["action_segment"] = "sleeping"
    return result


# ── Поиск аномалий ───────────────────────────────────────────────────

def find_anomalies(m: dict, dfc: pd.DataFrame, cols: dict) -> list:
    """Находит конкретные аномалии в данных для передачи в Claude."""
    anomalies = []
    avg_check = m.get("avg_check", 0) or 1

    # 1. Мастер с низким средним чеком
    ml = m.get("master_load")
    if ml is not None and not ml.empty and len(ml) >= 2:
        best_chk  = ml["avg_check"].max()
        worst     = ml.loc[ml["avg_check"].idxmin()]
        diff_pct  = (best_chk - worst["avg_check"]) / best_chk * 100
        if diff_pct > 20 and worst["orders"] >= 5:
            anomalies.append(
                f"Мастер {worst.name} — {int(worst['orders'])} заказов, "
                f"но средний чек {worst['avg_check']:,.0f}₽ "
                f"(на {diff_pct:.0f}% ниже лидера {best_chk:,.0f}₽). "
                f"Скорее всего берёт только дешёвые работы или не делает допродажи."
            )

    # 2. День с низкой эффективностью (средний чек)
    wdl = m.get("wd_load")
    if wdl is not None:
        active = wdl[wdl["orders"] >= 3].copy()
        if len(active) >= 3:
            active = active.copy()
            active["eff"] = active["revenue"] / active["orders"]
            avg_eff   = active["eff"].mean()
            worst_day = active.loc[active["eff"].idxmin()]
            diff_pct  = (avg_eff - worst_day["eff"]) / avg_eff * 100
            if diff_pct > 25:
                anomalies.append(
                    f"{worst_day['name']} — {int(worst_day['orders'])} заказов, "
                    f"но средний чек {worst_day['eff']:,.0f}₽ против среднего {avg_eff:,.0f}₽ "
                    f"(−{diff_pct:.0f}%). В этот день преобладают дешёвые работы."
                )

    # 3. Популярная услуга с низкой выручкой
    svc = m.get("services")
    if svc is not None and not svc.empty and len(svc) >= 4:
        top3_cnt = set(svc.nlargest(3, "count").index)
        top3_rev = set(svc.nlargest(3, "revenue").index)
        cheap    = top3_cnt - top3_rev
        if cheap:
            sname = list(cheap)[0]
            row   = svc.loc[sname]
            rc = list(svc.sort_values("count",   ascending=False).index).index(sname) + 1
            rr = list(svc.sort_values("revenue", ascending=False).index).index(sname) + 1
            anomalies.append(
                f"«{sname}» — #{rc} по количеству ({int(row['count'])} заказов), "
                f"но #{rr} по выручке. Средний чек {row['avg_check']:,.0f}₽. "
                f"Цена занижена или услуга съедает время без отдачи."
            )

    # 4. Клиенты первого месяца не вернулись в последний
    client_col = cols.get("client")
    if client_col and "_dt" in dfc.columns:
        dt_min = dfc["_dt"].min()
        dt_max = dfc["_dt"].max()
        if (dt_max - dt_min).days >= 45:
            cut1 = dt_min + pd.Timedelta(days=30)
            cut2 = dt_max - pd.Timedelta(days=30)
            first = set(dfc[dfc["_dt"] <= cut1][client_col].dropna().unique())
            last  = set(dfc[dfc["_dt"] >= cut2][client_col].dropna().unique())
            gone  = first - last
            if len(gone) >= 3:
                anomalies.append(
                    f"{len(gone)} клиентов были активны в начале периода, "
                    f"но не вернулись в последние 30 дней. "
                    f"Потенциал реактивации: {len(gone) * avg_check:,.0f}₽."
                )

    # 5. Лучший день по чеку — недозагружен
    if wdl is not None:
        active = wdl[wdl["orders"] >= 2].copy()
        if len(active) >= 3:
            active = active.copy()
            active["eff"] = active["revenue"] / active["orders"]
            best_day   = active.loc[active["eff"].idxmax()]
            max_orders = active["orders"].max()
            if best_day["orders"] < max_orders * 0.70:
                anomalies.append(
                    f"{best_day['name']} — самый прибыльный день "
                    f"(средний чек {best_day['eff']:,.0f}₽), "
                    f"но загрузка всего {int(best_day['orders'])} заказов "
                    f"при максимуме {int(max_orders)} в другой день. "
                    f"Именно сюда стоит направить рекламный трафик."
                )

    return anomalies


# ── Основной класс ────────────────────────────────────────────────────

class STOAnalyzer:
    def __init__(self, file_path: str, service_name: str):
        self.file_path    = file_path
        self.service_name = service_name
        self.df:    pd.DataFrame  = None
        self.cols:  dict          = {}
        self.m:     dict          = {}   # metrics

    # ----------------------------------------------------------------
    def load_data(self):
        print(f"  Загружаю: {self.file_path}")
        ext = Path(self.file_path).suffix.lower()
        if ext in (".xlsx", ".xls"):
            self.df = pd.read_excel(self.file_path)
        else:
            for enc in ("utf-8", "cp1251", "latin-1"):
                try:
                    self.df = pd.read_csv(self.file_path, encoding=enc,
                                          sep=None, engine="python")
                    break
                except Exception:
                    pass
        if self.df is None or self.df.empty:
            raise ValueError("Файл пуст или не удалось прочитать данные.")
        print(f"  Загружено {len(self.df)} строк | колонки: {', '.join(map(str, self.df.columns.tolist()))}")

    # ----------------------------------------------------------------
    def detect_columns(self):
        print("\n  Определяю колонки...")
        for field in COLUMN_KEYWORDS:
            col = detect_column(self.df.columns, field)
            if col:
                self.cols[field] = col
                print(f"    ✓ {field:12s} → «{col}»")
            else:
                print(f"    — {field:12s}: не найдена")

        for req in ("revenue",):
            if req not in self.cols:
                for col in self.df.columns:
                    ans = input(f"\n  Не найдена колонка «{req}». Введите её название: ").strip()
                    if ans in self.df.columns:
                        self.cols[req] = ans
                        break

    # ----------------------------------------------------------------
    def calculate_metrics(self):
        print("\n  Рассчитываю метрики...")
        df = self.df.copy()

        # Дата
        date_col = self.cols.get("date")
        if date_col:
            df["_dt"] = pd.to_datetime(df[date_col], errors="coerce", dayfirst=True)
            df = df.dropna(subset=["_dt"])
            df["_wd"]   = df["_dt"].dt.dayofweek
        else:
            df["_dt"] = pd.NaT

        # Выручка и себестоимость
        rev_col  = self.cols.get("revenue")
        cost_col = self.cols.get("cost")
        df["_rev"]  = to_numeric(df[rev_col])  if rev_col  else 0.0
        df["_cost"] = to_numeric(df[cost_col]) if cost_col else np.nan

        # Фильтрация по статусу (завершённые заказы)
        status_col = self.cols.get("status")
        if status_col:
            df["_ok"] = df[status_col].astype(str).str.lower().apply(
                lambda x: any(kw in x for kw in COMPLETED_KEYWORDS)
            )
            dfc = df[df["_ok"]].copy()
        else:
            dfc = df.copy()

        total_orders  = len(dfc)
        total_revenue = dfc["_rev"].sum()
        avg_check     = total_revenue / total_orders if total_orders else 0

        # Период
        if date_col and not dfc["_dt"].isna().all():
            period_start = dfc["_dt"].min().strftime("%d.%m.%Y")
            period_end   = dfc["_dt"].max().strftime("%d.%m.%Y")
        else:
            period_start = period_end = "Н/Д"

        # Клиенты
        client_col = self.cols.get("client")
        if client_col:
            cl = dfc[client_col].dropna().astype(str).str.strip()
            unique_clients = cl.nunique()
            cnt = cl.value_counts()
            repeat_clients = int((cnt > 1).sum())
            repeat_rate    = repeat_clients / unique_clients * 100 if unique_clients else 0
            avg_interval   = None
            if date_col and repeat_clients > 0:
                ivs = []
                for _, grp in dfc.groupby(client_col):
                    dates = grp["_dt"].sort_values()
                    if len(dates) > 1:
                        ivs.extend(dates.diff().dt.days.dropna().tolist())
                avg_interval = float(np.mean(ivs)) if ivs else None
        else:
            unique_clients = total_orders
            repeat_clients = 0
            repeat_rate    = 0.0
            avg_interval   = None

        # Услуги
        svc_col = self.cols.get("service")
        if svc_col and not dfc[svc_col].isna().all():
            g = dfc.groupby(svc_col)["_rev"].agg(["sum", "count", "mean"])
            g.columns = ["revenue", "count", "avg_check"]
            g = g.sort_values("revenue", ascending=False)

            total_rev = g["revenue"].sum()
            g["cumrev"] = g["revenue"].cumsum()
            pareto80 = g[g["cumrev"] <= total_rev * 0.80]
            if pareto80.empty:
                pareto80 = g.head(1)

            if cost_col:
                mg = dfc.groupby(svc_col).apply(
                    lambda x: (x["_rev"].sum() - x["_cost"].sum()) / x["_rev"].sum() * 100
                    if x["_rev"].sum() > 0 else 0
                ).rename("margin").reset_index()
                mg = mg.merge(g[["revenue"]], left_on=svc_col, right_index=True)
                mg = mg.sort_values("revenue", ascending=False)
            else:
                mg = None
        else:
            g = pareto80 = mg = None

        # Загрузка по дням недели
        WD_NAMES = ["Понедельник", "Вторник", "Среда", "Четверг",
                    "Пятница", "Суббота", "Воскресенье"]
        if date_col and not dfc["_dt"].isna().all():
            wd_load = (dfc.groupby("_wd")
                       .agg(orders=("_rev", "count"), revenue=("_rev", "sum"))
                       .reindex(range(7), fill_value=0))
            wd_load["name"] = WD_NAMES
            wd_load["avg_check"] = wd_load.apply(
                lambda r: r["revenue"] / r["orders"] if r["orders"] else 0, axis=1)
        else:
            wd_load = None

        # Топ-3 прибыльных дня
        if date_col and not dfc["_dt"].isna().all():
            daily = (dfc.assign(_d=dfc["_dt"].dt.date)
                     .groupby("_d").agg(orders=("_rev", "count"), revenue=("_rev", "sum"))
                     .sort_values("revenue", ascending=False))
            top3_days = daily.head(3)
        else:
            top3_days = None

        # Мастера
        master_col = self.cols.get("master")
        if master_col and not dfc[master_col].isna().all():
            master_load = (dfc.groupby(master_col)
                           .agg(orders=("_rev", "count"),
                                revenue=("_rev", "sum"),
                                avg_check=("_rev", "mean"))
                           .sort_values("revenue", ascending=False))
        else:
            master_load = None

        # ── Тренд среднего чека ─────────────────────────────────────────
        avg_check_trend = 0
        if date_col and not dfc["_dt"].isna().all() and len(dfc) > 10:
            mid = dfc["_dt"].min() + (dfc["_dt"].max() - dfc["_dt"].min()) / 2
            h1 = dfc[dfc["_dt"] <= mid]["_rev"].mean()
            h2 = dfc[dfc["_dt"] >  mid]["_rev"].mean()
            if h1 and h1 > 0:
                avg_check_trend = (h2 - h1) / h1 * 100

        # Общая маржа (если есть себестоимость)
        if cost_col and total_revenue > 0:
            total_cost = dfc["_cost"].dropna().sum()
            margin_pct = (total_revenue - total_cost) / total_revenue * 100 if total_cost > 0 else 0
        else:
            margin_pct = 0

        # Словарь загрузки по дням для Health Score
        load_by_day = {}
        if wd_load is not None:
            for idx, row in wd_load.iterrows():
                load_by_day[WD_NAMES[idx]] = int(row["orders"])

        # ── LTV ─────────────────────────────────────────────────────────
        if client_col and rev_col and date_col:
            def _avg_interval(grp):
                dates = grp["_dt"].dropna().sort_values()
                if len(dates) < 2:
                    return None
                return dates.diff().dt.days.dropna().mean()

            cg = dfc.groupby(client_col)
            ivs = cg.apply(_avg_interval).dropna()
            avg_interval_days = float(ivs.mean()) if len(ivs) > 0 else 90.0
            visits_per_year   = 365 / avg_interval_days if avg_interval_days > 0 else 4.0
            ltv_annual        = avg_check * visits_per_year
            lost_count        = unique_clients - repeat_clients
            lost_revenue_ann  = lost_count * ltv_annual
            top_clients_ltv   = cg["_rev"].sum().sort_values(ascending=False).head(5).to_dict()
        else:
            avg_interval_days = 0.0
            visits_per_year   = 0.0
            ltv_annual        = 0.0
            lost_count        = 0
            lost_revenue_ann  = 0.0
            top_clients_ltv   = {}

        self.dfc = dfc   # сохраняем для find_anomalies

        # ── RFM и Health Score ──────────────────────────────────────────
        rfm    = calc_rfm(dfc, self.cols)
        health = calc_health_score(dict(
            repeat_rate     = repeat_rate,
            margin_pct      = margin_pct,
            load_by_day     = load_by_day,
            avg_check_trend = avg_check_trend,
            unique_clients  = unique_clients,
        ))
        print(f"  Health Score: {health['score']}/100 — {health['level']}")

        self.m = dict(
            period_start      = period_start,
            period_end        = period_end,
            total_orders      = total_orders,
            total_revenue     = total_revenue,
            avg_check         = avg_check,
            unique_clients    = unique_clients,
            repeat_clients    = repeat_clients,
            repeat_rate       = repeat_rate,
            avg_interval      = avg_interval,
            ltv_annual        = ltv_annual,
            avg_interval_days = avg_interval_days,
            visits_per_year   = visits_per_year,
            lost_count        = lost_count,
            lost_revenue_ann  = lost_revenue_ann,
            top_clients_ltv   = top_clients_ltv,
            avg_check_trend   = avg_check_trend,
            margin_pct        = margin_pct,
            load_by_day       = load_by_day,
            rfm               = rfm,
            health            = health,
            services       = g,
            pareto80       = pareto80,
            margin         = mg,
            wd_load        = wd_load,
            wd_names       = WD_NAMES,
            top3_days      = top3_days,
            master_load    = master_load,
        )

        print(f"  Период: {period_start} — {period_end}")
        print(f"  Заказов: {fmt_num(total_orders)}  |  Выручка: {fmt_money(total_revenue)}  |  Средний чек: {fmt_money(avg_check)}")
        print(f"  Клиентов: {fmt_num(unique_clients)}  |  Повторных: {repeat_rate:.1f}%")

    # ----------------------------------------------------------------
    def _build_prompt(self) -> str:
        m    = self.m
        dfc  = getattr(self, "dfc", self.df)
        cols = self.cols

        # ── контекстные переменные ───────────────────────────────────
        h    = m.get("health") or {}
        rfm  = m.get("rfm") or {}
        svc  = m.get("services")
        wdl  = m.get("wd_load")
        ml   = m.get("master_load")

        # период в днях
        try:
            d1 = datetime.strptime(m["period_start"], "%d.%m.%Y")
            d2 = datetime.strptime(m["period_end"],   "%d.%m.%Y")
            days = (d2 - d1).days + 1
        except Exception:
            days = 90

        top_service    = svc.index[0]             if svc is not None and not svc.empty else "—"
        top_svc_rev    = svc.iloc[0]["revenue"]   if svc is not None and not svc.empty else 0
        busiest_day    = "—"
        best_master    = "—"
        best_mst_check = 0
        if wdl is not None:
            bd = wdl.loc[wdl["orders"].idxmax()]
            busiest_day = f"{bd['name']} ({int(bd['orders'])} заказов)"
        if ml is not None and not ml.empty:
            bm = ml.loc[ml["avg_check"].idxmax()]
            best_master    = str(bm.name)
            best_mst_check = bm["avg_check"]

        # ── аномалии ─────────────────────────────────────────────────
        anomalies = find_anomalies(m, dfc, cols)
        if anomalies:
            anom_block = "\n".join(f"  {i+1}. {a}" for i, a in enumerate(anomalies))
        else:
            anom_block = "  Явных аномалий не выявлено."

        # ── RFM строки ───────────────────────────────────────────────
        def _rfm_line(key):
            seg = rfm.get(key, {})
            return f"{seg.get('name','—')}: {seg.get('count',0)} чел."
        rfm_block = (
            f"Чемпионы: {rfm.get('champions',{}).get('count',0)} чел. | "
            f"Спящие: {rfm.get('sleeping',{}).get('count',0)} чел. | "
            f"Потерянные: {rfm.get('lost',{}).get('count',0)} чел."
        ) if rfm else "Нет данных о клиентах"

        season_context = {
            1:  "Январь — низкий сезон. Рекомендации должны учитывать спад.",
            2:  "Февраль — низкий сезон, готовиться к весеннему пику.",
            3:  "Март — начало весеннего пика, переобувка на летнюю резину.",
            4:  "Апрель — пик сезона, переобувка и диагностика после зимы.",
            5:  "Май — активный сезон, подготовка к летним поездкам.",
            6:  "Июнь — начало летнего спада.",
            7:  "Июль — летний спад, отпуска.",
            8:  "Август — конец лета, скоро осенний пик.",
            9:  "Сентябрь — начало осеннего сезона.",
            10: "Октябрь — осенний пик, переобувка на зимнюю резину.",
            11: "Ноябрь — пик сезона, последняя переобувка.",
            12: "Декабрь — снижение перед новогодними праздниками.",
        }
        season_note = season_context.get(datetime.now().month, "")

        prompt = f"""ТЕКУЩИЙ СЕЗОН: {season_note}

Вот данные автосервиса «{self.service_name}» за период {m['period_start']} — {m['period_end']}.

ОБЩИЕ ПОКАЗАТЕЛИ:
Выручка: {fmt_money(m['total_revenue'])} | Заказов: {fmt_num(m['total_orders'])} | Средний чек: {fmt_money(m['avg_check'])} | Клиентов: {fmt_num(m['unique_clients'])}
Повторных клиентов: {m['repeat_rate']:.1f}%
Health Score: {h.get('score', '—')}/100 ({h.get('level', '—')})

АНОМАЛИИ НАЙДЕННЫЕ В ДАННЫХ:
{anom_block}

RFM СЕГМЕНТЫ:
{rfm_block}

КОНТЕКСТ:
- Период анализа: {days} дней
- Топ услуга по выручке: {top_service} ({fmt_money(top_svc_rev)})
- Самый загруженный день: {busiest_day}
- Самый прибыльный мастер: {best_master} (средний чек {fmt_money(best_mst_check)})

На основе КОНКРЕТНЫХ АНОМАЛИЙ выше найди 3-5 проблем.

ВАЖНЫЕ ПРАВИЛА:
1. Каждый вывод должен ссылаться на конкретную цифру из данных — не давай общих советов
2. Если повторных клиентов > 65% — это хороший показатель, не считай это проблемой
3. Оценку потерь считай от реальных цифр этого сервиса
4. Решение должно быть конкретным действием, а не общей рекомендацией

Формат каждого вывода:
🔴 ПРОБЛЕМА: [конкретное название с цифрой]
💸 ПОТЕРИ: ~[сумма] ₽/мес
🔧 РЕШЕНИЕ: [конкретное действие]
📈 ЭФФЕКТ: +[результат]"""
        return prompt

    # ----------------------------------------------------------------
    def get_ai_insights(self) -> str:
        print("\n  Запрашиваю анализ у Claude API...")
        api_key = os.environ.get("ANTHROPIC_API_KEY", "")
        if not api_key:
            print("  ⚠  ANTHROPIC_API_KEY не задан → используется заглушка.")
            return _fallback_insights()

        client = anthropic.Anthropic(api_key=api_key)
        try:
            msg = client.messages.create(
                model="claude-sonnet-4-6",
                max_tokens=2000,
                system=(
                    "Ты — опытный бизнес-консультант специализирующийся на автосервисах России. "
                    "Говоришь только цифрами и конкретными действиями. Без воды.\n\n"
                    "НОРМЫ ОТРАСЛИ которые ты знаешь:\n"
                    "- Хороший % повторных клиентов: > 65% (если > 65% — НЕ проблема)\n"
                    "- Критически низкий % повторных: < 40%\n"
                    "- Норма визитов на 1 пост: 3-4 в день\n"
                    "- Средний интервал между визитами: 60-120 дней (норма)\n"
                    "- Клиент «спит»: интервал > 180 дней\n"
                    "- Клиент потерян: интервал > 365 дней\n"
                    "- Хорошая маржа по работам: > 65% валовой прибыли\n"
                    "- ФОТ не должен превышать 35-40% от выручки\n"
                    "- Допустимый отток: 150-180 клиентов в год на 1 пост\n\n"
                    "ГЛАВНЫЕ РЫЧАГИ РОСТА (в порядке финансового эффекта):\n"
                    "1. Допродажи при каждом визите → +15-25% к среднему чеку\n"
                    "2. Возврат спящих клиентов → каждый клиент = 1 LTV в год\n"
                    "3. Выравнивание загрузки по дням → +10-20% выручки\n"
                    "4. Оптимизация ценообразования → +8-10% без потери клиентов\n"
                    "5. Рост отзывов на Яндекс Картах → +25-40% новых клиентов\n\n"
                    "СЕЗОННОСТЬ:\n"
                    "- Март-апрель и Октябрь-ноябрь: пики (+30-40% поток, переобувка)\n"
                    "- Январь и Июль-август: провалы (-15-30%)\n"
                    "- Учитывай текущий месяц при рекомендациях\n\n"
                    "ПРАВИЛА АНАЛИЗА:\n"
                    "1. Каждую проблему считай в рублях на основе РЕАЛЬНЫХ данных этого сервиса\n"
                    "2. Сравнивай показатели с нормами отрасли — говори лучше или хуже рынка\n"
                    "3. Приоритизируй по финансовому эффекту — сначала самое дорогое\n"
                    "4. Конкретное действие лучше общего совета:\n"
                    "   ПЛОХО: «улучшить работу с клиентами»\n"
                    "   ХОРОШО: «позвонить 15 клиентам которые не были 90+ дней — "
                    "по статистике 20% вернутся = +X ₽»\n"
                    "5. Если показатель ЛУЧШЕ нормы — отметь это как сильную сторону, "
                    "не превращай в проблему\n"
                    "6. Учитывай RFM сегменты — спящие клиенты это всегда приоритет №1\n\n"
                    "ФОРМАТ КАЖДОГО ВЫВОДА (строго):\n"
                    "🔴 ПРОБЛЕМА: [название с конкретной цифрой из данных]\n"
                    "💸 ПОТЕРИ: ~[сумма]₽/мес\n"
                    "🔧 РЕШЕНИЕ: [одно конкретное действие]\n"
                    "📈 ЭФФЕКТ: +[результат в рублях или %]\n"
                    "---"
                ),
                messages=[{"role": "user", "content": self._build_prompt()}],
            )
            text = msg.content[0].text
            print("  ✓ Анализ получен")
            return text
        except anthropic.AuthenticationError:
            print("  ✗ Неверный API-ключ.")
            return _fallback_insights()
        except anthropic.APIError as exc:
            print(f"  ✗ Ошибка API: {exc}")
            return _fallback_insights()

    # ----------------------------------------------------------------
    def generate_pdf(self, insights: str, output_path: str):
        print(f"\n  Генерирую PDF-отчёт...")
        F, FB = setup_fonts()
        ST = make_styles(F, FB)
        blocks = _parse_insights(insights)

        doc = SimpleDocTemplate(
            output_path,
            pagesize=A4,
            rightMargin=2*cm, leftMargin=2*cm,
            topMargin=2*cm,   bottomMargin=2*cm,
            title=f"Аудит — {self.service_name}",
        )
        story = []
        m = self.m
        W = 17 * cm   # ширина контента

        # ── СТРАНИЦА 1: ОБЛОЖКА ──────────────────────────────────────
        story.append(Spacer(1, 0.5*cm))
        story.append(Paragraph("Specto", ParagraphStyle(
            "specto_logo", fontName="Helvetica-Bold", fontSize=28,
            textColor=colors.HexColor("#2563EB"), alignment=TA_CENTER, leading=34,
        )))
        story.append(Spacer(1, 0.8*cm))

        banner = Table(
            [[Paragraph("ОПЕРАЦИОННЫЙ АУДИТ<br/>АВТОСЕРВИСА", ST["cover_title"])]],
            colWidths=[W],
        )
        banner.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), C_ACCENT),
            ("PADDING",    (0,0), (-1,-1), 25),
        ]))
        story.append(banner)
        story.append(Spacer(1, 1.2*cm))
        story.append(Paragraph(self.service_name, ST["cover_sub"]))
        story.append(Spacer(1, 0.8*cm))

        meta = Table(
            [
                [Paragraph("Период анализа", ST["meta_lbl"]),
                 Paragraph(f"{m['period_start']} — {m['period_end']}", ST["meta_val"])],
                [Paragraph("Дата отчёта",    ST["meta_lbl"]),
                 Paragraph(datetime.now().strftime("%d.%m.%Y"),        ST["meta_val"])],
            ],
            colWidths=[8*cm, 9*cm],
        )
        meta.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), C_GRAY_LT),
            ("LINEBELOW",  (0,0), (-1,-2), 0.5, C_GRAY_MD),
            ("PADDING",    (0,0), (-1,-1), 10),
        ]))
        story.append(meta)
        story.append(Spacer(1, 3*cm))
        story.append(HRFlowable(width=W, thickness=3, color=C_ACCENT, spaceAfter=10))
        story.append(Paragraph("Конфиденциальный управленческий документ", ST["conf"]))
        story.append(Spacer(1, 0.3*cm))
        story.append(HRFlowable(width=W, thickness=0.5,
                                color=colors.HexColor("#94A3B8"), spaceAfter=6))
        story.append(Paragraph("specto.ru  ·  @NickG13", ParagraphStyle(
            "cover_footer", fontName="Helvetica", fontSize=10,
            textColor=colors.HexColor("#94A3B8"), alignment=TA_CENTER, leading=14,
        )))
        story.append(PageBreak())

        # ── СТРАНИЦА 2: HEALTH SCORE ─────────────────────────────────
        h = m.get("health")
        if h:
            story += _section_header("Индекс здоровья сервиса", ST, W)

            # Цветной круг с цифрой
            clr = colors.HexColor(h["circle_color"])
            d = Drawing(130, 130)
            d.add(Circle(65, 65, 60, fillColor=clr, strokeColor=None))
            d.add(GString(65, 47, str(h["score"]),
                          fontName=FB, fontSize=44,
                          fillColor=colors.white, textAnchor="middle"))
            circle_tbl = Table([[d]], colWidths=[W])
            circle_tbl.setStyle(TableStyle([
                ("ALIGN",  (0,0), (-1,-1), "CENTER"),
                ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
                ("LEFTPADDING",   (0,0), (-1,-1), 0),
                ("RIGHTPADDING",  (0,0), (-1,-1), 0),
                ("TOPPADDING",    (0,0), (-1,-1), 8),
                ("BOTTOMPADDING", (0,0), (-1,-1), 4),
            ]))
            story.append(circle_tbl)
            story.append(Paragraph(h["level"], ParagraphStyle(
                "hs_lv", parent=ST["h3"], alignment=TA_CENTER,
                textColor=clr, spaceBefore=4,
            )))
            story.append(Spacer(1, 0.7*cm))

            # Таблица компонентов
            bd_rows = [[Paragraph(hd, ST["th"]) for hd in ("Компонент", "Балл", "Макс")]]
            weak_name = h["weak"]
            for name, (earned, mx) in h["breakdown"].items():
                is_weak = (name == weak_name)
                sty = ST["insight_red"] if is_weak else ST["td"]
                bd_rows.append([
                    Paragraph(("⚠ " if is_weak else "") + name, sty),
                    Paragraph(str(earned), ST["td_c"]),
                    Paragraph(str(mx),     ST["td_c"]),
                ])
            bd_tbl = Table(bd_rows, colWidths=[10*cm, 3.5*cm, 3.5*cm])
            ts = base_ts()
            for i, (name, _) in enumerate(h["breakdown"].items(), 1):
                if name == weak_name:
                    ts.add("BACKGROUND", (0,i), (-1,i), colors.HexColor("#fff3f3"))
            bd_tbl.setStyle(ts)
            story.append(bd_tbl)
            story.append(Spacer(1, 0.6*cm))

            # Нижний блок — главная точка роста
            tip = Table([[
                Paragraph(f"Главная точка роста: <b>{weak_name}</b>",
                           ParagraphStyle("hs_tip", parent=ST["body"],
                                          textColor=colors.HexColor("#D97706"), leading=16)),
            ]], colWidths=[W])
            tip.setStyle(TableStyle([
                ("BACKGROUND",    (0,0), (-1,-1), colors.HexColor("#fffbeb")),
                ("LINEBEFORE",    (0,0), (0,-1),  5, colors.HexColor("#D97706")),
                ("LEFTPADDING",   (0,0), (-1,-1), 14),
                ("RIGHTPADDING",  (0,0), (-1,-1), 14),
                ("TOPPADDING",    (0,0), (-1,-1), 12),
                ("BOTTOMPADDING", (0,0), (-1,-1), 12),
            ]))
            story.append(tip)
            story.append(PageBreak())

        # ── СТРАНИЦА 3: КЛЮЧЕВЫЕ ПОКАЗАТЕЛИ ─────────────────────────
        story += _section_header("Ключевые показатели", ST, W)

        kpi = Table(
            [[
                [Paragraph(fmt_money(m["total_revenue"]), ST["kpi_num"]),
                 Spacer(1, 4), Paragraph("Выручка за период",    ST["kpi_lbl"])],
                [Paragraph(fmt_num(m["total_orders"]),    ST["kpi_num"]),
                 Spacer(1, 4), Paragraph("Выполнено заказов",    ST["kpi_lbl"])],
                [Paragraph(fmt_money(m["avg_check"]),     ST["kpi_num"]),
                 Spacer(1, 4), Paragraph("Средний чек",          ST["kpi_lbl"])],
                [Paragraph(fmt_num(m["unique_clients"]),  ST["kpi_num"]),
                 Spacer(1, 4), Paragraph("Уникальных клиентов",  ST["kpi_lbl"])],
                [Paragraph(fmt_money(m.get("ltv_annual", 0)), ST["kpi_num"]),
                 Spacer(1, 4), Paragraph("LTV клиента / год",    ST["kpi_lbl"])],
            ]],
            colWidths=[W/5]*5,
        )
        kpi.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), C_GRAY_LT),
            ("LINEAFTER",  (0,0), (-2,-1), 0.5, C_GRAY_MD),
            ("PADDING",    (0,0), (-1,-1), 14),
            ("VALIGN",     (0,0), (-1,-1), "MIDDLE"),
        ]))
        story.append(kpi)
        story.append(Spacer(1, 0.4*cm))

        # Дополнительные KPI
        extra = []
        if m["repeat_rate"] > 0:
            extra.append([
                Paragraph("Повторные клиенты", ST["body"]),
                Paragraph(
                    f"{m['repeat_rate']:.1f}% ({fmt_num(m['repeat_clients'])} чел.)",
                    ST["td_bold"],
                ),
            ])
        if m["avg_interval"]:
            extra.append([
                Paragraph("Средний интервал между визитами", ST["body"]),
                Paragraph(f"{m['avg_interval']:.0f} дней", ST["td_bold"]),
            ])
        if extra:
            et = Table(extra, colWidths=[10*cm, 7*cm])
            et.setStyle(TableStyle([
                ("BACKGROUND", (0,0), (-1,-1), C_GRAY_LT),
                ("LINEBELOW",  (0,0), (-1,-2), 0.3, C_GRAY_MD),
                ("PADDING",    (0,0), (-1,-1), 9),
            ]))
            story.append(et)

        # Топ-3 прибыльных дня
        top3 = m.get("top3_days")
        if top3 is not None and not top3.empty:
                story.append(Spacer(1, 0.6*cm))
                story.append(Paragraph("Топ-3 прибыльных дня", ST["h3"]))
                story.append(Spacer(1, 0.2*cm))
                rows = [[Paragraph(h, ST["th"]) for h in ("Дата", "Заказов", "Выручка")]]
                for d, r in top3.iterrows():
                    rows.append([
                        Paragraph(str(d), ST["td"]),
                        Paragraph(fmt_num(r["orders"]), ST["td_c"]),
                        Paragraph(fmt_money(r["revenue"]), ST["td_bold"]),
                    ])
                t = Table(rows, colWidths=[7*cm, 4*cm, 6*cm])
                t.setStyle(base_ts())
                story.append(t)

        story.append(PageBreak())

        # ── СТРАНИЦА 2б: LTV И КЛИЕНТСКАЯ ЦЕННОСТЬ ───────────────────
        if m.get("ltv_annual", 0) > 0:
            C_BLUE_ACC  = colors.HexColor("#2563EB")
            C_RED_LT    = colors.HexColor("#fff3f3")
            C_RED_BORDER= colors.HexColor("#DC2626")
            C_GREEN_LT  = colors.HexColor("#f0fff4")
            C_GREEN_ACC = colors.HexColor("#16A34A")

            story += _section_header("LTV и клиентская ценность", ST, W)

            # 1. Три большие цифры
            def _ltv_cell(val, lbl, val_color):
                return [
                    Paragraph(val,  ParagraphStyle("lv", parent=ST["kpi_num"],
                                                   textColor=val_color, fontSize=26)),
                    Spacer(1, 6),
                    Paragraph(lbl,  ST["kpi_lbl"]),
                ]

            big3 = Table([[
                _ltv_cell(fmt_money(m["ltv_annual"]),            "LTV за год",              C_BLUE_ACC),
                _ltv_cell(f"{m['avg_interval_days']:.0f} дней",  "Средний интервал",         C_GRAY_DK),
                _ltv_cell(f"{m['visits_per_year']:.1f}",         "Визитов в год на клиента", C_GRAY_DK),
            ]], colWidths=[W/3]*3)
            big3.setStyle(TableStyle([
                ("BACKGROUND", (0,0), (-1,-1), C_GRAY_LT),
                ("LINEAFTER",  (0,0), (-2,-1), 0.5, C_GRAY_MD),
                ("PADDING",    (0,0), (-1,-1), 18),
                ("VALIGN",     (0,0), (-1,-1), "MIDDLE"),
            ]))
            story.append(big3)
            story.append(Spacer(1, 0.7*cm))

            # 2. Красный блок "Что теряет сервис"
            lost_rev_ann  = m["lost_revenue_ann"]
            lost_rev_mon  = lost_rev_ann / 12
            red_text = (
                f"<b>Потерянных клиентов: {fmt_num(m['lost_count'])}</b><br/>"
                f"Каждый из них стоит {m['ltv_annual']:,.0f} ₽ в год<br/>"
                f"Суммарные потери: ~{lost_rev_ann:,.0f} ₽ в год<br/>"
                f"Это <b>{lost_rev_mon:,.0f} ₽ каждый месяц</b>"
            )
            red_block = Table([[
                Paragraph(red_text, ParagraphStyle("rt", parent=ST["body"],
                                                   textColor=C_RED_BORDER, leading=18)),
            ]], colWidths=[W])
            red_block.setStyle(TableStyle([
                ("BACKGROUND",    (0,0), (-1,-1), C_RED_LT),
                ("LINEBEFORE",    (0,0), (0,-1),  5, C_RED_BORDER),
                ("LEFTPADDING",   (0,0), (-1,-1), 14),
                ("RIGHTPADDING",  (0,0), (-1,-1), 14),
                ("TOPPADDING",    (0,0), (-1,-1), 12),
                ("BOTTOMPADDING", (0,0), (-1,-1), 12),
            ]))
            story.append(Paragraph("Что теряет сервис", ST["h3"]))
            story.append(Spacer(1, 0.2*cm))
            story.append(red_block)
            story.append(Spacer(1, 0.5*cm))

            # 3. Зелёный блок "Как это исправить"
            ret20_mon = lost_rev_ann * 0.2 / 12
            green_text = (
                f"<b>Вернуть 20% потерянных клиентов = +{ret20_mon:,.0f} ₽/мес</b><br/>"
                f"Инструмент: авто-напоминания в Telegram через 3 месяца после визита"
            )
            green_block = Table([[
                Paragraph(green_text, ParagraphStyle("gt", parent=ST["body"],
                                                     textColor=C_GREEN_ACC, leading=18)),
            ]], colWidths=[W])
            green_block.setStyle(TableStyle([
                ("BACKGROUND",    (0,0), (-1,-1), C_GREEN_LT),
                ("LINEBEFORE",    (0,0), (0,-1),  5, C_GREEN_ACC),
                ("LEFTPADDING",   (0,0), (-1,-1), 14),
                ("RIGHTPADDING",  (0,0), (-1,-1), 14),
                ("TOPPADDING",    (0,0), (-1,-1), 12),
                ("BOTTOMPADDING", (0,0), (-1,-1), 12),
            ]))
            story.append(Paragraph("Как это исправить", ST["h3"]))
            story.append(Spacer(1, 0.2*cm))
            story.append(green_block)

            # Топ-5 клиентов
            if m.get("top_clients_ltv"):
                story.append(Spacer(1, 0.7*cm))
                story.append(Paragraph("Топ-5 клиентов по выручке", ST["h3"]))
                story.append(Spacer(1, 0.2*cm))
                tc_rows = [[Paragraph(h, ST["th"]) for h in ("#", "Клиент", "Выручка")]]
                for i, (name, rev) in enumerate(m["top_clients_ltv"].items(), 1):
                    tc_rows.append([
                        Paragraph(str(i),        ST["td_c"]),
                        Paragraph(str(name),      ST["td"]),
                        Paragraph(fmt_money(rev), ST["td_bold"]),
                    ])
                tc = Table(tc_rows, colWidths=[1.5*cm, 10.5*cm, 5*cm])
                tc.setStyle(base_ts())
                story.append(tc)

            story.append(PageBreak())

        # ── СТРАНИЦА 3: ТОП УСЛУГ ────────────────────────────────────
        story += _section_header("Анализ услуг", ST, W)

        if (svc := m.get("services")) is not None and not svc.empty:
            p80 = m.get("pareto80")
            pareto_set = set((p80 if p80 is not None and not p80.empty else svc.head(1)).index.tolist())

            rows = [[
                Paragraph("Услуга",    ST["th"]),
                Paragraph("Выручка",   ST["th_r"]),
                Paragraph("Заказов",   ST["th_c"]),
                Paragraph("Ср. чек",   ST["th_r"]),
            ]]
            ts = base_ts()
            for i, (name, row) in enumerate(svc.head(10).iterrows(), start=1):
                is_p = name in pareto_set
                p_pfx = "★ " if is_p else ""
                rows.append([
                    Paragraph(f"{p_pfx}{str(name)[:40]}", ST["td_bold"] if is_p else ST["td"]),
                    Paragraph(fmt_money(row["revenue"]),   ST["td_bold"]),
                    Paragraph(fmt_num(row["count"]),       ST["td_c"]),
                    Paragraph(fmt_money(row["avg_check"]), ST["td_r"]),
                ])
                if is_p:
                    ts.add("BACKGROUND", (0,i), (-1,i), C_BLUE_LT)

            t = Table(rows, colWidths=[7.5*cm, 3.5*cm, 2.5*cm, 3.5*cm])
            t.setStyle(ts)
            story.append(t)
            story.append(Spacer(1, 0.3*cm))
            story.append(Paragraph(
                "★ — услуги, формирующие 80% выручки (правило Парето)",
                ST["legend"],
            ))
        else:
            story.append(Paragraph("Данные по услугам недоступны.", ST["body"]))

        story.append(PageBreak())

        # ── СТРАНИЦА 4: ЗАГРУЗКА ─────────────────────────────────────
        story += _section_header("Анализ загрузки", ST, W)

        if (wdl := m.get("wd_load")) is not None:
            story.append(Paragraph("По дням недели", ST["h3"]))
            story.append(Spacer(1, 0.2*cm))

            max_ord = wdl["orders"].max()
            min_ord = wdl[wdl["orders"] > 0]["orders"].min() if (wdl["orders"] > 0).any() else 0

            rows = [[Paragraph(h, sty) for h, sty in (
                ("День недели", ST["th"]), ("Заказов", ST["th_c"]),
                ("Выручка",     ST["th_r"]),("Ср. чек", ST["th_r"]),
                ("Загрузка",    ST["th_c"]),
            )]]
            ts = base_ts()
            ri = 1
            for idx, row in wdl.iterrows():
                if row["orders"] == 0:
                    continue
                pct  = int(row["orders"] / max_ord * 10) if max_ord else 0
                bar  = "█" * pct + "░" * (10 - pct)
                hi   = row["orders"] == max_ord
                lo   = row["orders"] == min_ord
                sty  = ST["green_hi"] if hi else (ST["red_lo"] if lo else ST["td"])
                rows.append([
                    Paragraph(row["name"],               sty),
                    Paragraph(fmt_num(row["orders"]),     sty),
                    Paragraph(fmt_money(row["revenue"]),  ST["td_r"]),
                    Paragraph(fmt_money(row["avg_check"]), ST["td_r"]),
                    Paragraph(bar,                        ST["td_c"]),
                ])
                ri += 1

            t = Table(rows, colWidths=[4.5*cm, 2.5*cm, 3.5*cm, 3*cm, 3.5*cm])
            t.setStyle(ts)
            story.append(t)
            story.append(Spacer(1, 0.2*cm))
            story.append(Paragraph("▲ зелёным — пиковый день  |  ▼ красным — провальный", ST["small"]))

        if (ml := m.get("master_load")) is not None and not ml.empty:
            story.append(Spacer(1, 0.7*cm))
            story.append(Paragraph("По мастерам", ST["h3"]))
            story.append(Spacer(1, 0.2*cm))
            rows = [[Paragraph(h, ST["th"]) for h in ("Мастер", "Заказов", "Выручка", "Ср. чек")]]
            for name, row in ml.iterrows():
                rows.append([
                    Paragraph(str(name)[:30], ST["td"]),
                    Paragraph(fmt_num(row["orders"]),     ST["td_c"]),
                    Paragraph(fmt_money(row["revenue"]),  ST["td_bold"]),
                    Paragraph(fmt_money(row["avg_check"]), ST["td_r"]),
                ])
            t = Table(rows, colWidths=[6*cm, 2.5*cm, 4.5*cm, 4*cm])
            t.setStyle(base_ts())
            story.append(t)

        story.append(PageBreak())

        # ── СТРАНИЦА 6: RFM-СЕГМЕНТАЦИЯ ─────────────────────────────
        rfm = m.get("rfm")
        if rfm:
            story += _section_header("Сегментация клиентов (RFM-анализ)", ST, W)
            story.append(Paragraph(
                "Кто ваши клиенты и что с ними делать",
                ST["small"],
            ))
            story.append(Spacer(1, 0.4*cm))

            rfm_order = ["champions", "loyal", "potential", "sleeping", "lost"]
            rfm_rows  = [[Paragraph(h, ST["th"]) for h in
                          ("Сегмент", "Клиентов", "Выручка", "Доля", "Что делать")]]
            ts = base_ts()
            total_rev_rfm = sum(rfm[k]["revenue"] for k in rfm_order if k in rfm)
            for ri, key in enumerate(rfm_order, 1):
                seg = rfm.get(key, {})
                if not seg:
                    continue
                rfm_rows.append([
                    Paragraph(seg["name"],             ST["td_bold"]),
                    Paragraph(fmt_num(seg["count"]),    ST["td_c"]),
                    Paragraph(fmt_money(seg["revenue"]),ST["td_bold"]),
                    Paragraph(f"{seg['pct']:.0f}%",    ST["td_c"]),
                    Paragraph(seg["action"],            ST["td"]),
                ])
                if key == "sleeping":
                    ts.add("BACKGROUND", (0,ri), (-1,ri), colors.HexColor("#fff3f3"))
                    ts.add("TEXTCOLOR",  (0,ri), (0,ri),  C_RED)

            rfm_tbl = Table(rfm_rows, colWidths=[3.5*cm, 2.5*cm, 3.5*cm, 2*cm, 5.5*cm])
            rfm_tbl.setStyle(ts)
            story.append(rfm_tbl)

            sl = rfm.get("sleeping", {})
            if sl.get("count", 0) > 0:
                story.append(Spacer(1, 0.6*cm))
                pot = sl["count"] * m.get("avg_check", 0) * 2
                react_txt = (
                    f"<b>Приоритет: реактивировать {fmt_num(sl['count'])} спящих клиентов.</b><br/>"
                    f"Потенциал: ~{pot:,.0f} ₽ выручки (2 визита на клиента)"
                )
                react_blk = Table([[
                    Paragraph(react_txt, ParagraphStyle("rfm_tip", parent=ST["body"],
                                                        textColor=C_RED, leading=18)),
                ]], colWidths=[W])
                react_blk.setStyle(TableStyle([
                    ("BACKGROUND",    (0,0), (-1,-1), colors.HexColor("#fff3f3")),
                    ("LINEBEFORE",    (0,0), (0,-1),  5, C_RED),
                    ("LEFTPADDING",   (0,0), (-1,-1), 14),
                    ("RIGHTPADDING",  (0,0), (-1,-1), 14),
                    ("TOPPADDING",    (0,0), (-1,-1), 12),
                    ("BOTTOMPADDING", (0,0), (-1,-1), 12),
                ]))
                story.append(react_blk)

            story.append(PageBreak())

        # ── СТРАНИЦА 7: AI-ВЫВОДЫ ────────────────────────────────────
        story += _section_header("Где сервис теряет деньги", ST, W)
        story.append(Paragraph(
            "Анализ на основе искусственного интеллекта (Claude)",
            ST["small"],
        ))
        story.append(Spacer(1, 0.4*cm))

        for block in blocks:
            story.append(KeepTogether(
                _insight_block(block, ST, W)
            ))
            story.append(Spacer(1, 0.5*cm))

        story.append(PageBreak())

        # ── СТРАНИЦА 8: РЕКОМЕНДАЦИИ ─────────────────────────────────
        story += _section_header("Приоритетные действия", ST, W)

        for i, block in enumerate(blocks[:3], start=1):
            rec = Table(
                [[
                    Paragraph(f"#{i}", ParagraphStyle(
                        f"rn{i}", fontName=FB, fontSize=22, textColor=C_WHITE,
                        alignment=TA_CENTER, leading=26,
                    )),
                    _rec_content(block, ST),
                ]],
                colWidths=[1.5*cm, 15.5*cm],
            )
            rec.setStyle(TableStyle([
                ("BACKGROUND", (0,0), (0,0), C_ACCENT),
                ("BACKGROUND", (1,0), (1,0), C_GRAY_LT),
                ("VALIGN",     (0,0), (-1,-1), "MIDDLE"),
                ("PADDING",    (0,0), (0,0), 12),
                ("PADDING",    (1,0), (1,0), 14),
            ]))
            story.append(rec)
            story.append(Spacer(1, 0.4*cm))

        story.append(Spacer(1, 0.6*cm))
        story.append(HRFlowable(width=W, thickness=2, color=C_ACCENT, spaceAfter=0))

        pot = Table(
            [[
                Paragraph("Суммарный потенциал роста прибыли", ST["pot_lbl"]),
                Paragraph(_total_potential(blocks), ST["pot_val"]),
            ]],
            colWidths=[9*cm, 8*cm],
        )
        pot.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), C_ACCENT),
            ("PADDING",    (0,0), (-1,-1), 16),
            ("VALIGN",     (0,0), (-1,-1), "MIDDLE"),
        ]))
        story.append(pot)

        # ── СТРАНИЦА 9: ЧТО ДАЛЬШЕ? ──────────────────────────────────
        story.append(PageBreak())

        C_BRAND_BLUE  = colors.HexColor("#2563EB")
        C_LIGHT_BG_PG = colors.HexColor("#EFF6FF")
        C_SLATE_GRAY  = colors.HexColor("#94A3B8")

        # Заголовок
        story.append(Paragraph("Что дальше?", ParagraphStyle(
            "next_h", fontName=FB, fontSize=22, textColor=C_ACCENT, leading=28,
        )))
        story.append(HRFlowable(width=W, thickness=3, color=C_BRAND_BLUE,
                                spaceBefore=6, spaceAfter=14))

        # Подзаголовок
        story.append(Paragraph(
            "Этот отчёт показывает где ваш сервис теряет деньги.<br/>"
            "Specto помогает это исправить автоматически.",
            ST["body"],
        ))
        story.append(Spacer(1, 0.7*cm))

        # Стили для блоков фич
        feat_icon_st = ParagraphStyle("feat_icon_st", fontName=F, fontSize=20,
                                      alignment=TA_CENTER, leading=26)
        feat_h_st    = ParagraphStyle("feat_h_st", fontName=FB, fontSize=11,
                                      textColor=C_ACCENT, alignment=TA_CENTER, leading=15)
        feat_t_st    = ParagraphStyle("feat_t_st", fontName=F, fontSize=9,
                                      textColor=C_BLACK, alignment=TA_CENTER, leading=13)

        feat1 = [
            Paragraph("🤖", feat_icon_st), Spacer(1, 6),
            Paragraph("Telegram-бот", feat_h_st), Spacer(1, 4),
            Paragraph(
                "Записывает клиентов 24/7 и автоматически<br/>"
                "возвращает их через 3 месяца",
                feat_t_st),
        ]
        feat2 = [
            Paragraph("📊", feat_icon_st), Spacer(1, 6),
            Paragraph("Ежемесячный отчёт", feat_h_st), Spacer(1, 4),
            Paragraph(
                "Каждый месяц новый анализ —<br/>"
                "видите динамику и новые точки роста",
                feat_t_st),
        ]
        feat3 = [
            Paragraph("📈", feat_icon_st), Spacer(1, 6),
            Paragraph("Рост выручки", feat_h_st), Spacer(1, 4),
            Paragraph(
                "Средний клиент Specto увеличивает<br/>"
                "выручку на 15-20% за первые 3 месяца",
                feat_t_st),
        ]

        feats_tbl = Table([[feat1, feat2, feat3]], colWidths=[W/3]*3)
        feats_tbl.setStyle(TableStyle([
            ("BACKGROUND",  (0,0), (-1,-1), C_LIGHT_BG_PG),
            ("LINEABOVE",   (0,0), (-1,0),  3, C_BRAND_BLUE),
            ("PADDING",     (0,0), (-1,-1), 12),
            ("VALIGN",      (0,0), (-1,-1), "TOP"),
        ]))
        story.append(feats_tbl)
        story.append(Spacer(1, 0.7*cm))

        # Большой CTA-блок
        cta_tbl = Table([
            [Paragraph("Первый месяц — бесплатно", ParagraphStyle(
                "cta_h", fontName=FB, fontSize=18, textColor=C_WHITE,
                alignment=TA_CENTER, leading=24,
            ))],
            [Spacer(1, 8)],
            [Paragraph(
                "Подключите сервис сегодня и уже через 7 дней<br/>"
                "получите следующий отчёт автоматически",
                ParagraphStyle("cta_sub", fontName=F, fontSize=12, textColor=C_WHITE,
                               alignment=TA_CENTER, leading=17),
            )],
        ], colWidths=[W])
        cta_tbl.setStyle(TableStyle([
            ("BACKGROUND",    (0,0), (-1,-1), C_ACCENT),
            ("PADDING",       (0,0), (-1,-1), 20),
            ("BOTTOMPADDING", (0,2), (-1,2),  16),
        ]))
        story.append(cta_tbl)

        # Кнопка
        btn_tbl = Table([[
            Paragraph("Написать в Telegram → @NickG13", ParagraphStyle(
                "btn_lbl", fontName=FB, fontSize=14, textColor=C_WHITE,
                alignment=TA_CENTER, leading=18,
            )),
        ]], colWidths=[W])
        btn_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), C_BRAND_BLUE),
            ("PADDING",    (0,0), (-1,-1), 14),
        ]))
        story.append(btn_tbl)
        story.append(Spacer(1, 0.5*cm))

        # Футер страницы
        story.append(Paragraph("Specto · specto.ru · @NickG13", ParagraphStyle(
            "pg9_footer", fontSize=9, textColor=C_SLATE_GRAY,
            alignment=TA_CENTER, leading=12,
        )))

        doc.build(story)
        print(f"  ✓ Сохранён: {output_path}")


# ── PDF-хелперы (модульный уровень) ──────────────────────────────────

def _section_header(title: str, ST: dict, W: float) -> list:
    return [
        Paragraph(title, ST["h2"]),
        HRFlowable(width=W, thickness=1, color=C_ACCENT, spaceBefore=4, spaceAfter=14),
    ]


def _insight_block(block: dict, ST: dict, W: float) -> list:
    """Одна карточка AI-вывода."""
    elems = []

    hdr = Table(
        [[Paragraph("🔴", ST["body"]),
          Paragraph(block.get("problem", ""), ST["insight_h"])]],
        colWidths=[0.8*cm, W - 0.8*cm],
    )
    hdr.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), C_ACCENT),
        ("PADDING",    (0,0), (-1,-1), 10),
        ("VALIGN",     (0,0), (-1,-1), "MIDDLE"),
    ]))
    elems.append(hdr)

    det_rows = []
    if block.get("losses"):
        det_rows.append([
            Paragraph("💸 ПОТЕРИ",  ST["insight_lbl"]),
            Paragraph(block["losses"], ST["insight_red"]),
        ])
    if block.get("solution"):
        det_rows.append([
            Paragraph("🔧 РЕШЕНИЕ", ST["insight_lbl"]),
            Paragraph(block["solution"], ST["body"]),
        ])
    if block.get("effect"):
        det_rows.append([
            Paragraph("📈 ЭФФЕКТ",  ST["insight_lbl"]),
            Paragraph(block["effect"], ST["insight_grn"]),
        ])

    if det_rows:
        dt = Table(det_rows, colWidths=[3*cm, W - 3*cm])
        dt.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), C_GRAY_LT),
            ("LINEBELOW",  (0,0), (-1,-2), 0.3, C_GRAY_MD),
            ("PADDING",    (0,0), (-1,-1), 9),
            ("VALIGN",     (0,0), (-1,-1), "TOP"),
        ]))
        elems.append(dt)

    return elems


def _rec_content(block: dict, ST: dict) -> list:
    """Содержимое ячейки рекомендации."""
    parts = []
    if block.get("problem"):
        parts.append(Paragraph(block["problem"], ST["h3"]))
    if block.get("solution"):
        parts += [Spacer(1, 4), Paragraph(f"→ {block['solution']}", ST["body"])]
    if block.get("effect"):
        parts += [Spacer(1, 4),
                  Paragraph(f"Эффект: {block['effect']}", ST["insight_grn"])]
    return parts


def _parse_insights(text: str) -> list:
    """Разбивает ответ Claude на структурированные блоки."""
    blocks, cur = [], {}
    for line in text.strip().splitlines():
        line = line.strip()
        if not line:
            continue
        if "🔴" in line:
            if cur:
                blocks.append(cur)
            cur = {"problem": re.sub(r"🔴\s*ПРОБЛЕМА:\s*", "", line, flags=re.I).strip()}
        elif "💸" in line:
            cur["losses"]   = re.sub(r"💸\s*ПОТЕРИ:\s*",   "", line, flags=re.I).strip()
        elif "🔧" in line:
            cur["solution"] = re.sub(r"🔧\s*РЕШЕНИЕ:\s*",  "", line, flags=re.I).strip()
        elif "📈" in line:
            cur["effect"]   = re.sub(r"📈\s*ЭФФЕКТ:\s*",   "", line, flags=re.I).strip()
    if cur:
        blocks.append(cur)

    if not blocks:
        # Если формат не распознан — показываем весь текст как один блок
        blocks = [{"problem": "Анализ AI", "solution": text, "losses": "", "effect": ""}]
    return blocks


def _total_potential(blocks: list) -> str:
    """Суммирует потенциальный эффект из текста выводов."""
    total = 0
    for b in blocks:
        nums = re.findall(r"(\d[\d\s]*(?:000|млн))", b.get("losses", "").replace(" ", ""))
        for n in nums:
            try:
                total += int(re.sub(r"\D", "", n))
            except ValueError:
                pass
    return fmt_money(total) + " в месяц" if total > 0 else "Оценка в тексте выводов"


def _fallback_insights() -> str:
    return """\
🔴 ПРОБЛЕМА: Низкий процент повторных клиентов
💸 ПОТЕРИ: ~90 000 ₽/мес
🔧 РЕШЕНИЕ: Внедрить WhatsApp-рассылку с напоминанием о ТО через 5 000–7 000 км
📈 ЭФФЕКТ: +20% повторных визитов, +180 000 ₽/мес

🔴 ПРОБЛЕМА: Неравномерная загрузка по дням недели
💸 ПОТЕРИ: ~50 000 ₽/мес
🔧 РЕШЕНИЕ: Скидка 10% на работы в понедельник и пятницу до 12:00
📈 ЭФФЕКТ: +25% загрузки в слабые дни, +50 000 ₽/мес

🔴 ПРОБЛЕМА: Упущенные допродажи при каждом визите
💸 ПОТЕРИ: ~70 000 ₽/мес
🔧 РЕШЕНИЕ: Обязательный осмотр кузова, тормозов и жидкостей с чек-листом для каждого заказа
📈 ЭФФЕКТ: +12% к среднему чеку, +70 000 ₽/мес

⚠ Примечание: анализ сгенерирован без Claude API (ключ не найден)."""


# ── Точка входа ───────────────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(
        description="Анализатор CRM автосервиса — генерирует PDF-отчёт с AI-выводами",
    )
    ap.add_argument("--file",   "-f", help="Путь к Excel-файлу")
    ap.add_argument("--name",   "-n", help="Название автосервиса")
    ap.add_argument("--output", "-o", help="Папка для PDF (по умолчанию: output/)")
    args = ap.parse_args()

    print("=" * 56)
    print("  Анализатор CRM автосервиса  |  Claude-powered  ")
    print("=" * 56)

    file_path = args.file or input("\nПуть к файлу данных (Excel/CSV): ").strip().strip('"')
    if not os.path.exists(file_path):
        sys.exit(f"Файл не найден: {file_path}")

    svc_name = args.name or input("Название автосервиса: ").strip() or "Автосервис"

    out_dir = args.output or "output"
    os.makedirs(out_dir, exist_ok=True)

    ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe = re.sub(r"[^\w\s-]", "_", svc_name)
    pdf  = os.path.join(out_dir, f"audit_{safe}_{ts}.pdf")

    analyzer = STOAnalyzer(file_path, svc_name)
    analyzer.load_data()
    analyzer.detect_columns()
    analyzer.calculate_metrics()
    insights = analyzer.get_ai_insights()
    analyzer.generate_pdf(insights, pdf)

    print(f"\n✨ Готово! Отчёт: {pdf}")
    print("=" * 56)


if __name__ == "__main__":
    main()
