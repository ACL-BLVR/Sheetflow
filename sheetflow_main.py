"""
SheetFlow Analytics — Python Financial ETL & Native Excel Builder
=================================================================
Autor: Alejandro Arcila (Ingeniería de Sistemas)

¿Qué hace este servidor en Python?
1. Recibe filas o archivos financieros y ejecuta un pipeline ETL completo:
   - Parseo inteligente de monedas y fechas heterogéneas.
   - Deduplicación automática y bitácora de calidad de datos (0-100).
   - Detección estadística de anomalías usando Z-Score (z = (x - mu) / sigma).
   - Agregación semanal P&L (Ingresos, Gastos, Utilidad, Margen %).
2. Genera reportes nativos de Excel (.xlsx) usando OpenPyXL con:
   - Fórmulas vivas de Excel (SUM, SUMIFS, COUNTIFS).
   - Gráfico de barras nativo editable incrustado dentro del archivo Excel.
3. Sirve directamente la interfaz web (`sheetflow_analytics.html`) en `/`.

Cómo ejecutarlo en tu PC:
    pip install -r sheetflow_requirements.txt
    python -m uvicorn sheetflow_main:app --reload
"""

from datetime import date, datetime, timedelta
import io
import math
import os
from pathlib import Path
import re
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from pydantic import BaseModel, Field

BASE_DIR = Path(__file__).resolve().parent

app = FastAPI(
    title="SheetFlow Analytics — Python Financial ETL API",
    description=(
        "Automated Excel/CSV ETL pipeline with duplicate interception, Z-Score statistical "
        "outlier detection, weekly P&L aggregation, and native OpenPyXL live-formula reports."
    ),
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# =============================================================================
# 1. ESQUEMAS PYDANTIC
# =============================================================================
class AnalyzeRowsRequest(BaseModel):
    headers: List[str] = Field(default_factory=list)
    rows: List[List[Any]] = Field(default_factory=list)
    headerRowOffset: int = Field(default=2, ge=1)
    dateIdx: int = Field(default=0)
    incomeIdx: int = Field(default=-1)
    expenseIdx: int = Field(default=-1)
    catIdx: int = Field(default=-1)
    dedupe: bool = Field(default=True)


class ExportExcelRequest(BaseModel):
    filename: str = "sheetflow_report.xlsx"
    cleanRows: List[Dict[str, Any]] = Field(default_factory=list)
    weeks: List[Dict[str, Any]] = Field(default_factory=list)
    categories: List[Dict[str, Any]] = Field(default_factory=list)
    kpis: Dict[str, Any] = Field(default_factory=dict)


# =============================================================================
# 2. UTILIDADES DE PARSEO Y MOTOR ETL ESTADÍSTICO
# =============================================================================
def parse_number(value: Any) -> Optional[float]:
    """Convierte montos con símbolos de moneda o separadores mixtos a float."""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value) if math.isfinite(value) else None
    if value is None or str(value).strip() == "":
        return 0.0
    cleaned = re.sub(r"[^\d,.\-]", "", str(value))
    if not re.search(r"\d", cleaned):
        return None
    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        cleaned = cleaned.replace(",", ".")
    try:
        return float(cleaned)
    except ValueError:
        return None


def parse_date(value: Any) -> Optional[date]:
    """Soporta fechas ISO, DD/MM/YYYY y números seriales de Excel."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and 20000 < value < 80000:
        return (datetime(1899, 12, 30) + timedelta(days=int(round(value)))).date()
    if not isinstance(value, str):
        return None

    s = value.strip()
    if not s:
        return None

    iso_match = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if iso_match:
        try:
            return date(int(iso_match.group(1)), int(iso_match.group(2)), int(iso_match.group(3)))
        except ValueError:
            return None

    dmy_match = re.match(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$", s)
    if dmy_match:
        day_val = int(dmy_match.group(1))
        month_val = int(dmy_match.group(2))
        year_val = int(dmy_match.group(3))
        if year_val < 100:
            year_val += 2000
        try:
            return date(year_val, month_val, day_val)
        except ValueError:
            return None
    return None


def monday_of_week(d: date) -> date:
    """Devuelve el lunes correspondiente a la semana ISO de una fecha."""
    return d - timedelta(days=d.weekday())


def run_python_etl(req: AnalyzeRowsRequest) -> Dict[str, Any]:
    """Ejecuta limpieza, deduplicación, agregación P&L y detección Z-Score."""
    seen_fingerprints = set()
    clean_rows: List[Dict[str, Any]] = []
    hygiene_log: List[Dict[str, Any]] = []

    duplicates_count = 0
    bad_amount_count = 0
    missing_date_count = 0

    for idx, raw_row in enumerate(req.rows):
        if not raw_row or not any(c is not None and str(c).strip() != "" for c in raw_row):
            continue

        excel_row = req.headerRowOffset + idx
        inc_raw = raw_row[req.incomeIdx] if 0 <= req.incomeIdx < len(raw_row) else 0
        exp_raw = raw_row[req.expenseIdx] if 0 <= req.expenseIdx < len(raw_row) else 0

        inc = parse_number(inc_raw)
        exp = parse_number(exp_raw)
        if inc is None or exp is None:
            bad_amount_count += 1
            hygiene_log.append(
                {
                    "row": excel_row,
                    "type": "invalid_amount",
                    "detail": f'Income="{inc_raw}", Expense="{exp_raw}"',
                    "action": "Excluded by Python ETL",
                }
            )
            continue

        date_raw = raw_row[req.dateIdx] if 0 <= req.dateIdx < len(raw_row) else None
        parsed_dt = parse_date(date_raw)
        iso_dt = parsed_dt.isoformat() if parsed_dt else ""
        if not parsed_dt:
            missing_date_count += 1
            hygiene_log.append(
                {
                    "row": excel_row,
                    "type": "missing_date",
                    "detail": f'Raw date="{date_raw}"',
                    "action": "Grouped as Undated",
                }
            )

        category = "General"
        if 0 <= req.catIdx < len(raw_row):
            cat_str = str(raw_row[req.catIdx] or "").strip()
            category = cat_str if cat_str else "Uncategorized"

        fingerprint = tuple(str(c if c is not None else "").strip().lower() for c in raw_row)
        if fingerprint in seen_fingerprints:
            duplicates_count += 1
            hygiene_log.append(
                {
                    "row": excel_row,
                    "type": "duplicate",
                    "detail": f"{iso_dt or 'N/A'} | {category} | ${inc or exp:,.2f}",
                    "action": "Removed by Python ETL" if req.dedupe else "Flagged (kept)",
                }
            )
            if req.dedupe:
                continue
        else:
            seen_fingerprints.add(fingerprint)

        clean_rows.append(
            {
                "excelRow": excel_row,
                "date": iso_dt,
                "weekKey": monday_of_week(parsed_dt).isoformat() if parsed_dt else "undated",
                "category": category,
                "income": round(inc, 2),
                "expense": round(exp, 2),
            }
        )

    # Agregaciones por semana y por categoría
    week_map: Dict[str, Dict[str, Any]] = {}
    cat_map: Dict[str, Dict[str, Any]] = {}
    total_income = 0.0
    total_expense = 0.0
    valid_dates: List[str] = []

    for r in clean_rows:
        total_income += r["income"]
        total_expense += r["expense"]
        if r["date"]:
            valid_dates.append(r["date"])

        wk = week_map.setdefault(
            r["weekKey"], {"weekKey": r["weekKey"], "income": 0.0, "expense": 0.0, "count": 0}
        )
        wk["income"] += r["income"]
        wk["expense"] += r["expense"]
        wk["count"] += 1

        ct = cat_map.setdefault(
            r["category"], {"category": r["category"], "income": 0.0, "expense": 0.0, "count": 0}
        )
        ct["income"] += r["income"]
        ct["expense"] += r["expense"]
        ct["count"] += 1

    weeks = []
    for w in sorted(week_map.values(), key=lambda x: (x["weekKey"] == "undated", x["weekKey"])):
        net = round(w["income"] - w["expense"], 2)
        margin = round((net / w["income"]) * 100, 1) if w["income"] > 0 else 0.0
        weeks.append(
            {
                "weekKey": w["weekKey"],
                "income": round(w["income"], 2),
                "expense": round(w["expense"], 2),
                "net": net,
                "marginPct": margin,
                "count": w["count"],
            }
        )

    categories = []
    for c in sorted(cat_map.values(), key=lambda x: -(x["income"] + x["expense"])):
        categories.append(
            {
                "category": c["category"],
                "income": round(c["income"], 2),
                "expense": round(c["expense"], 2),
                "net": round(c["income"] - c["expense"], 2),
                "count": c["count"],
            }
        )

    # Detección estadística de anomalías (Z-Score >= 2.0)
    anomalies: List[Dict[str, Any]] = []
    for field_name in ("expense", "income"):
        positive_rows = [r for r in clean_rows if r[field_name] > 0]
        if len(positive_rows) < 4:
            continue
        mean_val = sum(r[field_name] for r in positive_rows) / len(positive_rows)
        variance = sum((r[field_name] - mean_val) ** 2 for r in positive_rows) / len(positive_rows)
        std_dev = math.sqrt(variance)
        if std_dev <= 0:
            continue

        for r in positive_rows:
            z = (r[field_name] - mean_val) / std_dev
            if abs(z) >= 2.0:
                anomalies.append(
                    {
                        "excelRow": r["excelRow"],
                        "date": r["date"] or "undated",
                        "category": r["category"],
                        "type": field_name,
                        "amount": r[field_name],
                        "mean": round(mean_val, 2),
                        "zScore": round(z, 2),
                    }
                )

    anomalies.sort(key=lambda a: -abs(a["zScore"]))

    total_seen = len(clean_rows) + bad_amount_count + (duplicates_count if req.dedupe else 0)
    total_issues = duplicates_count + bad_amount_count + missing_date_count
    quality_score = (
        max(40, min(100, round(((total_seen - total_issues) / total_seen) * 100)))
        if total_seen > 0
        else 100
    )

    net_profit = round(total_income - total_expense, 2)
    net_margin = round((net_profit / total_income) * 100, 1) if total_income > 0 else 0.0

    return {
        "engine": "python-fastapi-etl",
        "kpis": {
            "totalIncome": round(total_income, 2),
            "totalExpense": round(total_expense, 2),
            "netProfit": net_profit,
            "netMarginPct": net_margin,
            "qualityScore": quality_score,
            "cleanCount": len(clean_rows),
            "weekCount": len([w for w in weeks if w["weekKey"] != "undated"]),
            "minDate": min(valid_dates) if valid_dates else None,
            "maxDate": max(valid_dates) if valid_dates else None,
        },
        "audit": {
            "duplicatesCount": duplicates_count,
            "badAmountCount": bad_amount_count,
            "missingDateCount": missing_date_count,
            "anomaliesCount": len(anomalies),
            "hygieneLog": hygiene_log,
            "anomalies": anomalies,
        },
        "weeks": weeks,
        "categories": categories,
        "cleanRows": clean_rows,
    }


# =============================================================================
# 3. GENERADOR NATIVO DE EXCEL CON FÓRMULAS VIVAS Y GRÁFICO (OPENPYXL)
# =============================================================================
def build_openpyxl_workbook(req: ExportExcelRequest) -> bytes:
    """Construye un .xlsx ejecutivo con fórmulas SUM/SUMIFS/COUNTIFS y BarChart nativo."""
    wb = Workbook()
    sr = wb.active
    sr.title = "Executive_Report"
    sr.views.sheetView[0].showGridLines = False

    sd = wb.create_sheet(title="Clean_Data")

    dark_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    white_bold = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    money_fmt = "$#,##0.00;[Red]-$#,##0.00"
    date_fmt = "yyyy-mm-dd"

    # --- Pestaña 2: Clean_Data ---
    sd.append(["Date", "Category", "Revenue_USD", "Expenses_USD"])
    for cell in sd[1]:
        cell.fill = dark_fill
        cell.font = white_bold

    for r in req.cleanRows:
        dt_obj = parse_date(r.get("date"))
        sd.append(
            [
                dt_obj if dt_obj else "Undated",
                r.get("category", "General"),
                float(r.get("income", 0)),
                float(r.get("expense", 0)),
            ]
        )

    for row in sd.iter_rows(min_row=2, max_row=sd.max_row):
        if isinstance(row[0].value, date):
            row[0].number_format = date_fmt
        row[2].number_format = money_fmt
        row[3].number_format = money_fmt

    sd.column_dimensions["A"].width = 14
    sd.column_dimensions["B"].width = 24
    sd.column_dimensions["C"].width = 16
    sd.column_dimensions["D"].width = 16
    sd.freeze_panes = "A2"

    # --- Pestaña 1: Executive_Report ---
    widths = {"A": 16, "B": 14, "C": 16, "D": 16, "E": 16, "F": 14}
    for col, w in widths.items():
        sr.column_dimensions[col].width = w

    sr["A1"] = "SheetFlow Analytics — Executive Financial Report"
    sr["A1"].font = Font(size=16, bold=True, color="0F172A")
    sr["A2"] = f"Generated by Python (OpenPyXL) from {req.filename} | Data Quality: {req.kpis.get('qualityScore', 100)}/100"
    sr["A2"].font = Font(size=10, color="64748B")

    kpi_cells = [
        ("A", "Total Revenue", "=SUM(Clean_Data!$C:$C)", "059669"),
        ("C", "Total Expenses", "=SUM(Clean_Data!$D:$D)", "E11D48"),
        ("E", "Net Profit", "=A5-C5", "0F172A"),
    ]
    for col, label, formula, color_hex in kpi_cells:
        sr[f"{col}4"] = label
        sr[f"{col}4"].font = Font(bold=True, color="64748B")
        sr[f"{col}5"] = formula
        sr[f"{col}5"].number_format = money_fmt
        sr[f"{col}5"].font = Font(size=14, bold=True, color=color_hex)

    headers = ["Week Start", "Week End", "Revenue", "Expenses", "Net Profit", "Rows"]
    for idx, text in enumerate(headers, start=1):
        c = sr.cell(row=7, column=idx, value=text)
        c.fill = dark_fill
        c.font = white_bold
        c.alignment = Alignment(horizontal="left" if idx <= 2 else "right")

    dated_weeks = [w for w in req.weeks if w.get("weekKey") != "undated"]
    row_cursor = 8
    for w in dated_weeks:
        start_dt = parse_date(w.get("weekKey"))
        if not start_dt:
            continue
        sr.cell(row=row_cursor, column=1, value=start_dt).number_format = date_fmt
        c_end = sr.cell(row=row_cursor, column=2, value=f"=A{row_cursor}+6")
        c_end.number_format = date_fmt
        c_inc = sr.cell(
            row=row_cursor,
            column=3,
            value=f'=SUMIFS(Clean_Data!$C:$C,Clean_Data!$A:$A,">="&$A{row_cursor},Clean_Data!$A:$A,"<"&$A{row_cursor}+7)',
        )
        c_inc.number_format = money_fmt
        c_exp = sr.cell(
            row=row_cursor,
            column=4,
            value=f'=SUMIFS(Clean_Data!$D:$D,Clean_Data!$A:$A,">="&$A{row_cursor},Clean_Data!$A:$A,"<"&$A{row_cursor}+7)',
        )
        c_exp.number_format = money_fmt
        c_net = sr.cell(row=row_cursor, column=5, value=f"=C{row_cursor}-D{row_cursor}")
        c_net.number_format = money_fmt
        sr.cell(
            row=row_cursor,
            column=6,
            value=f'=COUNTIFS(Clean_Data!$A:$A,">="&$A{row_cursor},Clean_Data!$A:$A,"<"&$A{row_cursor}+7)',
        )
        row_cursor += 1

    last_data_row = max(8, row_cursor - 1)
    sr.cell(row=row_cursor, column=1, value="TOTAL").font = Font(bold=True)
    for col_idx, col_letter in [(3, "C"), (4, "D"), (5, "E"), (6, "F")]:
        c = sr.cell(row=row_cursor, column=col_idx, value=f"=SUM({col_letter}8:{col_letter}{last_data_row})")
        c.font = Font(bold=True)
        if col_idx <= 5:
            c.number_format = money_fmt

    # Gráfico nativo editable en Excel (BarChart)
    if dated_weeks:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Weekly Revenue vs. Expenses"
        chart.y_axis.title = "USD"
        chart.x_axis.title = "Week Start"
        data_ref = Reference(sr, min_col=3, max_col=4, min_row=7, max_row=last_data_row)
        cats_ref = Reference(sr, min_col=1, min_row=8, max_row=last_data_row)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.width = 18
        chart.height = 10
        sr.add_chart(chart, f"A{row_cursor + 2}")

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


# =============================================================================
# 4. ENDPOINTS REST
# =============================================================================
@app.get("/api/v1/health", tags=["System"])
def health_check() -> Dict[str, Any]:
    return {
        "status": "ok",
        "service": "sheetflow-analytics-etl",
        "engine": "python-fastapi-etl",
        "version": "1.0.0",
    }


@app.post("/api/v1/analyze/rows", tags=["ETL Pipeline"])
def analyze_rows(req: AnalyzeRowsRequest) -> Dict[str, Any]:
    """Ejecuta el pipeline ETL completo en Python sobre filas estructuradas."""
    try:
        return run_python_etl(req)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"ETL processing error: {exc}") from exc


@app.post("/api/v1/export/xlsx", tags=["Excel Automation"])
def export_excel(req: ExportExcelRequest) -> StreamingResponse:
    """Genera y transmite un archivo .xlsx nativo con fórmulas vivas y BarChart."""
    try:
        xlsx_bytes = build_openpyxl_workbook(req)
        safe_name = re.sub(r"[^a-zA-Z0-9_\-.]", "_", req.filename.rsplit(".", 1)[0])
        return StreamingResponse(
            io.BytesIO(xlsx_bytes),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": f'attachment; filename="{safe_name}_executive_report.xlsx"'
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Excel build error: {exc}") from exc


@app.get("/", response_class=HTMLResponse, include_in_schema=False)
def serve_frontend():
    """Sirve la interfaz web directamente desde Python."""
    for candidate in (BASE_DIR / "sheetflow_analytics.html", BASE_DIR / "index.html"):
        if candidate.exists():
            return FileResponse(candidate)
    return HTMLResponse(
        "<h1>SheetFlow Analytics Python ETL Active</h1><p>Open <a href='/docs'>/docs</a> to test the API.</p>"
    )


if __name__ == "__main__":
    import uvicorn

    port = int(os.getenv("PORT", "8000"))
    uvicorn.run("sheetflow_main:app", host="0.0.0.0", port=port, reload=True)