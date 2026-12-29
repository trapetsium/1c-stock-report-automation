import argparse
import logging
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------- НАСТРОЙКИ ----------
BASE_DIR = Path(__file__).resolve().parent
DEFAULT_STOCK = BASE_DIR / "mock_warehouse.xlsx"
DEFAULT_SUPPLIERS = BASE_DIR / "mock_suppliers.xlsx"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("inventory_report")


# ---------- ЗАГРУЗКА И ОЧИСТКА (1С-СТИЛЬ) ----------
def _clean_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = (
        df.columns.astype(str)
        .str.replace("\n", " ", regex=False)
        .str.replace("\xa0", " ", regex=False)
        .str.strip()
    )
    return df


def _clean_numeric(series: pd.Series) -> pd.Series:
    s = (
        series.astype(str)
        .str.replace("\xa0", "", regex=False)
        .str.replace(" ", "", regex=False)
        .str.replace(",", ".", regex=False)
        .str.strip()
    )
    return pd.to_numeric(s, errors="coerce")


def load_1c_table(path: Path, numeric_cols: list[str]) -> pd.DataFrame:
    """Читает XLSX или CSV (cp1251/utf-8, ;/,) и чистит типовые артефакты 1С."""
    if not path.exists():
        raise FileNotFoundError(f"Файл не найден: {path}")

    logger.info("Чтение: %s", path.name)
    suffix = path.suffix.lower()

    if suffix == ".csv":
        df = None
        last_err = None
        for enc in ("utf-8-sig", "cp1251", "utf-8"):
            for sep in (";", ",", "\t"):
                try:
                    candidate = pd.read_csv(path, encoding=enc, sep=sep, dtype=str)
                    if len(candidate.columns) > 1:
                        df = candidate
                        logger.info("CSV: encoding=%s, sep=%r", enc, sep)
                        break
                except Exception as err:
                    last_err = err
            if df is not None:
                break
        if df is None:
            raise RuntimeError(f"Не удалось прочитать CSV: {path}") from last_err
    elif suffix in (".xlsx", ".xls"):
        df = pd.read_excel(path, dtype=str)
    else:
        raise ValueError(f"Неподдерживаемый формат: {suffix}")

    df = _clean_columns(df)
    df = df.dropna(how="all")

    not_empty = ~df.apply(
        lambda col: col.astype(str).str.strip().isin(["", "nan", "None", "NaN"])
    ).all(axis=1)
    df = df[not_empty].copy()

    for col in numeric_cols:
        if col in df.columns:
            df[col] = _clean_numeric(df[col])

    for col in df.columns:
        if col not in numeric_cols:
            df[col] = df[col].astype(str).str.strip()

    return df.reset_index(drop=True)


def validate_columns(df: pd.DataFrame, required: list[str], table_name: str) -> None:
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"В таблице '{table_name}' нет колонок: {missing}")


# ---------- АНАЛИТИКА ----------
def build_analytics(stock: pd.DataFrame, suppliers: pd.DataFrame) -> dict[str, pd.DataFrame]:
    stock = stock.copy()
    suppliers = suppliers.copy()

    stock["Номенклатура"] = stock["Номенклатура"].astype(str).str.strip()
    suppliers["Номенклатура"] = suppliers["Номенклатура"].astype(str).str.strip()

    stock["Сумма_остатка"] = stock["Количество"] * stock["Цена"]

    enriched = stock.merge(
        suppliers[["Номенклатура", "Поставщик", "Срок_поставки_дней"]],
        on="Номенклатура",
        how="left",
    )

    enriched["Есть_поставщик"] = enriched["Поставщик"].notna()
    enriched["Поставщик"] = enriched["Поставщик"].fillna("Не указан")
    enriched["Срок_поставки_дней"] = (
        enriched["Срок_поставки_дней"].fillna(0).astype(int)
    )

    by_warehouse = (
        enriched.groupby("Склад", as_index=False)
        .agg(
            Позиций=("Номенклатура", "count"),
            Всего_единиц=("Количество", "sum"),
            Общая_стоимость=("Сумма_остатка", "sum"),
        )
        .sort_values("Общая_стоимость", ascending=False)
    )
    total_value = by_warehouse["Общая_стоимость"].sum()
    by_warehouse["Доля_стоимости_%"] = (
        (by_warehouse["Общая_стоимость"] / total_value * 100).round(1)
        if total_value
        else 0.0
    )

    by_item = (
        enriched.groupby("Номенклатура", as_index=False)
        .agg(
            Всего_единиц=("Количество", "sum"),
            Общая_стоимость=("Сумма_остатка", "sum"),
            Поставщик=("Поставщик", "first"),
            Срок_поставки_дней=("Срок_поставки_дней", "first"),
        )
        .sort_values("Общая_стоимость", ascending=False)
    )

    mask = (
        (enriched["Количество"] <= 0)
        | (~enriched["Есть_поставщик"])
        | (enriched["Срок_поставки_дней"] > 7)
    )
    attention = enriched[mask].copy()

    def reason(row: pd.Series) -> str:
        r = []
        if row["Количество"] <= 0:
            r.append("нулевой/отрицательный остаток")
        if not row["Есть_поставщик"]:
            r.append("нет поставщика")
        if row["Срок_поставки_дней"] > 7:
            r.append("срок поставки > 7 дней")
        return "; ".join(r)

    if not attention.empty:
        attention["Причина"] = attention.apply(reason, axis=1)

    kpi = pd.DataFrame(
        [
            {"Показатель": "Всего складских строк", "Значение": len(enriched)},
            {"Показатель": "Уникальных номенклатур", "Значение": enriched["Номенклатура"].nunique()},
            {"Показатель": "Складов в отчёте", "Значение": enriched["Склад"].nunique()},
            {"Показатель": "Общая стоимость остатков, руб.", "Значение": round(float(enriched["Сумма_остатка"].sum()), 2)},
            {"Показатель": "Позиций без поставщика", "Значение": int((~enriched["Есть_поставщик"]).sum())},
            {"Показатель": "Проблемных строк", "Значение": len(attention)},
            {"Показатель": "Дата формирования", "Значение": datetime.now().strftime("%d.%m.%Y %H:%M")},
        ]
    )

    logger.info(
        "Аналитика готова: строк=%d, сумма=%.2f, проблем=%d",
        len(enriched),
        enriched["Сумма_остатка"].sum(),
        len(attention),
    )

    return {
        "kpi": kpi,
        "enriched": enriched.drop(columns=["Есть_поставщик"]),
        "by_warehouse": by_warehouse,
        "by_item": by_item,
        "attention": attention,
    }


# ---------- ОФОРМЛЕНИЕ EXCEL ----------
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")


def style_sheet(ws, df: pd.DataFrame, money_cols=(), int_cols=(), warn=False) -> None:
    money_cols = set(money_cols)
    int_cols = set(int_cols)

    for col_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER

    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"
    if ws.dimensions:
        ws.auto_filter.ref = ws.dimensions

    for col_idx, col_name in enumerate(df.columns, start=1):
        max_len = len(str(col_name))
        for val in df[col_name].astype(str):
            max_len = max(max_len, len(val))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len * 1.2 + 3, 12), 45)

    for row_idx in range(2, len(df) + 2):
        for col_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center")
            if col_name in money_cols:
                cell.number_format = "#,##0.00"
            elif col_name in int_cols:
                cell.number_format = "#,##0"
            if warn:
                cell.fill = WARN_FILL


def save_report(data: dict[str, pd.DataFrame], path: Path) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        data["kpi"].to_excel(writer, sheet_name="KPI", index=False)
        data["enriched"].to_excel(writer, sheet_name="Остатки_и_Поставщики", index=False)
        data["by_warehouse"].to_excel(writer, sheet_name="По_складам", index=False)
        data["by_item"].to_excel(writer, sheet_name="По_товарам", index=False)
        data["attention"].to_excel(writer, sheet_name="Требует_внимания", index=False)

        wb = writer.book
        style_sheet(wb["KPI"], data["kpi"])
        style_sheet(
            wb["Остатки_и_Поставщики"],
            data["enriched"],
            money_cols=["Цена", "Сумма_остатка"],
            int_cols=["Количество", "Срок_поставки_дней"],
        )
        style_sheet(
            wb["По_складам"],
            data["by_warehouse"],
            money_cols=["Общая_стоимость"],
            int_cols=["Позиций", "Всего_единиц"],
        )
        style_sheet(
            wb["По_товарам"],
            data["by_item"],
            money_cols=["Общая_стоимость"],
            int_cols=["Всего_единиц", "Срок_поставки_дней"],
        )
        style_sheet(
            wb["Требует_внимания"],
            data["attention"],
            money_cols=["Цена", "Сумма_остатка"],
            int_cols=["Количество", "Срок_поставки_дней"],
            warn=True,
        )

    logger.info("Отчёт сохранён: %s", path.name)


# ---------- CLI И ТОЧКА ВХОДА ----------
def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Обработка выгрузок 1С (остатки + поставщики) и формирование Excel-отчёта"
    )
    parser.add_argument(
        "--stock",
        type=Path,
        default=DEFAULT_STOCK,
        help="Файл остатков из 1С (CSV/XLSX)",
    )
    parser.add_argument(
        "--suppliers",
        type=Path,
        default=DEFAULT_SUPPLIERS,
        help="Файл справочника поставщиков (CSV/XLSX)",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=BASE_DIR,
        help="Папка для сохранения отчёта",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    stock = load_1c_table(args.stock, numeric_cols=["Количество", "Цена"])
    validate_columns(stock, ["Номенклатура", "Склад", "Количество", "Цена"], "Остатки")

    suppliers = load_1c_table(args.suppliers, numeric_cols=["Срок_поставки_дней"])
    validate_columns(suppliers, ["Номенклатура", "Поставщик", "Срок_поставки_дней"], "Поставщики")

    data = build_analytics(stock, suppliers)

    args.out.mkdir(parents=True, exist_ok=True)
    output_file = args.out / f"inventory_report_{datetime.now():%Y%m%d_%H%M}.xlsx"
    save_report(data, output_file)

    print("\n=== ГОТОВО ===")
    print(f"Файл отчёта: {output_file}")
    print("\nKPI:")
    print(data["kpi"].to_string(index=False))


if __name__ == "__main__":
    main()