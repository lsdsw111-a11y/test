"""Подготовка Excel-отчёта по сырым визитам Яндекс Метрики.

Сначала используются CSV-части из папки metrika_logs_2026_07 рядом со скриптом.
Если их нет, для проверки берётся test_data/ref_data.csv.
Для установки зависимостей используйте python -m pip install -r src\\requirements.txt.
"""

from __future__ import annotations

import ast
import csv
import json
import math
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Iterable
from urllib.parse import urlparse

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

SRC_DIR = Path(__file__).resolve().parent
PROJECT_DIR = SRC_DIR.parent
LOGS_DIR = SRC_DIR / "metrika_logs_2026_07"
SAMPLE_FILE = PROJECT_DIR / "test_data" / "ref_data.csv"
OUTPUT_FILE = SRC_DIR / "yandex_metrika_report.xlsx"

SOURCE_FIELDS = (
    "cross_device_last_significantTrafficSource",
    "cross_device_last_significantUTMSource",
    "cross_device_last_significantAdvEngine",
    "cross_device_last_significantSearchEngineRoot",
    "cross_device_last_significantReferalSource",
    "cross_device_last_significantSocialNetwork",
    "referer",
)


@dataclass
class SourceStats:
    visits: int = 0
    users: set[str] = field(default_factory=set)
    purchasing_visits: set[str] = field(default_factory=set)
    orders: set[str] = field(default_factory=set)
    revenues_by_currency: dict[str, float] = field(
        default_factory=lambda: defaultdict(float)
    )
    currencies: set[str] = field(default_factory=set)


@dataclass
class LandingStats:
    visits: int = 0
    users: set[str] = field(default_factory=set)
    orders: set[str] = field(default_factory=set)
    revenue_by_currency: dict[str, float] = field(
        default_factory=lambda: defaultdict(float)
    )


@dataclass
class BrandStats:
    quantity: float = 0.0
    orders: set[str] = field(default_factory=set)
    revenue_by_currency: dict[str, float] = field(
        default_factory=lambda: defaultdict(float)
    )
    priced_items: int = 0


@dataclass(frozen=True)
class Sale:
    order_id: str
    visit_key: str
    source: str
    landing_page: str
    sale_date: date | None
    revenue: float | None
    currency: str


def _text(value: Any) -> str:
    if value is None:
        return ""
    result = str(value).strip()
    if result.lower() in {"", "[]", "none", "null", "nan", r"\n"}:
        return ""
    return result.strip("\"'")


def _as_list(value: Any) -> list[Any]:
    """Преобразовать скалярное значение или сериализованный массив в список."""
    if value is None:
        return []
    if isinstance(value, (list, tuple)):
        return list(value)

    text = str(value).strip()
    if not text or text.lower() in {"[]", "none", "null", "nan", r"\n"}:
        return []

    try:
        parsed = ast.literal_eval(text)
    except (SyntaxError, ValueError):
        try:
            parsed = json.loads(text)
        except (json.JSONDecodeError, TypeError):
            return [_text(text)]

    if parsed is None:
        return []
    if isinstance(parsed, (list, tuple)):
        return list(parsed)
    return [parsed]


def _at(values: list[Any], index: int) -> Any:
    return values[index] if index < len(values) else None


def _number(value: Any) -> float | None:
    text = _text(value)
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        if text.count(",") == 1 and "." not in text:
            try:
                number = float(text.replace(",", "."))
            except ValueError:
                return None
        else:
            return None
    return number if math.isfinite(number) else None


def _date(value: Any) -> date | None:
    text = _text(value)
    if not text:
        return None
    try:
        return datetime.fromisoformat(text.replace("Z", "+00:00")).date()
    except ValueError:
        for date_format in ("%Y-%m-%d", "%d.%m.%Y"):
            try:
                return datetime.strptime(text, date_format).date()
            except ValueError:
                continue
    return None


def _field(row: dict[str, str], *names: str) -> str:
    for name in names:
        value = _text(row.get(name))
        if value:
            return value
    return ""


def _normalise_header(name: str) -> str:
    name = name.strip()
    return name[4:] if name.startswith("ym:s:") else name


def _input_files() -> tuple[list[Path], str]:
    log_files = sorted(LOGS_DIR.glob("*.csv"))
    if log_files:
        return log_files, "CSV-части Logs API"
    if SAMPLE_FILE.exists():
        return [SAMPLE_FILE], "тестовый образец ref_data.csv"
    raise FileNotFoundError(
        f"Не найдены CSV-части в {LOGS_DIR} и файл-образец {SAMPLE_FILE}"
    )


def _iter_rows(files: Iterable[Path]) -> Iterable[dict[str, str]]:
    for file_path in files:
        with file_path.open("r", encoding="utf-8-sig", newline="") as file:
            first_line = file.readline()
            if not first_line:
                continue
            file.seek(0)
            try:
                dialect = csv.Sniffer().sniff(
                    first_line, delimiters=",\t;"
                )
            except csv.Error:
                dialect = csv.excel_tab if "\t" in first_line else csv.excel

            reader = csv.DictReader(file, dialect=dialect)
            if not reader.fieldnames:
                continue
            for raw_row in reader:
                row = {
                    _normalise_header(key): value or ""
                    for key, value in raw_row.items()
                    if key is not None
                }
                yield row


def _source_for(row: dict[str, str]) -> tuple[str, bool]:
    for index, name in enumerate(SOURCE_FIELDS):
        value = _field(row, name)
        if not value:
            continue
        if index == len(SOURCE_FIELDS) - 1:
            parsed = urlparse(value if "://" in value else f"//{value}")
            value = parsed.netloc or parsed.path.split("/")[0]
        if value:
            return value, index != 0
    return "Не определено", True


def _week_start(day: date) -> date:
    return day - timedelta(days=day.weekday())


def _format_money(value: float | None) -> float | None:
    return round(value, 2) if value is not None else None


def _add_sale_to_stats(
    stats: SourceStats | LandingStats,
    sale: Sale,
) -> None:
    stats.orders.add(sale.order_id)
    if isinstance(stats, SourceStats):
        stats.currencies.add(sale.currency)
    if sale.revenue is None:
        return
    if isinstance(stats, SourceStats):
        stats.revenues_by_currency[sale.currency] += sale.revenue
    else:
        stats.revenue_by_currency[sale.currency] += sale.revenue


def _build_report(files: list[Path], input_description: str) -> Workbook:
    source_stats: dict[str, SourceStats] = defaultdict(SourceStats)
    landing_stats: dict[str, LandingStats] = defaultdict(LandingStats)
    brand_stats: dict[tuple[str, str], BrandStats] = defaultdict(BrandStats)
    daily_users: dict[date, set[str]] = defaultdict(set)
    daily_visits: dict[date, int] = defaultdict(int)
    weekly_sales: dict[tuple[date, str], dict[str, Any]] = {}
    seen_orders: set[str] = set()
    observed_dates: set[date] = set()
    sale_dates: set[date] = set()
    all_currencies: set[str] = set()
    known_revenue_currencies: set[str] = set()
    quality: dict[str, int] = defaultdict(int)
    visit_count = 0
    fallback_brand_sales = 0
    row_number = 0

    for row in _iter_rows(files):
        row_number += 1
        visit_count += 1
        visit_id = _field(row, "visitID")
        visit_key = visit_id or f"строка_{row_number}"
        if not visit_id:
            quality["Визиты без visitID"] += 1

        visit_date = _date(_field(row, "date", "dateTime"))
        if visit_date is None:
            quality["Визиты без корректной даты"] += 1
        else:
            observed_dates.add(visit_date)
            daily_visits[visit_date] += 1

        user_id = _field(row, "counterUserIDHash", "clientID")
        if not user_id:
            quality["Визиты без идентификатора пользователя"] += 1
        elif visit_date is not None:
            daily_users[visit_date].add(user_id)

        source, used_fallback = _source_for(row)
        if used_fallback:
            quality["Источники, определённые по резервным полям"] += 1
        source_stat = source_stats[source]
        source_stat.visits += 1
        if user_id:
            source_stat.users.add(user_id)

        landing_page = _field(row, "startURL") or "Не указана"
        landing_stat = landing_stats[landing_page]
        landing_stat.visits += 1
        if user_id:
            landing_stat.users.add(user_id)

        order_ids = _as_list(row.get("purchaseID"))
        purchase_dates = _as_list(row.get("purchaseDateTime"))
        revenues = _as_list(row.get("purchaseRevenue"))
        purchase_quantities = _as_list(row.get("purchaseProductQuantity"))
        purchase_currencies = _as_list(row.get("purchaseCurrency"))

        non_empty_lengths = [
            len(values)
            for values in (
                purchase_dates,
                revenues,
                purchase_quantities,
                purchase_currencies,
            )
            if values
        ]
        if non_empty_lengths and len(set(non_empty_lengths)) > 1:
            quality["Строки с несовпадающей длиной массивов покупок"] += 1

        event_count = max(
            len(order_ids),
            len(purchase_dates),
            len(revenues),
            len(purchase_quantities),
            len(purchase_currencies),
        )
        visit_sales: list[Sale] = []
        for index in range(event_count):
            order_id = _text(_at(order_ids, index))
            sale_date = _date(_at(purchase_dates, index)) or visit_date
            revenue = _number(_at(revenues, index))
            has_purchase_data = revenue is not None or _date(
                _at(purchase_dates, index)
            ) is not None

            if not has_purchase_data:
                if order_id:
                    quality["Строки с purchaseID без даты и выручки"] += 1
                continue

            if not order_id:
                quality["Покупки без purchaseID"] += 1
                order_id = f"без_ID:{visit_key}:{index}"
            elif order_id in seen_orders:
                quality["Повторные purchaseID"] += 1
                continue
            seen_orders.add(order_id)

            currency = _text(_at(purchase_currencies, index))
            if not currency:
                currency = _field(row, "purchaseCurrency") or "Не указана"
            all_currencies.add(currency)
            if revenue is not None:
                known_revenue_currencies.add(currency)
            sale = Sale(
                order_id=order_id,
                visit_key=visit_key,
                source=source,
                landing_page=landing_page,
                sale_date=sale_date,
                revenue=revenue,
                currency=currency,
            )
            visit_sales.append(sale)
            source_stat.purchasing_visits.add(visit_key)
            _add_sale_to_stats(source_stat, sale)
            _add_sale_to_stats(landing_stat, sale)

            if sale_date is not None:
                sale_dates.add(sale_date)
                week_key = (_week_start(sale_date), currency)
                week_stat = weekly_sales.setdefault(
                    week_key,
                    {"revenue": 0.0, "has_revenue": False, "orders": set()},
                )
                week_stat["orders"].add(order_id)
                if revenue is not None:
                    week_stat["revenue"] += revenue
                    week_stat["has_revenue"] = True

        product_brands = _as_list(row.get("purchasedProductBrand"))
        product_ids = _as_list(row.get("purchasedProductID"))
        product_order_ids = _as_list(row.get("purchasedProductPurchaseID"))
        product_prices = _as_list(row.get("purchasedProductPrice"))
        product_quantities = _as_list(row.get("purchasedProductQuantity"))
        product_currencies = _as_list(row.get("purchasedProductCurrency"))
        product_arrays = (
            product_brands,
            product_ids,
            product_order_ids,
            product_prices,
            product_quantities,
            product_currencies,
        )

        if product_brands:
            lengths = [len(values) for values in product_arrays if values]
            if lengths and len(set(lengths)) > 1:
                quality["Строки с несовпадающей длиной массивов товаров"] += 1
            product_count = max(len(values) for values in product_arrays)
            for index in range(product_count):
                brand = _text(_at(product_brands, index)) or "Не указан"
                product_id = _text(_at(product_ids, index))
                product_order_id = _text(_at(product_order_ids, index))
                if not product_order_id and len(visit_sales) == 1:
                    product_order_id = visit_sales[0].order_id
                quantity = _number(_at(product_quantities, index))
                price = _number(_at(product_prices, index))
                currency = (
                    _text(_at(product_currencies, index))
                    or (visit_sales[0].currency if visit_sales else "Не указана")
                )
                if quantity is None:
                    quantity = 1.0
                    quality["Товары без количества"] += 1
                if price is None:
                    quality["Товары без цены"] += 1
                if not _text(_at(product_brands, index)):
                    quality["Товары без бренда"] += 1

                brand_stat = brand_stats[(brand, currency)]
                brand_stat.quantity += quantity
                if product_order_id:
                    brand_stat.orders.add(product_order_id)
                if price is not None:
                    brand_stat.revenue_by_currency[currency] += price * quantity
                    brand_stat.priced_items += 1
                elif not product_id:
                    quality["Строки товара без ID и цены"] += 1
        elif visit_sales:
            # В ref_data.csv есть productBrand, но нет purchasedProductBrand.
            # Поэтому выручка заказа приписывается единственному бренду визита.
            legacy_brands = _as_list(row.get("productBrand"))
            brand = _text(_at(legacy_brands, 0)) or "Не указан"
            quantities = purchase_quantities
            for index, sale in enumerate(visit_sales):
                quantity = _number(_at(quantities, index))
                if quantity is None:
                    quantity = 1.0
                    quality["Покупки без количества товаров"] += 1
                brand_stat = brand_stats[(brand, sale.currency)]
                brand_stat.quantity += quantity
                brand_stat.orders.add(sale.order_id)
                if sale.revenue is not None:
                    brand_stat.revenue_by_currency[sale.currency] += sale.revenue
                    brand_stat.priced_items += 1
                fallback_brand_sales += 1

    if visit_count == 0:
        raise ValueError("В выбранных CSV-файлах нет строк визитов")

    workbook = Workbook()
    summary = workbook.active
    summary.title = "Итоги"

    days_in_period = 0
    average_daily_users: float | None = None
    if observed_dates:
        period_start = min(observed_dates)
        period_end = max(observed_dates)
        days_in_period = (period_end - period_start).days + 1
        total_daily_users = sum(
            len(daily_users.get(period_start + timedelta(days=offset), set()))
            for offset in range(days_in_period)
        )
        average_daily_users = total_daily_users / days_in_period
    else:
        period_start = None
        period_end = None

    overall_revenue: float | None = None
    overall_currency = "Не указана"
    if len(all_currencies) == 1 and known_revenue_currencies:
        overall_currency = next(iter(all_currencies))
        overall_revenue = sum(
            stats.revenues_by_currency.get(overall_currency, 0.0)
            for stats in source_stats.values()
        )
    elif len(all_currencies) > 1:
        overall_currency = "Несколько валют"

    summary_rows = [
        ("Показатель", "Значение"),
        ("Источник данных", input_description),
        ("Файлы CSV", len(files)),
        (
            "Период визитов",
            f"{period_start:%Y-%m-%d} — {period_end:%Y-%m-%d}"
            if period_start and period_end
            else "Нет корректных дат",
        ),
        ("Визиты", visit_count),
        ("Среднее число уникальных посетителей в день", average_daily_users),
        ("Уникальные заказы", len(seen_orders)),
        ("Выручка", _format_money(overall_revenue)),
        ("Валюта", overall_currency),
        (
            "Изменение продаж по неделям",
            "См. лист «Продажи по неделям»; для изменения нужны минимум 2 недели",
        ),
        (
            "Оценка окупаемости рекламы",
            "Не рассчитывается: в выгрузке нет расходов на рекламу",
        ),
    ]
    _write_sheet(summary, summary_rows)

    source_rows: list[tuple[Any, ...]] = [
        (
            "Источник",
            "Визиты",
            "Уникальные посетители",
            "Заказы",
            "Визиты с заказом",
            "Конверсия визита в заказ",
            "Выручка",
            "Валюта",
            "Выручка на визит",
        )
    ]
    for source, stats in sorted(
        source_stats.items(), key=lambda item: (-item[1].visits, item[0])
    ):
        currencies = set(stats.revenues_by_currency)
        currency = next(iter(currencies)) if len(currencies) == 1 else (
            "Несколько валют" if currencies else "Не указана"
        )
        revenue = (
            stats.revenues_by_currency.get(currency)
            if len(currencies) == 1
            else None
        )
        source_rows.append(
            (
                source,
                stats.visits,
                len(stats.users),
                len(stats.orders),
                len(stats.purchasing_visits),
                len(stats.purchasing_visits) / stats.visits
                if stats.visits
                else None,
                _format_money(revenue),
                currency,
                _format_money(revenue / stats.visits)
                if revenue is not None and stats.visits
                else None,
            )
        )
    _write_sheet(workbook.create_sheet("Источники"), source_rows)

    brand_rows: list[tuple[Any, ...]] = [
        ("Бренд", "Продано единиц", "Заказы", "Выручка по товарам", "Валюта")
    ]
    for (brand, currency), stats in sorted(
        brand_stats.items(),
        key=lambda item: (item[0][0], item[0][1]),
    ):
        revenue = stats.revenue_by_currency.get(currency)
        brand_rows.append(
            (
                brand,
                stats.quantity,
                len(stats.orders),
                _format_money(revenue) if stats.priced_items else None,
                currency,
            )
        )
    _write_sheet(workbook.create_sheet("Бренды"), brand_rows)

    daily_rows: list[tuple[Any, ...]] = [
        ("Дата", "Визиты", "Уникальные посетители")
    ]
    if observed_dates:
        for offset in range(days_in_period):
            day = period_start + timedelta(days=offset)
            daily_rows.append(
                (day, daily_visits.get(day, 0), len(daily_users.get(day, set())))
            )
    _write_sheet(workbook.create_sheet("Уникальные посетители"), daily_rows)

    landing_rows: list[tuple[Any, ...]] = [
        ("Страница входа", "Визиты", "Уникальные посетители", "Заказы", "Выручка")
    ]
    for page, stats in sorted(
        landing_stats.items(), key=lambda item: (-item[1].visits, item[0])
    )[:100]:
        currencies = set(stats.revenue_by_currency)
        revenue = (
            stats.revenue_by_currency.get(next(iter(currencies)))
            if len(currencies) == 1
            else None
        )
        landing_rows.append(
            (
                page,
                stats.visits,
                len(stats.users),
                len(stats.orders),
                _format_money(revenue),
            )
        )
    _write_sheet(workbook.create_sheet("Страницы входа"), landing_rows)

    weekly_rows: list[tuple[Any, ...]] = [
        ("Начало недели", "Валюта", "Заказы", "Выручка", "Изменение выручки к прошлой неделе")
    ]
    reporting_dates = observed_dates | sale_dates
    reporting_week_count = 0
    if reporting_dates:
        first_week = _week_start(min(reporting_dates))
        last_week = _week_start(max(reporting_dates))
        reporting_week_count = (last_week - first_week).days // 7 + 1
        currencies = sorted(all_currencies) or ["Не указана"]
        for currency in currencies:
            previous_revenue: float | None = None
            week_start = first_week
            while week_start <= last_week:
                stats = weekly_sales.get((week_start, currency))
                if stats is None:
                    revenue: float | None = 0.0
                elif stats["has_revenue"]:
                    revenue = stats["revenue"]
                else:
                    revenue = None
                change = (
                    (revenue - previous_revenue) / previous_revenue
                    if revenue is not None and previous_revenue not in (None, 0)
                    else None
                )
                weekly_rows.append(
                    (
                        week_start,
                        currency,
                        len(stats["orders"]) if stats else 0,
                        _format_money(revenue),
                        change,
                    )
                )
                previous_revenue = revenue
                week_start += timedelta(days=7)
    _write_sheet(workbook.create_sheet("Продажи по неделям"), weekly_rows)

    quality_rows: list[tuple[Any, ...]] = [
        ("Проверка", "Количество", "Комментарий"),
        (
            "Использованные файлы",
            len(files),
            "; ".join(file.name for file in files),
        ),
        (
            "Источники, определённые по резервным полям",
            quality["Источники, определённые по резервным полям"],
            "Если поле TrafficSource отсутствует, используются UTM, рекламная система и другие доступные поля.",
        ),
        (
            "Покупки без purchasedProductBrand",
            fallback_brand_sales,
            "Для них бренд взят из productBrand визита, а выручка заказа приписана этому бренду. Это приближение.",
        ),
    ]
    for label, comment in (
        (
            "Визиты без visitID",
            "Для внутренних расчётов использован номер строки.",
        ),
        (
            "Визиты без корректной даты",
            "Такие визиты исключены из дневной и недельной динамики.",
        ),
        (
            "Визиты без идентификатора пользователя",
            "Они не учитываются при подсчёте уникальных посетителей.",
        ),
        (
            "Строки с несовпадающей длиной массивов покупок",
            "Проверьте соответствие purchaseID, purchaseDateTime, purchaseRevenue и количества.",
        ),
        (
            "Строки с purchaseID без даты и выручки",
            "Идентификатор без данных о дате и сумме не считается заказом.",
        ),
        (
            "Покупки без purchaseID",
            "Для подсчёта им присвоен технический идентификатор.",
        ),
        (
            "Повторные purchaseID",
            "Повторные записи заказа не суммируются.",
        ),
        (
            "Строки с несовпадающей длиной массивов товаров",
            "Проверьте соответствие бренда, ID, цены, количества и валюты товара.",
        ),
        (
            "Товары без количества",
            "Для расчёта количества использовано значение 1.",
        ),
        (
            "Товары без цены",
            "Выручка бренда по таким товарам не рассчитывается.",
        ),
        (
            "Товары без бренда",
            "Они сгруппированы под названием «Не указан».",
        ),
    ):
        if quality[label]:
            quality_rows.append((label, quality[label], comment))

    if reporting_week_count < 2:
        quality_rows.append(
            (
                "Недостаточно недель для сравнения",
                reporting_week_count,
                "Нужно минимум две календарные недели в периоде визитов и покупок.",
            )
        )
    if len(all_currencies) > 1:
        quality_rows.append(
            (
                "Несколько валют в данных",
                len(all_currencies),
                "Суммы разных валют не складываются; строки с несколькими валютами оставлены без общего итога.",
            )
        )
    if fallback_brand_sales:
        quality_rows.append(
            (
                "Приближённая атрибуция выручки брендам",
                fallback_brand_sales,
                "Для точного отчёта нужны purchasedProductBrand и связанные с покупкой товарные поля.",
            )
        )
    _write_sheet(workbook.create_sheet("Контроль качества"), quality_rows)

    for sheet in workbook.worksheets:
        _format_sheet(sheet)
    return workbook


def _write_sheet(sheet: Worksheet, rows: list[tuple[Any, ...]]) -> None:
    for row in rows:
        sheet.append(list(row))


def _format_sheet(sheet: Worksheet) -> None:
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(wrap_text=True, vertical="center")

    for column in sheet.columns:
        column_letter = get_column_letter(column[0].column)
        max_length = max(
            (
                len(str(cell.value))
                for cell in column
                if cell.value is not None
            ),
            default=10,
        )
        sheet.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 55)

    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, date):
                cell.number_format = "yyyy-mm-dd"
            elif isinstance(cell.value, float):
                cell.number_format = "0.00"

    if sheet.title == "Источники":
        for row in sheet.iter_rows(min_row=2, min_col=6, max_col=6):
            row[0].number_format = "0.00%"
        for row in sheet.iter_rows(min_row=2, min_col=7, max_col=7):
            row[0].number_format = "#,##0.00"
        for row in sheet.iter_rows(min_row=2, min_col=9, max_col=9):
            row[0].number_format = "#,##0.00"
    elif sheet.title == "Продажи по неделям":
        for row in sheet.iter_rows(min_row=2, min_col=4, max_col=4):
            row[0].number_format = "#,##0.00"
        for row in sheet.iter_rows(min_row=2, min_col=5, max_col=5):
            row[0].number_format = "0.00%"


def main() -> None:
    files, input_description = _input_files()
    workbook = _build_report(files, input_description)
    workbook.save(OUTPUT_FILE)
    print(f"Отчёт сохранён: {OUTPUT_FILE}")
    print(f"Использованы файлы: {len(files)} ({input_description})")


if __name__ == "__main__":
    main()
