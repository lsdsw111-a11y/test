"""Выгрузка сырых данных о визитах из Яндекс Метрики за июль 2026 года.

Скрипт выполняет последовательность шагов Logs API: проверяет возможность
выгрузки, создаёт запрос, ожидает его обработки, скачивает все части и очищает
запрос. Скрипт запускается только напрямую и требует локальные переменные
окружения YANDEX_METRIKA_COUNTER_ID и YANDEX_METRIKA_TOKEN.
"""

from __future__ import annotations

import os
import time
from pathlib import Path
from typing import Any

import requests

API_ROOT = "https://api-metrika.yandex.net/management/v1"
DATE_FROM = "2026-07-01"
DATE_TO = "2026-07-31"
SOURCE = "visits"
ATTRIBUTION = "CROSS_DEVICE_LAST_SIGNIFICANT"
POLL_INTERVAL_SECONDS = 30
MAX_WAIT_SECONDS = 30 * 60
REQUEST_TIMEOUT = (10, 120)

# Данные о покупках и товарах остаются массивами внутри строки визита.
# Используются актуальные поля purchasedProduct вместо прежних.
VISIT_FIELDS = [
    "ym:s:visitID",
    "ym:s:date",
    "ym:s:dateTime",
    "ym:s:counterUserIDHash",
    "ym:s:startURL",
    "ym:s:cross_device_last_significantTrafficSource",
    "ym:s:cross_device_last_significantUTMSource",
    "ym:s:cross_device_last_significantUTMMedium",
    "ym:s:cross_device_last_significantUTMCampaign",
    "ym:s:cross_device_last_significantUTMContent",
    "ym:s:cross_device_last_significantUTMTerm",
    "ym:s:purchaseID",
    "ym:s:purchaseDateTime",
    "ym:s:purchaseRevenue",
    "ym:s:purchaseCurrency",
    "ym:s:purchaseProductQuantity",
    "ym:s:purchasedProductPurchaseID",
    "ym:s:purchasedProductID",
    "ym:s:purchasedProductName",
    "ym:s:purchasedProductBrand",
    "ym:s:purchasedProductPrice",
    "ym:s:purchasedProductQuantity",
    "ym:s:purchasedProductCurrency",
]

PENDING_STATUSES = {"created", "awaiting_retry"}
FAILED_STATUSES = {
    "canceled",
    "cleaned_by_user",
    "cleaned_automatically_as_too_old",
    "processing_failed",
}


def _get_json(
    session: requests.Session,
    url: str,
    *,
    params: dict[str, Any] | None = None,
) -> dict[str, Any]:
    response = session.get(url, params=params, timeout=REQUEST_TIMEOUT)
    response.raise_for_status()
    payload = response.json()
    if not isinstance(payload, dict):
        raise RuntimeError(f"В ответе {url} ожидался JSON-объект")
    return payload


def _get_log_request(
    session: requests.Session, counter_id: int, request_id: int
) -> dict[str, Any]:
    url = f"{API_ROOT}/counter/{counter_id}/logrequest/{request_id}"
    payload = _get_json(session, url)
    log_request = payload.get("log_request")
    if not isinstance(log_request, dict):
        raise RuntimeError("В ответе Logs API отсутствует log_request")
    return log_request


def _wait_until_processed(
    session: requests.Session, counter_id: int, request_id: int
) -> dict[str, Any]:
    deadline = time.monotonic() + MAX_WAIT_SECONDS

    while True:
        log_request = _get_log_request(session, counter_id, request_id)
        status = log_request.get("status")

        if status == "processed":
            return log_request
        if status in FAILED_STATUSES:
            raise RuntimeError(
                f"Запрос Logs API {request_id} завершился со статусом {status!r}"
            )
        if status not in PENDING_STATUSES:
            raise RuntimeError(
                f"Неожиданный статус {status!r} у запроса Logs API {request_id}"
            )
        if time.monotonic() >= deadline:
            raise TimeoutError(
                f"Запрос Logs API {request_id} не обработан "
                f"за {MAX_WAIT_SECONDS // 60} минут"
            )

        time.sleep(min(POLL_INTERVAL_SECONDS, max(0, deadline - time.monotonic())))


def _download_part(
    session: requests.Session,
    counter_id: int,
    request_id: int,
    part_number: int,
    output_dir: Path,
) -> Path:
    url = (
        f"{API_ROOT}/counter/{counter_id}/logrequest/{request_id}"
        f"/part/{part_number}/download"
    )
    output_path = output_dir / f"visits_{DATE_FROM}_{DATE_TO}_part_{part_number:03d}.csv"
    temporary_path = output_path.with_name(output_path.name + ".tmp")

    try:
        with session.get(
            url, stream=True, timeout=REQUEST_TIMEOUT
        ) as response:
            response.raise_for_status()
            with temporary_path.open("wb") as output_file:
                for chunk in response.iter_content(chunk_size=1024 * 1024):
                    if chunk:
                        output_file.write(chunk)
        temporary_path.replace(output_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()

    return output_path


def _clean_log_request(
    session: requests.Session, counter_id: int, request_id: int
) -> None:
    url = (
        f"{API_ROOT}/counter/{counter_id}/logrequest/{request_id}/clean"
    )
    response = session.post(url, timeout=REQUEST_TIMEOUT)
    response.raise_for_status()


def export_july_visits(counter_id: int, token: str, output_dir: Path) -> list[Path]:
    """Запросить и сохранить все части сырых данных о визитах за июль 2026 года."""
    output_dir.mkdir(parents=True, exist_ok=True)
    fields = ",".join(VISIT_FIELDS)
    request_params = {
        "date1": DATE_FROM,
        "date2": DATE_TO,
        "source": SOURCE,
        "fields": fields,
    }

    with requests.Session() as session:
        session.headers.update(
            {
                "Authorization": f"OAuth {token}",
                "Accept": "application/json",
            }
        )

        # Проверка необязательна, но помогает заранее обнаружить ограничения квоты или размера перед созданием асинхронного запроса.
        evaluation_url = f"{API_ROOT}/counter/{counter_id}/logrequests/evaluate"
        evaluation_payload = _get_json(
            session, evaluation_url, params=request_params
        )
        evaluation = evaluation_payload.get("log_request_evaluation")
        if not isinstance(evaluation, dict):
            raise RuntimeError("В ответе Logs API отсутствует оценка запроса")
        if not evaluation.get("possible", False):
            max_days = evaluation.get("max_possible_day_quantity")
            raise RuntimeError(
                "Logs API сообщает, что запрос нельзя создать; "
                f"максимальный доступный период — {max_days} дней"
            )

        create_url = f"{API_ROOT}/counter/{counter_id}/logrequests"
        create_params = {
            **request_params,
            "attribution": ATTRIBUTION,
        }
        response = session.post(
            create_url, params=create_params, timeout=REQUEST_TIMEOUT
        )
        response.raise_for_status()
        create_payload = response.json()
        if not isinstance(create_payload, dict):
            raise RuntimeError("Ответ Logs API при создании запроса — не JSON-объект")
        log_request = create_payload.get("log_request")
        if not isinstance(log_request, dict) or "request_id" not in log_request:
            raise RuntimeError("В ответе Logs API при создании запроса нет request_id")

        request_id = int(log_request["request_id"])
        processed_request = _wait_until_processed(
            session, counter_id, request_id
        )
        parts = processed_request.get("parts", [])
        if not isinstance(parts, list):
            raise RuntimeError("Logs API вернул некорректный список частей")

        downloaded_files = []
        for part in sorted(parts, key=lambda value: value["part_number"]):
            downloaded_files.append(
                _download_part(
                    session,
                    counter_id,
                    request_id,
                    int(part["part_number"]),
                    output_dir,
                )
            )

        # Если скачивание завершилось ошибкой, оставляем подготовленные логи на сервере для повторной попытки. 
        # Очищаем их только после сохранения всех частей на компьютер.
        _clean_log_request(session, counter_id, request_id)

    return downloaded_files


def main() -> None:
    token = os.environ.get("YANDEX_METRIKA_TOKEN")
    counter_id_value = os.environ.get("YANDEX_METRIKA_COUNTER_ID")
    if not token:
        raise RuntimeError("Задайте YANDEX_METRIKA_TOKEN в переменных окружения")
    if not counter_id_value:
        raise RuntimeError("Задайте YANDEX_METRIKA_COUNTER_ID в переменных окружения")
    try:
        counter_id = int(counter_id_value)
    except ValueError as error:
        raise RuntimeError("YANDEX_METRIKA_COUNTER_ID должен быть целым числом") from error

    output_dir = Path(__file__).resolve().parent / "metrika_logs_2026_07"
    files = export_july_visits(counter_id, token, output_dir)
    if files:
        print(f"Скачано частей: {len(files)}. Папка: {output_dir}")
    else:
        print("Запрос обработан, но Logs API не вернул ни одной части.")


if __name__ == "__main__":
    main()
