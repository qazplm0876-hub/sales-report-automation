"""챗봇 질의용 인수처 데이터 파일 생성.

보고서용 분석 엑셀과 별도로, 전체 인수처의 증감과 월별 추이를 평평한 표로 저장한다.
상위 인수처만 고르지 않고 모든 인수처를 담아 챗봇이 작은 거래처까지 답할 수 있게 한다.
"""

from __future__ import annotations

from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook

from .models import RecipientDataset
from .utils import previous_period

UNITS = {
    "domestic": {"amount": "백만원", "price": "천원/kg"},
    "export": {"amount": "천달러", "price": "달러/kg"},
}


def _price(amount: float, weight: float) -> float | None:
    return round(amount / weight, 3) if weight else None


def _round(value: float) -> float:
    return round(value, 3)


def _monthly_status(previous: float, current: float) -> str:
    if previous == 0 and current == 0:
        return ""
    if previous == 0:
        return "당월 신규·재개"
    if current == 0:
        return "당월 미출고"
    return ""


def _ytd_status(previous: float, current: float) -> str:
    if previous == 0 and current == 0:
        return ""
    if previous == 0:
        return "전년 실적 없음(신규)"
    if current == 0:
        return "당해 실적 없음(중단)"
    return ""


def build_chatbot_rows(
    datasets: dict[str, RecipientDataset],
    target_period: str,
    config: dict,
) -> tuple[list[list], list[list], list[list], list[str]]:
    year, month = int(target_period[:4]), int(target_period[4:])
    prev_period = previous_period(target_period)
    month_columns = [f"{y}{m:02d}" for y in (year - 1, year) for m in range(1, month + 1)]
    month_set = set(month_columns)

    change_rows: list[list] = []
    trend_rows: list[list] = []
    total_rows: list[list] = []
    order = [segment for segment in config["report_order"] if segment in datasets]

    for segment in order:
        dataset = datasets[segment]
        market = config["segments"][segment]["market"]
        units = UNITS[market]
        buckets: dict[tuple, dict] = defaultdict(lambda: defaultdict(float))
        names: dict[tuple, str] = {}
        monthly: dict[tuple, dict[str, float]] = defaultdict(lambda: defaultdict(float))
        totals = defaultdict(float)

        for row in dataset.rows:
            key = (row["primary"], row["secondary"], row["recipient_key"])
            names.setdefault(key, row["recipient_name"])
            amount, weight, period = row["amount"], row["weight"], row["period"]
            values = buckets[key]
            if period == prev_period:
                values["prev_amount"] += amount
                values["prev_weight"] += weight
            if period == target_period:
                values["curr_amount"] += amount
                values["curr_weight"] += weight
            if row["month"] <= month:
                prefix = "ly" if row["year"] == year - 1 else "ty" if row["year"] == year else None
                if prefix:
                    values[f"{prefix}_amount"] += amount
                    values[f"{prefix}_weight"] += weight
                    totals[f"{prefix}_amount"] += amount
                    totals[f"{prefix}_weight"] += weight
            if period == prev_period:
                totals["prev_amount"] += amount
                totals["prev_weight"] += weight
            if period == target_period:
                totals["curr_amount"] += amount
                totals["curr_weight"] += weight
            if period in month_set:
                monthly[key][period] += amount

        for key, v in buckets.items():
            if not any(abs(v[name]) > 1e-9 for name in ("prev_amount", "curr_amount", "ly_amount", "ty_amount")):
                continue
            primary, secondary, _ = key
            change_rows.append(
                [
                    dataset.label,
                    units["amount"],
                    primary,
                    secondary,
                    names[key],
                    _round(v["prev_amount"]),
                    _round(v["curr_amount"]),
                    _round(v["curr_amount"] - v["prev_amount"]),
                    _round(v["prev_weight"]),
                    _round(v["curr_weight"]),
                    _price(v["prev_amount"], v["prev_weight"]),
                    _price(v["curr_amount"], v["curr_weight"]),
                    _monthly_status(v["prev_amount"], v["curr_amount"]),
                    _round(v["ly_amount"]),
                    _round(v["ty_amount"]),
                    _round(v["ty_amount"] - v["ly_amount"]),
                    _round(v["ly_weight"]),
                    _round(v["ty_weight"]),
                    _price(v["ly_amount"], v["ly_weight"]),
                    _price(v["ty_amount"], v["ty_weight"]),
                    _ytd_status(v["ly_amount"], v["ty_amount"]),
                ]
            )
            trend_rows.append(
                [dataset.label, primary, secondary, names[key]]
                + [_round(monthly[key].get(period, 0.0)) for period in month_columns]
            )

        total_rows.append(
            [
                dataset.label,
                units["amount"],
                units["price"],
                _round(totals["prev_amount"]),
                _round(totals["curr_amount"]),
                _round(totals["curr_amount"] - totals["prev_amount"]),
                _round(totals["prev_weight"]),
                _round(totals["curr_weight"]),
                _round(totals["ly_amount"]),
                _round(totals["ty_amount"]),
                _round(totals["ty_amount"] - totals["ly_amount"]),
                _round(totals["ly_weight"]),
                _round(totals["ty_weight"]),
            ]
        )

    change_rows.sort(key=lambda row: (order_index(row[0], datasets, order), row[7]))
    return change_rows, trend_rows, total_rows, month_columns


DETAIL_HEADERS = [
    "부문", "출고요청년월", "인수처", "거래처", "담당자명", "담당자세부", "도착국가", "도착항",
    "품목", "세부품목", "품명", "규격", "선명/프로젝트", "수량", "수량단위", "중량(kg)",
    "금액", "금액단위", "단가", "단가단위", "출고건수", "비고",
]
DETAIL_UNITS = {"domestic": ("천원", "천원/kg"), "export": ("달러", "달러/kg")}


def build_detail_rows(datasets: dict[str, RecipientDataset], target_period: str, config: dict) -> list[list]:
    """당해 1월~기준월 출고를 품명·규격·담당자·도착지·프로젝트 단위로 묶은 상세 행."""
    year, month = int(target_period[:4]), int(target_period[4:])
    rows_out: list[list] = []
    for segment in [segment for segment in config["report_order"] if segment in datasets]:
        dataset = datasets[segment]
        amount_unit, price_unit = DETAIL_UNITS[config["segments"][segment]["market"]]
        grouped: dict[tuple, list] = {}
        for row in dataset.rows:
            detail = row.get("detail")
            if not detail or row["year"] != year or row["month"] > month:
                continue
            owner, owner_detail, country, port, item_name, spec, qty, qty_unit, project, note, customer, _ = detail
            key = (row["period"], row["recipient_name"], customer, owner, owner_detail, country, port,
                   row["primary"], row["secondary"], item_name, spec, project, qty_unit)
            entry = grouped.setdefault(key, [0.0, 0.0, 0.0, 0, note])
            entry[0] += qty
            entry[1] += row["weight"] * 1000.0
            entry[2] += row["amount"] * 1000.0
            entry[3] += 1
            if not entry[4] and note:
                entry[4] = note
        for key, (qty, weight_kg, amount, count, note) in grouped.items():
            period, recipient, customer, owner, owner_detail, country, port, primary, secondary, item_name, spec, project, qty_unit = key
            rows_out.append([
                dataset.label, period, recipient, customer, owner, owner_detail, country, port,
                primary, secondary, item_name, spec, project, _round(qty), qty_unit, _round(weight_kg),
                _round(amount), amount_unit, round(amount / weight_kg, 3) if weight_kg else None, price_unit,
                count, (note or "")[:80],
            ])
    rows_out.sort(key=lambda r: (r[0], r[1], r[2]))
    return rows_out


def order_index(label: str, datasets: dict[str, RecipientDataset], order: list[str]) -> int:
    for index, segment in enumerate(order):
        if datasets[segment].label == label:
            return index
    return len(order)


CHANGE_HEADERS = [
    "부문", "금액단위", "품목", "세부품목", "인수처",
    "전월금액", "당월금액", "전월대비증감", "전월중량(톤)", "당월중량(톤)", "전월단가", "당월단가", "전월대비상태",
    "전년누계금액", "당해누계금액", "누계증감", "전년누계중량(톤)", "당해누계중량(톤)", "전년누계단가", "당해누계단가", "누계상태",
]

TOTAL_HEADERS = [
    "부문", "금액단위", "단가단위",
    "전월금액", "당월금액", "전월대비증감", "전월중량(톤)", "당월중량(톤)",
    "전년누계금액", "당해누계금액", "누계증감", "전년누계중량(톤)", "당해누계중량(톤)",
]


def write_chatbot_workbook(
    path: Path,
    datasets: dict[str, RecipientDataset],
    target_period: str,
    config: dict,
) -> Path:
    change_rows, trend_rows, total_rows, month_columns = build_chatbot_rows(datasets, target_period, config)
    year, month = int(target_period[:4]), int(target_period[4:])
    prev = previous_period(target_period)

    workbook = Workbook(write_only=True)
    info = workbook.create_sheet("안내")
    for line in [
        ["항목", "내용"],
        ["기준월", f"{year}년 {month}월"],
        ["전월", f"{prev[:4]}년 {int(prev[4:])}월"],
        ["누계 범위", f"전년 {year - 1}년 1~{month}월 / 당해 {year}년 1~{month}월"],
        ["자료", "인수처 파일 기준 (계정 6 제외, 중량은 상품 분류 제외). 공식 실적과 합계가 다를 수 있음"],
        ["금액 단위", "내수 백만원, 수출 천달러"],
        ["단가 단위", "내수 천원/kg, 수출 달러/kg (금액 ÷ 중량)"],
        ["상태 표시", "숫자 패턴만으로 표시한 것이며 원인을 확정하지 않음"],
        ["출고상세", f"{year}년 1~{month}월 출고를 월·인수처·담당자·도착지·품명·규격·프로젝트별로 묶은 것. 금액은 내수 천원, 수출 달러, 중량 kg"],
        ["생성 시각", datetime.now().strftime("%Y-%m-%d %H:%M")],
    ]:
        info.append(line)

    totals = workbook.create_sheet("부문합계")
    totals.append(TOTAL_HEADERS)
    for row in total_rows:
        totals.append(row)

    changes = workbook.create_sheet("인수처증감")
    changes.append(CHANGE_HEADERS)
    for row in change_rows:
        changes.append(row)

    trend = workbook.create_sheet("인수처월별")
    trend.append(["부문", "품목", "세부품목", "인수처"] + [f"{p[:4]}-{p[4:]}" for p in month_columns])
    for row in trend_rows:
        trend.append(row)

    detail = workbook.create_sheet("출고상세")
    detail.append(DETAIL_HEADERS)
    for row in build_detail_rows(datasets, target_period, config):
        detail.append(row)

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path
