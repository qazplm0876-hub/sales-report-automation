from __future__ import annotations

import argparse
import logging
import os
import re
import subprocess
import sys
import traceback
from pathlib import Path

from .chatbot_export import write_chatbot_workbook
from .analysis import build_analysis
from .config import DEFAULT_CONFIG, load_config
from .input_loader import discover_inputs, discover_official, load_cumulative_datasets, load_recipient_datasets
from .narrative import build_markdown
from .official import parse_official_report
from .workbook_writer import write_analysis_workbook


def resolve_input_dir(input_root: Path, target_month: str) -> Path:
    """Choose a dated monthly folder, while retaining the existing flat layout."""
    if not input_root.exists():
        raise ValueError(f"input 폴더가 없습니다: {input_root}")

    monthly_dirs = sorted(
        (path for path in input_root.iterdir() if path.is_dir() and re.fullmatch(r"20\d{4}", path.name)),
        key=lambda path: path.name,
    )
    if not monthly_dirs:
        return input_root
    if target_month != "auto":
        selected = input_root / target_month
        if not selected.is_dir():
            raise ValueError(f"입력자료 폴더가 없습니다: {selected.name} (input 아래에 YYYYMM 폴더를 만들어 주세요.)")
        return selected
    return monthly_dirs[-1]


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="월간 매출실적 분석 자동화")
    parser.add_argument("--input", type=Path, default=Path("input"), help="원본 엑셀 폴더")
    parser.add_argument("--output", type=Path, default=Path("output"), help="결과 저장 폴더")
    parser.add_argument("--month", default="auto", help="분석월 YYYYMM 또는 auto")
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG, help="분석 규칙 YAML")
    return parser


def _configure_logging(log_path: Path):
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        handlers=[logging.FileHandler(log_path, encoding="utf-8")],
        force=True,
    )


def write_completed_official_report(input_dir: Path, output_dir: Path, year: int, month: int) -> Path:
    """Restore the established report template alongside the new detailed analysis workbook."""
    repository_root = Path(__file__).resolve().parents[2]
    script_path = repository_root / "monthly_report_final.py"
    completed_path = output_dir / f"사업계획대비매출실적분석 ({str(year)[-2:]}년 {month}월)_완성.xlsx"
    environment = os.environ.copy()
    environment["PYTHONPATH"] = str(repository_root) + os.pathsep + environment.get("PYTHONPATH", "")
    result = subprocess.run(
        [
            sys.executable,
            str(script_path),
            "--year", str(year),
            "--month", str(month),
            "--input-dir", str(input_dir),
            "--output-dir", str(output_dir),
        ],
        cwd=repository_root,
        env=environment,
        text=True,
        capture_output=True,
    )
    if result.stdout:
        print(result.stdout, end="")
    if result.returncode:
        detail = result.stderr.strip() or "기존 양식 완성본 생성이 실패했습니다."
        raise RuntimeError(detail)
    if not completed_path.exists():
        raise RuntimeError(f"기존 양식 완성본이 생성되지 않았습니다: {completed_path.name}")
    return completed_path


def run(args) -> tuple[Path, Path]:
    input_root = args.input.resolve()
    input_dir = resolve_input_dir(input_root, args.month)
    output_root = args.output.resolve()
    config = load_config(args.config.resolve())

    if input_dir != input_root:
        print(f"[0/6] 월별 입력폴더 자동 선택: {input_dir.name}")

    official_path = discover_official(input_dir)
    print(f"[1/6] 공식 실적표 확인: {official_path.name}")
    official = parse_official_report(official_path, config)
    official_period = f"{official.year}{official.month:02d}"
    if args.month == "auto":
        target_period = official_period
    else:
        if not re.fullmatch(r"20\d{4}", args.month):
            raise ValueError("분석월은 YYYYMM 형식으로 입력해 주세요. 예: 202607")
        target_period = args.month
        if target_period != official_period:
            raise ValueError(f"입력한 분석월({target_period})과 공식 실적표 제목({official_period})이 다릅니다.")
    if input_dir != input_root and input_dir.name != target_period:
        raise ValueError(
            f"입력폴더명({input_dir.name})과 공식 실적표 분석월({target_period})이 다릅니다. "
            "폴더명 또는 공식표를 확인해 주세요."
        )
    print(f"[2/6] 분석월 확정: {target_period}")

    manifest = discover_inputs(input_dir, official_path, official.year, config)
    cumulative_datasets = load_cumulative_datasets(manifest, target_period, config)
    print(
        f"[3/6] 누계 수치자료 확인: "
        f"{manifest.cumulative_files[official.year - 1].path.name}, {manifest.cumulative_files[official.year].path.name}"
    )

    recipient_datasets = load_recipient_datasets(manifest, target_period, config, official.metrics)
    recipient_file_count = len({candidate.path for candidate in manifest.recipient_files.values()})
    print(f"[4/6] 인수처 자료 확인: 파일 {recipient_file_count}개 (6개 부문 × {official.year - 1}·{official.year}년)")
    for note in manifest.notes:
        print("참고: " + note)
    if manifest.ignored_files:
        print("참고: 분석 대상이 아닌 파일은 무시했습니다: " + ", ".join(path.name for path in manifest.ignored_files))

    for segment in config["report_order"]:
        logging.info(
            "SOURCES %s | cumulative_rows=%s | recipient_rows=%s",
            segment,
            len(cumulative_datasets[segment].rows),
            len(recipient_datasets[segment].rows),
        )

    print("[5/6] 6개 부문 품목·인수처·지역·월별 추이 분석 중...")
    analysis = build_analysis(official, cumulative_datasets, recipient_datasets, target_period, config)
    run_dir = output_root / target_period
    run_dir.mkdir(parents=True, exist_ok=True)
    workbook_path = run_dir / f"{target_period}_매출실적_분석.xlsx"
    markdown_path = run_dir / f"{target_period}_보고용_초안.md"
    write_analysis_workbook(workbook_path, analysis, official, config)
    markdown_path.write_text(build_markdown(analysis, official, config), encoding="utf-8-sig")
    chatbot_path = write_chatbot_workbook(
        run_dir / f"{target_period}_인수처_챗봇데이터.xlsx", recipient_datasets, target_period, config
    )
    completed_official_path = write_completed_official_report(
        input_dir, run_dir, official.year, official.month
    )

    logging.info("MODEL STATUS %s", analysis["model_status"])
    for check in analysis["checks"]:
        logging.info(
            "CHECK %s | %s | status=%s | official=%.6f | calculated=%.6f | diff=%.6f | match=%s",
            check["label"],
            check["check"],
            check["status"],
            check["official"],
            check["calculated"],
            check["difference"],
            check["match_pct"],
        )
    logging.info("OUTPUT workbook=%s markdown=%s", workbook_path, markdown_path)
    logging.info("OUTPUT completed_official_report=%s", completed_official_path)
    logging.info("OUTPUT chatbot_data=%s", chatbot_path)
    print(f"[6/6] 완료: {workbook_path}")
    print(f"[6/6] 기존 양식 완성본: {completed_official_path}")
    print(f"[6/6] 챗봇용 인수처 데이터: {chatbot_path}")
    if analysis["model_status"] == "WARN":
        print("주의: 공식표와 누계파일 계산값에 차이가 있어 검산 시트에 WARN을 표시했습니다.")
    return workbook_path, markdown_path


def main(argv=None) -> int:
    args = _parser().parse_args(argv)
    log_root = args.output.resolve().parent / "logs"
    month_for_log = args.month if args.month != "auto" else "auto"
    log_path = log_root / f"run_{month_for_log}.log"
    _configure_logging(log_path)
    try:
        workbook_path, markdown_path = run(args)
        print(f"분석표: {workbook_path}")
        print(f"보고문안: {markdown_path}")
        return 0
    except Exception as exc:
        logging.error("분석 실패: %s\n%s", exc, traceback.format_exc())
        print(f"오류: {exc}", file=sys.stderr)
        print(f"상세 로그: {log_path}", file=sys.stderr)
        return 1
