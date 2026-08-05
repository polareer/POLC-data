from __future__ import annotations

import argparse
import json
import math
import sqlite3
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable

import numpy as np
import pandas as pd


PROGRAM_NAME = "设备稼动率分析程序"
DEFAULT_COMPLETE_STATUSES = ("1",)
EXCEL_DATA_ROW_LIMIT = 1_048_575

KANBAN_REQUIRED = {
    "LOADCELL_ID",
    "STATIONNAME",
    "EQUIPMENTNAME",
    "POS",
    "PRODUCTIONTYPE",
    "BEGINTIME",
    "STOPTIME",
    "STATUS",
}
EIP_REQUIRED = {"addTime", "ID", "EPI", "P"}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="分析设备/产品测试数据，生成两种设备稼动率对比视角。"
    )
    parser.add_argument("--kanban", type=Path, help="设备/Kanban CSV 路径")
    parser.add_argument("--eip", type=Path, help="产品测试/EIP CSV 路径")
    parser.add_argument(
        "--search-dir",
        type=Path,
        default=Path(__file__).resolve().parent.parent,
        help="未指定 CSV 时的搜索目录（默认：程序文件夹的上一级）",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path(__file__).resolve().parent / "output",
        help="输出目录",
    )
    parser.add_argument(
        "--complete-status",
        action="append",
        dest="complete_statuses",
        help="视为完成的 STATUS，可重复指定；默认 1",
    )
    return parser.parse_args()


def newest_csv(directory: Path, keyword: str) -> Path:
    candidates = [
        path
        for path in directory.glob("*.csv")
        if keyword.lower() in path.name.lower()
    ]
    if not candidates:
        raise FileNotFoundError(
            f"在 {directory} 中没有找到文件名包含“{keyword}”的 CSV。"
        )
    return max(candidates, key=lambda path: path.stat().st_mtime)


def resolve_sources(args: argparse.Namespace) -> tuple[Path, Path]:
    search_dir = args.search_dir.expanduser().resolve()
    kanban = (
        args.kanban.expanduser().resolve()
        if args.kanban
        else newest_csv(search_dir, "kanban")
    )
    eip = (
        args.eip.expanduser().resolve()
        if args.eip
        else newest_csv(search_dir, "eip")
    )
    if not kanban.is_file():
        raise FileNotFoundError(f"设备 CSV 不存在：{kanban}")
    if not eip.is_file():
        raise FileNotFoundError(f"EIP CSV 不存在：{eip}")
    return kanban, eip


def clean_text(series: pd.Series) -> pd.Series:
    cleaned = series.astype("string").str.strip()
    return cleaned.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA})


def clock_to_seconds(series: pd.Series) -> pd.Series:
    text = clean_text(series)
    parts = text.str.extract(r"^\s*(\d{1,2}):(\d{1,2}(?:\.\d+)?)\s*$")
    minutes = pd.to_numeric(parts[0], errors="coerce")
    seconds = pd.to_numeric(parts[1], errors="coerce")
    result = minutes * 60 + seconds
    return result.where(minutes.between(0, 59) & seconds.between(0, 59.999999))


def require_columns(df: pd.DataFrame, required: set[str], label: str) -> None:
    missing = sorted(required - set(df.columns))
    if missing:
        raise ValueError(f"{label} 缺少必要字段：{', '.join(missing)}")


def finite_or_none(value: Any) -> Any:
    if value is pd.NA or value is None:
        return None
    if isinstance(value, (np.integer,)):
        return int(value)
    if isinstance(value, (np.floating, float)):
        number = float(value)
        return number if math.isfinite(number) else None
    if isinstance(value, (pd.Timestamp, datetime)):
        return value.isoformat()
    if isinstance(value, dict):
        return {str(key): finite_or_none(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [finite_or_none(item) for item in value]
    return value


def records_for_json(df: pd.DataFrame) -> list[dict[str, Any]]:
    return finite_or_none(df.to_dict(orient="records"))


def pct(value: float | None, digits: int = 1) -> str:
    if value is None or not math.isfinite(float(value)):
        return "—"
    return f"{float(value) * 100:.{digits}f}%"


def number(value: float | int | None, digits: int = 0) -> str:
    if value is None or not math.isfinite(float(value)):
        return "—"
    return f"{float(value):,.{digits}f}"


def build_eip_profile(eip: pd.DataFrame) -> pd.DataFrame:
    work = eip.copy()
    work["station"] = clean_text(work["ID"])
    work["clock_sec"] = clock_to_seconds(work["addTime"])
    work["power"] = pd.to_numeric(work["P"], errors="coerce")
    work["epi"] = pd.to_numeric(work["EPI"], errors="coerce")

    rows: list[dict[str, Any]] = []
    for station, group in work.groupby("station", sort=False, dropna=False):
        deltas = group["clock_sec"].diff().mod(3600)
        valid_deltas = deltas[
            deltas.notna() & deltas.gt(0) & deltas.lt(3600)
        ]
        median_interval = (
            float(valid_deltas.median()) if len(valid_deltas) else float("nan")
        )
        observation_seconds = (
            float(valid_deltas.sum())
            if len(valid_deltas)
            else max(len(group) - 1, 0) * median_interval
        )
        positive_power = group.loc[group["power"].gt(0), "power"]
        rows.append(
            {
                "station": station,
                "samples": int(len(group)),
                "median_interval_sec": median_interval,
                "observation_hours": observation_seconds / 3600,
                "power_nonzero_rate": float(group["power"].gt(0).mean()),
                "mean_power_when_nonzero": (
                    float(positive_power.mean())
                    if len(positive_power)
                    else float("nan")
                ),
                "median_power_when_nonzero": (
                    float(positive_power.median())
                    if len(positive_power)
                    else float("nan")
                ),
                "epi_nonzero_rate": float(group["epi"].gt(0).mean()),
            }
        )
    return pd.DataFrame(rows)


def prepare_kanban(
    raw: pd.DataFrame, complete_statuses: set[str]
) -> tuple[pd.DataFrame, dict[str, Any]]:
    exact_duplicates = int(raw.duplicated().sum())
    work = raw.drop_duplicates().copy()

    text_columns = [
        "LOADCELL_ID",
        "STATIONNAME",
        "EQUIPMENTNAME",
        "POS",
        "PRODUCTIONTYPE",
        "BEGINTIME",
        "STOPTIME",
        "STATUS",
    ]
    for column in text_columns:
        work[column] = clean_text(work[column])

    work["begin_sec"] = clock_to_seconds(work["BEGINTIME"])
    work["stop_sec"] = clock_to_seconds(work["STOPTIME"])
    work["duration_sec"] = (work["stop_sec"] - work["begin_sec"]).mod(3600)
    work["is_complete"] = work["STATUS"].isin(complete_statuses)
    work["valid_cycle"] = (
        work["EQUIPMENTNAME"].notna()
        & work["POS"].notna()
        & work["PRODUCTIONTYPE"].notna()
        & work["begin_sec"].notna()
        & work["stop_sec"].notna()
        & work["duration_sec"].gt(0)
        & work["duration_sec"].lt(3600)
    )

    profile = {
        "raw_rows": int(len(raw)),
        "deduplicated_rows": int(len(work)),
        "exact_duplicate_rows": exact_duplicates,
        "valid_cycle_rows": int(work["valid_cycle"].sum()),
        "missing_stop_rows": int(work["STOPTIME"].isna().sum()),
        "missing_product_rows": int(work["PRODUCTIONTYPE"].isna().sum()),
        "invalid_clock_rows": int(
            (work["begin_sec"].isna() | work["stop_sec"].isna()).sum()
        ),
        "zero_duration_rows": int(work["duration_sec"].eq(0).sum()),
        "equipment_count": int(work["EQUIPMENTNAME"].nunique()),
        "product_count": int(work["PRODUCTIONTYPE"].nunique()),
        "station_count": int(work["STATIONNAME"].nunique()),
    }
    return work.loc[work["valid_cycle"]].copy(), profile


def aggregate_utilization(
    cycles: pd.DataFrame,
    eip_profile: pd.DataFrame,
    complete_statuses: set[str],
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, float]:
    observation_by_station = eip_profile.set_index("station")[
        "observation_hours"
    ].mul(3600)
    global_observation_seconds = float(
        eip_profile["observation_hours"].median() * 3600
    )

    equipment_base = (
        cycles.groupby("EQUIPMENTNAME", dropna=False)
        .agg(
            station=("STATIONNAME", "first"),
            position_count=("POS", "nunique"),
            product_count=("PRODUCTIONTYPE", "nunique"),
        )
        .reset_index()
        .rename(columns={"EQUIPMENTNAME": "equipment"})
    )
    equipment_base["observation_seconds"] = equipment_base["station"].map(
        observation_by_station
    )
    equipment_base["observation_basis"] = np.where(
        equipment_base["observation_seconds"].notna(),
        "对应工位 EIP 观测窗口",
        "全部 EIP 工位观测窗口中位数（代理）",
    )
    equipment_base["observation_seconds"] = equipment_base[
        "observation_seconds"
    ].fillna(global_observation_seconds)
    equipment_base["capacity_seconds"] = (
        equipment_base["observation_seconds"]
        * equipment_base["position_count"].clip(lower=1)
    )

    grouped = cycles.groupby(
        ["EQUIPMENTNAME", "PRODUCTIONTYPE"], dropna=False
    )
    device_product = (
        grouped.agg(
            station=("STATIONNAME", "first"),
            test_records=("LOADCELL_ID", "size"),
            unique_units=("LOADCELL_ID", "nunique"),
            busy_seconds=("duration_sec", "sum"),
            completed_records=("is_complete", "sum"),
            completed_busy_seconds=(
                "duration_sec",
                lambda values: float(
                    values[
                        cycles.loc[values.index, "STATUS"].isin(
                            complete_statuses
                        )
                    ].sum()
                ),
            ),
            avg_cycle_seconds=("duration_sec", "mean"),
            median_cycle_seconds=("duration_sec", "median"),
            p90_cycle_seconds=("duration_sec", lambda s: s.quantile(0.90)),
        )
        .reset_index()
        .rename(
            columns={
                "EQUIPMENTNAME": "equipment",
                "PRODUCTIONTYPE": "product",
            }
        )
    )
    device_product = device_product.merge(
        equipment_base[
            [
                "equipment",
                "position_count",
                "observation_seconds",
                "observation_basis",
                "capacity_seconds",
            ]
        ],
        on="equipment",
        how="left",
        validate="many_to_one",
    )
    device_product["completion_rate"] = (
        device_product["completed_records"] / device_product["test_records"]
    )
    device_product["repeated_id_rate"] = (
        (device_product["test_records"] - device_product["unique_units"])
        .clip(lower=0)
        .div(device_product["test_records"])
    )
    device_product["utilization_contribution"] = (
        device_product["busy_seconds"] / device_product["capacity_seconds"]
    )
    device_product["completed_utilization_contribution"] = (
        device_product["completed_busy_seconds"]
        / device_product["capacity_seconds"]
    )
    device_busy_total = device_product.groupby("equipment")[
        "busy_seconds"
    ].transform("sum")
    device_product["busy_time_mix_within_device"] = (
        device_product["busy_seconds"] / device_busy_total
    )
    device_product["busy_hours"] = device_product["busy_seconds"] / 3600

    equipment = (
        device_product.groupby("equipment", dropna=False)
        .agg(
            station=("station", "first"),
            test_records=("test_records", "sum"),
            unique_units=("unique_units", "sum"),
            product_count=("product", "nunique"),
            position_count=("position_count", "first"),
            busy_seconds=("busy_seconds", "sum"),
            completed_records=("completed_records", "sum"),
            completed_busy_seconds=("completed_busy_seconds", "sum"),
            observation_seconds=("observation_seconds", "first"),
            observation_basis=("observation_basis", "first"),
            capacity_seconds=("capacity_seconds", "first"),
        )
        .reset_index()
    )
    equipment["utilization_rate"] = (
        equipment["busy_seconds"] / equipment["capacity_seconds"]
    )
    equipment["completed_utilization_rate"] = (
        equipment["completed_busy_seconds"] / equipment["capacity_seconds"]
    )
    equipment["completion_rate"] = (
        equipment["completed_records"] / equipment["test_records"]
    )
    equipment["busy_hours"] = equipment["busy_seconds"] / 3600
    equipment["observation_hours"] = (
        equipment["observation_seconds"] / 3600
    )
    equipment = equipment.merge(
        eip_profile[
            [
                "station",
                "samples",
                "median_interval_sec",
                "power_nonzero_rate",
                "mean_power_when_nonzero",
                "epi_nonzero_rate",
            ]
        ],
        on="station",
        how="left",
        validate="many_to_one",
    )

    product_device = device_product.copy()
    product_device["device_count_for_product"] = product_device.groupby(
        "product"
    )["equipment"].transform("nunique")
    product_device["product_total_records"] = product_device.groupby("product")[
        "test_records"
    ].transform("sum")
    product_device["record_mix_within_product"] = (
        product_device["test_records"]
        / product_device["product_total_records"]
    )
    fastest = product_device.groupby("product")[
        "avg_cycle_seconds"
    ].transform("min")
    best_completion = product_device.groupby("product")[
        "completion_rate"
    ].transform("max")
    product_device["cycle_time_index_vs_fastest"] = (
        product_device["avg_cycle_seconds"] / fastest
    )
    product_device["completion_gap_vs_best_pp"] = (
        product_device["completion_rate"] - best_completion
    ) * 100
    product_device = product_device.loc[
        product_device["device_count_for_product"].ge(2)
    ].copy()

    return (
        equipment.sort_values("utilization_rate", ascending=False),
        device_product.sort_values(
            ["equipment", "utilization_contribution"],
            ascending=[True, False],
        ),
        product_device.sort_values(
            ["product_total_records", "product", "test_records"],
            ascending=[False, True, False],
        ),
        global_observation_seconds,
    )


def build_quality_summary(
    kanban_profile: dict[str, Any],
    eip_raw: pd.DataFrame,
    cycles: pd.DataFrame,
    equipment: pd.DataFrame,
    eip_profile: pd.DataFrame,
) -> pd.DataFrame:
    issues: list[dict[str, str]] = []

    def add(
        severity: str,
        issue: str,
        evidence: str,
        impact: str,
        suggestion: str,
    ) -> None:
        issues.append(
            {
                "severity": severity,
                "issue": issue,
                "evidence": evidence,
                "impact": impact,
                "suggestion": suggestion,
            }
        )

    if len(eip_raw) == EXCEL_DATA_ROW_LIMIT:
        add(
            "高",
            "EIP 数据疑似达到 Excel 单表行上限",
            f"EIP 恰有 {len(eip_raw):,} 行数据（不含表头）。",
            "导出可能在末尾被截断，时间覆盖和设备样本数可能不完整。",
            "从源系统按日期分批导出，或改用 Parquet/数据库查询结果。",
        )

    add(
        "高",
        "时间字段缺少日期和小时",
        "BEGINTIME、STOPTIME、addTime 均只保留“分:秒”。",
        "无法恢复真实班次、停机区间和跨小时测试时长；当前稼动率只能估算。",
        "下次导出完整时间戳（建议 ISO 8601，包含时区）。",
    )

    if kanban_profile["missing_stop_rows"]:
        add(
            "中",
            "部分设备记录缺少停止时间",
            f"{kanban_profile['missing_stop_rows']:,} 行 STOPTIME 为空。",
            "这些记录无法计入忙碌时长，可能低估稼动率。",
            "补齐停止时间，或提供进行中记录的截断规则。",
        )

    if kanban_profile["missing_product_rows"]:
        add(
            "中",
            "部分设备记录缺少产品型号",
            f"{kanban_profile['missing_product_rows']:,} 行 PRODUCTIONTYPE 为空。",
            "无法纳入同设备跨产品或同产品跨设备比较。",
            "补齐产品型号或提供空值对应的业务含义。",
        )

    if kanban_profile["exact_duplicate_rows"]:
        add(
            "低",
            "存在完全重复行",
            f"发现 {kanban_profile['exact_duplicate_rows']:,} 行完全重复记录，程序已去重。",
            "若不去重会轻微高估测试次数和忙碌时长。",
            "在源查询中按业务主键去重并记录最新版本。",
        )

    unmatched = int(equipment["samples"].isna().sum())
    if unmatched:
        add(
            "中",
            "部分设备无法直接匹配 EIP 工位",
            f"{unmatched} 台设备的 STATIONNAME 与 EIP.ID 无直接匹配。",
            "这些设备使用全部 EIP 工位观测窗口中位数作为分母。",
            "提供设备型号/设备名到 EIP.ID 的映射表。",
        )

    near_zero = eip_profile.loc[
        eip_profile["power_nonzero_rate"].lt(0.05), "station"
    ].dropna()
    if len(near_zero):
        add(
            "高",
            "部分 EIP 功率信号几乎全为零",
            "工位 "
            + "、".join(map(str, near_zero.tolist()))
            + " 的 P>0 样本率低于 5%。",
            "与设备测试记录可能不一致，不能把 P>0 直接当作开动状态。",
            "核对传感器量程、字段单位、采集点和工位映射。",
        )

    add(
        "中",
        "测试时长按 60 分钟取模",
        f"当前有效记录 {len(cycles):,} 行，单条时长被限制在 0–60 分钟。",
        "真实超过 1 小时的测试会被低估。",
        "导出完整起止时间戳后重新计算。",
    )
    return pd.DataFrame(issues)


def select_focus(
    equipment: pd.DataFrame,
    device_product: pd.DataFrame,
    product_device: pd.DataFrame,
) -> tuple[str, str, pd.DataFrame, pd.DataFrame]:
    focus_equipment = str(equipment.iloc[0]["equipment"])
    same_device = (
        device_product.loc[device_product["equipment"].eq(focus_equipment)]
        .nlargest(12, "utilization_contribution")
        .copy()
    )

    eligible = product_device.loc[product_device["test_records"].ge(100)].copy()
    if eligible.empty:
        eligible = product_device.copy()
    product_rank = (
        eligible.groupby("product")
        .agg(
            device_count=("equipment", "nunique"),
            total_records=("test_records", "sum"),
        )
        .query("device_count >= 4")
        .sort_values(["total_records", "device_count"], ascending=False)
    )
    if product_rank.empty:
        product_rank = (
            eligible.groupby("product")
            .agg(
                device_count=("equipment", "nunique"),
                total_records=("test_records", "sum"),
            )
            .query("device_count >= 2")
            .sort_values(["total_records", "device_count"], ascending=False)
        )
    focus_product = (
        str(product_rank.index[0])
        if len(product_rank)
        else str(product_device.iloc[0]["product"])
    )
    same_product = (
        eligible.loc[eligible["product"].eq(focus_product)]
        .sort_values("avg_cycle_seconds")
        .copy()
    )
    return focus_equipment, focus_product, same_device, same_product


def output_columns() -> dict[str, list[str]]:
    return {
        "equipment": [
            "equipment",
            "station",
            "utilization_rate",
            "completed_utilization_rate",
            "completion_rate",
            "test_records",
            "completed_records",
            "busy_hours",
            "position_count",
            "product_count",
            "observation_hours",
            "observation_basis",
            "power_nonzero_rate",
            "mean_power_when_nonzero",
            "samples",
        ],
        "device_product": [
            "equipment",
            "station",
            "product",
            "utilization_contribution",
            "completed_utilization_contribution",
            "busy_time_mix_within_device",
            "completion_rate",
            "test_records",
            "unique_units",
            "repeated_id_rate",
            "busy_hours",
            "avg_cycle_seconds",
            "median_cycle_seconds",
            "p90_cycle_seconds",
            "position_count",
            "observation_basis",
        ],
        "product_device": [
            "product",
            "equipment",
            "station",
            "device_count_for_product",
            "utilization_contribution",
            "completion_rate",
            "completion_gap_vs_best_pp",
            "test_records",
            "record_mix_within_product",
            "busy_hours",
            "avg_cycle_seconds",
            "cycle_time_index_vs_fastest",
            "position_count",
            "observation_basis",
        ],
    }


def build_report(
    kanban_path: Path,
    eip_path: Path,
    complete_statuses: set[str],
    kanban_profile: dict[str, Any],
    equipment: pd.DataFrame,
    device_product: pd.DataFrame,
    product_device: pd.DataFrame,
    eip_profile: pd.DataFrame,
    quality: pd.DataFrame,
    global_observation_seconds: float,
    focus_equipment: str,
    focus_product: str,
    same_device: pd.DataFrame,
    same_product: pd.DataFrame,
) -> str:
    top = equipment.iloc[0]
    median_util = float(equipment["utilization_rate"].median())
    overall_completion = float(
        equipment["completed_records"].sum()
        / equipment["test_records"].sum()
    )
    top_product = same_device.iloc[0]

    fastest_text = "样本不足"
    if len(same_product):
        fastest = same_product.loc[same_product["avg_cycle_seconds"].idxmin()]
        slowest = same_product.loc[same_product["avg_cycle_seconds"].idxmax()]
        fastest_text = (
            f"{fastest['equipment']} 平均 {number(fastest['avg_cycle_seconds'], 1)} 秒，"
            f"{slowest['equipment']} 平均 {number(slowest['avg_cycle_seconds'], 1)} 秒"
        )

    quality_lines = "\n".join(
        f"- [{row.severity}] {row.issue}：{row.evidence} {row.suggestion}"
        for row in quality.itertuples()
    )
    status_label = "、".join(sorted(complete_statuses))
    return f"""# 设备稼动率分析

生成时间：{datetime.now().astimezone().strftime('%Y-%m-%d %H:%M:%S %z')}

## 结论摘要

- 主口径“通道占用率估算”最高的设备是 `{top['equipment']}`，估算值为 {pct(top['utilization_rate'])}；全部设备中位数为 {pct(median_util)}。
- 全部有效测试记录的完成率为 {pct(overall_completion)}，完成状态按 `STATUS ∈ {{{status_label}}}`。
- 在最高稼动设备 `{focus_equipment}` 中，贡献最大的产品是 `{top_product['product']}`，占该设备忙碌时长 {pct(top_product['busy_time_mix_within_device'])}，对设备容量的贡献为 {pct(top_product['utilization_contribution'])}。
- 同产品跨设备示例选择 `{focus_product}`：{fastest_text}。平均周期较短并不自动等于完成率更高，应结合 `完成率` 和 `记录数` 判断。
- EIP 推断的共同观测窗口约 {number(global_observation_seconds / 3600, 1)} 小时；由于原始时间缺少日期和小时，此值来自每个 EIP.ID 的有序采样间隔累加。

## 稼动率口径

`通道占用率估算 = Σ单条测试时长 ÷ (EIP 观测窗口 × 设备有效 POS 数)`

- 单条测试时长：`(STOPTIME - BEGINTIME) mod 60 分钟`，仅保留 0–60 分钟内且产品、设备、POS、起止时间齐全的记录。
- 忙碌时间统计所有有效测试记录；完成率仅把 `STATUS ∈ {{{status_label}}}` 视为完成。
- 能直接用 `STATIONNAME = EIP.ID` 匹配的设备使用该工位观测窗口；其余设备使用所有 EIP 工位观测窗口中位数作为代理。
- EIP 的 `P>0` 仅展示为“功率非零采样率”，不等同于开动状态。

## 两种分析视角

1. **同一设备、不同产品**：查看 `同设备_不同产品.csv`。重点比较产品对设备容量的贡献、设备内忙碌时间占比、平均/中位/P90 周期、完成率和重复 ID 比例。
2. **同一产品、不同设备**：查看 `同产品_不同设备.csv`。重点比较同型号在各设备上的平均周期、相对最快设备的周期指数、完成率差、记录量和设备容量贡献。

## 数据质量

{quality_lines}

## 数据来源

- 设备记录：`{kanban_path.name}`，原始 {kanban_profile['raw_rows']:,} 行。
- 测试采样：`{eip_path.name}`，原始 {len(pd.read_csv(eip_path, usecols=[0])):,} 行。
"""


def build_artifact(
    kanban_path: Path,
    eip_path: Path,
    complete_statuses: set[str],
    kanban_profile: dict[str, Any],
    equipment: pd.DataFrame,
    device_product: pd.DataFrame,
    product_device: pd.DataFrame,
    eip_profile: pd.DataFrame,
    quality: pd.DataFrame,
    global_observation_seconds: float,
    focus_equipment: str,
    focus_product: str,
    same_device: pd.DataFrame,
    same_product: pd.DataFrame,
) -> dict[str, Any]:
    generated_at = datetime.now(timezone.utc).isoformat()
    overall_completion = float(
        equipment["completed_records"].sum()
        / equipment["test_records"].sum()
    )
    overview = pd.DataFrame(
        [
            {
                "max_utilization_rate": float(
                    equipment["utilization_rate"].max()
                ),
                "median_utilization_rate": float(
                    equipment["utilization_rate"].median()
                ),
                "overall_completion_rate": overall_completion,
                "valid_test_records": int(equipment["test_records"].sum()),
                "equipment_count": int(len(equipment)),
                "product_count": int(
                    device_product["product"].nunique()
                ),
                "observation_hours": global_observation_seconds / 3600,
            }
        ]
    )

    escaped_equipment = focus_equipment.replace("'", "''")
    escaped_product = focus_product.replace("'", "''")
    sql_by_dataset = {
        "equipment_summary": (
            "SELECT * FROM equipment_summary "
            "ORDER BY utilization_rate DESC"
        ),
        "same_device_focus": (
            "SELECT * FROM device_product_summary "
            f"WHERE equipment = '{escaped_equipment}' "
            "ORDER BY utilization_contribution DESC LIMIT 12"
        ),
        "same_product_focus": (
            "SELECT * FROM product_device_summary "
            f"WHERE product = '{escaped_product}' AND test_records >= 100 "
            "ORDER BY avg_cycle_seconds ASC"
        ),
        "device_product_top": (
            "SELECT * FROM device_product_summary "
            "ORDER BY utilization_contribution DESC LIMIT 100"
        ),
        "product_device_top": (
            "SELECT * FROM product_device_summary "
            "WHERE test_records >= 30 "
            "ORDER BY test_records DESC LIMIT 100"
        ),
        "quality_summary": (
            "SELECT * FROM quality_summary "
            "ORDER BY CASE severity "
            "WHEN '高' THEN 1 WHEN '中' THEN 2 ELSE 3 END, issue"
        ),
    }
    with sqlite3.connect(":memory:") as connection:
        equipment.to_sql(
            "equipment_summary", connection, index=False, if_exists="replace"
        )
        device_product.to_sql(
            "device_product_summary",
            connection,
            index=False,
            if_exists="replace",
        )
        product_device.to_sql(
            "product_device_summary",
            connection,
            index=False,
            if_exists="replace",
        )
        quality.to_sql(
            "quality_summary", connection, index=False, if_exists="replace"
        )
        sql_results = {
            dataset: pd.read_sql_query(sql, connection)
            for dataset, sql in sql_by_dataset.items()
        }

    sources = [
        {
            "id": "kanban_csv",
            "label": kanban_path.name,
            "path": kanban_path.name,
        },
        {
            "id": "eip_csv",
            "label": eip_path.name,
            "path": eip_path.name,
        },
    ]
    source_specs = [
        (
            "equipment_sql",
            "设备汇总（SQLite 查询）",
            "设备稼动率分析程序/output/设备汇总.csv",
            "equipment_summary",
        ),
        (
            "same_device_sql",
            "同设备不同产品（SQLite 查询）",
            "设备稼动率分析程序/output/同设备_不同产品.csv",
            "same_device_focus",
        ),
        (
            "same_product_sql",
            "同产品不同设备（SQLite 查询）",
            "设备稼动率分析程序/output/同产品_不同设备.csv",
            "same_product_focus",
        ),
        (
            "device_product_table_sql",
            "同设备不同产品明细（SQLite 查询）",
            "设备稼动率分析程序/output/同设备_不同产品.csv",
            "device_product_top",
        ),
        (
            "product_device_table_sql",
            "同产品不同设备明细（SQLite 查询）",
            "设备稼动率分析程序/output/同产品_不同设备.csv",
            "product_device_top",
        ),
        (
            "quality_sql",
            "数据质量清单（SQLite 查询）",
            "设备稼动率分析程序/output/数据质量清单.csv",
            "quality_summary",
        ),
    ]
    table_names = {
        "equipment_summary": ["equipment_summary"],
        "same_device_focus": ["device_product_summary"],
        "same_product_focus": ["product_device_summary"],
        "device_product_top": ["device_product_summary"],
        "product_device_top": ["product_device_summary"],
        "quality_summary": ["quality_summary"],
    }
    for source_id, label, path, dataset in source_specs:
        sources.append(
            {
                "id": source_id,
                "label": label,
                "path": path,
                "query": {
                    "sql": sql_by_dataset[dataset],
                    "description": "从程序清洗后的内存 SQLite 聚合表读取仪表盘数据。",
                    "engine": "sqlite",
                    "language": "sql",
                    "executed_at": generated_at,
                    "tables_used": table_names[dataset],
                    "metric_definitions": [
                        "通道占用率估算 = 测试时长合计 / (EIP观测窗口秒数 × 设备有效POS数)",
                        "完成率 = STATUS属于完成状态的记录数 / 有效测试记录数",
                    ],
                },
            }
        )

    equipment_chart = sql_results["equipment_summary"].copy()
    same_device_chart = sql_results["same_device_focus"].copy()
    same_product_chart = sql_results["same_product_focus"].copy()
    top_device_product = sql_results["device_product_top"].copy()
    top_product_device = sql_results["product_device_top"].copy()
    quality_chart = sql_results["quality_summary"].copy()

    manifest = {
        "version": 1,
        "surface": "dashboard",
        "title": "设备稼动率分析",
        "description": "同设备跨产品、同产品跨设备的稼动率估算与质量校验。",
        "generatedAt": generated_at,
        "blocks": [
            {
                "id": "method_notice",
                "type": "markdown",
                "body": "当前主指标是**通道占用率估算**，不是带完整班次日历的正式 OEE。完成状态按 `STATUS = "
                + ",".join(sorted(complete_statuses))
                + "`。",
            },
            {
                "id": "equipment_utilization_block",
                "type": "chart",
                "chartId": "equipment_utilization",
            },
            {
                "id": "same_device_products_block",
                "type": "chart",
                "chartId": "same_device_products",
            },
            {
                "id": "same_product_devices_block",
                "type": "chart",
                "chartId": "same_product_devices",
            },
            {
                "id": "device_product_table_block",
                "type": "table",
                "tableId": "device_product_table",
            },
            {
                "id": "product_device_table_block",
                "type": "table",
                "tableId": "product_device_table",
            },
            {
                "id": "methodology",
                "type": "markdown",
                "body": "## 口径与限制\n\n`估算稼动率 = 测试时长合计 ÷ (EIP观测窗口 × 有效POS数)`。原始时间只有分秒，跨小时按 60 分钟取模；EIP 文件疑似达到 Excel 行上限；未直接匹配 EIP.ID 的设备使用观测窗口中位数代理。",
            },
            {
                "id": "quality_table_block",
                "type": "table",
                "tableId": "quality_table",
            },
        ],
        "charts": [
            {
                "id": "equipment_utilization",
                "title": "设备通道占用率估算",
                "description": "按设备比较；分母包含 EIP 观测窗口和有效 POS 数。",
                "dataset": "equipment_summary",
                "type": "bar",
                "encodings": {
                    "x": {"field": "equipment", "type": "nominal"},
                    "y": {
                        "field": "utilization_rate",
                        "type": "quantitative",
                        "format": "percent",
                    },
                },
                "options": {
                    "orientation": "horizontal",
                    "grouping": "single",
                },
                "sourceId": "equipment_sql",
            },
            {
                "id": "same_device_products",
                "title": f"{focus_equipment} 的产品稼动贡献",
                "description": "同一设备上贡献最大的 12 个产品。",
                "dataset": "same_device_focus",
                "type": "bar",
                "encodings": {
                    "x": {"field": "product", "type": "nominal"},
                    "y": {
                        "field": "utilization_contribution",
                        "type": "quantitative",
                        "format": "percent",
                    },
                },
                "options": {
                    "orientation": "horizontal",
                    "grouping": "single",
                },
                "sourceId": "same_device_sql",
            },
            {
                "id": "same_product_devices",
                "title": f"{focus_product} 在不同设备上的平均周期",
                "description": "每台设备至少 100 条记录；周期越短越好，同时需结合完成率。",
                "dataset": "same_product_focus",
                "type": "bar",
                "encodings": {
                    "x": {"field": "equipment", "type": "nominal"},
                    "y": {
                        "field": "avg_cycle_seconds",
                        "type": "quantitative",
                    },
                },
                "options": {
                    "orientation": "horizontal",
                    "grouping": "single",
                },
                "sourceId": "same_product_sql",
            },
        ],
        "tables": [
            {
                "id": "device_product_table",
                "title": "同一设备的不同产品",
                "description": "按产品对设备容量的贡献排序（展示前 100 组）。",
                "dataset": "device_product_top",
                "columns": [
                    {"field": "equipment", "label": "设备", "type": "text"},
                    {"field": "product", "label": "产品", "type": "text"},
                    {
                        "field": "utilization_contribution",
                        "label": "稼动贡献",
                        "type": "percent",
                        "format": "percent",
                    },
                    {
                        "field": "busy_time_mix_within_device",
                        "label": "设备内忙碌占比",
                        "type": "percent",
                        "format": "percent",
                    },
                    {
                        "field": "completion_rate",
                        "label": "完成率",
                        "type": "percent",
                        "format": "percent",
                    },
                    {
                        "field": "test_records",
                        "label": "记录数",
                        "type": "number",
                        "format": "number",
                    },
                    {
                        "field": "avg_cycle_seconds",
                        "label": "平均周期秒",
                        "type": "number",
                        "format": "number",
                    },
                ],
                "defaultSort": {
                    "field": "utilization_contribution",
                    "direction": "desc",
                },
                "sourceId": "device_product_table_sql",
            },
            {
                "id": "product_device_table",
                "title": "同一产品的不同设备",
                "description": "仅保留至少 2 台设备、单组合至少 30 条记录的产品设备组合（展示前 100 组）。",
                "dataset": "product_device_top",
                "columns": [
                    {"field": "product", "label": "产品", "type": "text"},
                    {"field": "equipment", "label": "设备", "type": "text"},
                    {
                        "field": "device_count_for_product",
                        "label": "覆盖设备数",
                        "type": "number",
                    },
                    {
                        "field": "test_records",
                        "label": "记录数",
                        "type": "number",
                        "format": "number",
                    },
                    {
                        "field": "avg_cycle_seconds",
                        "label": "平均周期秒",
                        "type": "number",
                        "format": "number",
                    },
                    {
                        "field": "cycle_time_index_vs_fastest",
                        "label": "相对最快周期",
                        "type": "number",
                    },
                    {
                        "field": "completion_rate",
                        "label": "完成率",
                        "type": "percent",
                        "format": "percent",
                    },
                    {
                        "field": "completion_gap_vs_best_pp",
                        "label": "完成率较最佳差(pp)",
                        "type": "number",
                        "movement": True,
                    },
                ],
                "defaultSort": {
                    "field": "test_records",
                    "direction": "desc",
                },
                "sourceId": "product_device_table_sql",
            },
            {
                "id": "quality_table",
                "title": "数据质量与口径风险",
                "description": "先修复高严重度问题，再把该结果用于正式 OEE 或班次考核。",
                "dataset": "quality_summary",
                "columns": [
                    {"field": "severity", "label": "严重度", "type": "text"},
                    {"field": "issue", "label": "问题", "type": "text"},
                    {"field": "evidence", "label": "证据", "type": "text"},
                    {"field": "impact", "label": "影响", "type": "text"},
                    {"field": "suggestion", "label": "建议", "type": "text"},
                ],
                "defaultSort": {"field": "severity", "direction": "asc"},
                "sourceId": "quality_sql",
            },
        ],
        "sources": sources,
    }

    snapshot = {
        "version": 1,
        "status": "ready",
        "generatedAt": generated_at,
        "datasets": {
            "overview": records_for_json(overview),
            "equipment_summary": records_for_json(equipment_chart),
            "same_device_focus": records_for_json(same_device_chart),
            "same_product_focus": records_for_json(same_product_chart),
            "device_product_top": records_for_json(top_device_product),
            "product_device_top": records_for_json(top_product_device),
            "eip_summary": records_for_json(eip_profile),
            "quality_summary": records_for_json(quality_chart),
        },
    }
    return {
        "surface": "dashboard",
        "manifest": manifest,
        "snapshot": snapshot,
        "sources": sources,
    }


def save_csv(df: pd.DataFrame, path: Path, columns: Iterable[str]) -> None:
    existing = [column for column in columns if column in df.columns]
    df.loc[:, existing].to_csv(path, index=False, encoding="utf-8-sig")


def main() -> int:
    args = parse_args()
    complete_statuses = set(
        args.complete_statuses or DEFAULT_COMPLETE_STATUSES
    )
    kanban_path, eip_path = resolve_sources(args)
    output_dir = args.output_dir.expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    print(f"[1/5] 读取设备数据：{kanban_path}")
    kanban_raw = pd.read_csv(kanban_path, dtype="string", encoding="utf-8-sig")
    require_columns(kanban_raw, KANBAN_REQUIRED, "设备/Kanban CSV")

    print(f"[2/5] 读取测试数据：{eip_path}")
    eip_raw = pd.read_csv(eip_path, dtype="string", encoding="utf-8-sig")
    require_columns(eip_raw, EIP_REQUIRED, "产品测试/EIP CSV")

    print("[3/5] 清洗、推断观测窗口并聚合")
    cycles, kanban_profile = prepare_kanban(
        kanban_raw, complete_statuses
    )
    eip_profile = build_eip_profile(eip_raw)
    (
        equipment,
        device_product,
        product_device,
        global_observation_seconds,
    ) = aggregate_utilization(cycles, eip_profile, complete_statuses)
    quality = build_quality_summary(
        kanban_profile, eip_raw, cycles, equipment, eip_profile
    )
    (
        focus_equipment,
        focus_product,
        same_device,
        same_product,
    ) = select_focus(equipment, device_product, product_device)

    print("[4/5] 写出完整明细和解读")
    columns = output_columns()
    save_csv(
        equipment,
        output_dir / "设备汇总.csv",
        columns["equipment"],
    )
    save_csv(
        device_product,
        output_dir / "同设备_不同产品.csv",
        columns["device_product"],
    )
    save_csv(
        product_device,
        output_dir / "同产品_不同设备.csv",
        columns["product_device"],
    )
    eip_profile.to_csv(
        output_dir / "EIP采样质量.csv", index=False, encoding="utf-8-sig"
    )
    quality.to_csv(
        output_dir / "数据质量清单.csv", index=False, encoding="utf-8-sig"
    )

    report = build_report(
        kanban_path,
        eip_path,
        complete_statuses,
        kanban_profile,
        equipment,
        device_product,
        product_device,
        eip_profile,
        quality,
        global_observation_seconds,
        focus_equipment,
        focus_product,
        same_device,
        same_product,
    )
    (output_dir / "分析解读.md").write_text(report, encoding="utf-8")

    artifact = build_artifact(
        kanban_path,
        eip_path,
        complete_statuses,
        kanban_profile,
        equipment,
        device_product,
        product_device,
        eip_profile,
        quality,
        global_observation_seconds,
        focus_equipment,
        focus_product,
        same_device,
        same_product,
    )
    (output_dir / "artifact.json").write_text(
        json.dumps(
            finite_or_none(artifact),
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    run_metadata = {
        "program": PROGRAM_NAME,
        "generated_at": datetime.now().astimezone().isoformat(),
        "kanban_file": str(kanban_path),
        "eip_file": str(eip_path),
        "complete_statuses": sorted(complete_statuses),
        "kanban_profile": kanban_profile,
        "eip_rows": int(len(eip_raw)),
        "eip_station_count": int(eip_profile["station"].nunique()),
        "global_observation_hours": global_observation_seconds / 3600,
        "focus_equipment": focus_equipment,
        "focus_product": focus_product,
    }
    (output_dir / "run_metadata.json").write_text(
        json.dumps(
            finite_or_none(run_metadata),
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )

    print("[5/5] 完成")
    print(f"输出目录：{output_dir}")
    print(
        f"最高设备稼动率估算：{equipment.iloc[0]['equipment']} "
        f"{equipment.iloc[0]['utilization_rate']:.2%}"
    )
    print(f"同设备示例：{focus_equipment}")
    print(f"同产品示例：{focus_product}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"错误：{exc}", file=sys.stderr)
        raise
