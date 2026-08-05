from __future__ import annotations

import json
import math
import sqlite3
import sys
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Iterable

import numpy as np
import pandas as pd


SCHEMA_VERSION = 1
MERGE_GAP_SECONDS = 300
BUNDLED_SITE_PACKAGES = Path(r"C:\Users\zzr\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\Lib\site-packages")


def load_workbook(*args, **kwargs):
    try:
        from openpyxl import load_workbook as loader
    except ModuleNotFoundError:
        if str(BUNDLED_SITE_PACKAGES) not in sys.path:
            sys.path.append(str(BUNDLED_SITE_PACKAGES))
        from openpyxl import load_workbook as loader
    return loader(*args, **kwargs)


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"none", "nan", "null"} else text


def as_datetime(value: Any) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if value is None:
        return None
    text = str(value).strip()
    if not text or text.upper() == "NULL":
        return None
    try:
        return datetime.fromisoformat(text)
    except ValueError:
        return None


def as_float(value: Any) -> float | None:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def newest_xlsx(directory: Path, keyword: str) -> Path:
    candidates = [
        path
        for path in directory.glob("*.xlsx")
        if keyword.lower() in path.name.lower()
        and not path.name.startswith("~$")
        and "时间显示已统一" not in path.stem
    ]
    if not candidates:
        raise FileNotFoundError(f"在 {directory} 中没有找到名称包含 {keyword} 的 XLSX")
    return max(candidates, key=lambda item: item.stat().st_mtime)


def resolve_sources(search_dir: Path, kanban: Path | None = None, eip: Path | None = None) -> tuple[Path, Path]:
    kanban_path = kanban.resolve() if kanban else newest_xlsx(search_dir, "kanban")
    eip_path = eip.resolve() if eip else newest_xlsx(search_dir, "eip")
    if not kanban_path.is_file() or not eip_path.is_file():
        raise FileNotFoundError("设备表或用电表不存在")
    return kanban_path, eip_path


def find_header(headers: list[Any], exact: Iterable[str] = (), prefix: Iterable[str] = ()) -> int:
    normalized = [clean_text(item) for item in headers]
    for wanted in exact:
        if wanted in normalized:
            return normalized.index(wanted)
    for wanted in prefix:
        for index, value in enumerate(normalized):
            if value.startswith(wanted):
                return index
    raise ValueError(f"缺少字段：exact={list(exact)}, prefix={list(prefix)}")


def connect_database(path: Path) -> sqlite3.Connection:
    connection = sqlite3.connect(path)
    connection.execute("PRAGMA journal_mode=WAL")
    connection.execute("PRAGMA synchronous=NORMAL")
    connection.execute("PRAGMA temp_store=MEMORY")
    return connection


def create_schema(connection: sqlite3.Connection) -> None:
    connection.executescript(
        """
        DROP TABLE IF EXISTS metadata;
        DROP TABLE IF EXISTS raw_cycles;
        DROP TABLE IF EXISTS power_samples;
        DROP TABLE IF EXISTS test_batches;
        DROP TABLE IF EXISTS batch_products;

        CREATE TABLE metadata(key TEXT PRIMARY KEY, value TEXT NOT NULL);
        CREATE TABLE raw_cycles(
            device_id TEXT NOT NULL,
            equipment_serial TEXT NOT NULL,
            product TEXT NOT NULL,
            pos TEXT,
            loadcell_id TEXT,
            begin_ts TEXT NOT NULL,
            stop_ts TEXT NOT NULL,
            status TEXT,
            UNIQUE(device_id, equipment_serial, product, pos, loadcell_id, begin_ts, stop_ts)
        );
        CREATE TABLE power_samples(
            device_id TEXT NOT NULL,
            ts TEXT NOT NULL,
            epi REAL,
            power REAL,
            PRIMARY KEY(device_id, ts)
        );
        CREATE TABLE test_batches(
            batch_id INTEGER PRIMARY KEY,
            device_id TEXT NOT NULL,
            equipment_serial TEXT NOT NULL,
            begin_ts TEXT NOT NULL,
            stop_ts TEXT NOT NULL,
            duration_hours REAL NOT NULL,
            product_count INTEGER NOT NULL,
            row_count INTEGER NOT NULL,
            sample_count INTEGER NOT NULL DEFAULT 0,
            observed_hours REAL NOT NULL DEFAULT 0,
            coverage_ratio REAL NOT NULL DEFAULT 0,
            meter_energy_kwh REAL,
            integrated_energy_kwh REAL,
            avg_power_kw REAL,
            peak_power_kw REAL,
            power_nonzero_rate REAL
        );
        CREATE TABLE batch_products(
            batch_id INTEGER NOT NULL,
            product TEXT NOT NULL,
            pos_count INTEGER NOT NULL,
            row_count INTEGER NOT NULL,
            allocation_share REAL NOT NULL,
            attribution TEXT NOT NULL,
            allocated_energy_kwh REAL,
            allocated_integrated_kwh REAL,
            allocated_avg_power_kw REAL,
            PRIMARY KEY(batch_id, product),
            FOREIGN KEY(batch_id) REFERENCES test_batches(batch_id)
        );
        """
    )


def insert_metadata(connection: sqlite3.Connection, key: str, value: Any) -> None:
    connection.execute(
        "INSERT OR REPLACE INTO metadata(key, value) VALUES (?, ?)",
        (key, json.dumps(value, ensure_ascii=False, default=str)),
    )


def read_eip(path: Path, connection: sqlite3.Connection, progress=None) -> dict[str, Any]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    worksheet = workbook[workbook.sheetnames[0]]
    headers = [cell.value for cell in next(worksheet.iter_rows(min_row=1, max_row=1))]
    time_i = find_header(headers, exact=["addTime"])
    device_i = find_header(headers, exact=["ID"])
    epi_i = find_header(headers, prefix=["EPI"])
    power_i = find_header(headers, exact=["P"])

    total = valid = invalid_time = 0
    buffer: list[tuple[Any, ...]] = []
    for row in worksheet.iter_rows(min_row=2, values_only=True):
        total += 1
        timestamp = as_datetime(row[time_i])
        device = clean_text(row[device_i])
        if timestamp is None or not device:
            invalid_time += 1
            continue
        buffer.append((device, timestamp.isoformat(sep=" ", timespec="microseconds"), as_float(row[epi_i]), as_float(row[power_i])))
        valid += 1
        if len(buffer) >= 20_000:
            connection.executemany("INSERT OR REPLACE INTO power_samples VALUES (?, ?, ?, ?)", buffer)
            connection.commit()
            buffer.clear()
            if progress:
                progress(f"正在读取用电表：{total:,} 行")
    if buffer:
        connection.executemany("INSERT OR REPLACE INTO power_samples VALUES (?, ?, ?, ?)", buffer)
        connection.commit()
    workbook.close()
    connection.execute("CREATE INDEX idx_power_device_time ON power_samples(device_id, ts)")
    connection.commit()
    return {"rows": total, "valid_rows": valid, "invalid_time_rows": invalid_time}


def read_kanban(path: Path, connection: sqlite3.Connection, progress=None) -> dict[str, Any]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    worksheet = workbook[workbook.sheetnames[0]]
    headers = [cell.value for cell in next(worksheet.iter_rows(min_row=1, max_row=1))]
    loadcell_i = find_header(headers, exact=["LOADCELL_ID"])
    device_i = find_header(headers, prefix=["GROUPNAME"])
    serial_i = find_header(headers, prefix=["EQUIPMENTNAME"])
    product_i = find_header(headers, prefix=["PRODUCTIONTYPE"])
    pos_i = find_header(headers, exact=["POS"])
    begin_i = find_header(headers, exact=["BEGINTIME"])
    stop_i = find_header(headers, exact=["STOPTIME"])
    status_i = find_header(headers, exact=["STATUS"])

    total = valid = missing_stop = invalid_duration = missing_key = 0
    buffer: list[tuple[Any, ...]] = []
    for row in worksheet.iter_rows(min_row=2, values_only=True):
        total += 1
        device = clean_text(row[device_i])
        serial = clean_text(row[serial_i])
        product = clean_text(row[product_i])
        begin = as_datetime(row[begin_i])
        stop = as_datetime(row[stop_i])
        if not device or not serial or not product or begin is None:
            missing_key += 1
            continue
        if stop is None:
            missing_stop += 1
            continue
        if stop <= begin:
            invalid_duration += 1
            continue
        buffer.append(
            (
                device,
                serial,
                product,
                clean_text(row[pos_i]),
                clean_text(row[loadcell_i]),
                begin.isoformat(sep=" ", timespec="microseconds"),
                stop.isoformat(sep=" ", timespec="microseconds"),
                clean_text(row[status_i]),
            )
        )
        valid += 1
        if len(buffer) >= 20_000:
            connection.executemany("INSERT OR IGNORE INTO raw_cycles VALUES (?, ?, ?, ?, ?, ?, ?, ?)", buffer)
            connection.commit()
            buffer.clear()
            if progress:
                progress(f"正在读取工艺表：{total:,} 行")
    if buffer:
        connection.executemany("INSERT OR IGNORE INTO raw_cycles VALUES (?, ?, ?, ?, ?, ?, ?, ?)", buffer)
        connection.commit()
    workbook.close()
    connection.execute("CREATE INDEX idx_cycles_device_time ON raw_cycles(device_id, equipment_serial, begin_ts, stop_ts)")
    connection.commit()
    return {
        "rows": total,
        "valid_rows": valid,
        "missing_stop_rows": missing_stop,
        "invalid_duration_rows": invalid_duration,
        "missing_key_rows": missing_key,
    }


@dataclass
class BatchState:
    device_id: str
    equipment_serial: str
    begin: datetime
    stop: datetime
    row_count: int = 0
    products: dict[str, dict[str, Any]] = field(default_factory=lambda: defaultdict(lambda: {"positions": set(), "rows": 0}))

    def add(self, product: str, pos: str, begin: datetime, stop: datetime) -> None:
        self.begin = min(self.begin, begin)
        self.stop = max(self.stop, stop)
        self.row_count += 1
        self.products[product]["rows"] += 1
        if pos:
            self.products[product]["positions"].add(pos)


def build_batches(connection: sqlite3.Connection, progress=None) -> int:
    cursor = connection.execute(
        "SELECT device_id, equipment_serial, product, pos, begin_ts, stop_ts "
        "FROM raw_cycles ORDER BY device_id, equipment_serial, begin_ts, stop_ts"
    )
    current: BatchState | None = None
    batch_rows: list[tuple[Any, ...]] = []
    product_rows: list[tuple[Any, ...]] = []
    batch_id = 0

    def flush() -> None:
        nonlocal current, batch_id
        if current is None:
            return
        batch_id += 1
        duration = (current.stop - current.begin).total_seconds() / 3600
        product_count = len(current.products)
        weights = {
            product: max(len(details["positions"]), 1)
            for product, details in current.products.items()
        }
        weight_total = sum(weights.values())
        batch_rows.append(
            (
                batch_id,
                current.device_id,
                current.equipment_serial,
                current.begin.isoformat(sep=" ", timespec="microseconds"),
                current.stop.isoformat(sep=" ", timespec="microseconds"),
                duration,
                product_count,
                current.row_count,
            )
        )
        attribution = "exclusive" if product_count == 1 else "mixed_allocated"
        for product, details in current.products.items():
            share = weights[product] / weight_total
            product_rows.append(
                (batch_id, product, len(details["positions"]), details["rows"], share, attribution)
            )

    for device, serial, product, pos, begin_text, stop_text in cursor:
        begin = datetime.fromisoformat(begin_text)
        stop = datetime.fromisoformat(stop_text)
        if (
            current is None
            or device != current.device_id
            or serial != current.equipment_serial
            or begin > current.stop + timedelta(seconds=MERGE_GAP_SECONDS)
        ):
            flush()
            current = BatchState(device, serial, begin, stop)
        current.add(product, pos, begin, stop)
        if len(batch_rows) >= 2_000:
            connection.executemany(
                "INSERT INTO test_batches(batch_id, device_id, equipment_serial, begin_ts, stop_ts, duration_hours, product_count, row_count) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                batch_rows,
            )
            connection.executemany(
                "INSERT INTO batch_products(batch_id, product, pos_count, row_count, allocation_share, attribution) VALUES (?, ?, ?, ?, ?, ?)",
                product_rows,
            )
            connection.commit()
            batch_rows.clear()
            product_rows.clear()
            if progress:
                progress(f"已合并测试批次：{batch_id:,}")
    flush()
    if batch_rows:
        connection.executemany(
            "INSERT INTO test_batches(batch_id, device_id, equipment_serial, begin_ts, stop_ts, duration_hours, product_count, row_count) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            batch_rows,
        )
        connection.executemany(
            "INSERT INTO batch_products(batch_id, product, pos_count, row_count, allocation_share, attribution) VALUES (?, ?, ?, ?, ?, ?)",
            product_rows,
        )
    connection.commit()
    return batch_id


def calculate_metrics(times: np.ndarray, epi: np.ndarray, power: np.ndarray, begin: datetime, stop: datetime, median_interval: float) -> dict[str, Any]:
    if len(times) == 0:
        return {"sample_count": 0, "observed_hours": 0.0, "coverage_ratio": 0.0}
    begin64 = np.datetime64(begin, "us")
    stop64 = np.datetime64(stop, "us")
    left = int(np.searchsorted(times, begin64, side="left"))
    right = int(np.searchsorted(times, stop64, side="right"))
    selected_times = times[left:right]
    selected_epi = epi[left:right]
    selected_power = power[left:right]
    if len(selected_times) < 2:
        peak = float(np.nanmax(selected_power)) if len(selected_power) and np.isfinite(selected_power).any() else None
        return {"sample_count": len(selected_times), "observed_hours": 0.0, "coverage_ratio": 0.0, "peak_power_kw": peak}

    dt = np.diff(selected_times).astype("timedelta64[us]").astype(np.float64) / 1_000_000
    max_gap = max(3 * median_interval, 1_800.0)
    valid_gap = (dt > 0) & (dt <= max_gap)
    observed_seconds = float(dt[valid_gap].sum())
    duration_seconds = max((stop - begin).total_seconds(), 1.0)
    coverage = min(observed_seconds / duration_seconds, 1.0)

    p1, p2 = selected_power[:-1], selected_power[1:]
    valid_power = valid_gap & np.isfinite(p1) & np.isfinite(p2)
    integrated = float(np.sum(((p1[valid_power] + p2[valid_power]) / 2) * dt[valid_power] / 3600)) if valid_power.any() else None
    observed_hours = observed_seconds / 3600
    avg_power = integrated / observed_hours if integrated is not None and observed_hours > 0 else None

    e1, e2 = selected_epi[:-1], selected_epi[1:]
    delta_e = e2 - e1
    expected_limit = np.maximum(np.nan_to_num(p1, nan=0.0), np.nan_to_num(p2, nan=0.0)) * dt / 3600 * 3 + 1.0
    valid_energy = valid_gap & np.isfinite(delta_e) & (delta_e >= 0) & (delta_e <= np.maximum(expected_limit, 5.0))
    meter_energy = float(delta_e[valid_energy].sum()) if valid_energy.any() else None
    finite_power = selected_power[np.isfinite(selected_power)]
    peak_power = float(finite_power.max()) if len(finite_power) else None
    nonzero_rate = float(np.mean(finite_power > 0)) if len(finite_power) else None
    return {
        "sample_count": int(len(selected_times)),
        "observed_hours": observed_hours,
        "coverage_ratio": coverage,
        "meter_energy_kwh": meter_energy,
        "integrated_energy_kwh": integrated,
        "avg_power_kw": avg_power,
        "peak_power_kw": peak_power,
        "power_nonzero_rate": nonzero_rate,
    }


def link_power_to_batches(connection: sqlite3.Connection, progress=None) -> dict[str, Any]:
    devices = [row[0] for row in connection.execute("SELECT DISTINCT device_id FROM test_batches ORDER BY device_id")]
    matched = mixed = 0
    for device_number, device in enumerate(devices, start=1):
        sample_rows = connection.execute(
            "SELECT ts, epi, power FROM power_samples WHERE device_id=? ORDER BY ts", (device,)
        ).fetchall()
        if sample_rows:
            times = np.array([np.datetime64(row[0]) for row in sample_rows], dtype="datetime64[us]")
            epi = np.array([row[1] if row[1] is not None else np.nan for row in sample_rows], dtype=float)
            power = np.array([row[2] if row[2] is not None else np.nan for row in sample_rows], dtype=float)
            all_dt = np.diff(times).astype("timedelta64[us]").astype(np.float64) / 1_000_000
            normal_dt = all_dt[(all_dt > 0) & (all_dt < 3600)]
            median_interval = float(np.median(normal_dt)) if len(normal_dt) else 300.0
        else:
            times = np.array([], dtype="datetime64[us]")
            epi = power = np.array([], dtype=float)
            median_interval = 300.0

        batches = connection.execute(
            "SELECT batch_id, begin_ts, stop_ts, product_count FROM test_batches WHERE device_id=? ORDER BY begin_ts",
            (device,),
        ).fetchall()
        for batch_id, begin_text, stop_text, product_count in batches:
            metrics = calculate_metrics(times, epi, power, datetime.fromisoformat(begin_text), datetime.fromisoformat(stop_text), median_interval)
            connection.execute(
                "UPDATE test_batches SET sample_count=?, observed_hours=?, coverage_ratio=?, meter_energy_kwh=?, integrated_energy_kwh=?, avg_power_kw=?, peak_power_kw=?, power_nonzero_rate=? WHERE batch_id=?",
                (
                    metrics.get("sample_count", 0), metrics.get("observed_hours", 0), metrics.get("coverage_ratio", 0),
                    metrics.get("meter_energy_kwh"), metrics.get("integrated_energy_kwh"), metrics.get("avg_power_kw"),
                    metrics.get("peak_power_kw"), metrics.get("power_nonzero_rate"), batch_id,
                ),
            )
            if metrics.get("sample_count", 0) >= 2:
                matched += 1
            if product_count > 1:
                mixed += 1
            energy = metrics.get("meter_energy_kwh")
            integrated = metrics.get("integrated_energy_kwh")
            avg_power = metrics.get("avg_power_kw")
            connection.execute(
                "UPDATE batch_products SET "
                "allocated_energy_kwh=CASE WHEN ? IS NULL THEN NULL ELSE ?*allocation_share END, "
                "allocated_integrated_kwh=CASE WHEN ? IS NULL THEN NULL ELSE ?*allocation_share END, "
                "allocated_avg_power_kw=CASE WHEN ? IS NULL THEN NULL ELSE ?*allocation_share END "
                "WHERE batch_id=?",
                (energy, energy, integrated, integrated, avg_power, avg_power, batch_id),
            )
        connection.commit()
        if progress:
            progress(f"正在关联功耗：{device_number}/{len(devices)} 台设备（{device}）")
    connection.execute("CREATE INDEX idx_batches_device ON test_batches(device_id, equipment_serial, begin_ts)")
    connection.execute("CREATE INDEX idx_products_name ON batch_products(product, batch_id)")
    connection.commit()
    return {"device_count": len(devices), "matched_batches": matched, "mixed_batches": mixed}


def preprocess(kanban: Path, eip: Path, database: Path, progress=None) -> dict[str, Any]:
    database.parent.mkdir(parents=True, exist_ok=True)
    temporary = database.with_suffix(".building.sqlite")
    if temporary.exists():
        temporary.unlink()
    connection = connect_database(temporary)
    try:
        create_schema(connection)
        eip_profile = read_eip(eip, connection, progress)
        kanban_profile = read_kanban(kanban, connection, progress)
        batch_count = build_batches(connection, progress)
        link_profile = link_power_to_batches(connection, progress)
        summary = {
            "schema_version": SCHEMA_VERSION,
            "created_at": datetime.now().isoformat(timespec="seconds"),
            "kanban_file": str(kanban),
            "kanban_size": kanban.stat().st_size,
            "kanban_mtime_ns": kanban.stat().st_mtime_ns,
            "eip_file": str(eip),
            "eip_size": eip.stat().st_size,
            "eip_mtime_ns": eip.stat().st_mtime_ns,
            "kanban_profile": kanban_profile,
            "eip_profile": eip_profile,
            "batch_count": batch_count,
            "link_profile": link_profile,
            "attribution_note": "单产品批次直接归属；多产品混合批次按各产品占用POS数量分摊设备总电量。",
        }
        for key, value in summary.items():
            insert_metadata(connection, key, value)
        connection.commit()
    finally:
        connection.close()
    if database.exists():
        database.unlink()
    temporary.replace(database)
    database.with_suffix(".summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return summary


def cache_is_current(database: Path, kanban: Path, eip: Path) -> bool:
    if not database.exists():
        return False
    try:
        connection = sqlite3.connect(database)
        meta = {key: json.loads(value) for key, value in connection.execute("SELECT key, value FROM metadata")}
        connection.close()
        return (
            meta.get("schema_version") == SCHEMA_VERSION
            and meta.get("kanban_file") == str(kanban)
            and meta.get("kanban_size") == kanban.stat().st_size
            and meta.get("kanban_mtime_ns") == kanban.stat().st_mtime_ns
            and meta.get("eip_file") == str(eip)
            and meta.get("eip_size") == eip.stat().st_size
            and meta.get("eip_mtime_ns") == eip.stat().st_mtime_ns
        )
    except Exception:
        return False


def list_devices(database: Path) -> pd.DataFrame:
    connection = sqlite3.connect(database)
    frame = pd.read_sql_query(
        "SELECT device_id, equipment_serial, COUNT(*) AS batches, COUNT(DISTINCT product) AS products "
        "FROM test_batches JOIN batch_products USING(batch_id) GROUP BY device_id, equipment_serial ORDER BY device_id, equipment_serial",
        connection,
    )
    connection.close()
    return frame


def list_products(database: Path, device_id: str, equipment_serial: str) -> pd.DataFrame:
    connection = sqlite3.connect(database)
    frame = pd.read_sql_query(
        "SELECT bp.product, COUNT(*) AS batches, SUM(CASE WHEN tb.sample_count>=2 THEN 1 ELSE 0 END) AS matched_batches, "
        "MIN(tb.begin_ts) AS first_test, MAX(tb.stop_ts) AS last_test "
        "FROM batch_products bp JOIN test_batches tb USING(batch_id) "
        "WHERE tb.device_id=? AND tb.equipment_serial=? GROUP BY bp.product ORDER BY bp.product",
        connection,
        params=(device_id, equipment_serial),
    )
    connection.close()
    return frame


def compare_products(
    database: Path,
    device_id: str,
    equipment_serial: str,
    products: list[str],
    include_mixed: bool = True,
    start_date: str | None = None,
    end_date: str | None = None,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    if not products:
        return pd.DataFrame(), pd.DataFrame()
    placeholders = ",".join("?" for _ in products)
    conditions = ["tb.device_id=?", "tb.equipment_serial=?", f"bp.product IN ({placeholders})"]
    params: list[Any] = [device_id, equipment_serial, *products]
    if not include_mixed:
        conditions.append("tb.product_count=1")
    if start_date:
        conditions.append("tb.stop_ts>=?")
        params.append(start_date + " 00:00:00")
    if end_date:
        conditions.append("tb.begin_ts<=?")
        params.append(end_date + " 23:59:59.999999")
    query = f"""
        SELECT bp.product, tb.batch_id, tb.begin_ts, tb.stop_ts, tb.duration_hours,
               tb.product_count, bp.pos_count, bp.allocation_share, bp.attribution,
               tb.sample_count, tb.observed_hours, tb.coverage_ratio,
               tb.meter_energy_kwh, tb.integrated_energy_kwh, tb.avg_power_kw, tb.peak_power_kw,
               bp.allocated_energy_kwh, bp.allocated_integrated_kwh, bp.allocated_avg_power_kw
        FROM batch_products bp JOIN test_batches tb USING(batch_id)
        WHERE {' AND '.join(conditions)}
        ORDER BY tb.begin_ts, bp.product
    """
    connection = sqlite3.connect(database)
    detail = pd.read_sql_query(query, connection, params=params)
    connection.close()
    if detail.empty:
        return pd.DataFrame(), detail
    detail["begin_ts"] = pd.to_datetime(detail["begin_ts"])
    detail["stop_ts"] = pd.to_datetime(detail["stop_ts"])
    detail["matched"] = detail["sample_count"].ge(2) & detail["allocated_energy_kwh"].notna()

    summaries = []
    for product, group in detail.groupby("product", sort=True):
        matched = group[group["matched"]]
        weight = matched["observed_hours"].fillna(0)
        weighted_power = (
            float(np.average(matched["avg_power_kw"], weights=weight))
            if len(matched) and weight.sum() > 0 and matched["avg_power_kw"].notna().all()
            else float("nan")
        )
        summaries.append(
            {
                "产品型号": product,
                "测试批次": int(len(group)),
                "功耗匹配批次": int(len(matched)),
                "独占批次": int(group["product_count"].eq(1).sum()),
                "混合批次": int(group["product_count"].gt(1).sum()),
                "测试时长(h)": float(group["duration_hours"].sum()),
                "有效观测(h)": float(matched["observed_hours"].sum()),
                "分摊电量(kWh)": float(matched["allocated_energy_kwh"].sum()),
                "批均电量(kWh)": float(matched["allocated_energy_kwh"].mean()) if len(matched) else float("nan"),
                "设备平均功率(kW)": weighted_power,
                "分摊平均功率(kW)": float(matched["allocated_avg_power_kw"].mean()) if len(matched) else float("nan"),
                "峰值功率(kW)": float(matched["peak_power_kw"].max()) if len(matched) else float("nan"),
                "平均覆盖率": float(matched["coverage_ratio"].mean()) if len(matched) else 0.0,
            }
        )
    return pd.DataFrame(summaries), detail
