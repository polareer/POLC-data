from pathlib import Path
import sqlite3

from power_analysis_core import (
    cache_is_current,
    compare_products,
    list_batches,
    list_devices,
    list_process_rules,
    list_products,
    normalize_filter_time,
    normalize_min_duration,
    resolve_sources,
)
from power_analysis_app import (
    DETAIL_FIELD_HELP,
    DETAIL_RESULT_COLUMNS,
    SUMMARY_FIELD_HELP,
    SUMMARY_RESULT_COLUMNS,
    build_chinese_detail_export,
)


program_dir = Path(__file__).resolve().parent
kanban, eip = resolve_sources(program_dir.parent)
database = program_dir / "output" / "power_analysis_cache.sqlite"

assert normalize_filter_time("2025-10-29").hour == 0, "开始日期边界解析错误"
assert normalize_filter_time("2025-10-29", end_of_day=True).hour == 23, "结束日期未包含全天"
assert normalize_min_duration("120") == 120, "最短测试时长解析错误"
assert cache_is_current(database, kanban, eip), "缓存与最新输入文件不一致"

connection = sqlite3.connect(database)
assert connection.execute("PRAGMA integrity_check").fetchone()[0] == "ok", "SQLite缓存完整性检查失败"
connection.close()

devices = list_devices(database)
assert not devices.empty, "缓存中没有设备"
device = devices.iloc[0]
device_id = str(device["device_id"])
serial = str(device["equipment_serial"])
products_frame = list_products(database, device_id, serial)
assert not products_frame.empty, "所选设备没有产品"
products = products_frame["product"].head(2).tolist()

process_rules = list_process_rules(database, products)
assert not process_rules.empty, "所选产品在Sheet4中没有PROCESSID配置"
assert process_rules["temperature_profile"].astype(str).str.len().gt(0).all(), "Sheet4温度变化信息缺失"

batches = list_batches(
    database, device_id, serial, products,
    include_mixed=True, min_duration_minutes=120,
)
assert not batches.empty, "没有满足120分钟条件的独占批次"
assert (batches["duration_minutes"] >= 120).all(), "短于120分钟的批次未被排除"
assert batches["pass_rate"].between(0, 1).all(), "测试合格率超出0到1"
assert (batches["pos_count"] >= 1).all(), "测试工位数无效"

summary, detail = compare_products(
    database, device_id, serial, products,
    include_mixed=True, min_duration_minutes=120,
)
assert not summary.empty and not detail.empty, "汇总或批次明细为空"
assert (detail["duration_hours"] * 60 >= 120).all(), "明细包含短批次"
assert "工序号" in summary.columns, "汇总结果缺少工序号"
assert detail["process_ids"].astype(str).str.len().gt(0).all(), "批次明细缺少工序号"
assert "温度点" in summary.columns, "汇总结果缺少温度点"
assert detail["temperature_points"].astype(str).str.len().gt(0).all(), "批次明细缺少温度点"
assert "额定功率(kW)" in summary.columns and "总工位数" in summary.columns, "汇总结果缺少设备参数"
assert "电表用电量(kWh)" in summary.columns, "汇总结果缺少设备表电量"
assert "单只平均用电量(kWh)" in summary.columns, "汇总结果缺少单只平均用电量"
assert "有效观测(h)" not in summary.columns and "峰值功率(kW)" not in summary.columns, "汇总仍包含已删除字段"
assert {"rated_power_kw", "total_positions", "unit_avg_energy_kwh"}.issubset(detail.columns), "批次明细缺少设备参数或单只平均用电量"
assert SUMMARY_RESULT_COLUMNS.index("总工位数") == SUMMARY_RESULT_COLUMNS.index("测试工位数") + 1, "汇总工位字段未相邻"
assert DETAIL_RESULT_COLUMNS.index("总工位数") == DETAIL_RESULT_COLUMNS.index("测试工位数") + 1, "明细工位字段未相邻"
assert set(SUMMARY_RESULT_COLUMNS) <= set(SUMMARY_FIELD_HELP), "汇总字段悬浮说明不完整"
assert set(DETAIL_RESULT_COLUMNS) <= set(DETAIL_FIELD_HELP), "明细字段悬浮说明不完整"

batch_id = int(batches.iloc[0]["batch_id"])
single_summary, single_detail = compare_products(
    database, device_id, serial, products,
    include_mixed=True, min_duration_minutes=120, batch_id=batch_id,
)
assert len(single_detail["batch_id"].unique()) == 1, "具体批次筛选未生效"
assert int(single_detail.iloc[0]["batch_id"]) == batch_id, "具体批次返回错误"

summary.to_csv(program_dir / "output" / "验证_产品功耗对比.csv", index=False, encoding="utf-8-sig")
chinese_detail = build_chinese_detail_export(detail)
assert "batch_id" not in chinese_detail.columns and "批次编号" in chinese_detail.columns, "批次明细仍包含英文表头"
assert "工序号" in chinese_detail.columns, "中文导出缺少工序号"
assert "温度点" in chinese_detail.columns, "中文导出缺少温度点"
assert "额定功率(kW)" in chinese_detail.columns and "总工位数" in chinese_detail.columns, "中文导出缺少设备参数"
assert "电表用电量(kWh)" in chinese_detail.columns, "中文导出缺少设备表电量"
assert "单只平均用电量(kWh)" in chinese_detail.columns, "中文导出缺少单只平均用电量"
assert "功率采样数" not in chinese_detail.columns, "中文导出仍包含采样数"
assert "有效观测时长(h)" not in chinese_detail.columns and "峰值功率(kW)" not in chinese_detail.columns, "中文导出仍包含已删除字段"
assert chinese_detail.columns.get_loc("总工位数") == chinese_detail.columns.get_loc("测试工位数") + 1, "中文导出工位字段未相邻"
chinese_detail.to_csv(program_dir / "output" / "验证_批次功耗明细.csv", index=False, encoding="utf-8-sig")
print("PASS")
print(f"设备={device_id}，产品={products}，120分钟以上批次={len(batches)}，功耗匹配={int(detail['matched'].sum())}")
print(summary.to_string(index=False))
