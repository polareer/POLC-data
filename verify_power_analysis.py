from pathlib import Path
import sqlite3

from power_analysis_core import cache_is_current, compare_products, list_devices, list_products, resolve_sources


program_dir = Path(__file__).resolve().parent
kanban, eip = resolve_sources(program_dir.parent)
database = program_dir / "output" / "power_analysis_cache.sqlite"
assert cache_is_current(database, kanban, eip), "缓存与最新输入文件不一致"
connection = sqlite3.connect(database)
assert connection.execute("PRAGMA integrity_check").fetchone()[0] == "ok", "SQLite缓存完整性检查失败"
all_batch_stats = connection.execute(
    "SELECT COUNT(*), SUM(sample_count>=2), SUM(product_count=1), SUM(product_count!=1) FROM test_batches"
).fetchone()
a80_batch_stats = connection.execute(
    "SELECT COUNT(*), SUM(sample_count>=2), SUM(product_count=1), SUM(product_count!=1) FROM test_batches WHERE device_id=?",
    ("A80",),
).fetchone()
connection.close()

devices = list_devices(database)
selected = devices[(devices["device_id"] == "A80") & (devices["equipment_serial"] == "CN11WWSLP84XD2")]
assert len(selected) == 1, "A80 / CN11WWSLP84XD2 设备不存在"

products = list_products(database, "A80", "CN11WWSLP84XD2")
targets = {"SLP846011KGV0025", "SLP846011KGV0050"}
assert targets.issubset(set(products["product"])), "示例产品不完整"

summary, detail = compare_products(database, "A80", "CN11WWSLP84XD2", sorted(targets), include_mixed=False)
assert set(summary["产品型号"]) == targets, "示例产品汇总缺失"
assert (summary["功耗匹配批次"] >= 1).all(), "至少一个产品没有独占功耗批次"
matched = detail[detail["matched"]].copy()
assert len(matched) >= 2, "功耗匹配明细不足"
matched["energy_gap_rate"] = (matched["meter_energy_kwh"] - matched["integrated_energy_kwh"]).abs() / matched["meter_energy_kwh"]
assert (matched["energy_gap_rate"] < 0.05).all(), "EPI电量与功率积分差异超过5%"
assert (matched["coverage_ratio"] > 0.95).all(), "示例独占批次功率覆盖率不足95%"

summary.to_csv(program_dir / "output" / "示例_A80_两产品功耗对比.csv", index=False, encoding="utf-8-sig")
matched.to_csv(program_dir / "output" / "示例_A80_两产品批次明细.csv", index=False, encoding="utf-8-sig")
print("PASS")
print("全部批次/匹配/独占/混合", all_batch_stats)
print("A80批次/匹配/独占/混合", a80_batch_stats)
print(summary.to_string(index=False))
