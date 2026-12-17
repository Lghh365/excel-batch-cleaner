# -*- coding: utf-8 -*-
"""
test_summary_stats.py
---------------------
「清洗统计」sheet 合计行账目回归测试,锁死 v1.2.1 修复的"跨文件去重没进合计"问题:
  - 合计行新增「跨文件去重」列,填实际跨文件去重行数,单文件行该列为 0;
  - 合计行必须满足: 原始 - 空行 - 无效 - 去重 - 跨文件去重 = 保留;
  - 合计行的保留行数 == 「清洗结果」sheet 实际数据行数;
  - --no-dedup 时跨文件去重为 0,账同样平。

运行方法(在项目根目录 excel-batch-cleaner 下):
    python tests/test_summary_stats.py
也兼容 pytest。测试在临时目录造文件、写输出,跑完自动清理,不碰项目数据。
"""

import contextlib
import io
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook, load_workbook

import clean_excel as ce


def _make_file(path, rows):
    wb = Workbook()
    ws = wb.active
    ws.append(["客户姓名", "联系电话", "消费金额", "消费日期"])
    for row in rows:
        ws.append(row)
    wb.save(path)


def _run_main(argv):
    """在测试里直接调用 clean_excel.main(),临时替换命令行参数并吞掉控制台输出。"""
    old_argv = sys.argv
    sys.argv = ["clean_excel.py"] + argv
    try:
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            rc = ce.main()
        return rc
    finally:
        sys.argv = old_argv


def _read_stats(xlsx_path):
    """读回「清洗统计」sheet,返回 (表头列表, 行字典列表, 清洗结果数据行数)。"""
    wb = load_workbook(xlsx_path)
    ws = wb["清洗统计"]
    rows = list(ws.iter_rows(values_only=True))
    headers = list(rows[0])
    records = [dict(zip(headers, r)) for r in rows[1:]]
    result_rows = wb["清洗结果"].max_row - 1
    return headers, records, result_rows


def _check_balanced(total, expected_cross, label, failures):
    """核心校验:合计行各项能对上账,且跨文件去重值符合预期。"""
    calc = (total["原始行数"] - total["空行剔除"] - total["无效行剔除"]
            - total["去重剔除"] - total["跨文件去重"])
    ok = (calc == total["保留行数"]) and (total["跨文件去重"] == expected_cross)
    flag = "通过" if ok else "失败"
    print(f"  [{flag}] {label}: 合计 原始{total['原始行数']} - 空行{total['空行剔除']} - 无效{total['无效行剔除']}"
          f" - 去重{total['去重剔除']} - 跨文件{total['跨文件去重']} = {calc}, 保留 {total['保留行数']}"
          f"(期望跨文件去重 {expected_cross})")
    if not ok:
        failures.append(label)


def test_summary_balance():
    failures = []
    with tempfile.TemporaryDirectory() as td:
        raw = os.path.join(td, "raw")
        os.makedirs(raw)

        # 场景1:两个文件内容完全相同(纯跨文件重复)
        same = [
            ["张三", "13800000000", 10, "2026-01-02"],
            ["李四", "13900000000", 20, "2026-01-03"],
        ]
        _make_file(os.path.join(raw, "一月.xlsx"), same)
        _make_file(os.path.join(raw, "一月_重复交来.xlsx"), same)
        out1 = os.path.join(td, "out1", "汇总表.xlsx")
        assert _run_main(["--input", raw, "--output", out1]) == 0

        headers, records, result_rows = _read_stats(out1)
        assert "跨文件去重" in headers, f"清洗统计缺少「跨文件去重」列,实际表头: {headers}"
        total = records[-1]
        assert total["文件"] == "合计"
        assert all(r["跨文件去重"] == 0 for r in records[:-1]), "单文件行的跨文件去重应为 0"
        _check_balanced(total, 2, "纯跨文件重复(合计行)", failures)
        assert total["保留行数"] == result_rows == 2, \
            f"合计保留行数应与清洗结果一致(2),实际 合计{total['保留行数']} / 结果{result_rows}"

        # 场景2:文件内去重 + 跨文件去重 + 空行 + 无效行 混合
        raw2 = os.path.join(td, "raw2")
        os.makedirs(raw2)
        _make_file(os.path.join(raw2, "a.xlsx"), [
            ["张三", "13800000000", 100, "2026-02-01"],
            ["张三", "13800000000", 100, "2026-02-01"],   # 文件内重复
            ["张三", "13800000000", 100, "2026-02-01"],   # 文件内重复
            ["李四", "13900000000", 200, "2026-02-02"],
            [None, None, None, None],                     # 空行
            [None, "13700000000", 50, "2026-02-03"],      # 无效行(姓名缺失)
        ])
        _make_file(os.path.join(raw2, "b.xlsx"), [
            ["张三", "13800000000", 100, "2026-02-01"],   # 与 a.xlsx 跨文件重复
            ["王五", "13600000000", 300, "2026-02-04"],
            ["赵六", "13500000000", 400, "未知"],         # 日期未知不参与去重
        ])
        out2 = os.path.join(td, "out2", "汇总表.xlsx")
        assert _run_main(["--input", raw2, "--output", out2]) == 0

        headers, records, result_rows = _read_stats(out2)
        total = records[-1]
        # a: 原始6 - 空行1 - 无效1 - 去重2 = 2; b: 原始3 - 0 = 3; 跨文件去重1 -> 最终 4
        assert (total["原始行数"], total["空行剔除"], total["无效行剔除"], total["去重剔除"]) == (9, 1, 1, 2), \
            f"混合场景基础统计不符: {total}"
        _check_balanced(total, 1, "混合场景(文件内+跨文件)", failures)
        assert total["保留行数"] == result_rows == 4, \
            f"合计保留行数应与清洗结果一致(4),实际 合计{total['保留行数']} / 结果{result_rows}"

        # 场景3:--no-dedup 时跨文件去重为 0,账仍然平
        out3 = os.path.join(td, "out3", "汇总表.xlsx")
        assert _run_main(["--input", raw, "--output", out3, "--no-dedup"]) == 0
        headers, records, result_rows = _read_stats(out3)
        total = records[-1]
        _check_balanced(total, 0, "--no-dedup(合计行)", failures)
        assert total["保留行数"] == result_rows == 4, \
            f"--no-dedup 应保留全部4行,实际 合计{total['保留行数']} / 结果{result_rows}"

    return failures


if __name__ == "__main__":
    print("清洗统计合计行账目回归测试(跨文件去重计入合计):\n")
    try:
        failed = test_summary_balance()
    except AssertionError as e:
        print(f"\n结果:失败 - {e}")
        sys.exit(1)
    if failed:
        print(f"\n结果:失败 {'、'.join(failed)} 未对上账")
        sys.exit(1)
    print("\n全部断言通过")
    sys.exit(0)
