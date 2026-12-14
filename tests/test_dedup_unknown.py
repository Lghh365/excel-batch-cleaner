# -*- coding: utf-8 -*-
"""
test_dedup_unknown.py
---------------------
去重规则回归测试,锁死 v1.2.0 修复的"日期未知的行被误去重"问题:
  - 日期解析失败(未知)的行,文件内、跨文件都不参与去重,全部保留;
  - 日期已知的重复行,照常去重(不能因为修 bug 把正常去重修坏)。

运行方法(在项目根目录 excel-batch-cleaner 下):
    python tests/test_dedup_unknown.py
也兼容 pytest。测试在临时目录造文件,跑完自动清理,不碰项目数据。
"""

import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd
from openpyxl import Workbook

from clean_excel import DEDUP_KEYS, clean_one_file


def _make_file(path, rows):
    wb = Workbook()
    ws = wb.active
    ws.append(["客户姓名", "联系电话", "消费金额", "消费日期"])
    for row in rows:
        ws.append(row)
    wb.save(path)


def test_unknown_date_rows_survive_dedup():
    with tempfile.TemporaryDirectory() as td:
        f1 = os.path.join(td, "a.xlsx")
        f2 = os.path.join(td, "b.xlsx")
        # 文件1:张三两条完全相同但日期无法解析(应都保留);李四两条已知日期重复(应去重1条)
        _make_file(f1, [
            ["张三", "13800000000", 100, "未知"],
            ["张三", "13800000000", 100, "未知"],
            ["李四", "13900000000", 200, "2026-03-05"],
            ["李四", "13900000000", 200, "2026-03-05"],
        ])
        # 文件2:又一条张三,日期也无法解析(跨文件不应与文件1的合并)
        _make_file(f2, [["张三", "13800000000", 100, "乱码日期"]])

        d1, s1 = clean_one_file(f1)
        d2, s2 = clean_one_file(f2)

        assert s1["去重剔除"] == 1, f"文件内应只去掉李四的1条重复,实际 {s1['去重剔除']}"
        assert len(d1) == 3, f"文件1应保留3行(张三2+李四1),实际 {len(d1)}"
        assert s1["日期待确认"] == 2, f"文件1应有2行日期待确认,实际 {s1['日期待确认']}"

        # 模拟 main 的跨文件去重逻辑
        merged = pd.concat([d1, d2], ignore_index=True)
        known = merged[merged["消费日期"] != "未知"]
        unknown = merged[merged["消费日期"] == "未知"]
        out = pd.concat([known.drop_duplicates(subset=DEDUP_KEYS), unknown], ignore_index=True)

        assert len(out) == 4, f"跨文件后应保留4行(张三3条未知日期+李四1条),实际 {len(out)}"
        print("  [通过] 文件内:已知日期重复正常去重,未知日期重复全部保留")
        print("  [通过] 跨文件:未知日期的不同记录不被误合并")


if __name__ == "__main__":
    print("去重规则回归测试(未知日期不参与去重):\n")
    try:
        test_unknown_date_rows_survive_dedup()
    except AssertionError as e:
        print(f"\n结果:失败 - {e}")
        sys.exit(1)
    print("\n全部断言通过")
    sys.exit(0)
