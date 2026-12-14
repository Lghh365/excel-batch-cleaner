# -*- coding: utf-8 -*-
"""
test_parse_amount.py
--------------------
金额清洗回归测试,锁死 v1.2.0 修复的"欧式金额被洗错 1000 倍"问题:
  - 旧版无脑删逗号: '1.234,50'(=1234.50) 被洗成 1.23;
  - 新版先辨认格式(欧式/美式/纯数字)再转换;认不出的写法返回 None,宁可剔除也不输出错数。

运行方法(在项目根目录 excel-batch-cleaner 下):
    python tests/test_parse_amount.py
不依赖 pytest,一条命令即可跑。
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from clean_excel import parse_amount

CASES = [
    # ---- 欧式(点千分位 + 逗号小数) ----
    ("欧式:点千分位+逗号小数(旧版洗成1.23,错1000倍)", "1.234,50", 1234.5),
    ("欧式多级千分位", "1.234.567,89", 1234567.89),
    ("欧式无千分位", "1234,50", 1234.5),
    ("欧式单位小数", "12,5", 12.5),
    # ---- 美式(逗号千分位) ----
    ("美式千分位", "1,234.50", 1234.5),
    ("美式整数千分位", "1,234", 1234.0),
    # ---- 带货币符号 / 单位 ----
    ("带人民币符号", "¥1,234.50", 1234.5),
    ("带元字", "1234.5元", 1234.5),
    # ---- 纯数字与原生数值 ----
    ("纯数字字符串", "1234.50", 1234.5),
    ("float 原值", 1234.5, 1234.5),
    ("int 原值", 100, 100.0),
    ("负数美式", "-1,234.50", -1234.5),
    # ---- 认不出的写法,不瞎猜 ----
    ("带万不猜", "2万", None),
    ("异常分组不猜", "12,34,567", None),
    ("纯文字", "abc", None),
    # ---- 空值 ----
    ("空值None", None, None),
    ("空值NaN", float("nan"), None),
    ("空字符串", "", None),
]


def main() -> int:
    print(f"parse_amount 回归测试,共 {len(CASES)} 项断言:\n")
    failed = 0
    for name, raw, expect in CASES:
        got = parse_amount(raw)
        ok = got == expect
        flag = "通过" if ok else "失败"
        print(f"  [{flag}] {name}: {raw!r} -> {got!r} (期望 {expect!r})")
        if not ok:
            failed += 1
    if failed:
        print(f"\n结果:失败 {failed} 项")
        return 1
    print(f"\n全部 {len(CASES)} 项断言通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
