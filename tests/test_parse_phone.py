# -*- coding: utf-8 -*-
"""
test_parse_phone.py
-------------------
电话清洗回归测试,锁死两个修复点:
  - v1.1.1:科学计数法 "1.38E+10" 旧版会被洗成 "13810" 错号,现还原成 "13800000000";
  - v1.2.0:号段校验 1[3-9]\\d{9},短号/位数不对/非手机号段一律返回 None(计入"电话待确认")。

运行方法(在项目根目录 excel-batch-cleaner 下):
    python tests/test_parse_phone.py
不依赖 pytest,一条命令即可跑。
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from clean_excel import parse_phone

CASES = [
    # ---- v1.1.1 科学计数法(核心修复) ----
    ("大写E带+号(旧版会洗成错号13810)", "1.38E+10", "13800000000"),
    ("小写e带+号", "1.38e+10", "13800000000"),
    ("小写e不带+号", "1.38e10", "13800000000"),
    ("完整精度的科学计数法", "1.3800000000E+10", "13800000000"),
    ("float 原值(Excel 数字单元格)", 13800000000.0, "13800000000"),
    # ---- 常规格式归一 ----
    ("标准11位", "13800000000", "13800000000"),
    ("带横杠", "138-0000-0000", "13800000000"),
    ("带空格", "138 0000 0000", "13800000000"),
    ("带国际区号", "+86 13800000000", "13800000000"),
    ("区号+横杠组合", "+86 138-0000-0000", "13800000000"),
    ("前后空格", " 13800000000 ", "13800000000"),
    ("带.0尾巴(数字存成文本)", "13800000000.0", "13800000000"),
    ("int 原值", 13800000000, "13800000000"),
    # ---- 空值 ----
    ("空值None", None, None),
    ("空值NaN", float("nan"), None),
    ("空字符串", "", None),
    ("纯空格", "   ", None),
    # ---- v1.2.0 号段校验(不合格一律 None) ----
    ("纯文字提不出数字", "abc", None),
    ("短号不是手机号", "12345", None),
    ("只有10位", "1380000000", None),
    ("12位超长", "138000000001", None),
    ("2开头不是手机号段", "23800000000", None),
]


def main() -> int:
    print(f"parse_phone 回归测试,共 {len(CASES)} 项断言:\n")
    failed = 0
    for name, raw, expect in CASES:
        got = parse_phone(raw)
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
