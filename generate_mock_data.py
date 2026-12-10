# -*- coding: utf-8 -*-
"""
generate_mock_data.py
---------------------
用途：生成 10 个包含各种"脏数据"的 Excel 文件，放在 data/raw 目录下，
      用于演示和测试 clean_excel.py 的清洗能力。

为什么需要它：
  真实客户给你的表往往长这样——列名不一样、日期格式五花八门、金额带"元"字、
  电话带分隔符、有重复记录、有空的错误行。别人交付的作品集如果只有干净的假数据，
  看不出真实能力。这个脚本故意把这些坑都造出来，才能证明你的脚本能扛住。

怎么运行（在项目根目录 excel-batch-cleaner 下）：
    python generate_mock_data.py

运行结果：
    data/raw/销售记录_01.xlsx ... data/raw/销售记录_10.xlsx
    每个文件 30 行左右，列名和脏数据种类各不相同。
"""

import os
import random

from openpyxl import Workbook

# ---------------------------------------------------------------
# 1. 配置区：想改数据量、脏数据比例，改这里就行
# ---------------------------------------------------------------
FILE_COUNT = 10          # 生成几个文件
ROWS_PER_FILE = 30       # 每个文件多少行数据
OUTPUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "raw")

# 三种"不同的人"交来的表格，列名完全对不上，这是清洗的第一个难点
COLUMN_VARIANTS = [
    {"name": "姓名", "tel": "电话", "amount": "金额", "date": "日期"},
    {"name": "客户姓名", "tel": "联系电话", "amount": "消费金额", "date": "消费日期"},
    {"name": "name", "tel": "tel", "amount": "amount", "date": "date"},
]

# 姓氏池和名字池，随机拼人名
SURNAMES = list("赵钱孙李周吴郑王冯陈褚卫蒋沈韩杨朱秦尤许")
GIVEN = list("伟芳娜秀英敏静丽强磊洋艳勇军杰娟涛明超秀兰")

# 故意的脏值：全角空格、前后空格、空字符串、None
DIRTY_NAMES = ["  张三  ", "李四\u3000", "王五", "", None, "赵六 "]


def random_phone(seed_index: int) -> str:
    """生成一个手机号，并随机套上分隔符/国际区号，模拟"人手工填"的格式。"""
    base = f"1{random.choice('3578')}{random.randint(100000000, 999999999)}"
    style = seed_index % 4
    if style == 0:
        return base
    if style == 1:
        return f"{base[:3]}-{base[3:7]}-{base[7:]}"
    if style == 2:
        return f"+86 {base}"
    return f" {base} "


def random_amount(index: int) -> object:
    """生成金额，随机带上 ¥ / 元 / 千分位逗号，或者直接是数字/空值。"""
    value = round(random.uniform(20, 5000), 2)
    style = index % 5
    if style == 0:
        return value
    if style == 1:
        return f"¥{value}"
    if style == 2:
        return f"{value}元"
    if style == 3:
        return f"{value:,.2f}"
    return None  # 模拟漏填


def random_date(index: int) -> object:
    """生成日期，随机用 5 种常见写法，还有一种是文本乱码。"""
    y, m, d = 2026, random.randint(1, 6), random.randint(1, 28)
    style = index % 6
    if style == 0:
        return f"{y}-{m:02d}-{d:02d}"          # 2026-03-05
    if style == 1:
        return f"{y}/{m}/{d}"                   # 2026/3/5
    if style == 2:
        return f"{y}{m:02d}{d:02d}"             # 20260305
    if style == 3:
        return f"{y}年{m}月{d}日"                # 2026年3月5日
    if style == 4:
        return f"{m}/{d}/{y}"                   # 3/5/2026（美式）
    return "未知"                                # 脏值：直接写中文


def main() -> None:
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    random.seed(42)  # 固定随机种子，保证每次生成的数据一样，方便对照截图

    for file_index in range(1, FILE_COUNT + 1):
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"

        columns = COLUMN_VARIANTS[file_index % len(COLUMN_VARIANTS)]
        header = [columns["name"], columns["tel"], columns["amount"], columns["date"]]
        ws.append(header)

        rows = []
        for row_index in range(ROWS_PER_FILE):
            # 每 7 行插一条明显重复的记录（模拟同一个人被录了两遍）
            if row_index > 0 and row_index % 7 == 0:
                rows.append(list(rows[-1]))
                continue

            # 每 11 行插一条整行空白的记录（模拟误敲回车）
            if row_index > 0 and row_index % 11 == 0:
                ws.append([None, None, None, None])
                continue

            name = random.choice(DIRTY_NAMES) or f"{random.choice(SURNAMES)}{random.choice(GIVEN)}"
            rows.append([
                name,
                random_phone(row_index),
                random_amount(row_index),
                random_date(row_index),
            ])

        for row in rows:
            ws.append(row)

        # 数值列设置成文本格式的概率很高（客户从系统导出常见），这里保持默认由 openpyxl 推断
        path = os.path.join(OUTPUT_DIR, f"销售记录_{file_index:02d}.xlsx")
        wb.save(path)
        print(f"[生成] {path}  列名={header}  行数={len(rows)}")

    print(f"\n完成：共生成 {FILE_COUNT} 个文件，输出目录 {OUTPUT_DIR}")


if __name__ == "__main__":
    main()
