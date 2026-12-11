# -*- coding: utf-8 -*-
"""
clean_excel.py
--------------
把 data/raw 目录下多个格式不统一的 Excel 文件,清洗合并成一张干净的表。

它能解决什么(也是你卖给客户时要说的话):
  1. 列名不统一  -> 姓名/客户姓名/name 自动映射到同一列
  2. 日期格式乱  -> 2026-03-05 / 2026/3/5 / 20260305 / 2026年3月5日 / 3/5/2026 统一成 YYYY-MM-DD
  3. 金额带脏字符 -> "¥1,234.50"、"1234.5元" 统一成数字
  4. 电话格式乱  -> 去掉 - 空格 +86,统一成 11 位
  5. 空行、全空行、重复行 -> 自动剔除
  6. 全部合并 + 输出一份清洗报告(每个文件处理了多少行、剔除了多少)

用法(在项目根目录 excel-batch-cleaner 下执行):

  # 最基本:清洗 data/raw 下所有 xlsx,结果写到 data/output/汇总表.xlsx
  python clean_excel.py

  # 指定输入目录
  python clean_excel.py --input "D:/客户数据"

  # 指定输出文件名
  python clean_excel.py --output data/output/6月汇总.xlsx

  # 不去重(有些客户要求保留所有原始记录)
  python clean_excel.py --no-dedup

  # 客户的日期是欧式"日/月/年"(3/5/2026 表示 5月3日)时:
  python clean_excel.py --date-order dmy
  # 不指定时默认 --date-order mdy,即美式"月/日/年"(3/5/2026 表示 3月5日)
  # 年-月-日、20260305、2026年3月5日 等无歧义格式不受该参数影响

  # 只看清洗结果不写文件(快速检查)
  python clean_excel.py --dry-run

输出:
  data/output/汇总表.xlsx   —— 清洗后的合并结果
  data/output/清洗报告.txt   —— 处理过程统计,发给客户看这份就能证明工作量和质量
"""

import argparse
import datetime
import os
import re
import sys
import time

import pandas as pd

# ---------------------------------------------------------------
# 项目根目录:用脚本自身位置推算,而不是用当前工作目录
# 这样在 IDLE 里按 F5、在别的目录下执行、双击运行都能找到 data 文件夹
# ---------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ---------------------------------------------------------------
# 统一的列名:不管你原来叫什么,最后都变成这四个
# ---------------------------------------------------------------
CANONICAL_COLUMNS = ["客户姓名", "联系电话", "消费金额", "消费日期"]

# 列名映射表:左边是可能出现的各种写法,右边是统一后的名字
# 客户表头怎么变,往这里加一行就行 —— 这是脚本可维护的关键
COLUMN_ALIASES = {
    "客户姓名": ["姓名", "客户姓名", "名字", "name", "客户", "姓 名"],
    "联系电话": ["电话", "联系电话", "手机号", "手机", "tel", "phone", "联系方式"],
    "消费金额": ["金额", "消费金额", "付款金额", "总额", "amount", "money", "消费额"],
    "消费日期": ["日期", "消费日期", "下单日期", "交易日期", "date", "时间"],
}


def parse_date(value, date_order="mdy"):
    """
    把各种奇形怪状的日期写法转成 datetime.date。
    解析不了就返回 None(输出里标为"未知",计入报告的"日期待确认")。

    覆盖的格式:
        2026-03-05 / 2026/3/5 / 2026.3.5  -> 用 - / . 统一成 -
        20260305                          -> 8 位纯数字
        2026年3月5日                       -> 中文
        3/5/2026                          -> 歧义日期,按 date_order 约定解释
        已经是 datetime / date / Timestamp 的 -> 直接转

    date_order 参数(修复"日期歧义被静默解析错"的关键):
        "mdy"(默认): 3-5-2026 -> 3月5日,美式 月/日/年
        "dmy"       : 3-5-2026 -> 5月3日,欧式 日/月/年
    同一个字符串两种读法都合法时,严格按 date_order 来,不再偷偷按固定顺序猜;
    只有按选定约定根本解析不出(如 13-5-2026,13 月不存在)才回退到另一种
    —— 此时只有一种读法成立,不存在歧义,不会解错。

    注意:只有年月的写法(如 2026-03)不再自动补成 1 号(那是造出来的假日期),
    而是返回 None,交给报告里的"日期待确认"让人工核实。
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, (datetime.datetime, pd.Timestamp)):
        return value.date() if hasattr(value, "date") else value
    if isinstance(value, datetime.date):
        return value

    text = str(value).strip()
    if not text:
        return None

    # Excel 里数字格式的日期有时会是 46000 这种序列号
    if re.fullmatch(r"\d{5}", text):
        try:
            return (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(text))).date()
        except Exception:
            pass

    text = (
        text.replace("年", "-")
        .replace("月", "-")
        .replace("日", "")
        .replace("/", "-")
        .replace(".", "-")
    )
    text = re.sub(r"\s+", "", text)

    # 年月日在前的格式无歧义,先试;
    # 月/日在前还是日/月在前有歧义,严格按 date_order 指定的约定解析
    ambiguous = {"mdy": "%m-%d-%Y", "dmy": "%d-%m-%Y"}
    preferred = ambiguous.get(date_order, "%m-%d-%Y")
    fallback = "%d-%m-%Y" if preferred == "%m-%d-%Y" else "%m-%d-%Y"
    patterns = [
        "%Y-%m-%d",   # 2026-3-5(已补齐前导0也走这个),无歧义
        "%Y%m%d",     # 20260305,无歧义
        preferred,    # 歧义日期:按用户约定的顺序解释
        fallback,     # 仅当首选约定解析不出(如 13-5-2026)才会走到,此时无歧义
    ]
    for fmt in patterns:
        try:
            return datetime.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def parse_amount(value):
    """把 '¥1,234.50元' 这类字符串洗成 float,洗不出来返回 None。"""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, (int, float)):
        return round(float(value), 2)

    text = str(value).strip()
    if not text:
        return None
    # 删掉货币符号、千分位逗号、单位、空格,只留数字和小数点
    text = re.sub(r"[¥￥$,，元块\s]", "", text)
    try:
        return round(float(text), 2)
    except ValueError:
        return None


def parse_phone(value):
    """把 '138-0000-0000' / '+86 13800000000' / ' 13800000000 ' 统一成 11 位纯数字。"""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    text = str(value).strip()
    if not text:
        return None
    # Excel 偶尔会把电话当数字存,变成 1.38e10 这种,先转整数字符串
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".")[0]
    digits = re.sub(r"\D", "", text)
    if digits.startswith("86") and len(digits) == 13:
        digits = digits[2:]
    return digits or None


def parse_name(value):
    """去掉姓名里的普通空格、全角空格、制表符。"""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    text = str(value).replace("\u3000", "").replace("\t", "").strip()
    text = re.sub(r"\s+", "", text)
    return text or None


def normalize_columns(df: pd.DataFrame, file_name: str) -> pd.DataFrame:
    """把当前文件的表头映射成统一列名,不认识的列直接丢掉。"""
    rename_map = {}
    for target, aliases in COLUMN_ALIASES.items():
        for col in df.columns:
            clean_col = str(col).strip().lower()
            if clean_col in [a.lower() for a in aliases]:
                rename_map[col] = target
                break

    df = df.rename(columns=rename_map)

    # 补齐缺失的列,保证 4 列都在,后续 concat 才对得上
    for col in CANONICAL_COLUMNS:
        if col not in df.columns:
            df[col] = None
            print(f"  [提示] {file_name} 缺少列「{col}」,已补空值")

    return df[CANONICAL_COLUMNS]


def clean_one_file(path: str, date_order: str = "mdy") -> tuple[pd.DataFrame, dict]:
    """清洗单个文件,返回(清洗后的 DataFrame, 该文件的统计信息)。
    date_order 透传给 parse_date,控制歧义日期按月/日还是日/月解释。"""
    file_name = os.path.basename(path)
    # .xlsx 显式指定 openpyxl 引擎,避免 pandas 自动判断失败(文件扩展名大小写、路径特殊字符都可能踩坑)
    engine = "openpyxl" if path.lower().endswith(".xlsx") else None
    try:
        df = pd.read_excel(path, dtype=object, engine=engine)  # dtype=object:不让 pandas 自动猜类型,避免电话变科学计数法
    except Exception as exc:
        raise RuntimeError(
            f"{file_name} 读取失败,文件可能已损坏或不是真正的 Excel 文件。"
            f"原始错误: {exc}"
        ) from exc
    raw_rows = len(df)

    df = normalize_columns(df, file_name)

    # 逐列清洗
    df["客户姓名"] = df["客户姓名"].map(parse_name)
    df["联系电话"] = df["联系电话"].map(parse_phone)
    df["消费金额"] = df["消费金额"].map(parse_amount)
    df["消费日期"] = df["消费日期"].map(lambda v: parse_date(v, date_order=date_order))

    # 整行全空 -> 剔除
    before = len(df)
    df = df.dropna(how="all")
    empty_removed = before - len(df)

    # 关键字段为空的行 -> 剔除(客户姓名和金额都没有的记录没有分析价值)
    before = len(df)
    df = df.dropna(subset=["客户姓名", "消费金额"])
    invalid_removed = before - len(df)

    # 日期解析失败的保留行:不删除,但要在报告里标出来让客户自己确认
    date_failed = int(df["消费日期"].isna().sum())

    # 文件内去重(同一人同一天同一金额视为重复)
    before = len(df)
    df = df.drop_duplicates(subset=["客户姓名", "联系电话", "消费金额", "消费日期"])
    dup_removed = before - len(df)

    # 把日期转成可读字符串,解析失败的写成"未知";金额保留 2 位
    df["消费日期"] = df["消费日期"].map(lambda d: d.strftime("%Y-%m-%d") if d else "未知")
    df["消费金额"] = df["消费金额"].round(2)

    stats = {
        "文件": file_name,
        "原始行数": raw_rows,
        "空行剔除": empty_removed,
        "无效行剔除": invalid_removed,
        "去重剔除": dup_removed,
        "日期待确认": date_failed,
        "保留行数": len(df),
    }
    return df, stats


def main() -> int:
    parser = argparse.ArgumentParser(
        description="批量清洗并合并 Excel 表格",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "--input",
        default=os.path.join(BASE_DIR, "data", "raw"),
        help="原始 Excel 所在目录,默认 <项目目录>/data/raw",
    )
    parser.add_argument(
        "--output",
        default=os.path.join(BASE_DIR, "data", "output", "汇总表.xlsx"),
        help="输出文件路径,默认 <项目目录>/data/output/汇总表.xlsx",
    )
    parser.add_argument("--no-dedup", action="store_true", help="合并后不做跨文件去重")
    parser.add_argument("--dry-run", action="store_true", help="只处理不写文件,用于快速检查")
    parser.add_argument(
        "--date-order",
        choices=["mdy", "dmy"],
        default="mdy",
        help="歧义日期(如 3/5/2026)的解释约定:mdy=月/日/年(默认,美式),dmy=日/月/年(欧式)。"
             "年-月-日等无歧义格式不受影响",
    )
    args = parser.parse_args()

    start = time.time()

    if not os.path.isdir(args.input):
        print(f"[错误] 输入目录不存在:{args.input}")
        return 1

    files = [
        os.path.join(args.input, f)
        for f in sorted(os.listdir(args.input))
        if f.lower().endswith((".xlsx", ".xls")) and not f.startswith("~$")  # ~$ 是 Excel 打开时产生的临时文件
    ]
    if not files:
        print(f"[错误] {args.input} 里没有找到 xlsx/xls 文件")
        return 1

    order_desc = "月/日/年(美式)" if args.date_order == "mdy" else "日/月/年(欧式)"
    print(f"发现 {len(files)} 个文件,开始清洗...(歧义日期按 {order_desc} 解释)\n")

    frames, all_stats = [], []
    for path in files:
        df, stats = clean_one_file(path, date_order=args.date_order)
        frames.append(df)
        all_stats.append(stats)
        print(
            f"  {stats['文件']}: 原始 {stats['原始行数']} 行 -> 保留 {stats['保留行数']} 行"
            f"(空行 {stats['空行剔除']} / 无效 {stats['无效行剔除']} / 重复 {stats['去重剔除']}"
            f" / 日期待确认 {stats['日期待确认']})"
        )

    merged = pd.concat(frames, ignore_index=True)

    # 跨文件去重:不同人交来的表可能互相有重复记录
    cross_dup = 0
    if not args.no_dedup:
        before = len(merged)
        merged = merged.drop_duplicates(subset=["客户姓名", "联系电话", "消费金额", "消费日期"])
        cross_dup = before - len(merged)

    # 按日期排序,空日期排最后
    if "消费日期" in merged.columns:
        merged = merged.sort_values(by="消费日期", key=lambda s: s.replace("未知", "9999-99-99")).reset_index(drop=True)

    elapsed = time.time() - start

    print(f"\n合并完成:共 {len(merged)} 行,跨文件去重剔除 {cross_dup} 行")

    if args.dry_run:
        print("\n[dry-run] 不写文件。前 5 行预览:")
        print(merged.head(5).to_string(index=False))
        return 0

    # ------- 写输出 -------
    out_dir = os.path.dirname(args.output)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    with pd.ExcelWriter(args.output, engine="openpyxl") as writer:
        merged.to_excel(writer, sheet_name="清洗结果", index=False)

        # 第二个 sheet 放统计,客户打开就能看到处理过程
        summary = pd.DataFrame(all_stats)
        summary.loc[len(summary)] = {
            "文件": "合计",
            "原始行数": summary["原始行数"].sum(),
            "空行剔除": summary["空行剔除"].sum(),
            "无效行剔除": summary["无效行剔除"].sum(),
            "去重剔除": summary["去重剔除"].sum(),
            "日期待确认": summary["日期待确认"].sum(),
            "保留行数": len(merged),
        }
        summary.to_excel(writer, sheet_name="清洗统计", index=False)

        # 自动列宽,让客户打开时不是一列挤在一起
        for sheet_name in writer.sheets:
            worksheet = writer.sheets[sheet_name]
            for column_cells in worksheet.columns:
                max_len = max((len(str(c.value)) for c in column_cells if c.value is not None), default=8)
                worksheet.column_dimensions[column_cells[0].column_letter].width = min(max_len * 2 + 4, 30)

    # ------- 写文本报告 -------
    report_path = os.path.join(out_dir or ".", "清洗报告.txt")
    total_raw = sum(s["原始行数"] for s in all_stats)
    with open(report_path, "w", encoding="utf-8") as f:
        f.write("Excel 批量清洗报告\n")
        f.write("=" * 40 + "\n")
        f.write(f"处理时间:{datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"输入目录:{os.path.abspath(args.input)}\n")
        f.write(f"输出文件:{os.path.abspath(args.output)}\n")
        f.write(f"文件数量:{len(files)} 个\n")
        f.write(f"歧义日期解释约定:{order_desc},可用 --date-order 切换\n")
        f.write(f"原始总行数:{total_raw} 行\n")
        f.write(f"最终有效行数:{len(merged)} 行\n")
        f.write(f"跨文件重复剔除:{cross_dup} 行\n")
        f.write(f"日期无法识别(已标为「未知」,建议人工确认):{sum(s['日期待确认'] for s in all_stats)} 行\n")
        f.write(f"总耗时:{elapsed:.2f} 秒\n\n")
        f.write("各文件明细:\n")
        for s in all_stats:
            f.write(
                f"  {s['文件']}: 原始 {s['原始行数']},空行 {s['空行剔除']},"
                f"无效 {s['无效行剔除']},重复 {s['去重剔除']},"
                f"日期待确认 {s['日期待确认']},保留 {s['保留行数']}\n"
            )
        f.write("\n说明:空行=整行无数据;无效行=姓名或金额缺失;重复=姓名+电话+金额+日期完全相同\n")

    print(f"\n已写入:{args.output}")
    print(f"已写入:{report_path}")
    print(f"总耗时:{elapsed:.2f} 秒")
    if total_raw:
        print(f"数据量:{total_raw} 行 -> {len(merged)} 行,有效率 {len(merged) / total_raw * 100:.1f}%")
    return 0


if __name__ == "__main__":
    sys.exit(main())
