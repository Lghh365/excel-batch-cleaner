# Excel 批量清洗合并工具

把十几个格式乱七八糟的 Excel 表，一次性合并成一张干净、可直接分析的表。

> 真实场景：客户每月从系统导出十几张销售表，列名不一样、日期写法有 5 种、金额带"元"和逗号、还有重复录入和空行。手工整理要 2 小时，这个脚本 0.5 秒跑完。

## 能解决什么

| 问题 | 例子 | 处理结果 |
|---|---|---|
| 列名不统一 | `姓名` / `客户姓名` / `name` | 统一为 `客户姓名` |
| 日期格式混乱 | `2026-03-05`、`2026/3/5`、`20260305`、`2026年3月5日`、`3/5/2026` | 统一为 `2026-03-05` |
| 金额带脏字符 | `¥1,234.50`、`1234.5元`、`1,234.50` | 统一为数字 `1234.5` |
| 电话格式乱 | `138-0000-0000`、`+86 13800000000`、前后带空格 | 统一为 11 位纯数字 |
| 空行 / 无效行 | 误敲回车产生的空白行、姓名或金额缺失的行 | 自动剔除 |
| 重复记录 | 同一个人同一天同一金额被录了两遍 | 自动去重（含跨文件） |
| 需要向客户证明工作量 | —— | 自动生成清洗统计表和文本报告 |

## 环境要求

- Python 3.9 及以上（本项目在 3.13 上测试）
- 依赖：`pandas`、`openpyxl`

## 安装

```powershell
# 进入项目目录
cd excel-batch-cleaner

# 安装依赖（如果 pip 命令不可用，就用 python -m pip）
python -m pip install -r requirements.txt
```

## 在 PyCharm 里打开并运行

1. 打开 PyCharm，`打开`（Open）选择项目目录 `excel-batch-cleaner`
2. 右下角若显示 `<无解释器>`，点它 → `添加本地解释器` → `系统解释器` → 路径填 `D:\Python313\python.exe`
3. 打开 `clean_excel.py`，右键 → `运行 'clean_excel'`，或按 `Ctrl+Shift+F10`
4. 结果打印在底部「运行」窗口，最后一行为 `进程已结束，退出代码为 0` 即成功

**不要选「新建 Virtualenv」**。项目依赖装在 `D:\Python313`，新建虚拟环境会得到一个空环境，运行时报 `ModuleNotFoundError: No module named 'pandas'`。

## 在 IDLE 里运行（不用命令行）

1. 开始菜单搜索 `IDLE`，打开 **IDLE (Python 3.13 64-bit)**
2. 菜单 `File` → `Open...`，选择 `clean_excel.py`
3. 按 `F5` 运行，结果直接打印在 IDLE 的 Shell 窗口里
4. 换 `generate_mock_data.py` 重复一次，即可生成测试数据

IDLE 的 `Run` → `Run Module` 和 F5 等价。运行 `generate_mock_data.py` 前不需要先跑 `clean_excel.py`，两者顺序反过来也行，只要保证 `data/raw` 有文件即可。

## 快速开始（三步）

### 第 1 步：生成测试数据

如果你手上没有真实的脏数据，先跑这个脚本造 10 个文件练手：

```powershell
python generate_mock_data.py
```

输出：

```
[生成] ...\data\raw\销售记录_01.xlsx  列名=['客户姓名', '联系电话', '消费金额', '消费日期']  行数=28
...
完成：共生成 10 个文件，输出目录 ...\data\raw
```

它会故意造出这些问题：三种不同的表头、6 种日期写法、带 `¥` 和"元"的金额、带 `-` 和 `+86` 的电话、每 7 行重复一次、每 11 行一个空行。

### 第 2 步：运行清洗

```powershell
python clean_excel.py
```

输出：

```
发现 10 个文件,开始清洗...

  销售记录_01.xlsx: 原始 30 行 -> 保留 19 行(空行 2 / 无效 5 / 重复 4)
  ...

合并完成:共 190 行,跨文件去重剔除 0 行

已写入:data/output/汇总表.xlsx
已写入:data/output/清洗报告.txt
总耗时:0.44 秒
数据量:300 行 -> 190 行,有效率 63.3%
```

### 第 3 步：查看结果

- `data/output/汇总表.xlsx` —— 两个 sheet：
  - **清洗结果**：合并后的干净数据，按日期排序
  - **清洗统计**：每个文件处理了多少行、剔除了多少、为什么剔除
- `data/output/清洗报告.txt` —— 纯文本报告，可以直接贴给客户当交付说明

## 命令行参数

| 参数 | 说明 | 默认值 |
|---|---|---|
| `--input` | 原始 Excel 所在目录 | `<项目目录>/data/raw` |
| `--output` | 输出文件路径 | `<项目目录>/data/output/汇总表.xlsx` |
| `--no-dedup` | 不做跨文件去重（客户要求保留原始记录时用） | 关闭（默认去重） |
| `--dry-run` | 只处理不写文件，终端预览前 5 行 | 关闭 |

> 默认路径是按脚本自身位置推算的，所以在任何目录下执行、用 IDLE 按 F5、甚至双击运行都能找到数据文件夹。

常用组合：

```powershell
# 处理别的目录
python clean_excel.py --input "D:\客户数据\6月" --output "D:\客户数据\6月汇总.xlsx"

# 先看看结果对不对，不写文件
python clean_excel.py --dry-run

# 客户说"一条都别删"
python clean_excel.py --no-dedup
```

查看全部参数：

```powershell
python clean_excel.py --help
```

## 换成自己的业务字段（重点）

这个脚本的结构是"统一的四列"，换成任何业务都能用。你只需要改两个地方，都在 `clean_excel.py` 顶部：

**1. 改统一列名** `CANONICAL_COLUMNS`

```python
CANONICAL_COLUMNS = ["订单号", "商品名", "数量", "单价", "下单日期"]
```

**2. 改列名映射表** `COLUMN_ALIASES`

```python
COLUMN_ALIASES = {
    "订单号": ["订单号", "单号", "order_no", "订单编号"],
    "商品名": ["商品", "商品名", "产品", "product"],
    "数量": ["数量", "件数", "qty", "num"],
    "单价": ["单价", "价格", "price"],
    "下单日期": ["日期", "下单日期", "时间", "date"],
}
```

改完这两处，再在 `clean_one_file()` 里补一句新字段的清洗函数调用（比如数量用 `parse_int`），就能直接跑。

## 常见报错

| 报错 | 原因 | 解决 |
|---|---|---|
| `ModuleNotFoundError: No module named 'pandas'` | 依赖没装 | `python -m pip install pandas openpyxl` |
| `'pip' 不是内部或外部命令` | pip 不在 PATH | 改用 `python -m pip` |
| `Configuration file contains invalid cp936 characters` | pip 配置文件编码有问题 | 加 `--isolated` 参数，或重装 Python 时不勾选自定义配置 |
| `PermissionError: 文件被占用` | Excel 正开着这个文件 | 先关掉 Excel |
| 输入目录不存在 | 路径写错 / 用了相对路径但不在项目根目录 | 用绝对路径，或先 `cd` 到项目根目录 |
| GitHub 上传时看到 `~$xxx.xlsx` | Excel 打开文件时生成的临时文件锁 | 脚本已自动跳过 `~$` 开头的文件 |

## 项目结构

```
excel-batch-cleaner/
├── clean_excel.py          # 主脚本：清洗 + 合并 + 出报告
├── generate_mock_data.py   # 测试数据生成器（造 10 个脏 Excel）
├── requirements.txt
├── README.md
├── data/
│   ├── raw/                # 原始 Excel 放这里
│   └── output/             # 清洗结果 + 报告
└── docs/                   # 运行截图（作品集用）
```

## 性能

300 行 / 10 个文件：0.44 秒。
pandas 的 `read_excel` 是瓶颈，1 万行以内的表基本都在几秒内，日常对账完全够用。

## 许可

MIT
