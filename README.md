# 钢筋（材）物理性能检验原始记录自动生成模板

基于 `钢筋.xlsx` 的版式、合并单元格、数字格式与公式体系，提供一份**干净模板 + 批量生成脚本**：只需录入委托信息与每根试样的实测值，即可自动生成各规格的「原始记录」，所有派生量由 Excel 公式联动。

## 目录结构

```text
.
├── template/
│   └── 钢筋原始记录模板.xlsx   # 干净模板：仅「重要信息」+「原始记录模板」，含 R3:T18 直径对照表
├── src/
│   ├── constants.py            # 直径-面积-理论重量-允许偏差对照表、字段映射、设备清单
│   └── generator.py            # 批量生成脚本（CLI）
├── examples/
│   └── input_sample.json       # 脱敏示例输入（3 个规格）
├── build_template.py           # 维护工具：从原始 钢筋.xlsx 重建干净模板
├── requirements.txt
└── output/                     # 生成结果（.gitignore 忽略）
```

## 快速开始

```bash
pip install -r requirements.txt
python src/generator.py --input examples/input_sample.json --output output/钢筋原始记录.xlsx
```

参数：

| 参数 | 说明 | 默认值 |
| --- | --- | --- |
| `-i, --input` | 输入 JSON（必填） | — |
| `-o, --output` | 输出 xlsx 路径 | `output/钢筋原始记录.xlsx` |
| `-t, --template` | 模板 xlsx 路径 | `template/钢筋原始记录模板.xlsx` |
| `--keep-template` | 输出中保留空白「原始记录模板」表 | 不保留 |

## 输入格式

`examples/input_sample.json` 包含两段：

### `commission` — 写入「重要信息」B 列

常用字段：`commission_date`（委托日期）、`client`（委托单位）、`commission_no`（委托编号）、`sample_no`（样品编号）、`sample_name`、`sample_quantity`、`sample_state`、`grade`（如 `HRB400E`）、`manufacturer`、`test_category`、`project_name`、`supervisor_unit`、`supervisor`、`test_standard`、`environment`、`record_form_no`、`project_part` 等；完整键名见 `src/constants.py` 的 `COMMISSION_ROWS`。

- 只需填写 `commission_date`，`重要信息!B30`（检测日期 = B2+1）与 `B33`（签发日期 = B2+2）自动联动。
- `checker` / `tester` / `approver` 默认留空，由人工签署，不编造姓名印章。

### `records` — 每个规格一条记录

| 字段 | 说明 |
| --- | --- |
| `diameter` | 公称直径（6/8/10/12/14/16/18/20/22/25/28/32/36/40/50），自动查面积 S0 与理论重量 |
| `sample_seq` | 样品编号后缀，默认按顺序 `01`、`02`…；O3 = `重要信息!B6&"-序号"` |
| `sheet_name` | 生成的工作表名，默认 `原始记录{直径}` |
| `page` | 页码文字，默认 `共 N 页 第 i 页` |
| `specimens` | 恰好 2 根拉伸试样：`FeL`(屈服力 kN)、`Fm`(最大拉力 kN)、`Ag0`(原始标距 mm)、`Ag1`(断后标距 mm)、`bend_result`(默认"无裂纹")、`conclusion`(默认"合格") |
| `lengths` | 恰好 5 根单根长度（mm），写入 B13:B17 |
| `total_weight` | 试样总重量（g），写入 G13 |
| `weight_conclusion` | 重量偏差结论（默认"合格"） |
| `equipment` | 已使用设备编号数组，可选 `SJ-106`、`SJ-107`、`SJ-108`、`SJ-268`；生成 Wingdings 勾选框富文本 |
| `equipment_note` | 设备使用状态备注（如"使用前正常，使用后正常。"） |
| `bend_factor` | 弯心直径系数，默认 Ø28 及以上为 6，其余为 5（K10/K11 = `=A10*系数`） |
| `yield_floor` | 超屈比分母，默认按 `grade` 数字自动识别（HRB400E → 400） |

## 公式联动（与 `钢筋.xlsx` 保持一致）

| 单元格 | 公式 | 含义 |
| --- | --- | --- |
| `C10/C11` | `=A10*5` | 原始标距 L0 = 5d |
| `E10/E11` | `=MROUND(D10/B10*1000,5)` | 下屈服强度 R0eL，修约到 5 MPa |
| `G10/G11` | `=MROUND(F10/B10*1000,5)` | 抗拉强度 R0m，修约到 5 MPa |
| `J10/J11` | `=I10-H10+G10/2000` | 最大力总延伸率 Agt |
| `K10/K11` | `=A10*5`（或 `*6`） | 弯心直径 |
| `L10/L11` | `=G10/E10` | 实测强屈比 |
| `M10/M11` | `=E10/400` | 实测超屈比 |
| `E13` | `=SUM(B13:D17)` | 试样总长度 |
| `K13` | `=ROUND((G13-E13*理论重量)/(E13*理论重量)*100,1)` | 重量偏差 |
| `N21` | `=重要信息!B30` | 检测日期 |
| `D3/K3/D4/O4/O5/D5/N20/O3` | 引用「重要信息」 | 样品名称、生产单位、状态、报告编号、环境、检测依据、表格编号、样品编号 |

脚本会在控制台按直径给出重量偏差及允许范围提示；超出允许范围时输出警告，便于人工复核。

## 已知差异与使用须知

1. 原 `钢筋.xlsx` 中的若干历史不一致已在本模板中统一：报告编号 G7 硬编码、样品编号后缀重复、页码混乱、原始记录6 的 J10 异常公式、原始记录22/25 的 N21 误引用委托日期等。
2. 原表「报告N」的签名图片与检测专用章不在本模板范围内；本模板只生成原始记录，签字栏留空由人工签署。
3. 示例输入中的实测数值取自原表样例，仅用于演示公式联动；**正式出具检测记录前必须与实测原始记录逐项核对**。
4. 重建模板（维护者）：`python build_template.py --source "C:/Users/Administrator/Desktop/钢筋.xlsx"`，会从源表保留「重要信息」与「原始记录模板 (2)」并清空业务数据。

## 许可

内部使用模板，按实际检测机构的质量体系要求调整后再投入使用。
