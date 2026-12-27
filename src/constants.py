"""钢筋（材）物理性能检验原始记录 —— 标准参数与字段映射。

数据来源：钢筋.xlsx 中「原始记录模板 (2)」右侧 R3:T18 公称直径对照表、
各「原始记录N」的公式体系，以及「报告N」的重量偏差技术要求。
"""

from __future__ import annotations

# 公称直径 -> (公称横截面积 S0 / mm², 理论重量 / kg·m⁻¹, 重量偏差允许范围 / ±%)
# 允许范围取自原工作簿「报告N」重量偏差技术要求；None 表示原表未给出，需人工确认。
DIAMETER_TABLE: dict[int, tuple[float, float, float | None]] = {
    6: (28.27, 0.222, 4.0),
    8: (50.27, 0.395, 6.0),
    10: (78.54, 0.617, 5.5),
    12: (113.1, 0.888, 5.5),
    14: (153.9, 1.21, 4.5),
    16: (201.1, 1.58, 4.5),
    18: (254.5, 2.0, 4.5),
    20: (314.2, 2.47, 4.5),
    22: (380.1, 2.98, 3.5),
    25: (490.9, 3.85, 3.5),
    28: (615.8, 4.83, 4.0),
    32: (804.2, 6.31, None),
    36: (1018.0, 7.99, None),
    40: (1257.0, 9.87, None),
    50: (1964.0, 15.42, None),
}

# 输入 JSON 中 commission 字段 -> 「重要信息」B 列行号
COMMISSION_ROWS: dict[str, int] = {
    "commission_date": 2,       # 委托日期（B30 自动 =B2+1 检测日期，B33 自动 =B2+2 签发日期）
    "commission_form_no": 3,    # 钢筋委托单表格编号
    "client": 4,                # 委托单位
    "commission_no": 5,         # 委托编号/检测编号
    "sample_no": 6,             # 样品编号（各记录 O3 = 重要信息!B6 & "-序号"）
    "sample_name": 7,           # 样品名称
    "sample_quantity": 8,       # 样品数量
    "sample_state": 9,          # 样品状态
    "grade": 10,                # 规格型号/样品种类，如 HRB400E
    "manufacturer": 11,         # 生产单位
    "test_category": 12,        # 检测类别
    "project_name": 13,         # 工程名称
    "supervisor_unit": 14,      # 监理单位
    "supervisor": 15,           # 监理人
    "test_standard": 16,        # 检测依据
    "lab_address": 17,          # 通讯地址/实验室地址
    "phone": 18,                # 联系电话及传真
    "client_contact": 19,       # 委托人
    "contact_info": 20,         # 及联系方式
    "project_part": 21,         # 工程部位
    "receiver": 22,             # 受理人
    "office_address": 23,       # 办公地址
    "postal_code": 24,          # 邮编
    "record_form_no": 25,       # 钢筋实检测原始记录表格编号
    "environment": 26,          # 温度/环境条件
    "checker": 27,              # 钢筋校核（留空由人工签署）
    "tester": 28,               # 钢筋主检（留空由人工签署）
    "approver": 29,             # 钢筋批准人（留空由人工签署）
    # 30: 钢筋检测日期，公式 =B2+1，不由输入覆盖
    "test_location": 31,        # 检测地点
    "report_form_no": 32,       # 钢筋报告表格编号
    # 33: 钢筋报告签发日期，公式 =B2+2，不由输入覆盖
}

# 设备勾选清单（与模板 C18:H19 固定文字一致）
EQUIPMENT_ITEMS: list[tuple[str, str, str]] = [
    ("SJ-106", "编号SJ-106 WEW-600B", "万能试验机"),
    ("SJ-107", "编号SJ-107 WEW-300B", "万能试验机"),
    ("SJ-108", "编号SJ-108 GW-40B", "钢筋弯曲试验机"),
    ("SJ-268", "编号SJ-268 BH-30", "电子天平"),
]

TEMPLATE_SHEET = "原始记录模板"
COMMISSION_SHEET = "重要信息"
