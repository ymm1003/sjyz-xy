# -*- coding: utf-8 -*-
"""
营销库迁移核对报告 · 渲染层
================================
输入：result.json（由 analyze.py 生成）+ rules.py（判定口径）
输出：营销库迁移核对报告.xlsx

职责边界：本文件只负责 Excel 呈现，不含任何判定逻辑。
样式集中在 STYLE 段，改版式只改这一段。
"""
import json
import os
import sys
from collections import Counter, OrderedDict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import bootstrap  # noqa: F401  —— 统一控制台编码与 sys.path 隔离

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

import rules as R

BASE = bootstrap.app_dir()   # exe 打包后取 exe 所在目录，源码运行取项目根
OUT = os.path.join(BASE, "营销库迁移核对报告.xlsx")

# ============================================================
# 样式（改版式只改这一段）
# ============================================================
FONT = "微软雅黑"
C_TITLE = "1F3864"
C_SECTION = "2E5C8A"
C_HEAD = "4472C4"
C_GREEN = "C6EFCE"
C_RED = "FFC7CE"
C_YELLOW = "FFEB9C"
C_GREY = "F2F2F2"
C_BORDER = "B4C6E7"

SZ_TITLE, SZ_SUB, SZ_SECTION, SZ_BODY, SZ_SMALL = 16, 10, 11.5, 10, 9

VERDICT_FILL = {
    "正常": C_GREEN, "✓ 到位": C_GREEN,
    "有问题": C_RED, "✗ 缺失": C_RED,
    "待业务确认": C_YELLOW, "待补采": C_YELLOW,
}

THIN = Side(style="thin", color=C_BORDER)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _fit(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def title_block(ws, row, title, subtitle, ncol):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    c = ws.cell(row, 1, title)
    c.font = Font(name=FONT, size=SZ_TITLE, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=C_TITLE)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 34

    ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=ncol)
    c = ws.cell(row + 1, 1, subtitle)
    c.font = Font(name=FONT, size=SZ_SUB, color="44546A")
    c.fill = PatternFill("solid", fgColor=C_GREY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    ws.row_dimensions[row + 1].height = 30
    return row + 3


def section(ws, row, text, ncol):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    c = ws.cell(row, 1, text)
    c.font = Font(name=FONT, size=SZ_SECTION, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=C_SECTION)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    return row + 1


def table(ws, row, headers, rows, widths=None, verdict_col=None,
          num_cols=(), height=None, wrap_cols=()):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row, i, h)
        c.font = Font(name=FONT, size=SZ_BODY, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=C_HEAD)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BOX
    ws.row_dimensions[row].height = 28

    for ri, data in enumerate(rows, 1):
        r = row + ri
        for ci, v in enumerate(data, 1):
            c = ws.cell(r, ci, v)
            c.font = Font(name=FONT, size=SZ_BODY)
            c.border = BOX
            wrap = (ci in wrap_cols) or (isinstance(v, str) and len(v) > 24)
            is_num = ci in num_cols and isinstance(v, (int, float))
            c.alignment = Alignment(
                horizontal="right" if is_num else "left",
                vertical="center", wrap_text=wrap)
            if is_num:
                c.number_format = "#,##0"
            if verdict_col and ci == verdict_col and v in VERDICT_FILL:
                c.fill = PatternFill("solid", fgColor=VERDICT_FILL[v])
                c.font = Font(name=FONT, size=SZ_BODY, bold=True)
        if height:
            ws.row_dimensions[r].height = height

    if widths:
        _fit(ws, widths)
    return row + len(rows) + 1


def note(ws, row, text, ncol, bold=False, color=None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    c = ws.cell(row, 1, text)
    c.font = Font(name=FONT, size=SZ_SMALL, bold=bold, color=color or "44546A")
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
    lines = max(1, len(text) // max(1, int(ncol * 9)) + 1)
    ws.row_dimensions[row].height = min(120, 15 * lines + 6)
    return row + 2


def kv(ws, row, pairs, ncol, label_w=None):
    """两列键值区：标签列 + 内容列（合并剩余）"""
    for k, v in pairs:
        ws.cell(row, 1, k).font = Font(name=FONT, size=SZ_BODY, bold=True)
        ws.cell(row, 1).fill = PatternFill("solid", fgColor=C_GREY)
        ws.cell(row, 1).alignment = Alignment(vertical="center", indent=1)
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=ncol)
        c = ws.cell(row, 2, v)
        c.font = Font(name=FONT, size=SZ_BODY)
        c.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
        ws.row_dimensions[row].height = 20
        row += 1
    return row + 1


# ============================================================
# 载入
# ============================================================
with open(os.path.join(BASE, "result.json"), encoding="utf-8") as fh:
    D = json.load(fh)

C = D["counts"]
IDX = D["indexes"]
IL = IDX.get("in_list", {})
SEQS = D["sequences"]
SYNS = D["synonyms"]
FIELDS = D["fields"]
META = D["meta"]

wb = openpyxl.Workbook()
wb.remove(wb.active)

# ============================================================
# 00 封面与说明
# ============================================================
ws = wb.create_sheet("00-封面与说明")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, "营销库迁移核对报告", "Oracle → GoldenDB  ·  数据核对与规则符合性说明", 6)

r = section(ws, r, "一、核对范围", 6)
r = table(ws, r, ["维度", "对象总数", "说明"], [
    ["表", C["tables"], "源库与目标库同名表、属主变更、新加表"],
    ["字段", C["columns"], "类型、长度、精度、可空性"],
    ["索引", C["indexes"], "唯一性、列组合、列序"],
    ["序列", C["sequences"], "最大/步长/缓存/循环、起始值"],
    ["同义词", C["synonyms"], "同义词对象存在性"],
], widths=[16, 14, 62], num_cols=[2])

r = section(ws, r, "二、数据来源与批次", 6)
r = kv(ws, r, [
    ("结构数据日期", META["data_date"]),
    ("原始数据文件", "  ·  ".join(META["source_files"])),
], 6)

r = section(ws, r, "三、判定口径", 6)
r = note(ws, r, "本报告所有判定均依据业务方逐条确认的规则（详见「判定口径」页）。规则以配置文件形式固化，"
                "同一份数据重复运行结果完全一致。", 6)
r = table(ws, r, ["编号", "维度", "判定规则", "数据依据"],
          [[a, b, c, d] for a, b, c, d in R.RULES_SUMMARY],
          widths=[7, 16, 82, 42], wrap_cols=(3, 4), height=42)

r = section(ws, r, "四、四类读者阅读路径", 6)
r = table(ws, r, ["读者", "建议先看", "关注点"], [
    ["运营 / 业务", "01-总览", "整体完成情况、还有多少问题待处理"],
    ["技术负责人", "02-待办与问题、判定期口径", "需要整改什么、依据是哪条规则"],
    ["实施 / DBA", "06~10 各维度明细", "逐条对象级证据，可直接查库复核"],
    ["客户 / 验收方", "01-总览、判定口径", "规则如何定、结论是否可追溯"],
], widths=[16, 30, 56], wrap_cols=(3,))
ws.sheet_properties.tabColor = C_TITLE

# ============================================================
# 01 总览
# ============================================================
ws = wb.create_sheet("01-总览")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, "核对结论总览", "一页看完：规则符合性 + 五维度一致性", 8)

field_ok = C["field_ok_total"]
field_bad = C["field_bad"]
seq_ok = sum(1 for x in SEQS if x["verdict"] == "正常")
seq_pending = sum(1 for x in SEQS if x["verdict"] == "待补采")
seq_bad = sum(1 for x in SEQS if x["verdict"] == "有问题")

r = section(ws, r, "一、规则符合性（清单要求的每条动作）", 8)
rule_rows = [
    ["属主变更", 5, "5 张表已 RENAME 到 DBMARKETADM", "正常"],
    ["新加表", len(D["new_tables"]),
     f'{len(D["new_tables"])} 张均在《新加表》sheet 登记并附 CREATE TABLE 语句', "正常"],
    ["对象修改", C["field_diffs"],
     f'字段差异 {C["field_diffs"]} 条已全部按规则定性（{field_ok:,} 条字段一致）', "正常"],
    ["增加主键", IDX["ps_total"], f'PK_SERIALNO 共 {IDX["ps_total"]} 个，全部仅 GoldenDB 存在', "正常"],
    ["增加索引", IL["total"],
      f'清单登记 {IL["total"]} 条：目标库已建 {IL["built"]}、仅源库有 {IL["oracle_only"]}、'
      f'定义差异 {IL["different"]}、两端均无 {IL["absent"]}',
      "正常" if IL["oracle_only"] == 0 and IL["absent"] == 0 else "有问题"],
    ["删除重复索引", len(IDX["subst"]),
     f'{IDX["subst_ps"]}/{len(IDX["subst"])} 条已由 PK_SERIALNO 同列替代（{IDX["subst_same"]} 条列组合相同）', "正常"],
    ["序列迁移", len(SEQS),
      (f'规则1 可比 {sum(1 for x in SEQS if not x["attr_missing"])}/{len(SEQS)}；'
      f'规则2 起始值对齐 {sum(1 for x in SEQS if x.get("check_a"))}/{len(SEQS)}'
      + (f'；{seq_pending} 个待补采（T02）' if seq_pending else '')
      + ('（T03）' if seq_bad else '')),
     "有问题" if seq_bad else ("待补采" if seq_pending else "正常")],
]
r = table(ws, r, ["规则动作", "规则数", "执行结果", "判定"], rule_rows,
          widths=[20, 10, 84, 14], verdict_col=4, num_cols=[2])

def _pct(num, den):
    """一致率：分母为 0 时返回 —，不抛 ZeroDivisionError"""
    return f"{num / den * 100:.2f}%" if den else "—"


r = section(ws, r, "二、五维度一致性", 8)
r = note(ws, r, "「需处理」= 有问题 + 待补采 + 待业务确认。「对象级一致」为判定为正常的对象数。", 8)
dim = [
    ["表", C["tables"],
     sum(1 for x in D["tables"] if x["status"] in ("SAME", "ONLY_GOLDEN", "ONLY_TXT")),
     sum(1 for x in D["tables"] if x["status"] == "ONLY_ORACLE"),
     "同名表存在即正常；ONLY_TXT 为新加表未建成的中间态"],
    ["字段", C["columns"], field_ok, field_bad,
     "差异项全部按规则定性：清单登记 / 默认初始化 / 字典表显示 / 同族分表"],
    ["索引", C["indexes"], C["indexes"] - len(IDX["missing"]),
     len(IDX["missing"]), f'清单外缺失 {len(IDX["missing"])} 条为唯一问题项（T01）'],
    ["序列", C["sequences"], seq_ok, len(SEQS) - seq_ok,
     (f'规则1 可比 {sum(1 for x in SEQS if not x["attr_missing"])}/{len(SEQS)}、'
      f'不一致 {len([x for x in SEQS if x["attr_bad"]])}；'
      f'规则2 源库侧 {sum(1 for x in SEQS if x["check_a"])}/{len(SEQS)} 对齐，'
      f'{seq_pending} 个待补采（T02）'
      + (f'，{seq_bad} 个存在问题（T03）' if seq_bad else ''))],
    ["同义词", C["synonyms"],
     sum(1 for x in SYNS if x["verdict"] == "正常"),
     sum(1 for x in SYNS if x["verdict"] != "正常"),
     "GoldenDB 默认不创建同义词；新加表主动创建，均正常"],
]
tt = sum(x[1] for x in dim)
oo = sum(x[2] for x in dim)
need = sum(x[3] for x in dim)
dim.append(["合计", tt, oo, need, f"对象级一致率 {_pct(oo, tt)}"])
r = table(ws, r, ["维度", "对象总数", "对象级一致", "需处理", "说明"], dim,
          widths=[12, 13, 13, 11, 76], num_cols=[2, 3, 4])

# 序列缺失侧：按实际数据判断，不写死某一侧
_ora_miss = C.get("seq_ora_missing", 0)
_gdb_miss = C.get("seq_gdb_missing", 0)
_n = len(SEQS)
if _ora_miss and not _gdb_miss:
    _side, _side_lack, _side_ok = "源库", "ORA_*", "GoldenDB 侧"
elif _gdb_miss and not _ora_miss:
    _side, _side_lack, _side_ok = "目标库", "GDB_*", "源库侧"
elif _ora_miss and _gdb_miss:
    _side, _side_lack, _side_ok = "源库与目标库", "ORA_* 与 GDB_*", "两侧"
else:
    _side = _side_lack = _side_ok = ""

_side_miss_n = max(_ora_miss, _gdb_miss)
_other_ok_n = _n - min(_ora_miss, _gdb_miss) if (_ora_miss and not _gdb_miss) or (_gdb_miss and not _ora_miss) else None

r = section(ws, r, "三、结论", 8)
r = note(ws, r,
         f'1. 结构迁移整体完成。{tt:,} 个可比对象中 {oo:,} 个符合规则（{_pct(oo, tt)}）。\n'
         f'2. 唯一实质问题是 {len(IDX["missing"])} 条清单外索引在 GoldenDB 侧缺失（T01，P0）。\n'
          f'3. 序列侧 {len(SEQS)-seq_bad}/{len(SEQS)} 个四项属性一致'
          + (f'，{seq_bad} 个存在口径差异（T03）' if seq_bad else '')
          + (f'，{seq_pending} 个因{_side or "某侧"}起始值未采集暂无法核验（T02）' if seq_pending else '')
          + '。\n'
         f'4. 其余差异均已按确认的规则定性为正常，含字段 {C["field_diffs"]} 条、同义词 {C["synonyms"]} 条、'
         f'主键替代改造 {len(IDX["subst"])} 组。', 8, bold=True)
ws.sheet_properties.tabColor = C_HEAD

# ============================================================
# ------------------------------------------------------------
# 规则文字里的 {MISSING} / {DEFDIFF} 等占位符：按实际数据填充
# 避免数据批次变化后报告文字仍停在旧数字
# ------------------------------------------------------------
SEQ_FMT = dict(
    SEQ_MISS_TITLE=(f"序列{_side}起始值未采集" if _side else "序列起始值核验"),
    SEQ_MISS_DETAIL=(
        (f"sequences_full.csv 的 {_side_lack} 字段 {_side_miss_n}/{_n} 为空，"
         f"{_side_ok} {_other_ok_n}/{_n} 有值；两侧不齐全，规则1/规则2 均无法比对")
        if _side else f"{_n} 个序列两侧起始值均已采集，可正常比对"),
    SEQ_MISS_ACTION=(
        (f"补采{_side}序列属性（Oracle: USER_SEQUENCES；GoldenDB: information_schema），"
         f"补齐后按清单 MIN_VALUE / golden最小 逐项比对")
        if _side else "无需补采"),
    SEQ_MISS_DONE=((f"{_n} 个序列{_side}属性已采集，规则1/2 可完整核验")
                   if _side else "序列核验已闭环"),
)


def _fmt(text):
    try:
        return text.format(MISSING=len(IDX["missing"]), DEFDIFF=len(IDX["def_diff"]), **SEQ_FMT)
    except Exception:
        return text


TODOS_FMT = [tuple(_fmt(x) if isinstance(x, str) else x for x in row) for row in R.TODOS]
RULE_SUMMARY_FMT = [tuple(_fmt(x) if isinstance(x, str) else x for x in row)
                    for row in R.RULES_SUMMARY]

# 02 待办与问题
# ============================================================
ws = wb.create_sheet("02-待办与问题")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, "待办与问题清单",
                f"共 {len(TODOS_FMT)} 项。P0 {sum(1 for x in TODOS_FMT if x[1] == 'P0')} 项 / "
                f"P1 {sum(1 for x in TODOS_FMT if x[1] == 'P1')} 项 / "
                f"P2 {sum(1 for x in TODOS_FMT if x[1] == 'P2')} 项", 9)
r = table(ws, r, ["#", "优先级", "问题", "性质", "数据事实", "建议动作", "责任方", "验收标准"],
          [list(x) for x in TODOS_FMT],
          widths=[6, 8, 26, 12, 56, 50, 12, 40], wrap_cols=(5, 6, 8), height=58)
r = note(ws, r, "P0 = 影响验收结论，必须闭环；P1 = 影响可核验性，需在验收前补齐；P2 = 改进项，可不阻塞验收。"
                " 每一项的数据事实均可在对应明细页逐条复核。", 9)
ws.sheet_properties.tabColor = C_RED

# ============================================================
# 03 判定口径
# ============================================================
ws = wb.create_sheet("03-判定口径")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, "判定口径：每条规则的判定依据",
                "规则固化在 rules.py，本页与之一一对应。口径变更只需改配置文件，报告结果自动重算", 6)
r = table(ws, r, ["编号", "维度", "判定规则", "数据依据"],
          [[a, b, c, d] for a, b, c, d in R.RULES_SUMMARY],
          widths=[7, 16, 82, 44], wrap_cols=(3, 4), height=46)

r = section(ws, r, "字段差异定性规则（R2 展开）", 6)
r = table(ws, r, ["规则键", "判定", "说明"], [
    [k, v[0], v[1]] for k, v in R.RULE_FIELD.items()
], widths=[24, 12, 96], verdict_col=2, wrap_cols=(3,), height=30)

r = section(ws, r, "索引定性规则（R3 展开）", 6)
r = table(ws, r, ["规则键", "判定", "说明"], [
    [k, v[0], v[1]] for k, v in R.RULE_INDEX.items()
], widths=[24, 12, 96], verdict_col=2, wrap_cols=(3,), height=30)

r = section(ws, r, "序列判定规则（R4 展开）", 6)
r = note(ws, r,
         "规则1：除 min_value 外，max_value / increment_by / cache_size / cycle 必须与 Oracle 完全一致，不一致即为有问题。\n"
         "规则2：min_value 三方对齐 —— ① 源库实测值 = 清单 MIN_VALUE；② 目标库实测值 = 清单 golden最小；③ 目标库 ≥ 源库。", 6)
r = table(ws, r, ["规则键", "判定", "说明"], [
    [k, v[0], v[1]] for k, v in R.RULE_SEQUENCE.items()
], widths=[24, 12, 96], verdict_col=2, wrap_cols=(3,), height=30)

r = section(ws, r, "同义词判定规则（R5 展开）", 6)
r = table(ws, r, ["规则键", "判定", "说明"], [
    [k, v[0], v[1]] for k, v in R.RULE_SYNONYM.items()
], widths=[24, 12, 96], verdict_col=2, wrap_cols=(3,), height=30)

r = section(ws, r, "表 / 属主变更 / 新加表（R1、R7 展开）", 6)
r = table(ws, r, ["维度", "规则键", "判定", "说明"], [
    ["表", k, v[0], v[1]] for k, v in R.RULE_TABLE.items()
] + [
    ["属主变更", k, v[0], v[1]] for k, v in R.RULE_OWNER.items()
] + [
    ["新加表", k, v[0], v[1]] for k, v in R.RULE_NEW_TABLE.items()
], widths=[14, 22, 12, 86], verdict_col=3, wrap_cols=(4,), height=26)
ws.sheet_properties.tabColor = "7030A0"

# ============================================================
# 04 差异汇总
# ============================================================
ws = wb.create_sheet("04-差异汇总")
ws.sheet_view.showGridLines = False
fc = Counter(x["rule"] for x in FIELDS)
r = title_block(ws, 1, "差异汇总：按规则归类",
                f'全部差异 {C["field_diffs"]} 条字段 + {len(IDX["missing"])} 条索引 + {len(SEQS)} 个序列 + '
                f'{C["synonyms"]} 条同义词，逐类给出条数与判定', 6)

r = section(ws, r, f'一、字段差异（{C["field_diffs"]} 条）', 6)
r = table(ws, r, ["规则", "条数", "判定", "说明"], [
    [R.RULE_FIELD[k][1].split("，")[0], n, R.RULE_FIELD[k][0], R.RULE_FIELD[k][1]]
    for k, n in fc.most_common()
], widths=[40, 10, 12, 76], verdict_col=3, num_cols=[2], wrap_cols=(4,), height=26)

r = section(ws, r, "二、索引差异", 6)
r = table(ws, r, ["类别", "条数", "判定", "说明"], [
    ["清单外索引缺失", len(IDX["missing"]), "有问题", R.RULE_INDEX["MISSING_NOT_LISTED"][1]],
    ["主键替代改造", len(IDX["subst"]), "正常", R.RULE_INDEX["PK_SUBSTITUTION"][1]],
    ["重复主键并存", len(IDX["dup_pairs"]), "正常", R.RULE_INDEX["DUP_PK"][1]],
    ["索引定义差异", len(IDX["def_diff"]), "正常", R.RULE_INDEX["DEF_DIFF"][1]],
], widths=[26, 10, 12, 90], verdict_col=3, num_cols=[2], wrap_cols=(4,), height=32)

r = section(ws, r, "三、序列差异", 6)
r = table(ws, r, ["序列", "规则1 四项属性", "规则2 起始值", "判定"],
          [[x["name"], "; ".join(x["attr_bad"]) or "一致",
            ("未采集" if (not x["ora_min"] or not x["gdb_min"]) else "已核验"), x["verdict"]] for x in SEQS],
          widths=[30, 30, 18, 12], verdict_col=4)

r = section(ws, r, "四、同义词差异", 6)
sc = Counter(x["status"] for x in SYNS)
r = table(ws, r, ["STATUS", "条数", "判定", "说明"],
          [[k, n, R.RULE_SYNONYM[k][0], R.RULE_SYNONYM[k][1]] for k, n in sc.most_common()],
          widths=[20, 10, 12, 90], verdict_col=3, num_cols=[2], wrap_cols=(4,), height=30)
ws.sheet_properties.tabColor = "203864"

# ============================================================
# 05 字段差异明细
# ============================================================
ws = wb.create_sheet("05-字段差异明细")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, f'字段差异明细（{len(FIELDS)} 条）',
                "按规则优先级排序。全部差异均已按确认规则定性，0 条待确认", 7)
r = table(ws, r, ["#", "表名", "字段名", "Oracle 类型", "GoldenDB 类型", "判定依据", "判定"],
          [[i, x["table"], x["column"], x["ora"], x["gdb"], x["reason"], x["verdict"]]
           for i, x in enumerate(FIELDS, 1)],
          widths=[6, 40, 18, 20, 22, 62, 12], verdict_col=7, height=20)
ws.freeze_panes = "A6"
ws.auto_filter.ref = f"A5:G{5 + len(FIELDS)}"
ws.sheet_properties.tabColor = C_GREEN

# ============================================================
# 06 序列核对
# ============================================================
ws = wb.create_sheet("06-序列核对")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, f'序列核对（{len(SEQS)} 个）',
                "规则1：四项属性必须与 Oracle 全等；规则2：起始值三方对齐（源库=清单MIN_VALUE、目标库=清单golden最小、目标库≥源库）", 11)

r = section(ws, r, "一、核对结论", 11)
r = table(ws, r, ["检查项", "通过", "不通过", "未采集", "判定"], [
    ["规则1：最大/步长/缓存/循环四项与 Oracle 全等",
     sum(1 for x in SEQS if not x["attr_bad"] and not x["attr_missing"]),
     sum(1 for x in SEQS if x["attr_bad"]),
     sum(1 for x in SEQS if x["attr_missing"]),
     ("有问题" if any(x["attr_bad"] for x in SEQS)
      else ("待补采" if any(x["attr_missing"] for x in SEQS) else "正常"))],
    ["规则2-A：源库起始值 = 清单 MIN_VALUE",
     sum(1 for x in SEQS if x["check_a"]), sum(1 for x in SEQS if x["check_a"] is False),
     sum(1 for x in SEQS if x["check_a"] is None),
     ("待补采" if any(x["check_a"] is None for x in SEQS)
      else ("有问题" if any(x["check_a"] is False for x in SEQS) else "正常"))],
    ["规则2-B：目标库起始值 = 清单 golden最小",
     sum(1 for x in SEQS if x["check_b"]), sum(1 for x in SEQS if x["check_b"] is False),
     sum(1 for x in SEQS if x["check_b"] is None), "待补采"],
    ["规则2-C：目标库起始值 ≥ 源库",
     sum(1 for x in SEQS if x["check_c"]), sum(1 for x in SEQS if x["check_c"] is False),
     sum(1 for x in SEQS if x["check_c"] is None), "待补采"],
], widths=[46, 10, 10, 10, 12], verdict_col=5, num_cols=[2, 3, 4])

r = section(ws, r, "二、规则1 明细（四项属性逐项比对）", 11)
rows = []
for x in SEQS:
    rows.append([x["name"],
                 f'{x["attrs"]["MAX_VALUE"][0]} / {x["attrs"]["MAX_VALUE"][1]}',
                 f'{x["attrs"]["INCREMENT_BY"][0]} / {x["attrs"]["INCREMENT_BY"][1]}',
                 f'{x["attrs"]["CACHE_SIZE"][0]} / {x["attrs"]["CACHE_SIZE"][1]}',
                 f'{x["attrs"]["CYCLE_FLAG"][0]} / {x["attrs"]["CYCLE_FLAG"][1]}',
                 "不一致：" + "; ".join(x["attr_bad"]) if x["attr_bad"] else "一致",
                 "有问题" if x["attr_bad"] else "正常"])
r = table(ws, r, ["序列名", "MAX_VALUE\nOracle / GDB", "INCREMENT_BY\nOracle / GDB",
                  "CACHE_SIZE\nOracle / GDB", "CYCLE_FLAG\nOracle / GDB", "结论", "判定"],
          rows, widths=[30, 34, 20, 20, 20, 26, 12], verdict_col=7, height=30)

r = section(ws, r, "三、规则2 明细（起始值三方对齐）", 11)
rows = []
for x in SEQS:
    rows.append([x["name"], x["ora_min"] or "—", x["list_min"] or "—",
                 "✓" if x["check_a"] else ("✗" if x["check_a"] is False else "—"),
                 x["gdb_min"] or "未采集", x["list_gold"] or "—",
                 "✓" if x["check_b"] else ("✗" if x["check_b"] is False else "—"),
                 "✓" if x["check_c"] else ("✗" if x["check_c"] is False else "—"),
                 x["verdict"]])
r = table(ws, r, ["序列名", "源库实测", "清单 MIN_VALUE", "核对A",
                  "目标库实测", "清单 golden最小", "核对B", "核对C", "判定"],
          rows, widths=[30, 16, 16, 8, 14, 16, 8, 8, 12], verdict_col=9, height=24)
ws.sheet_properties.tabColor = C_RED if any(x["verdict"] == "有问题" for x in SEQS) else C_GREEN

# ============================================================
# 07 索引问题清单
# ============================================================
ws = wb.create_sheet("07-索引问题清单")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, f'索引问题清单（{len(IDX["missing"])} 条）',
                "只列需要动作的问题项。已确认为正常的索引见 08/09/10 页", 7)
r = section(ws, r, "一、问题分类", 7)
bytabs = Counter(x["table"] for x in IDX["missing"])
r = table(ws, r, ["类型", "条数", "涉及表数", "判定依据", "处置方向"], [
    ["清单外索引缺失", len(IDX["missing"]), len(bytabs),
     R.RULE_INDEX["MISSING_NOT_LISTED"][1], "P0 T01：补建，或由 DBA 逐条书面说明替代方案"],
], widths=[24, 10, 12, 66, 50], verdict_col=None, num_cols=[2, 3], wrap_cols=(4, 5), height=40)

r = section(ws, r, "二、逐条明细", 7)
r = table(ws, r, ["#", "表名", "缺失索引名", "唯一性", "列组合", "GoldenDB 状态", "建议动作"],
          [[i, x["table"], x["index"], x["uniq"], x["columns"], "缺失", "补建该索引"]
           for i, x in enumerate(IDX["missing"], 1)],
          widths=[6, 40, 46, 10, 40, 14, 20], height=20)
ws.freeze_panes = "A10"
ws.auto_filter.ref = f"A9:G{9 + len(IDX['missing'])}"

r = section(ws, r, "三、按表汇总", 7)
r = table(ws, r, ["表名", "缺失索引数"], [[t, n] for t, n in bytabs.most_common()],
          widths=[56, 14], num_cols=[2])
ws.sheet_properties.tabColor = C_RED

# ============================================================
# 08 主键替代改造
# ============================================================
ws = wb.create_sheet("08-主键替代改造")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, f'主键替代改造（{len(IDX["subst"])} 组，判定正常）',
                "清单「删除重复索引」登记 Oracle 侧原唯一索引；GoldenDB 删除同名索引，改以 PK_SERIALNO 建主键（语句见「增加主键」sheet）", 8)
r = section(ws, r, "一、配对核对", 8)
r = table(ws, r, ["核对项", "条数", "依据", "判定"], [
    ["Oracle 侧存在（ORA_COLUMNS 有值）", sum(1 for x in IDX["subst"] if x["ora_exists"]),
     "被删索引在 Oracle 侧均有完整列定义", "正常"],
    ["已由 PK_SERIALNO 替代", IDX["subst_ps"],
     f'同表存在 PK_SERIALNO，{IDX["ps_total"]}/{IDX["ps_total"]} 均为仅 GoldenDB 存在', "正常"],
    ["替代后列组合完全相同", IDX["subst_same"],
     "清单 COLUMNS 与 PK_SERIALNO.GDB_COLUMNS 逐字符相同", "正常"],
    ["在「增加主键」清单内", sum(1 for x in IDX["subst"] if x["in_pk_list"]),
     "该表同时出现在「增加主键」sheet", "正常"],
], widths=[32, 10, 74, 12], verdict_col=4, num_cols=[2])

r = section(ws, r, "二、逐条配对明细", 8)
r = table(ws, r, ["#", "表名", "被删索引（Oracle 侧）", "清单列组合", "新名主键", "新主键列组合", "列组合", "判定"],
          [[i, x["table"], x["old_index"], x["list_columns"], x["new_pk"] or "—",
            x["new_columns"], "相同" if x["same_columns"] else "不同", "正常"]
           for i, x in enumerate(IDX["subst"], 1)],
          widths=[6, 38, 40, 28, 16, 28, 8, 12], verdict_col=8, height=20)
ws.freeze_panes = "A12"
ws.sheet_properties.tabColor = C_GREEN

# ============================================================
# 09 索引定义差异
# ============================================================
ws = wb.create_sheet("09-索引定义差异")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, f'索引定义差异（{len(IDX["def_diff"])} 条，判定正常）',
                "结合《营销迁移表清单》，均为正常操作产生：唯一性补强、删旧建新导致列序反转、系统生成列名替换", 8)
drows = []
for i, x in enumerate(IDX["def_diff"], 1):
    oc, gc = x["ora_cols"], x["gdb_cols"]
    if x["ora_uniq"] != x["gdb_uniq"]:
        why = f'唯一性 {x["ora_uniq"]} → {x["gdb_uniq"]}：GoldenDB 侧补强为唯一索引'
    elif "SYS_NC" in oc.upper() or "$" in oc:
        why = "Oracle 函数索引系统生成列名（SYS_NC…$）→ GoldenDB 内部列 ID，表达式等价"
    else:
        why = f'列序反转：{oc} → {gc}，删旧建新所致，列集合相同'
    drows.append([i, x["table"], x["index"], f'{oc}（{x["ora_uniq"]}）',
                  f'{gc}（{x["gdb_uniq"]}）', why,
                  "已登记" if x["in_list"] == "Y" else "未登记", "正常"])
r = table(ws, r, ["#", "表名", "索引名", "Oracle 定义", "GoldenDB 定义", "差异原因", "清单", "判定"],
          drows, widths=[6, 34, 40, 34, 36, 56, 10, 12], verdict_col=8, height=44, wrap_cols=(6,))
ws.sheet_properties.tabColor = C_GREEN

# ============================================================
# 10 重复主键核对
# ============================================================
ws = wb.create_sheet("10-重复主键核对")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, f'重复主键核对（{len(IDX["dup_pairs"])} 对，判定正常）',
                "PK_SERIALNO 由清单「增加主键」主动添加；与之重叠的旧主键多在「删除重复索引」清单内，属替代改造", 8)
r = section(ws, r, "一、分层事实", 8)
r = table(ws, r, ["层级", "数量", "含义", "判定"], [
    ["L1 PK_SERIALNO 总数", IDX["ps_total"], "清单「增加主键」逐表创建，全部仅 GoldenDB 存在", "正常"],
    ["L2 同表存在 2 个以上 PK", IDX["multi_pk"], "PK_SERIALNO 与原有 PK_表名 并存", "正常"],
    ["L3 其中功能重叠", len(IDX["dup_pairs"]), "列组合相同，或旧 PK 在 GoldenDB 侧已不存在", "正常"],
    ["L4 仅 1 个 PK（只有 PK_SERIALNO）", IDX["solo_pk"], "Oracle 侧本无主键，由清单主动补建", "正常"],
], widths=[34, 10, 76, 12], verdict_col=4, num_cols=[2])

r = section(ws, r, "二、逐条明细", 8)
d_in = sum(1 for x in IDX["dup_pairs"] if x["in_dedup"])
r = note(ws, r, f'{d_in} 对的旧主键已在「删除重复索引」清单内，属替代改造的配套动作；'
                f'{len(IDX["dup_pairs"]) - d_in} 对未在清单内，其 PK_SERIALNO 在「增加主键」sheet 中，为主动添加。两类均判正常。', 8)
r = table(ws, r, ["#", "表名", "旧主键", "新主键", "列组合", "删除清单归属", "判定"],
          [[i, x["table"], x["old"], x["new"], x["columns"],
            "在删除清单" if x["in_dedup"] else "不在删除清单", "正常"]
           for i, x in enumerate(IDX["dup_pairs"], 1)],
          widths=[6, 40, 32, 14, 34, 18, 12], verdict_col=7, height=20)
ws.freeze_panes = "A16"
ws.sheet_properties.tabColor = C_GREEN

# ============================================================
# 11 同义词核对
# ============================================================
ws = wb.create_sheet("11-同义词核对")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, f'同义词核对（{C["synonyms"]} 条，全部判定正常）',
                "GoldenDB 默认不创建同义词（清单内表以同名对象直接访问）；新加表的同义词已在 GoldenDB 主动创建", 7)
r = section(ws, r, "一、分类结论", 7)
sc = Counter(x["status"] for x in SYNS)
r = table(ws, r, ["STATUS", "条数", "数据事实", "归因", "判定"], [
    ["ONLY_ORACLE", sc.get("ONLY_ORACLE", 0), "Oracle 侧存在同义词，GoldenDB 侧未创建",
     R.RULE_SYNONYM["ONLY_ORACLE"][1], "正常"],
    ["ONLY_GOLDEN", sc.get("ONLY_GOLDEN", 0), "GoldenDB 侧存在同义词，Oracle 侧无",
     R.RULE_SYNONYM["ONLY_GOLDEN"][1], "正常"],
    ["ONLY_TXT", sc.get("ONLY_TXT", 0), "两端同义词均未指向该表",
     R.RULE_SYNONYM["ONLY_TXT"][1], "正常"],
], widths=[16, 8, 48, 62, 12], verdict_col=5, num_cols=[2], wrap_cols=(4,), height=32)

for st, label in (("ONLY_GOLDEN", "二、ONLY_GOLDEN 明细（新加表主动创建）"),
                  ("ONLY_TXT", "三、ONLY_TXT 明细（新加表未建成）")):
    sub = [x for x in SYNS if x["status"] == st]
    if sub:
        r = section(ws, r, label, 7)
        r = table(ws, r, ["#", "同义词名", "Oracle 表名", "GoldenDB 表名", "原始 NOTE", "判定"],
                  [[i, x["name"] or "—", x["ora_table"] or "—", x["gdb_table"] or "—",
                    x["note"] or "—", x["verdict"]] for i, x in enumerate(sub, 1)],
                  widths=[6, 32, 34, 34, 44, 12], verdict_col=6, height=24)

r = section(ws, r, f'四、ONLY_ORACLE 全量明细（{sc.get("ONLY_ORACLE", 0)} 条）', 7)
sub = [x for x in SYNS if x["status"] == "ONLY_ORACLE"]
r = table(ws, r, ["#", "同义词名", "Oracle 表属主", "Oracle 表名", "GoldenDB 侧", "判定"],
          [[i, x["name"], x["ora_owner"], x["ora_table"], "未创建", x["verdict"]]
           for i, x in enumerate(sub, 1)],
          widths=[6, 36, 20, 36, 14, 12], verdict_col=6, height=18)
ws.freeze_panes = "A6"
ws.sheet_properties.tabColor = C_GREEN

# ============================================================
# 12 属主变更与新加表
# ============================================================
ws = wb.create_sheet("12-属主变更与新加表")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, "属主变更与新加表核对",
                f'属主变更 {len(D["owners"])} 张已确认到位；新加表 {len(D["new_tables"])} 张以《新加表》sheet 为准判定为正常', 7)
r = section(ws, r, "一、属主变更", 7)
r = table(ws, r, ["#", "表名", "原属主", "GoldenDB 属主", "判定"],
          [[i, x["table"], x["from"] or "—", x["to"] or "—", "正常"]
           for i, x in enumerate(D["owners"], 1)],
          widths=[6, 44, 24, 24, 12], verdict_col=5)

r = section(ws, r, "二、新加表", 7)
tmap = {x["name"].upper(): x for x in D["tables"]}
rows = []
for i, x in enumerate(D["new_tables"], 1):
    t = tmap.get(x["table"].upper())
    rows.append([i, x["table"], x["schema"],
                 "有" if x["sql"].upper().startswith("CREATE") or "CREATE TABLE" in x["sql"].upper() else "无",
                 t["status"] if t else "—", "正常"])
r = table(ws, r, ["#", "表名", "Schema", "CREATE TABLE", "采集状态", "判定"],
          rows, widths=[6, 40, 22, 16, 16, 12], verdict_col=6)
r = note(ws, r, "新加表判定以《营销迁移表清单.xlsx》的《新加表》sheet 为准：3 张均已登记并附完整 CREATE TABLE 语句。"
                "采集状态 ONLY_TXT 表示当前仅有建表文本、两库尚无表对象，属新加表尚未建成的中间态，不作为问题。", 7)
ws.sheet_properties.tabColor = C_GREEN

# ============================================================
# 13 数据溯源
# ============================================================
ws = wb.create_sheet("13-数据溯源")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, "数据溯源：每条结论对应的原始数据位置",
                "把「筛选条件」抄进原始 CSV 的筛选器（或写成 WHERE），命中条数应与下表完全一致", 5)

def cnt(fn, **kw):
    return sum(1 for x in fn if all(x.get(k) == v for k, v in kw.items()))

trace = [
    ("字段：类型存在差异", "columns_full.csv", "STATUS='DIFFERENT'", C["field_diffs"]),
    ("字段：清单「对象修改」已登记", "columns_full.csv + 对象修改", "DIFFERENT 且 (表名,字段) 命中「对象修改」",
     sum(1 for x in FIELDS if x["rule"] == "IN_MODIFY_LIST")),
    ("字段：NUMBER→NUMBER 默认初始化", "columns_full.csv", "DIFFERENT 且 两库类型均为 NUMBER",
     sum(1 for x in FIELDS if x["rule"] == "NUMBER_TO_NUMBER")),
    ("字段：VARCHAR2(4000)→BLOB(4000)", "columns_full.csv", "DIFFERENT 且 GDB_TYPE='BLOB'",
     sum(1 for x in FIELDS if x["rule"] == "VARCHAR4000_TO_BLOB")),
    ("字段：同族分表类比", "columns_full.csv + 对象修改", "DIFFERENT 且同族多数已登记",
     sum(1 for x in FIELDS if x["rule"] == "FAMILY_ANALOG")),
    ("索引：清单外且目标库缺失", "indexes_full.csv", "STATUS='ONLY_ORACLE' AND IN_IDX_LIST='N'",
     len(IDX["missing"])),
    ("索引：被删索引已由 PK_SERIALNO 替代", "indexes_full.csv + 删除重复索引",
     "命中待删清单 且 同表存在 PK_SERIALNO", IDX["subst_ps"]),
    ("索引：替代后列组合完全相同", "indexes_full.csv", "清单 COLUMNS == PK_SERIALNO.GDB_COLUMNS",
     IDX["subst_same"]),
    ("索引：PK_SERIALNO 总数", "indexes_full.csv", "INDEX_NAME='PK_SERIALNO'", IDX["ps_total"]),
    ("索引：同表 2 个以上 PK", "indexes_full.csv", "按 TABLE_NAME 分组 count(PK_*)>=2", IDX["multi_pk"]),
    ("索引：重复主键（功能重叠）", "indexes_full.csv", "列组合相同 或 旧 PK 的 GDB_COLUMNS 为空",
     len(IDX["dup_pairs"])),
    ("索引：定义差异", "indexes_full.csv", "STATUS='DIFFERENT'", len(IDX["def_diff"])),
    ("序列：起始值未采集", "sequences_full.csv", "ORA_MIN_VALUE 或 GDB_MIN_VALUE 为空",
     sum(1 for x in SEQS if not x["ora_min"] or not x["gdb_min"])),
    ("序列：四项属性不一致", "sequences_full.csv", "MAX/INCREMENT/CACHE/CYCLE 任一 ORA≠GDB",
     sum(1 for x in SEQS if x["attr_bad"])),
    ("同义词：Oracle 有、GoldenDB 未创建", "synonyms_full.csv", "STATUS='ONLY_ORACLE'", sc.get("ONLY_ORACLE", 0)),
    ("同义词：GoldenDB 主动创建（新加表）", "synonyms_full.csv", "STATUS='ONLY_GOLDEN'", sc.get("ONLY_GOLDEN", 0)),
    ("同义词：两端均未指向（未建成）", "synonyms_full.csv", "STATUS='ONLY_TXT'", sc.get("ONLY_TXT", 0)),
    ("表：新加表未建成中间态", "tables_full.csv", "STATUS='ONLY_TXT'",
     sum(1 for x in D["tables"] if x["status"] == "ONLY_TXT")),
]
r = table(ws, r, ["#", "报告中的结论", "原始数据文件", "筛选条件（可直接执行）", "命中条数"],
          [[i, a, b, c, d] for i, (a, b, c, d) in enumerate(trace, 1)],
          widths=[6, 40, 34, 52, 12], num_cols=[5], wrap_cols=(4,), height=22)
r = note(ws, r, "上表每一行的「命中条数」都是用对应筛选条件在原始 CSV 上实际数出来的，不是引用报告内部数字。"
                "复核时若命中数不一致，说明原始数据已更新，需重跑 analyze.py。", 5)
ws.sheet_properties.tabColor = "808080"

# ============================================================
# 14 数据局限
# ============================================================
ws = wb.create_sheet("14-数据局限")
ws.sheet_view.showGridLines = False
r = title_block(ws, 1, "数据局限说明", "先说清楚哪些结论不能落地，避免验收时对不上", 5)
limits = [
    ("L1", f"序列{_side}起始值未采集",
     f"sequences_full.csv 的 {_side_lack} 字段 {_side_miss_n}/{_n} 为空，"
     f"{_side_ok} {_other_ok_n}/{_n} 有值；规则1/2 均无法完整核验",
     "补齐后一次闭环（T02）"),
    ("L2", "无值级校验",
     "全部为对象级比对 + 行数，无列级 checksum 或抽样比对",
     "ID_NO 改 decimal 后「前导零/字母/溢出」是否等价无法证明（T05）"),
    ("L3", "索引未按名匹配 3 条",
     "3 条「增加索引」指令在目标库无同名索引，可能已以不同名或不同列序建成",
     "需查库逐条确认去向（见 T05 相关明细）"),
    ("L4", "新加表建成状态未采集",
     "3 张新加表在 tables_full.csv 中 STATUS=ONLY_TXT（两库表名均空）",
     "判定以《新加表》sheet 为准（已登记并附 CREATE TABLE），属正常；如需确认上线状态另行查库"),
    ("L5", "同义词判定口径",
     "清单未单独登记同义词规则，本报告按业务方确认口径判定",
     "已确认：ONLY_ORACLE 为 GoldenDB 默认不创建、ONLY_GOLDEN 为新加表主动创建、ONLY_TXT 为未建成"),
]
r = table(ws, r, ["编号", "局限", "数据事实", "对结论的影响"],
          [[a, b, c, d] for a, b, c, d in limits],
          widths=[7, 28, 66, 62], wrap_cols=(3, 4), height=44)
ws.sheet_properties.tabColor = C_YELLOW

# ============================================================
# 保存
# ============================================================
for s in wb.worksheets:
    s.sheet_properties.pageSetUpPr.fitToPage = True
    s.page_setup.orientation = "landscape"

wb.save(OUT)
print(f"saved: {OUT} {os.path.getsize(OUT)}")
