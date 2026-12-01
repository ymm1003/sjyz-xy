# -*- coding: utf-8 -*-
"""
营销库迁移核对 · 分析层
================================
职责：读取原始 CSV + 清单 → 套用 rules.py 的判定规则 → 输出 result.json
不做任何渲染。报告样式改动只影响 build_report.py，判定口径改动只影响 rules.py。

用法：
    python analyze.py
输出：
    result.json
"""
import csv
import json
import os
import re
import sys
import collections

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import bootstrap  # noqa: F401  —— 统一控制台编码与 sys.path 隔离

import openpyxl

import rules as R

BASE = bootstrap.app_dir()   # exe 打包后取 exe 所在目录，源码运行取项目根


# ------------------------------------------------------------
# 读取工具
# ------------------------------------------------------------
def load_csv(name):
    """CSV 编码回退读取：utf-8-sig → gb18030"""
    path = os.path.join(BASE, name)
    for enc in ("utf-8-sig", "gb18030"):
        try:
            with open(path, encoding=enc, newline="") as fh:
                return list(csv.DictReader(fh))
        except UnicodeDecodeError:
            continue
    raise RuntimeError(f"无法解码 {name}")


def load_manifest():
    """读取《营销迁移表清单.xlsx》，返回 {sheet名: [dict,...]}"""
    path = os.path.join(BASE, "营销迁移表清单.xlsx")
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {}
    for sn in wb.sheetnames:
        ws = wb[sn]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            out[sn] = []
            continue
        hdr = [("" if x is None else str(x).strip()) for x in rows[0]]
        recs = []
        for r in rows[1:]:
            if all(x is None for x in r):
                continue
            recs.append({h: ("" if v is None else str(v).strip()) for h, v in zip(hdr, r)})
        out[sn] = recs
    return out


def S(v):
    return "" if v is None else str(v).strip()


# ------------------------------------------------------------
# 载入数据
# ------------------------------------------------------------
tabs = load_csv("tables_full.csv")
cols = load_csv("columns_full.csv")
idxs = load_csv("indexes_full.csv")
seqs = load_csv("sequences_full.csv")
syns = load_csv("synonyms_full.csv")
MAN = load_manifest()


def sheet(name):
    return [x for x in MAN.get(name, []) if any(v for k, v in x.items()
                                                 if k not in ("数据库", "TABLE_SCHEMA"))]


MOD = sheet("对象修改")
PKL = [x for x in MAN.get("增加主键", []) if x.get("表名")]
IDXL = sheet("增加索引")
DEDUP = [x for x in MAN.get("删除重复索引", []) if x.get("INDEX_NAME")]
OWNC = sheet("属主变更")
NEWT = [x for x in MAN.get("新加表", []) if x.get("表名")]
SEQR = sheet("序列迁移规则")
MAINT = [x for x in MAN.get("迁移表清单", []) if x.get("表名")]

MODKEYS = {(S(x.get("TABLE_NAME")).upper(), S(x.get("字段")).upper()) for x in MOD if x.get("字段")}
DEDUP_TABS = {S(x.get("TABLE_NAME")).upper() for x in DEDUP}
DEDUP_KEYS = {(S(x.get("TABLE_NAME")).upper(), S(x.get("INDEX_NAME")).upper()) for x in DEDUP}
PK_ADD = {S(x.get("表名")).upper() for x in PKL}
NEW_TABS = {S(x.get("表名")).upper() for x in NEWT}


# ------------------------------------------------------------
# R2 字段判定
# ------------------------------------------------------------
diff_cols = [r for r in cols if S(r.get("STATUS")) == "DIFFERENT"]


def split_family(tname):
    """年月分表归族：MK_X_202608 → MK_X；非年月分表自身独立成族"""
    m = re.match(r"^(.*?)_(20\d{2}20\d{2}|20\d{4})$", tname.upper())
    return m.group(1) if m else tname.upper()


_fam = {}
for r in diff_cols:
    key = (split_family(r["TABLE_NAME"]), r["COLUMN_NAME"].upper(),
           S(r["ORA_TYPE"]).upper(), S(r["GDB_TYPE"]).upper())
    d = _fam.setdefault(key, {"mod": 0, "unmod": 0})
    if (r["TABLE_NAME"].upper(), r["COLUMN_NAME"].upper()) in MODKEYS:
        d["mod"] += 1
    else:
        d["unmod"] += 1


def family_analog(r):
    """同族分表类比：返回同族统计或 None"""
    key = (split_family(r["TABLE_NAME"]), r["COLUMN_NAME"].upper(),
           S(r["ORA_TYPE"]).upper(), S(r["GDB_TYPE"]).upper())
    d = _fam.get(key)
    if not d:
        return None
    tot = d["mod"] + d["unmod"]
    if d["mod"] >= R.FAMILY_MIN and tot >= R.FAMILY_MIN and d["mod"] / tot >= R.FAMILY_RATIO:
        return {"family": split_family(r["TABLE_NAME"]), "total": tot,
                "mod": d["mod"], "unmod": d["unmod"]}
    return None


def classify_field(r):
    """返回 (rule_key, 判定, 说明)"""
    t = r["TABLE_NAME"].upper()
    c = r["COLUMN_NAME"].upper()
    o, g = S(r["ORA_TYPE"]).upper(), S(r["GDB_TYPE"]).upper()

    if (t, c) in MODKEYS:
        k = "IN_MODIFY_LIST"
        return k, R.RULE_FIELD[k][0], R.RULE_FIELD[k][1]
    if o == "NUMBER" and g == "NUMBER":
        k = "NUMBER_TO_NUMBER"
        return k, R.RULE_FIELD[k][0], R.RULE_FIELD[k][1]
    if g == "BLOB" and S(r["ORA_LENGTH"]) == "4000" and S(r["GDB_LENGTH"]) == "4000":
        k = "VARCHAR4000_TO_BLOB"
        return k, R.RULE_FIELD[k][0], R.RULE_FIELD[k][1]
    fa = family_analog(r)
    if fa:
        k = "FAMILY_ANALOG"
        return k, R.RULE_FIELD[k][0], (
            f"同类分表 {fa['total']} 张同改法，{fa['mod']} 张已登记、{fa['unmod']} 张漏登"
            f"（{fa['family']} 族），按同族规则判正常")
    k = "UNKNOWN"
    return k, R.RULE_FIELD[k][0], R.RULE_FIELD[k][1]


FIELDS = []
for r in diff_cols:
    k, v, why = classify_field(r)
    FIELDS.append({
        "table": r["TABLE_NAME"], "column": r["COLUMN_NAME"],
        "ora": f"{S(r['ORA_TYPE'])}({S(r['ORA_LENGTH'])})",
        "gdb": f"{S(r['GDB_TYPE'])}({S(r['GDB_PRECISION'])},{S(r['GDB_SCALE'])})"
               if S(r["GDB_TYPE"]).upper() in ("NUMBER", "DECIMAL")
               else f"{S(r['GDB_TYPE'])}({S(r['GDB_LENGTH'])})",
        "rule": k, "verdict": v, "reason": why,
    })
fields_bad = [x for x in FIELDS if x["verdict"] != "正常"]
field_ok_total = sum(1 for x in cols if S(x["STATUS"]) in ("SAME", "EQUIVALENT")) + \
                 sum(1 for x in FIELDS if x["verdict"] == "正常")


# ------------------------------------------------------------
# R3 索引判定
# ------------------------------------------------------------
IDXMAP = {(r["TABLE_NAME"].upper(), r["INDEX_NAME"].upper()): r for r in idxs}
ps = [r for r in idxs if r["INDEX_NAME"].upper() == "PK_SERIALNO"]


def gdb_exists(r):
    return bool(S(r.get("GDB_COLUMNS")))


# 主键替代改造配对
SUBST = []
for d in DEDUP:
    t = S(d.get("TABLE_NAME")).upper()
    n = S(d.get("INDEX_NAME")).upper()
    rec = IDXMAP.get((t, n))
    psrec = IDXMAP.get((t, "PK_SERIALNO"))
    col = S(d.get("COLUMNS")).replace(" ", "").upper()
    ps_col = S(psrec["GDB_COLUMNS"]).replace(" ", "").upper() if psrec else ""
    SUBST.append({
        "table": S(d.get("TABLE_NAME")),
        "old_index": S(d.get("INDEX_NAME")),
        "list_columns": S(d.get("COLUMNS")),
        "new_pk": "PK_SERIALNO" if psrec else "",
        "new_columns": S(psrec["GDB_COLUMNS"]) if psrec else "",
        "same_columns": bool(psrec) and col == ps_col,
        "ora_exists": bool(rec and S(rec.get("ORA_COLUMNS"))),
        "gdb_still": bool(rec and gdb_exists(rec)),
        "in_pk_list": t in PK_ADD,
    })
subst_ps = sum(1 for x in SUBST if x["new_pk"])
subst_same = sum(1 for x in SUBST if x["same_columns"])

# 重复主键
multi_pk_tabs, dup_pairs, solo_pk = [], [], []
by_tab_pk = collections.defaultdict(list)
for r in idxs:
    if S(r.get("INDEX_NAME")).upper().startswith("PK_"):
        by_tab_pk[r["TABLE_NAME"].upper()].append(r)
ps_map_tab = {r["TABLE_NAME"].upper() for r in ps}

# 重复主键（列组合相同或旧 PK 在 GoldenDB 侧已不存在）
#   判定口径：PK_SERIALNO 与同表另一 PK 功能重叠即计入
#   - 列组合相同 → 功能重复
#   - 旧 PK 的 GDB_COLUMNS 为空 → GoldenDB 侧已无该对象，仅剩 PK_SERIALNO 生效，亦属重叠
for t, lst in sorted(by_tab_pk.items()):
    if len(lst) < 2:
        continue
    multi_pk_tabs.append(t)
    p = [x for x in lst if x["INDEX_NAME"].upper() == "PK_SERIALNO"]
    if not p:
        continue
    p_cols = S(p[0]["GDB_COLUMNS"]).replace(" ", "").upper()
    p_uniq = S(p[0]["GDB_UNIQUENESS"])
    for o in lst:
        if o["INDEX_NAME"].upper() == "PK_SERIALNO":
            continue
        o_cols = S(o["GDB_COLUMNS"]).replace(" ", "").upper()
        o_uniq = S(o["GDB_UNIQUENESS"])
        if not o_cols:
            # 旧 PK 在 GoldenDB 侧不存在（已被 PK_SERIALNO 取代）
            dup_pairs.append((t, o["INDEX_NAME"], "PK_SERIALNO",
                              S(p[0]["GDB_COLUMNS"]), t in DEDUP_TABS))
            break
        if o_cols == p_cols and (not p_uniq or not o_uniq or o_uniq == p_uniq):
            dup_pairs.append((t, o["INDEX_NAME"], "PK_SERIALNO",
                              S(o["GDB_COLUMNS"]), t in DEDUP_TABS))
            break
for t in ps_map_tab:
    if len(by_tab_pk.get(t, [])) == 1:
        solo_pk.append(t)

# 清单外缺失（源库有、GoldenDB 无、两份清单均未登记）
oo218 = [r for r in idxs if S(r["STATUS"]) == "ONLY_ORACLE" and S(r.get("IN_IDX_LIST")) == "N"]
# 定义差异
# 清单内索引（《增加索引》sheet 已登记）的建成情况
idx_in_list = [r for r in idxs if S(r.get("IN_IDX_LIST")) == "Y"]
IDXL_STAT = {
    "total": len(idx_in_list),
    "built": sum(1 for r in idx_in_list if S(r["STATUS"]) == "ONLY_GOLDEN"),
    "oracle_only": sum(1 for r in idx_in_list if S(r["STATUS"]) == "ONLY_ORACLE"),
    "different": sum(1 for r in idx_in_list if S(r["STATUS"]) == "DIFFERENT"),
    "absent": sum(1 for r in idx_in_list if S(r["STATUS"]) == "ONLY_IDX_LIST"),
    "same": sum(1 for r in idx_in_list if S(r["STATUS"]) == "SAME"),
}
diff3 = [r for r in idxs if S(r["STATUS"]) == "DIFFERENT"]
# 主键与旧PK并存（全部，不分列组合）
dup_all = sum(1 for t in multi_pk_tabs if t in ps_map_tab)


# ------------------------------------------------------------
# R4 序列判定
# ------------------------------------------------------------
SEQM = {(S(x.get("SEQUENCE_NAME")).upper()): x for x in SEQR if x.get("SEQUENCE_NAME")}
EVAL = []
for r in seqs:
    n = S(r.get("SEQUENCE_NAME"))
    rule = SEQM.get(n.upper(), {})
    attrs = {}
    for k in R.SEQ_MUST_EQUAL:
        attrs[k] = (S(r.get("ORA_" + k)), S(r.get("GDB_" + k)))
    attr_bad = [k for k, (a, b) in attrs.items() if a and b and a != b]
    ora_min = S(r.get("ORA_MIN_VALUE"))
    gdb_min = S(r.get("GDB_MIN_VALUE"))
    list_min = S(rule.get("MIN_VALUE"))
    list_gold = S(rule.get("golden最小"))
    chk_a = (ora_min == list_min) if (ora_min and list_min) else None
    chk_b = (gdb_min == list_gold) if (gdb_min and list_gold) else None
    chk_c = None
    if ora_min and gdb_min:
        try:
            chk_c = int(float(gdb_min)) >= int(float(ora_min))
        except ValueError:
            chk_c = None
    attr_missing = [k for k, (a, b) in attrs.items() if not a or not b]
    if attr_bad:
        k = "ATTR_DIFF"
    elif attr_missing:
        # 任一属性有一侧为空 → 规则1 根本没比对，不能算通过
        k = "ATTR_NOT_COLLECTED"
    elif not ora_min or not gdb_min:
        # 起始值任一侧为空 → 规则2 不完整，不能算通过
        k = "MIN_NOT_COLLECTED"
    elif chk_b is False or chk_c is False:
        k = "MIN_MISMATCH"
    else:
        k = "OK"
    EVAL.append({
"name": n, "attrs": attrs, "attr_bad": attr_bad, "attr_missing": attr_missing,
        "ora_min": ora_min, "gdb_min": gdb_min,
        "list_min": list_min, "list_gold": list_gold,
        "check_a": chk_a, "check_b": chk_b, "check_c": chk_c,
        "scene": S(rule.get("场景")), "rule_cache": S(rule.get("CACHE_SIZE")),
        "ora_cache": S(r.get("ORA_CACHE_SIZE")),
        "verdict": R.RULE_SEQUENCE[k][0], "rule": k,
    })


# ------------------------------------------------------------
# R5 同义词判定
# ------------------------------------------------------------
SYNS = []
for r in syns:
    st = S(r.get("STATUS"))
    v, why = R.RULE_SYNONYM.get(st, ("待业务确认", "未知状态"))
    SYNS.append({"name": S(r.get("SYNONYM_NAME")), "status": st,
                 "ora_owner": S(r.get("ORA_TABLE_OWNER")), "ora_table": S(r.get("ORA_TABLE_NAME")),
                 "gdb_owner": S(r.get("GDB_TABLE_OWNER")), "gdb_table": S(r.get("GDB_TABLE_NAME")),
                 "note": S(r.get("NOTE")), "verdict": v, "reason": why})


# ------------------------------------------------------------
# 输出
# ------------------------------------------------------------
data = {
    "meta": {
        "data_date": "2026-11-09",
        "row_date": "2026-11-04",
        "source_files": ["tables_full.csv", "columns_full.csv", "indexes_full.csv",
                         "sequences_full.csv", "synonyms_full.csv",
                         "营销迁移表清单.xlsx"],
    },
    "counts": {
        "tables": len(tabs), "columns": len(cols), "indexes": len(idxs),
        "sequences": len(seqs), "synonyms": len(syns),
        "field_diffs": len(FIELDS), "field_ok_total": field_ok_total,
        "field_bad": len(fields_bad),
        # 序列缺失侧统计：报告文案据此说明"哪一侧没采到"，不写死
        "seq_ok": sum(1 for x in EVAL if x["verdict"] == "正常"),
        "seq_bad": sum(1 for x in EVAL if x["verdict"] == "有问题"),
        "seq_pending": sum(1 for x in EVAL if x["verdict"] == "待补采"),
        "seq_ora_missing": sum(1 for x in EVAL if not x["ora_min"]),
        "seq_gdb_missing": sum(1 for x in EVAL if not x["gdb_min"]),
        "seq_attr_ora_missing": sum(1 for x in EVAL if any(not a for a, b in x["attrs"].values())),
        "seq_attr_gdb_missing": sum(1 for x in EVAL if any(not b for a, b in x["attrs"].values())),
    },
    "tables": [{"name": r["TABLE_NAME"], "status": S(r["STATUS"]),
                "ora": S(r.get("ORA_TABLE_NAME")), "gdb": S(r.get("GDB_TABLE_NAME")),
                "owner": S(r.get("OWNER")), "schema": S(r.get("SCHEMA"))} for r in tabs],
    "fields": FIELDS,
    "indexes": {
        "subst": SUBST, "subst_ps": subst_ps, "subst_same": subst_same,
        "missing": [{"table": r["TABLE_NAME"], "index": r["INDEX_NAME"],
                     "uniq": S(r.get("ORA_UNIQUENESS")), "columns": S(r.get("ORA_COLUMNS"))}
                    for r in sorted(oo218, key=lambda x: (x["TABLE_NAME"], x["INDEX_NAME"]))],
        "def_diff": [{"table": r["TABLE_NAME"], "index": r["INDEX_NAME"],
                      "ora_uniq": S(r.get("ORA_UNIQUENESS")), "gdb_uniq": S(r.get("GDB_UNIQUENESS")),
                      "ora_cols": S(r.get("ORA_COLUMNS")), "gdb_cols": S(r.get("GDB_COLUMNS")),
                      "in_list": S(r.get("IN_IDX_LIST"))} for r in diff3],
        "dup_pairs": [{"table": a, "old": b, "new": c, "columns": d, "in_dedup": e}
                      for (a, b, c, d, e) in dup_pairs],
        "multi_pk": sum(1 for t in multi_pk_tabs if t in ps_map_tab),
        "multi_pk_all": len(multi_pk_tabs),
        "solo_pk": len(solo_pk), "dup_all": dup_all,
        "ps_total": len(ps),
        "in_list": IDXL_STAT,
    },
    "sequences": EVAL,
    "synonyms": SYNS,
    "owners": [{"table": S(x.get("表名")), "from": S(x.get("原表属主")),
                "to": S(x.get("golden库属主"))} for x in OWNC],
    "new_tables": [{"table": S(x.get("表名")), "schema": S(x.get("TABLE_SCHEMA")),
                    "sql": S(x.get("sql语句"))} for x in NEWT],
}

with open(os.path.join(BASE, "result.json"), "w", encoding="utf-8") as fh:
    json.dump(data, fh, ensure_ascii=False)

print(json.dumps({
    "tables": len(tabs), "columns": len(cols), "indexes": len(idxs),
    "sequences": len(seqs), "synonyms": len(syns),
    "field_diffs": len(FIELDS), "field_bad": len(fields_bad),
    "fields_ok": field_ok_total,
    "missing_idx": len(oo218), "def_diff": len(diff3),
    "subst": subst_ps, "dup_pairs": len(dup_pairs),
    "seq_ok": sum(1 for x in EVAL if x["verdict"] == "正常"),
    "seq_bad": sum(1 for x in EVAL if x["verdict"] == "有问题"),
    "seq_pending": sum(1 for x in EVAL if x["verdict"] == "待补采"),
}, ensure_ascii=False, indent=2))
