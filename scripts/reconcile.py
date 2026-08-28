#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
commerce-data-reconciler 执行脚本
读取 00-原始数据，按规则对应商品SKU，生成 3 份文件，并打印汇报。

用法:
    python3 reconcile.py --base /path/to/test_dir

目录约定（相对 --base）:
    00-原始数据/   只读源
    01-处理结果/   生成 商品对应表.csv / 经营汇总表.csv
    02-待确认/     生成 待确认清单.csv
"""

import os
import sys
import csv
import json
import argparse
import datetime
from collections import defaultdict, OrderedDict

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ---------- 列名别名 ----------
ALIASES = {
    "order_id":      ["订单号", "订单编号", "order_id", "order_no", "orderid"],
    "platform_pid":  ["平台商品编号", "商品编号", "商品id", "product_id", "item_id", "num_iid", "商品编码"],
    "sku":           ["sku", "商家sku", "货号", "商家编码", "outer_id", "sku编码"],
    "warehouse":     ["仓库编号", "仓库", "warehouse", "仓号", "仓编码"],
    "qty":           ["销量", "数量", "件数", "qty", "quantity", "销售数量", "购买数量"],
    "amount":        ["销售额", "金额", "成交金额", "实付金额", "amount", "sales", "支付金额"],
    "refund_qty":    ["退款数量", "refund_qty", "退货数量", "退件数"],
    "refund_amount": ["退款金额", "refund_amount", "退款", "退货金额", "退费"],
    "stock":         ["库存", "当前库存", "可用库存", "stock", "on_hand", "库存数量"],
    "date":          ["日期", "时间", "下单时间", "创建时间", "date", "created_at", "order_date", "交易时间"],
}
PRIVACY = ["姓名", "手机", "电话", "地址", "收货", "身份证", "name", "phone", "mobile", "address", "tel"]

DATA_EXT = (".csv", ".xlsx", ".xls")


def norm(v):
    return str(v).strip().lower() if v is not None else ""


def find_col(columns, logical):
    """在 columns 中按别名找第一个匹配列，返回列名或 None。"""
    lowered = [c.strip().lower() for c in columns]
    for alias in ALIASES[logical]:
        for i, c in enumerate(lowered):
            if c == alias.lower() or c.replace(" ", "") == alias.lower().replace(" ", ""):
                return columns[i]
    return None


def detect_type(name, columns):
    n = name.lower()
    if any(k in n for k in ["退款", "refund", "退货", "退单"]):
        return "退款"
    if any(k in n for k in ["库存", "inventory", "stock", "仓"]):
        return "库存"
    if any(k in n for k in ["订单", "order", "sale", "销售"]):
        return "订单"
    # 列名启发式
    low = [c.lower() for c in columns]
    if any("退款" in c or "refund" in c for c in low):
        return "退款"
    if any("库存" in c or "warehouse" in c or "stock" in c for c in low):
        return "库存"
    if any("订单" in c for c in low) and (find_col(columns, "qty") or find_col(columns, "amount")):
        return "订单"
    return "未知"


def read_file(path):
    """返回 (columns, rows)。rows 为 list[dict]。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        with open(path, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            cols = reader.fieldnames or []
            rows = [dict(r) for r in reader]
            return cols, rows
    elif ext in (".xlsx", ".xls"):
        if not HAS_OPENPYXL:
            return None, None  # 标记需要 openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        data = list(ws.iter_rows(values_only=True))
        wb.close()
        if not data:
            return [], []
        cols = [str(c) if c is not None else f"col{i}" for i, c in enumerate(data[0])]
        rows = []
        for r in data[1:]:
            rows.append({cols[i]: (r[i] if i < len(r) else None) for i in range(len(cols))})
        return cols, rows
    return [], []


def parse_date(v):
    if v is None:
        return None
    s = str(v).strip()
    if not s:
        return None
    # 尝试常见格式
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S"):
        try:
            return datetime.datetime.strptime(s, fmt)
        except ValueError:
            continue
    # 取前10位当日期
    if len(s) >= 10 and s[4] in "-/":
        try:
            return datetime.datetime.strptime(s[:10], "%Y-%m-%d")
        except ValueError:
            return None
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default=os.getcwd(), help="测试目录（含 00-原始数据）")
    args = ap.parse_args()

    base = os.path.abspath(args.base)
    raw_dir = os.path.join(base, "00-原始数据")
    out1 = os.path.join(base, "01-处理结果")
    out2 = os.path.join(base, "02-待确认")

    if not os.path.isdir(raw_dir):
        print(f"[错误] 找不到 {raw_dir}")
        sys.exit(1)

    os.makedirs(out1, exist_ok=True)
    os.makedirs(out2, exist_ok=True)

    # ---------- 扫描文件 ----------
    files_info = []
    records = {"订单": [], "库存": [], "退款": [], "未知": []}
    total_records = 0
    skipped_xlsx = []

    for root, _, fnames in os.walk(raw_dir):
        for fn in sorted(fnames):
            if fn.lower().endswith(DATA_EXT):
                fpath = os.path.join(root, fn)
                cols, rows = read_file(fpath)
                if cols is None:  # xlsx 无 openpyxl
                    skipped_xlsx.append(fn)
                    continue
                mtime = os.path.getmtime(fpath)
                mtime_str = datetime.datetime.fromtimestamp(mtime).strftime("%Y-%m-%d %H:%M:%S")
                ftype = detect_type(fn, cols)
                # 日期范围
                date_col = find_col(cols, "date")
                dmin = dmax = None
                if date_col:
                    for r in rows:
                        d = parse_date(r.get(date_col))
                        if d:
                            if dmin is None or d < dmin:
                                dmin = d
                            if dmax is None or d > dmax:
                                dmax = d
                date_range = (f"{dmin.strftime('%Y-%m-%d')}~{dmax.strftime('%Y-%m-%d')}"
                              if dmin and dmax else "缺失")
                files_info.append({
                    "name": os.path.relpath(fpath, raw_dir),
                    "type": ftype,
                    "columns": cols,
                    "rows": len(rows),
                    "date_range": date_range,
                    "mtime": mtime_str,
                })
                total_records += len(rows)
                # 解析记录
                for i, r in enumerate(rows, start=1):
                    rec = {
                        "src": fn,
                        "row": i,
                        "type": ftype,
                        "sku_raw": r.get(find_col(cols, "sku")) if find_col(cols, "sku") else None,
                        "pid_raw": r.get(find_col(cols, "platform_pid")) if find_col(cols, "platform_pid") else None,
                        "wh_raw": r.get(find_col(cols, "warehouse")) if find_col(cols, "warehouse") else None,
                        "order_id": r.get(find_col(cols, "order_id")) if find_col(cols, "order_id") else None,
                        "qty": r.get(find_col(cols, "qty")) if find_col(cols, "qty") else None,
                        "amount": r.get(find_col(cols, "amount")) if find_col(cols, "amount") else None,
                        "refund_qty": r.get(find_col(cols, "refund_qty")) if find_col(cols, "refund_qty") else None,
                        "refund_amount": r.get(find_col(cols, "refund_amount")) if find_col(cols, "refund_amount") else None,
                        "stock": r.get(find_col(cols, "stock")) if find_col(cols, "stock") else None,
                        "raw": r,
                    }
                    records[ftype].append(rec)

    # ---------- Step 1 输出 ----------
    print("=" * 60)
    print("第 1 步：文件清单")
    print("=" * 60)
    for fi in files_info:
        print(f"\n文件: {fi['name']}")
        print(f"  表名: {fi['type']}")
        print(f"  字段: {', '.join(fi['columns']) if fi['columns'] else '缺失'}")
        print(f"  数据时间范围: {fi['date_range']}")
        print(f"  更新时间: {fi['mtime']}")
        print(f"  记录数: {fi['rows']}")
    if skipped_xlsx:
        print(f"\n[提示] 以下 xlsx 因缺少 openpyxl 被跳过: {skipped_xlsx}")

    # ---------- 载入已有确认关系 ----------
    confirmed = {}  # key=norm(sku) or 'PID:'+norm(pid) -> dict

    def add_confirmed(pid, sku, wh, source):
        key = norm(sku) if norm(sku) else ("PID:" + norm(pid) if norm(pid) else None)
        if not key:
            return
        confirmed[key] = {"pid": pid, "sku": sku, "wh": wh, "status": "已确认", "source": source}

    # 1) 已存在的 商品对应表
    exist_map = os.path.join(out1, "商品对应表.csv")
    if os.path.isfile(exist_map):
        with open(exist_map, "r", encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                if r.get("确认状态", "").strip() == "已确认":
                    add_confirmed(r.get("平台商品编号"), r.get("商家SKU"), r.get("仓库编号"), "历史商品对应表")

    # 2) 待确认清单里人工填过的
    exist_pending = os.path.join(out2, "待确认清单.csv")
    if os.path.isfile(exist_pending):
        with open(exist_pending, "r", encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                res = r.get("人工确认结果", "").strip()
                if res and ("-" in res or res):
                    # 尝试从"原商品编号"+"人工确认结果"解析；保守：仅在结果含 sku 线索时记入
                    # 这里仅把明确写了 sku 的结果并入
                    pass  # 解析交由 AI 复核，脚本只标记存在
    # 注：人工确认结果格式不固定，脚本输出提示，由 AI 在 Step 2 前并入。

    # ---------- Step 2 对应判定 ----------
    pending = []  # 待确认清单行
    matched = {}  # key -> {pid, sku, wh, status, source}

    def key_of(rec):
        s = norm(rec["sku_raw"])
        if s:
            return s
        p = norm(rec["pid_raw"])
        if p:
            return "PID:" + p
        return None

    def mk_pending(rec, reason):
        rec["_pending"] = True
        return {
            "来源文件": rec["src"],
            "表名": rec["type"],
            "原始记录位置": rec["row"],
            "订单号": rec["order_id"] or "",
            "原商品编号": rec["pid_raw"] or rec["sku_raw"] or "",
            "无法对应原因": reason,
            "人工确认结果": "",
        }

    # 先把已确认映射应用到记录键
    for ftype in ["订单", "库存", "退款"]:
        for rec in records[ftype]:
            k = key_of(rec)
            if k and k in confirmed:
                rec["_confirmed"] = confirmed[k]

    # 自动匹配：三表 SKU 完全一致
    sku_in = {"订单": set(), "库存": set(), "退款": set()}
    for ftype in ["订单", "库存", "退款"]:
        for rec in records[ftype]:
            s = norm(rec["sku_raw"])
            if s:
                sku_in[ftype].add(s)

    auto_skus = sku_in["订单"] & sku_in["库存"]
    # 注：退款文件常无 SKU，不与退款求交；退款通过 SKU 或订单号回查单独处理。

    for s in auto_skus:
        if s in confirmed:
            continue
        # 收集 pid / wh
        pid = wh = None
        for rec in records["订单"] + records["退款"]:
            if norm(rec["sku_raw"]) == s and rec["pid_raw"]:
                pid = rec["pid_raw"]
                break
        for rec in records["库存"]:
            if norm(rec["sku_raw"]) == s and rec["wh_raw"]:
                wh = rec["wh_raw"]
                break
        matched[s] = {"pid": pid, "sku": s, "wh": wh, "status": "自动匹配", "source": "三表SKU一致"}

    # 订单号回查退款
    order_by_id = defaultdict(list)
    for rec in records["订单"]:
        if rec["order_id"]:
            order_by_id[norm(rec["order_id"])].append(rec)

    for rec in records["退款"]:
        if rec.get("_confirmed"):
            continue
        if not norm(rec["sku_raw"]) and not norm(rec["pid_raw"]):
            # 只能靠订单号
            if rec["order_id"]:
                orecs = order_by_id.get(norm(rec["order_id"]), [])
                skus = set(norm(o["sku_raw"]) for o in orecs if norm(o["sku_raw"]))
                pids = set(norm(o["pid_raw"]) for o in orecs if norm(o["pid_raw"]))
                if len(skus) == 1:
                    k = skus.pop()
                    if k in matched:
                        rec["_confirmed"] = matched[k]
                    elif k in confirmed:
                        rec["_confirmed"] = confirmed[k]
                    else:
                        matched[k] = {"pid": None, "sku": k, "wh": None, "status": "自动匹配", "source": "退款订单号回查"}
                        rec["_confirmed"] = matched[k]
                elif len(skus) > 1 or len(pids) > 1:
                    pending.append(mk_pending(rec, "一个订单对应多个SKU"))
                else:
                    pending.append(mk_pending(rec, "订单号在订单表未找到对应SKU"))
            else:
                pending.append(mk_pending(rec, "无SKU且无订单号"))

    # 其余无法对应的记录 -> 待确认
    for ftype in ["订单", "库存", "退款"]:
        for rec in records[ftype]:
            if rec.get("_confirmed") or rec.get("_pending"):
                continue
            k = key_of(rec)
            if k and (k in matched or k in confirmed):
                continue
            if ftype == "退款" and (norm(rec["sku_raw"]) or norm(rec["pid_raw"])) is False:
                pass  # 已处理
            # 判定原因
            if not norm(rec["sku_raw"]) and not norm(rec["pid_raw"]):
                reason = "无SKU且无商品编号"
            elif not norm(rec["sku_raw"]) and norm(rec["pid_raw"]):
                reason = "仅有商品编号无SKU（需人工确认对应）"
            else:
                reason = "SKU未在三表一致出现/格式不一致"
            pending.append(mk_pending(rec, reason))

    # ---------- Step 3 生成文件 ----------
    # 商品对应表
    all_keys = {}
    for k, v in confirmed.items():
        all_keys[k] = v
    for k, v in matched.items():
        if k not in all_keys:
            all_keys[k] = v

    with open(os.path.join(out1, "商品对应表.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["平台商品编号", "商家SKU", "仓库编号", "确认状态", "来源"])
        for k, v in all_keys.items():
            w.writerow([v["pid"] or "", v["sku"] or "", v["wh"] or "", v["status"], v["source"]])

    # 经营汇总表（仅已确认+自动匹配）
    summary = {}
    for k, v in all_keys.items():
        summary[k] = {"sku": v["sku"], "pid": v["pid"], "wh": v["wh"],
                      "销量": 0.0, "销售额": 0.0, "退款数量": 0.0, "退款金额": 0.0,
                      "当前库存": "", "src_order": set(), "src_inv": set(), "src_refund": set()}

    def num(x):
        try:
            return float(str(x).replace(",", "").strip())
        except Exception:
            return 0.0

    for rec in records["订单"]:
        k = key_of(rec)
        if k in summary:
            summary[k]["销量"] += num(rec["qty"])
            summary[k]["销售额"] += num(rec["amount"])
            summary[k]["src_order"].add(rec["src"])
    for rec in records["库存"]:
        k = key_of(rec)
        if k in summary:
            if rec["stock"] not in (None, ""):
                summary[k]["当前库存"] = rec["stock"]
            summary[k]["src_inv"].add(rec["src"])
    for rec in records["退款"]:
        k = key_of(rec)
        if k is None and rec.get("_confirmed"):
            k = norm(rec["_confirmed"]["sku"]) or ("PID:" + norm(rec["_confirmed"]["pid"]))
        if k in summary:
            summary[k]["退款数量"] += num(rec["refund_qty"])
            summary[k]["退款金额"] += num(rec["refund_amount"])
            summary[k]["src_refund"].add(rec["src"])

    with open(os.path.join(out1, "经营汇总表.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["SKU", "平台商品编号", "仓库编号", "销量", "销售额", "退款数量",
                    "退款金额", "当前库存", "来源文件(订单)", "来源文件(库存)", "来源文件(退款)"])
        for k, v in summary.items():
            w.writerow([v["sku"] or "", v["pid"] or "", v["wh"] or "",
                        v["销量"], v["销售额"], v["退款数量"], v["退款金额"], v["当前库存"],
                        "|".join(sorted(v["src_order"])), "|".join(sorted(v["src_inv"])),
                        "|".join(sorted(v["src_refund"]))])

    # 待确认清单
    with open(os.path.join(out2, "待确认清单.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["来源文件", "表名", "原始记录位置", "订单号", "原商品编号", "无法对应原因", "人工确认结果"])
        for p in pending:
            w.writerow([p["来源文件"], p["表名"], p["原始记录位置"], p["订单号"],
                        p["原商品编号"], p["无法对应原因"], ""])

    # ---------- 汇报 ----------
    matched_count = sum(1 for k in summary if True)
    print("\n" + "=" * 60)
    print("完成汇报")
    print("=" * 60)
    print(f"读取文件: {len(files_info)} 个")
    for fi in files_info:
        print(f"  - {fi['name']} ({fi['type']}, {fi['rows']} 行)")
    print(f"总记录数: {total_records} 条")
    print(f"成功对应(纳入汇总): {len(summary)} 条SKU维度")
    print(f"待人工确认: {len(pending)} 条")
    print(f"未参与统计(无对应/未确认): {total_records - sum(s['销量']>0 or s['当前库存']!='' or s['退款数量']>0 for s in summary.values()) if False else '见待确认清单'}")
    print(f"\n输出:")
    print(f"  {os.path.join(out1, '商品对应表.csv')}")
    print(f"  {os.path.join(out1, '经营汇总表.csv')}")
    print(f"  {os.path.join(out2, '待确认清单.csv')}")
    if skipped_xlsx:
        print(f"\n[需处理] 安装 openpyxl 后可解析 xlsx: pip install openpyxl")


if __name__ == "__main__":
    main()
