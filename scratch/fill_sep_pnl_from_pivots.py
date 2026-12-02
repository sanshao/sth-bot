#!/usr/bin/env python3
"""Fill 9月电商利润表 platform-fee columns from bill 透视 sheets by shop."""

from __future__ import annotations

import shutil
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
RESOURCE_SEP = ROOT / "resource" / "2026" / "9月"
TEMPLATE = Path(
    "/Users/sanshao/Library/Containers/com.tencent.xWeChat/Data/Documents/"
    "xwechat_files/sanshao_fdb9/msg/file/2026-11/2026电商利润表-9月.xlsx"
)
SHEET = "9月利润表-含税（总表）"
SHEET_EX = "9月利润表-不含税（总表）"

# shop folder / 整理 stem → template row (含税总表)
SHOP_ROW = {
    "淘宝-品牌护肤": 6,  # 御泥坊正品美妆店
    "淘宝-小木登子": 7,  # 一个小木登子
    "天猫-千橙食品": 12,  # 千橙食品专营店
    "淘工厂-杭州": 13,  # 千橙食品淘工厂
    "淘宝买菜": 18,
    "天猫-吾岛": 19,  # oarmilk千橙专卖
    "天猫-简爱": 20,  # 简爱千橙专卖店
    "天猫-光明": 26,  # 光明低温乳制品旗舰店（代运营，透视几乎为空）
}

# Column letters / indexes for fee inputs we overwrite
# X=24 先用后付, Y=25 返点, Z=26 佣金, AA=27 百亿, AB=28 软件,
# AC=29 其他小额, AD=30 技术服务费,
# AH=34 推广, AI=35 补单佣金, AJ=36 淘客, AK=37 促销等, AL=38 首单,
# AP=42 保险, AQ=43 返现, AR=44 售后其他
FEE_COLS = {
    "X": 24,
    "Y": 25,
    "Z": 26,
    "AA": 27,
    "AB": 28,
    "AC": 29,
    "AD": 30,
    "AH": 34,
    "AI": 35,
    "AJ": 36,
    "AK": 37,
    "AL": 38,
    "AP": 42,
    "AQ": 43,
    "AR": 44,
}

# category keyword rules → fee bucket (first match wins)
# expense amounts in 透视 are negative; we store absolute values like the template
RULES: list[tuple[str, list[str]]] = [
    ("X", ["先用后付"]),
    ("Y", ["返点积分"]),
    ("Z", ["天猫佣金"]),  # 天猫平台扣点
    ("AA", ["百亿"]),
    ("AB", [
        "基础软件",
        "淘金币",
        "学生价",
        "赤兔",
        "严选优品软件",
        "竞价",
        "软件服务",
        "软件技术服务",
    ]),
    ("AD", ["技术服务费"]),  # 淘工厂/京东等技术服务费（非软件包名）
    ("AH", ["万相台", "投流推广", "推广充值", "店铺推广", "直播推广", "推广费"]),
    ("AJ", ["淘宝客", "淘宝佣金", "淘客"]),
    ("AK", ["促销", "会员购", "京豆", "签到佣金"]),
    ("AL", ["首单拉新", "首单"]),
    ("AP", ["运费险", "保险费", "保险"]),
    ("AQ", ["好评返现", "评价有礼", "返现"]),
    ("AR", ["售后赔付", "赔付", "退款赔付", "商家处罚"]),
    ("AC", ["物流轨迹异常", "物流轨迹"]),
]

# categories to ignore entirely (非费用列 / 冲减销售额类，仅记入明细)
IGNORE_SUBSTR = [
    "提现",
    "交易收款",
    "交易退款",
    "交易补贴",
    "平台补贴",
    "保证金",
    "结息",
    "退佣",
    "多买多省",
    "限时红包",
    "消费券",
    "在线支付",
    "其它-未分类",
]


def expense_abs(v: float) -> float:
    """Template stores platform costs as positive numbers."""
    return round(abs(float(v or 0)), 2)


def bucket_for(category: str) -> str | None:
    if any(s in category for s in IGNORE_SUBSTR):
        return None
    for bucket, keys in RULES:
        if any(k in category for k in keys):
            # AD vs AB: "软件技术服务" already in AB; plain 技术服务费 → AD
            if bucket == "AD" and any(k in category for k in ["软件", "淘金币", "学生价"]):
                continue
            return bucket
    return None


def load_pivot(path: Path) -> dict[str, float]:
    df = pd.read_excel(path, sheet_name="透视")
    out: dict[str, float] = {}
    for _, row in df.iterrows():
        cat = row.iloc[0]
        if pd.isna(cat):
            continue
        cat = str(cat).strip()
        if cat in ("分类", "总和"):
            continue
        val = row.iloc[1]
        try:
            out[cat] = float(val or 0)
        except (TypeError, ValueError):
            continue
    return out


def aggregate_fees(pivot: dict[str, float]) -> tuple[dict[str, float], dict[str, list[tuple[str, float]]]]:
    totals = defaultdict(float)
    detail: dict[str, list[tuple[str, float]]] = defaultdict(list)
    unmapped: list[tuple[str, float]] = []
    for cat, val in pivot.items():
        b = bucket_for(cat)
        if b is None:
            if any(s in cat for s in IGNORE_SUBSTR):
                continue
            unmapped.append((cat, val))
            continue
        # only take expense-like (negative) into fee columns; credits reduce expense
        amt = -float(val)  # flip sign: expense negative → positive fee
        totals[b] += amt
        detail[b].append((cat, val))
    for k in list(totals):
        totals[k] = round(totals[k], 2)
    detail["_unmapped"] = unmapped
    return dict(totals), detail


def find_整理_files() -> dict[str, Path]:
    found: dict[str, Path] = {}
    for p in RESOURCE_SEP.rglob("*_整理.xlsx"):
        if p.name.startswith("~$"):
            continue
        shop_key = p.parent.name
        if shop_key in SHOP_ROW:
            found[shop_key] = p
    return found


def fill_sheet(ws, row: int, fees: dict[str, float]) -> None:
    """Only overwrite columns that 透视 actually produced (avoid wiping 推广费等外部数)."""
    for key, val in fees.items():
        col = FEE_COLS.get(key)
        if col is None:
            continue
        ws.cell(row, col).value = round(float(val or 0), 2)


def fill_ex_tax(ws, row: int, fees: dict[str, float], rate: float = 1.06) -> None:
    """不含税 sheet: divide fee inputs by 1.06 to match existing template pattern."""
    for key, val in fees.items():
        col = FEE_COLS.get(key)
        if col is None:
            continue
        v = float(val or 0)
        ws.cell(row, col).value = round(v / rate, 2) if v else 0


def write_audit_sheet(wb, audit_rows: list[dict], details: dict[str, dict]) -> None:
    name = "账单透视填入"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name, 0)
    thin = Border(
        left=Side(style="thin", color="CCCCCC"),
        right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC"),
    )
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    headers = [
        "店铺目录",
        "利润表行",
        "利润表店铺",
        "来源文件",
        "X先用后付",
        "Y返点",
        "Z佣金",
        "AA百亿",
        "AB软件",
        "AC其他",
        "AD技术服务",
        "AH推广",
        "AI补单佣金",
        "AJ淘客",
        "AK促销",
        "AL首单",
        "AP保险",
        "AQ返现",
        "AR售后",
        "未映射分类",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(wrap_text=True, horizontal="center")

    for i, row in enumerate(audit_rows, 2):
        vals = [
            row["shop_key"],
            row["row"],
            row["shop_name"],
            row["source"],
            row["fees"].get("X", 0),
            row["fees"].get("Y", 0),
            row["fees"].get("Z", 0),
            row["fees"].get("AA", 0),
            row["fees"].get("AB", 0),
            row["fees"].get("AC", 0),
            row["fees"].get("AD", 0),
            row["fees"].get("AH", 0),
            row["fees"].get("AI", 0),
            row["fees"].get("AJ", 0),
            row["fees"].get("AK", 0),
            row["fees"].get("AL", 0),
            row["fees"].get("AP", 0),
            row["fees"].get("AQ", 0),
            row["fees"].get("AR", 0),
            row["unmapped"],
        ]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(i, c, v)
            cell.border = thin
            if c >= 5 and c <= 19 and isinstance(v, (int, float)):
                cell.number_format = "#,##0.00"

    # detail sheet
    dname = "透视分类明细"
    if dname in wb.sheetnames:
        del wb[dname]
    dws = wb.create_sheet(dname, 1)
    dws.append(["店铺目录", "费用列", "透视分类", "透视净值", "计入金额(取反)"])
    for cell in dws[1]:
        cell.fill = header_fill
        cell.font = header_font
    for shop_key, detail in details.items():
        for bucket, items in detail.items():
            if bucket == "_unmapped":
                for cat, val in items:
                    dws.append([shop_key, "未映射", cat, val, ""])
                continue
            for cat, val in items:
                dws.append([shop_key, bucket, cat, val, round(-val, 2)])

    for ws_ in (ws, dws):
        for col in range(1, ws_.max_column + 1):
            ws_.column_dimensions[get_column_letter(col)].width = 14
        ws_.column_dimensions["A"].width = 16
        ws_.column_dimensions["C"].width = 22
        ws_.column_dimensions["D"].width = 40


def main() -> None:
    if not TEMPLATE.exists():
        raise SystemExit(f"模板不存在: {TEMPLATE}")

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_dir = ROOT / "output" / "管报" / stamp
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / "2026电商利润表-9月-账单透视填入.xlsx"

    shutil.copy2(TEMPLATE, out_path)
    out_path.chmod(0o644)
    wb = load_workbook(out_path)
    ws = wb[SHEET]
    ws_ex = wb[SHEET_EX] if SHEET_EX in wb.sheetnames else None

    files = find_整理_files()
    audit_rows: list[dict] = []
    details: dict[str, dict] = {}

    print(f"找到 {len(files)} 个店铺整理文件")
    for shop_key, path in sorted(files.items(), key=lambda x: SHOP_ROW[x[0]]):
        row = SHOP_ROW[shop_key]
        shop_name = ws.cell(row, 4).value
        pivot = load_pivot(path)
        fees, detail = aggregate_fees(pivot)
        details[shop_key] = detail
        fill_sheet(ws, row, fees)
        if ws_ex is not None:
            fill_ex_tax(ws_ex, row, fees)
        unmapped = "; ".join(f"{c}:{v}" for c, v in detail.get("_unmapped", []))
        audit_rows.append(
            {
                "shop_key": shop_key,
                "row": row,
                "shop_name": shop_name,
                "source": str(path.relative_to(ROOT)),
                "fees": fees,
                "unmapped": unmapped,
            }
        )
        print(f"  row{row} {shop_name} ← {shop_key}")
        for k in ("X", "Y", "Z", "AA", "AB", "AC", "AD", "AH", "AJ", "AK", "AL", "AP", "AQ", "AR"):
            if fees.get(k):
                print(f"    {k}={fees[k]}")
        if unmapped:
            print(f"    未映射: {unmapped}")

    write_audit_sheet(wb, audit_rows, details)
    wb.save(out_path)
    print(f"\n已写出: {out_path}")


if __name__ == "__main__":
    main()
