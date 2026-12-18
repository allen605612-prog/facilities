# /// script
# requires-python = ">=3.10"
# dependencies = ["pandas", "openpyxl"]
# ///
"""把平板上網儀表板的內容輸出成 Excel（總覽／各車與位置／未上網清單三個工作表）。

先跑 匯出平板儀表板資料.py 產生 CSV，再跑這支：
  uv run 匯出平板儀表板Excel.py
輸出：C:\\Users\\user\\Downloads\\YYYYMMDD_平板上網儀表板.xlsx
"""
import os
from datetime import datetime

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

DOWNLOADS = r"C:\Users\user\Downloads"
SRC = os.path.join(DOWNLOADS, "平板上網_儀表板資料.csv")
OUT = os.path.join(DOWNLOADS, datetime.now().strftime("%Y%m%d") + "_平板上網儀表板.xlsx")
LIMIT = 70  # 上網率低於此值標紅（與網頁儀表板一致）

df = pd.read_csv(SRC, dtype={"serialNumber": str})
df["ok"] = df["本月上網"].eq("是")


def stat(g):
    n, ok = len(g), int(g["ok"].sum())
    return pd.Series({"總數": n, "已上網": ok, "未上網": n - ok, "上網率(%)": round(ok / n * 100, 1) if n else 0})


by_type = pd.concat([
    stat(df).to_frame("全部").T,
    df.groupby("類型").apply(stat, include_groups=False).reindex(["iPad", "Surface GO"]),
]).rename_axis("類型").reset_index()
by_group = df.groupby(["類型", "群組"]).apply(stat, include_groups=False).reset_index()
by_group = by_group.sort_values(["類型", "群組"]).reset_index(drop=True)
off = df[~df["ok"]].copy()
off["未連線天數"] = pd.to_numeric(off["未連線天數"], errors="coerce")
off["類型"] = pd.Categorical(off["類型"], ["iPad", "Surface GO"], ordered=True)
off = off.sort_values(["類型", "未連線天數", "載具"], ascending=[True, False, True], na_position="first")
off["最後連線日"] = off["最後連線日"].fillna("從未連線")
off = off[["載具", "類型", "群組", "最後連線日", "未連線天數", "serialNumber"]].rename(
    columns={"載具": "編號", "群組": "位置", "最後連線日": "最後連線", "serialNumber": "序號"})
for c in ["總數", "已上網", "未上網"]:
    by_type[c] = by_type[c].astype(int)
    by_group[c] = by_group[c].astype(int)

thin = Side(style="thin", color="BBBBBB")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
head_fill = PatternFill("solid", fgColor="DDEBF7")
red = Font(color="C00000", bold=True)

with pd.ExcelWriter(OUT, engine="openpyxl") as xw:
    sheets = {"總覽": by_type, "各車與位置": by_group, "未上網清單": off}
    for name, data in sheets.items():
        data.to_excel(xw, sheet_name=name, index=False, startrow=2)
        ws = xw.sheets[name]
        ws["A1"] = f"平板上網儀表板－{name}（資料日期 {datetime.now():%Y/%m/%d}）"
        ws["A1"].font = Font(size=14, bold=True)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=data.shape[1])
        for col_idx, col in enumerate(data.columns, 1):
            width = max([len(str(col))] + [len(str(v)) for v in data[col]]) * 1.6 + 2
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width, 8), 28)
        for row in ws.iter_rows(min_row=3, max_row=3 + len(data), max_col=data.shape[1]):
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if cell.row == 3:
                    cell.font = Font(bold=True)
                    cell.fill = head_fill
        # 標紅：上網率低於門檻、未連線超過 30 天
        for col_name, rule in [("上網率(%)", lambda v: v < LIMIT), ("未連線天數", lambda v: pd.isna(v) or v > 30)]:
            if col_name in data.columns:
                ci = list(data.columns).index(col_name) + 1
                for r in range(4, 4 + len(data)):
                    v = ws.cell(r, ci).value
                    if rule(v if v is not None else float("nan")):
                        ws.cell(r, ci).font = red
        ws.freeze_panes = "A4"
        ws.print_title_rows = "3:3"
        ws.page_setup.orientation = "portrait"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_options.horizontalCentered = True

print("輸出：", OUT)
print(by_type.to_string(index=False))
print("未上網清單：", len(off), "台")
