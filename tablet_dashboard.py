# /// script
# requires-python = ">=3.10"
# dependencies = ["pandas", "openpyxl", "rich"]
# ///
"""平板上網儀表板（給 herdr pane 用）

用法：
  uv run tablet_dashboard.py --view summary   # 總覽：上網率、各車 iPad、Surface 位置
  uv run tablet_dashboard.py --view ipad      # 當月未上網 iPad 清單（依車號）
  uv run tablet_dashboard.py --view surface   # 當月未上網 Surface GO 清單（依位置）
  加 --once 只顯示一次；預設每 60 秒自動重讀 Downloads 最新的載具清單。
"""
import argparse
import glob
import os
import re
import time
from datetime import datetime

import pandas as pd
from rich.console import Console, Group
from rich.live import Live
from rich.panel import Panel
from rich.table import Table
from rich.text import Text

DOWNLOADS = r"C:\Users\user\Downloads"
SURFACE_REF = os.path.join(DOWNLOADS, "113學年度surfacego名稱與機碼.xlsx")
EXCLUDE_SERIALS = {"0B33RTH222333F"}  # 報廢機，與 check_offline_tablets.py 一致
IPAD_CART_LOC = {
    "A": "印刷室", "B": "探究教室", "C": "圖書館", "D": "會卿三樓",
    "E": "誠意樓二樓導師室", "F": "多功能教室A", "G": "設備組",
}


def natural_key(s):
    return [int(p) if p.isdigit() else p.lower() for p in re.split(r"(\d+)", str(s))]


def load():
    files = glob.glob(os.path.join(DOWNLOADS, "*_載具清單_*.xlsx"))
    if not files:
        return None
    path = max(files, key=os.path.getmtime)
    df = pd.read_excel(path)
    df["serialNumber"] = df["serialNumber"].astype(str).str.strip()
    df = df[~df["serialNumber"].isin(EXCLUDE_SERIALS)].copy()
    df["dt"] = pd.to_datetime(df["最後連線"], errors="coerce")
    now = datetime.now()
    df["本月上網"] = df["dt"].dt.to_period("M") == now.strftime("%Y-%m")
    df["天數"] = (now - df["dt"]).dt.days
    df["iOS"] = df["作業系統"].astype(str).str.contains("iOS", case=False)
    df["車號"] = df["載具名稱"].astype(str).str[0].where(df["iOS"])
    if os.path.exists(SURFACE_REF):
        ref = pd.read_excel(SURFACE_REF, usecols=["學校平板編號末三碼", "機器編碼全部", "位置"])
        ref = ref.rename(columns={"機器編碼全部": "serialNumber", "學校平板編號末三碼": "編號"})
        ref["serialNumber"] = ref["serialNumber"].astype(str).str.strip()
        df = df.merge(ref, on="serialNumber", how="left")
    else:
        df["編號"], df["位置"] = None, None
    return path, os.path.getmtime(path), df


def bar(ok, total, width=24):
    pct = ok / total if total else 0
    n = round(pct * width)
    color = "green" if pct >= 0.9 else "yellow" if pct >= 0.7 else "red"
    t = Text("█" * n, style=color)
    t.append("░" * (width - n), style="grey37")
    t.append(f" {ok}/{total} {pct:5.1%}", style=f"bold {color}")
    return t


def last_seen(row):
    if pd.isna(row["dt"]):
        return Text("從未連線", style="bold red")
    d = int(row["天數"])
    style = "red" if d > 30 else "yellow"
    return Text(f"{row['dt']:%m/%d}（{d}天）", style=style)


def header(path, mtime, df):
    total, ok = len(df), int(df["本月上網"].sum())
    t = Text()
    t.append("平板上網儀表板  ", style="bold cyan")
    t.append(f"資料 {datetime.fromtimestamp(mtime):%m/%d %H:%M}  ", style="grey70")
    t.append(f"更新：{datetime.now():%H:%M:%S}", style="grey50")
    return Group(t, bar(ok, total, max(10, min(40, Console().width - 16))))


def view_summary(df):
    w = Console().width
    narrow = w < 70   # 筆電上三格並排時，拿掉次要欄位
    pct_w = 16        # 「 299/306 97.7%」文字長度
    os_t = Table(title="依作業系統（本月上網）", expand=True, title_style="bold")
    os_t.add_column("系統", no_wrap=True); os_t.add_column("上網率", no_wrap=True)
    if not narrow:
        os_t.add_column("7 日內", justify="right"); os_t.add_column("從未", justify="right")
    bw = max(4, min(24, w - (9 + 7 + pct_w) - (0 if narrow else 16)))
    for name, g in df.groupby("作業系統"):
        row = [str(name), bar(int(g["本月上網"].sum()), len(g), bw)]
        if not narrow:
            row += [str(int((g["天數"] <= 7).sum())), str(int(g["dt"].isna().sum()))]
        os_t.add_row(*row)

    cart = Table(title="iPad 各車", expand=True, title_style="bold")
    cart.add_column("車", no_wrap=True)
    if not narrow:
        cart.add_column("位置", no_wrap=True)
    cart.add_column("本月上網", no_wrap=True)
    cw = max(4, min(16, w - (5 + 7 + pct_w) - (0 if narrow else 20)))
    ip = df[df["iOS"]]
    for c, g in sorted(ip.groupby("車號"), key=lambda x: x[0]):
        row = [f"{c} 車"] + ([] if narrow else [IPAD_CART_LOC.get(c, "未知")])
        cart.add_row(*row, bar(int(g["本月上網"].sum()), len(g), cw))

    loc = Table(title="Surface GO 各位置", expand=True, title_style="bold")
    loc.add_column("位置", no_wrap=True); loc.add_column("本月上網", no_wrap=True)
    lw = max(4, min(16, w - (13 + 7 + pct_w)))
    sg = df[df["位置"].notna()]
    for l, g in sorted(sg.groupby("位置"), key=lambda x: natural_key(x[0])):
        loc.add_row(str(l), bar(int(g["本月上網"].sum()), len(g), lw))
    return Group(os_t, cart, loc)


def view_ipad(df):
    off = df[df["iOS"] & ~df["本月上網"]]
    off = off.iloc[sorted(range(len(off)), key=lambda i: natural_key(off["載具名稱"].iloc[i]))]
    t = Table(title=f"當月未上網 iPad：{len(off)} 台", expand=True, title_style="bold red")
    t.add_column("載具", no_wrap=True); t.add_column("位置", no_wrap=True)
    t.add_column("最後連線", no_wrap=True)
    for _, r in off.iterrows():
        t.add_row(str(r["載具名稱"]).replace("-SHSH", ""), IPAD_CART_LOC.get(r["車號"], "未知"),
                  last_seen(r))
    return t


def view_surface(df):
    off = df[df["位置"].notna() & ~df["本月上網"]].copy()
    off["編號n"] = pd.to_numeric(off["編號"], errors="coerce")
    off = off.sort_values(["位置", "編號n"])
    t = Table(title=f"當月未上網 Surface GO：{len(off)} 台", expand=True, title_style="bold red")
    t.add_column("位置", no_wrap=True); t.add_column("編號", justify="right", no_wrap=True)
    t.add_column("最後連線", no_wrap=True)
    for _, r in off.iterrows():
        n = "" if pd.isna(r["編號n"]) else str(int(r["編號n"]))
        t.add_row(str(r["位置"]), n, last_seen(r))
    other = df[~df["iOS"] & df["位置"].isna() & ~df["本月上網"]]
    if len(other):
        t.caption = f"另有 {len(other)} 台 Windows 未對照到 Surface 參考檔"
    return t


VIEWS = {"summary": view_summary, "ipad": view_ipad, "surface": view_surface}


def render(view):
    data = load()
    if data is None:
        return Panel("找不到 Downloads\\*_載具清單_*.xlsx", style="red")
    path, mtime, df = data
    return Group(header(path, mtime, df), VIEWS[view](df))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--view", choices=VIEWS, default="summary")
    ap.add_argument("--interval", type=int, default=60)
    ap.add_argument("--once", action="store_true")
    a = ap.parse_args()
    console = Console()
    if a.once:
        console.print(render(a.view))
        return
    with Live(render(a.view), console=console, screen=True, auto_refresh=False) as live:
        while True:
            time.sleep(a.interval)
            try:
                live.update(render(a.view), refresh=True)
            except Exception as e:  # 檔案下載中途可能讀不到
                live.update(Panel(f"讀取失敗，稍後重試：{e}", style="yellow"), refresh=True)


if __name__ == "__main__":
    main()
