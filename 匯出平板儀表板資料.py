# /// script
# requires-python = ">=3.10"
# dependencies = ["pandas", "openpyxl"]
# ///
"""把 Downloads 最新的載具清單整理成「平板上網儀表板」（claude.ai 網頁版）要用的 CSV。

用法：uv run 匯出平板儀表板資料.py
輸出：C:\\Users\\user\\Downloads\\平板上網_儀表板資料.csv
規則與 tablet_dashboard.py / check_offline_tablets.py 相同（排除報廢機、Surface GO 對照參考檔）。
"""
import glob
import os
from datetime import datetime

import pandas as pd

DOWNLOADS = r"C:\Users\user\Downloads"
SURFACE_REF = os.path.join(DOWNLOADS, "113學年度surfacego名稱與機碼.xlsx")
OUT = os.path.join(DOWNLOADS, "平板上網_儀表板資料.csv")
EXCLUDE_SERIALS = {"0B33RTH222333F"}  # 報廢機
IPAD_CART_LOC = {
    "A": "印刷室", "B": "探究教室", "C": "圖書館", "D": "會卿三樓",
    "E": "誠意樓二樓導師室", "F": "多功能教室A", "G": "設備組",
}

files = glob.glob(os.path.join(DOWNLOADS, "*_載具清單_*.xlsx"))
path = max(files, key=os.path.getmtime)
df = pd.read_excel(path)
df["serialNumber"] = df["serialNumber"].astype(str).str.strip()
df = df[~df["serialNumber"].isin(EXCLUDE_SERIALS)].copy()
df["dt"] = pd.to_datetime(df["最後連線"], errors="coerce")

ref = pd.read_excel(SURFACE_REF, usecols=["學校平板編號末三碼", "機器編碼全部", "位置"])
ref = ref.rename(columns={"機器編碼全部": "serialNumber", "學校平板編號末三碼": "編號"})
ref["serialNumber"] = ref["serialNumber"].astype(str).str.strip()
df = df.merge(ref, on="serialNumber", how="left")

now = datetime.now()
ios = df["作業系統"].astype(str).str.contains("iOS", case=False)
car = df["載具名稱"].astype(str).str[0]
df["類型"] = ios.map({True: "iPad", False: "Surface GO"})
df["群組"] = (car + "車（" + car.map(IPAD_CART_LOC).fillna("未知") + "）").where(ios, df["位置"].fillna("未對照"))
num = pd.to_numeric(df["編號"], errors="coerce")
df["載具"] = df["載具名稱"].astype(str).str.split("-").str[0].where(ios, "SG-" + num.map(lambda n: "" if pd.isna(n) else f"{int(n):03d}"))
df["最後連線日"] = df["dt"].dt.strftime("%Y-%m-%d")
df["本月上網"] = (df["dt"].dt.to_period("M") == now.strftime("%Y-%m")).map({True: "是", False: "否"})
df["未連線天數"] = (now - df["dt"]).dt.days

out = df[["類型", "群組", "載具", "serialNumber", "最後連線日", "本月上網", "未連線天數"]]
out = out.sort_values(["類型", "群組", "載具"])
out.to_csv(OUT, index=False, encoding="utf-8")
print("來源：", os.path.basename(path))
print("輸出：", OUT, len(out), "列")
print(out.groupby("類型")["本月上網"].value_counts().to_string())
