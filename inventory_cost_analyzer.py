from pathlib import Path
from datetime import datetime
import pandas as pd
import traceback
import sys
import os

ROOT=Path(__file__).resolve().parent
SOURCE=ROOT/"貨品表_2_完整測試版-v2.xlsx"

def run(source_path=None):
    source=Path(source_path) if source_path else Path(os.environ.get("INVENTORY_INPUT_FILE",SOURCE))
    if not source.is_absolute(): source=ROOT/source
    if not source.exists(): raise FileNotFoundError(f"找不到資料檔：{source.name}")
    workbook=pd.ExcelFile(source)
    sheets=set(workbook.sheet_names)
    required_sheets=["食材資料","進貨資料表","盤點資料表","POS銷售資料"]
    missing_sheets=[name for name in required_sheets if name not in sheets]
    if missing_sheets:
        raise ValueError(f"缺少必要工作表：{', '.join(missing_sheets)}")
    master=pd.read_excel(workbook,sheet_name="食材資料")
    purchase=pd.read_excel(workbook,sheet_name="進貨資料表")
    inventory=pd.read_excel(workbook,sheet_name="盤點資料表")
    raw=pd.read_excel(workbook,sheet_name="POS銷售資料",header=1)
    mapping_fallback=False
    if "POS商品對應表" in sheets:
        mapping_sheet="POS商品對應表"
    elif "BOM 配方表" in sheets:
        mapping_sheet="BOM 配方表"
        mapping_fallback=True
    else:
        raise ValueError(
            "缺少 POS 商品對應資料：請提供「POS商品對應表」，或提供含 POS品號、ERP品號、每份標準用量欄位的「BOM 配方表」。"
            "沒有此對應資料時無法計算 POS 食材耗用量與正確庫存差異，已停止分析以避免產生誤導結果。"
        )
    mapping=pd.read_excel(workbook,sheet_name=mapping_sheet)
    workbook.close()
    for sheet,df,cols in [
        ("食材資料",master,["ERP品號","品名","單位成本","換算倍率"]),
        ("進貨資料表",purchase,["品號","收貨數"]),
        ("盤點資料表",inventory,["品號","盤點日期","庫存數量"]),
        (mapping_sheet,mapping,["POS品號","ERP品號","每份標準用量"])]:
        missing=[c for c in cols if c not in df.columns]
        if missing: raise ValueError(f"{sheet} 缺少欄位：{', '.join(missing)}")
    if len(raw.columns)<7: raise ValueError("POS銷售資料欄位不足，請確認匯出格式。")
    sales=raw.iloc[1:,[0,2,6]].copy()
    sales.columns=["POS品號","POS品名","銷售數量"]
    sales=sales[sales["POS品號"].notna()]
    for df,col in [(master,"ERP品號"),(purchase,"品號"),(inventory,"品號"),(mapping,"ERP品號"),(mapping,"POS品號"),(sales,"POS品號")]:
        df[col]=df[col].astype("string").str.strip().str.replace(r"\.0$","",regex=True)
    for df,col in [(master,"單位成本"),(master,"換算倍率"),(purchase,"收貨數"),(inventory,"庫存數量"),(mapping,"每份標準用量"),(sales,"銷售數量")]:
        df[col]=pd.to_numeric(df[col],errors="coerce")
        if df[col].isna().any(): raise ValueError(f"欄位「{col}」含空白或非數字資料，請修正後再執行。")
    inventory["盤點日期"]=pd.to_datetime(inventory["盤點日期"],errors="coerce")
    if inventory["盤點日期"].isna().any(): raise ValueError("盤點日期有無法辨識的格式。")
    dates=sorted(inventory["盤點日期"].dt.normalize().unique())
    if len(dates)<2: raise ValueError("至少需要兩個盤點日期。")
    opening_date,closing_date=dates[-2],dates[-1]
    # 有進貨日期時依期間篩選；無日期欄位時視為已篩好的期間資料。
    date_col=next((c for c in ["進貨日期","收貨日期"] if c in purchase.columns),None)
    if date_col:
        purchase[date_col]=pd.to_datetime(purchase[date_col],errors="coerce")
        if purchase[date_col].isna().any(): raise ValueError(f"{date_col} 含無法辨識的日期。")
        purchase=purchase[(purchase[date_col]>opening_date)&(purchase[date_col]<=closing_date)]
    purchase=purchase.merge(master[["ERP品號","換算倍率"]],left_on="品號",right_on="ERP品號",how="left")
    purchase["進貨量"]=purchase["收貨數"]*purchase["換算倍率"]
    p_sum=purchase.groupby("品號")["進貨量"].sum()
    sm=sales.merge(mapping[["POS品號","ERP品號","每份標準用量"]],on="POS品號",how="left")
    unmapped=sm[sm["ERP品號"].isna()][["POS品號","POS品名"]].drop_duplicates()
    sm["耗用量"]=sm["銷售數量"]*sm["每份標準用量"]
    s_sum=sm.dropna(subset=["ERP品號"]).groupby("ERP品號")["耗用量"].sum()
    opening=inventory[inventory["盤點日期"].dt.normalize()==opening_date].groupby("品號")["庫存數量"].sum()
    closing=inventory[inventory["盤點日期"].dt.normalize()==closing_date].groupby("品號")["庫存數量"].sum()
    report=master[["ERP品號","品名","單位成本"]].drop_duplicates("ERP品號").set_index("ERP品號")
    report["期初庫存"]=opening; report["進貨量"]=p_sum; report["耗用量"]=s_sum; report["期末盤點"]=closing
    for c in ["期初庫存","進貨量","耗用量","期末盤點"]: report[c]=report[c].fillna(0)
    report["理論庫存"]=report["期初庫存"]+report["進貨量"]-report["耗用量"]
    report["差異量"]=report["期末盤點"]-report["理論庫存"]
    report["差異成本"]=report["差異量"]*report["單位成本"]
    report["差異狀態"]=report["差異量"].map(lambda n:"短少" if n<0 else ("溢餘" if n>0 else "相符"))
    report=report.reset_index()[["ERP品號","品名","期初庫存","進貨量","耗用量","理論庫存","期末盤點","差異量","單位成本","差異成本","差異狀態"]]
    summary=pd.DataFrame({"項目":["期初盤點日","期末盤點日","品項數","短少品項","溢餘品項","差異成本淨額","絕對差異成本"],
      "結果":[pd.Timestamp(opening_date).date(),pd.Timestamp(closing_date).date(),len(report),int((report["差異量"]<0).sum()),int((report["差異量"]>0).sum()),report["差異成本"].sum(),report["差異成本"].abs().sum()]})
    missing_cost=report[report["單位成本"].isna()][["ERP品號","品名"]]
    exceptions=pd.concat([
      pd.DataFrame({"類型":"POS品號未對應","代碼":unmapped["POS品號"],"說明":unmapped["POS品名"]}),
      pd.DataFrame({"類型":"食材缺少單位成本","代碼":missing_cost["ERP品號"],"說明":missing_cost["品名"]}),
      pd.DataFrame({"類型":"進貨品號未對應","代碼":purchase.loc[~purchase["品號"].isin(master["ERP品號"]),"品號"].drop_duplicates(),"說明":"請檢查食材主檔"})
    ],ignore_index=True)
    if mapping_fallback:
        exceptions=pd.concat([
          exceptions,
          pd.DataFrame([{"類型":"POS商品對應表缺失，已使用BOM配方表","代碼":mapping_sheet,"說明":"POS耗用量依此分頁的 POS品號、ERP品號、每份標準用量計算；請確認配方對應完整。"}])
        ],ignore_index=True)
    output=source.parent/f"庫存差異分析報表_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    with pd.ExcelWriter(output,engine="openpyxl") as writer:
        summary.to_excel(writer,index=False,sheet_name="分析摘要")
        report.to_excel(writer,index=False,sheet_name="品項差異明細")
        exceptions.to_excel(writer,index=False,sheet_name="待修正資料")
        for ws in writer.book.worksheets:
            ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
            for cells in ws.columns:
                ws.column_dimensions[cells[0].column_letter].width=min(max(max(len(str(c.value or "")) for c in cells)+2,12),36)
    return output

if __name__=="__main__":
    try: print(f"完成：{run(sys.argv[1] if len(sys.argv)>1 else None)}")
    except Exception as exc:
        print(f"分析未完成：{exc}"); traceback.print_exc(); sys.exit(1)
