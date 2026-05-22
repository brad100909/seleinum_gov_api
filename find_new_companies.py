"""
GCIS 新成立公司自動抓取工具
用途：從政府商工行政資料開放平臺找出近期新成立的公司，做為網頁設計開發信名單

資料來源：https://data.gcis.nat.gov.tw
"""

import requests
import time
import sys
import os
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Windows 輸出使用 UTF-8，避免中文亂碼
if sys.platform == "win32":
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")

# ─────────────────────────────────────────
# API 端點設定
# ─────────────────────────────────────────
CHANGE_API   = "https://data.gcis.nat.gov.tw/od/data/api/4347A009-6489-4F19-AC79-78F366BE7976"
DETAIL_API   = "https://data.gcis.nat.gov.tw/od/data/api/5F64D864-61CB-4D0D-8AD9-492047CC1EA6"
BUSINESS_API = "https://data.gcis.nat.gov.tw/od/data/api/236EE382-4942-41A9-BD03-CA0709025E7C"

REQUEST_DELAY = 0.1  # 每次 API 呼叫間隔（秒）
MAX_WORKERS   = 5    # 平行查詢數量（同時最多 5 條連線）


# ─────────────────────────────────────────
# 工具函式
# ─────────────────────────────────────────

def roc_to_ad(roc_str: str) -> str:
    """民國日期 (YYYMMDD) → 西元 (YYYY/MM/DD)"""
    if not roc_str or len(roc_str) < 7:
        return ""
    try:
        year  = int(roc_str[:3]) + 1911
        month = roc_str[3:5]
        day   = roc_str[5:7]
        return f"{year}/{month}/{day}"
    except Exception:
        return roc_str

def ad_to_roc(dt: datetime) -> str:
    """西元日期 → 民國 YYYMMDD"""
    roc_year = dt.year - 1911
    return f"{roc_year:03d}{dt.month:02d}{dt.day:02d}"

def get_changed_companies(date_roc: str) -> list:
    """查詢指定民國日期有異動的所有公司"""
    companies = []
    skip = 0
    page = 1
    while True:
        try:
            if page > 1:
                print(f"  [下載] 第 {page} 頁異動清單（已取得 {skip} 筆）...")
            r = requests.get(
                CHANGE_API,
                params={
                    "$format": "json",
                    "$filter": f"Change_Of_Approval_Data eq '{date_roc}'",
                    "$skip":   skip,
                    "$top":    1000,
                },
                timeout=20,
            )
            if r.status_code != 200:
                print(f"  [警告] 伺服器回傳 {r.status_code}，停止下載")
                break
            data = r.json()
            if not data:
                break
            companies.extend(data)
            if len(data) < 1000:
                break
            skip += 1000
            page += 1
            time.sleep(REQUEST_DELAY)
        except Exception as e:
            print(f"  [警告] 下載失敗（第 {page} 頁）: {e}")
            break
    return companies


def get_company_detail(business_no: str) -> dict | None:
    """取得單一公司的詳細資料（應用一）"""
    try:
        r = requests.get(
            DETAIL_API,
            params={
                "$format": "json",
                "$filter": f"Business_Accounting_NO eq '{business_no}'",
                "$top":    1,
            },
            timeout=15,
        )
        if r.status_code != 200:
            return None
        raw = r.json()
        # 格式可能是 list 或 {"value": [...], "Count": N}
        if isinstance(raw, list) and raw:
            return raw[0]
        if isinstance(raw, dict) and raw.get("value"):
            return raw["value"][0]
    except Exception as e:
        print(f"  [警告] 查詢 {business_no} 詳細資料失敗: {e}")
    return None


def get_business_items(business_no: str) -> str:
    """取得公司營業項目（最多 5 項）"""
    try:
        r = requests.get(
            BUSINESS_API,
            params={
                "$format": "json",
                "$filter": f"Business_Accounting_NO eq '{business_no}'",
                "$top":    1,
            },
            timeout=15,
        )
        if r.status_code != 200:
            return ""
        raw = r.json()
        record = None
        if isinstance(raw, list) and raw:
            record = raw[0]
        elif isinstance(raw, dict) and raw.get("value"):
            record = raw["value"][0]

        if record:
            items = record.get("Cmp_Business", [])
            descs = [item.get("Business_Item_Desc", "") for item in items[:5]]
            return "、".join(d for d in descs if d)
    except Exception:
        pass
    return ""


# ─────────────────────────────────────────
# 主要邏輯
# ─────────────────────────────────────────

def check_one_company(no: str, cutoff_dt: datetime) -> dict | None:
    """查單一公司詳細資料並判斷是否為新公司（供平行呼叫用）"""
    time.sleep(REQUEST_DELAY)
    detail = get_company_detail(no)
    if not detail:
        return None

    setup_date  = detail.get("Company_Setup_Date", "")
    status_desc = detail.get("Company_Status_Desc") or ""

    if "核准設立" not in status_desc:
        return None

    try:
        setup_dt = datetime(
            int(setup_date[:3]) + 1911,
            int(setup_date[3:5]),
            int(setup_date[5:7]),
        )
        if setup_dt < cutoff_dt:
            return None
    except Exception:
        return None

    # 通過篩選，再取營業項目
    time.sleep(REQUEST_DELAY)
    biz_items = get_business_items(no)

    return {
        "統一編號":     no,
        "公司名稱":     detail.get("Company_Name", ""),
        "公司狀態":     status_desc,
        "負責人":       detail.get("Responsible_Name", ""),
        "設立日期":     roc_to_ad(setup_date),
        "設立日期民國": setup_date,
        "登記地址":     detail.get("Company_Location", ""),
        "資本額":       detail.get("Capital_Stock_Amount", ""),
        "登記機關":     detail.get("Register_Organization_Desc", ""),
        "主要營業項目": biz_items,
        "網站":         "",
        "聯絡信箱":     "",
        "備註":         "",
    }


def fetch_new_companies(days_back: int = 7, new_within: int = 90) -> list:
    """
    抓取近期新成立的公司清單（平行查詢加速）

    參數
    ----
    days_back  : 往回查幾天的「異動記錄」（預設 7 天）
    new_within : 設立日期在幾天內算「新公司」（預設 90 天）
    """
    today     = datetime.today()
    results   = []
    seen_nos  = set()
    cutoff_dt = today - timedelta(days=new_within)
    lock      = threading.Lock()  # 保護 results 和 seen_nos 的寫入

    for d in range(1, days_back + 1):
        target_dt  = today - timedelta(days=d)
        target_roc = ad_to_roc(target_dt)
        target_ad  = target_dt.strftime("%Y/%m/%d")

        print(f"\n{'='*50}")
        print(f"  第 {d}/{days_back} 天：{target_ad}")
        print(f"{'='*50}")
        print(f"  [步驟 1/3] 連接政府資料庫，下載當日異動公司清單...")
        changed = get_changed_companies(target_roc)

        if not changed:
            print(f"  --> 此日期無資料（假日或資料尚未上線），跳過")
            continue

        # 去除已查過的統編
        unique_nos = [
            c["Business_Accounting_NO"]
            for c in changed
            if c.get("Business_Accounting_NO") and c["Business_Accounting_NO"] not in seen_nos
        ]
        total = len(unique_nos)
        print(f"  --> 下載完成，共 {total} 筆異動紀錄")
        print(f"  [步驟 2/3] 逐一查詢每家公司的設立日期，篩選近期新公司...")
        print(f"             （使用 {MAX_WORKERS} 條平行連線，速度較快）")

        done_count = 0

        def on_done(future):
            nonlocal done_count
            done_count += 1
            rec = future.result()
            with lock:
                if done_count % 10 == 0 or done_count == total:
                    bar_len = 30
                    filled  = int(bar_len * done_count / total)
                    bar     = "#" * filled + "-" * (bar_len - filled)
                    pct     = int(100 * done_count / total)
                    print(f"  [{bar}] {pct}% ({done_count}/{total})  找到新公司: {len(results)} 家", end="\r")
                if rec:
                    no = rec["統一編號"]
                    if no not in seen_nos:
                        seen_nos.add(no)
                        results.append(rec)
                        print(f"\n  [發現新公司] {rec['公司名稱']}")
                        print(f"               設立日期：{rec['設立日期']}  地址：{rec['登記地址'][:20]}...")

        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
            futures = {pool.submit(check_one_company, no, cutoff_dt): no for no in unique_nos}
            for future in as_completed(futures):
                on_done(future)

        print(f"\n  --> 篩選完成！{target_ad} 共找到符合條件的新公司（累計 {len(results)} 家）")

    return results


# ─────────────────────────────────────────
# Excel 匯出
# ─────────────────────────────────────────

def export_to_excel(data: list, filename: str) -> str:
    """將結果匯出成 Excel 檔案"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "新成立公司名單"

    if not data:
        ws.append(["查無資料"])
        wb.save(filename)
        return filename

    # ── 標題行樣式
    headers = list(data[0].keys())
    header_fill = PatternFill(fill_type="solid", fgColor="2E4057")
    header_font = Font(name="微軟正黑體", bold=True, color="FFFFFF", size=11)
    center      = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left        = Alignment(horizontal="left",   vertical="center", wrap_text=True)

    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"),  bottom=Side(style="thin"),
    )

    ws.append(headers)
    for col_idx, cell in enumerate(ws[1], 1):
        cell.fill      = header_fill
        cell.font      = header_font
        cell.alignment = center
        cell.border    = thin_border

    # ── 資料行
    row_fills = [
        PatternFill(fill_type="solid", fgColor="FFFFFF"),
        PatternFill(fill_type="solid", fgColor="F0F4FF"),
    ]
    data_font = Font(name="微軟正黑體", size=10)

    for row_idx, record in enumerate(data, 2):
        ws.append(list(record.values()))
        fill = row_fills[row_idx % 2]
        for cell in ws[row_idx]:
            cell.fill      = fill
            cell.font      = data_font
            cell.border    = thin_border
            cell.alignment = left

    # ── 欄寬自適應
    col_widths = {
        "A": 12,  # 統一編號
        "B": 28,  # 公司名稱
        "C": 10,  # 公司狀態
        "D": 10,  # 負責人
        "E": 13,  # 設立日期
        "F": 12,  # 設立日期民國
        "G": 40,  # 登記地址
        "H": 14,  # 資本額
        "I": 12,  # 登記機關
        "J": 45,  # 主要營業項目
        "K": 30,  # 網站
        "L": 30,  # 聯絡信箱
        "M": 20,  # 備註
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"

    # ── 說明工作表
    ws2           = wb.create_sheet("使用說明")
    ws2["A1"]     = "📋 欄位說明"
    ws2["A1"].font = Font(name="微軟正黑體", bold=True, size=14)

    notes = [
        ("統一編號",     "公司統一編號（可至 GCIS 進一步查詢）"),
        ("公司名稱",     "登記公司名稱"),
        ("公司狀態",     "核准設立＝有效營業中"),
        ("負責人",       "公司負責人姓名"),
        ("設立日期",     "公司正式設立的西元日期"),
        ("登記地址",     "公司登記地址（可寄實體信或 Google 搜尋聯絡方式）"),
        ("資本額",       "資本總額（新台幣元）"),
        ("登記機關",     "管轄的商業司/縣市政府"),
        ("主要營業項目", "登記的業務類型（最多 5 項）"),
        ("網站",         "【預留】請手動填入或搜尋後補上"),
        ("聯絡信箱",     "【預留】請透過 Google / Facebook 查詢後補上"),
        ("備註",         "自由填寫（如：已聯絡、已回覆等）"),
    ]
    for i, (col, desc) in enumerate(notes, 3):
        ws2.cell(row=i, column=1, value=col).font   = Font(name="微軟正黑體", bold=True)
        ws2.cell(row=i, column=2, value=desc).font  = Font(name="微軟正黑體")
        ws2.column_dimensions["A"].width = 18
        ws2.column_dimensions["B"].width = 60

    ws2["A15"] = "⚠️  注意事項"
    ws2["A15"].font = Font(name="微軟正黑體", bold=True, size=12)
    notes2 = [
        "政府登記資料不含電子郵件，需自行透過 Google / Facebook / Instagram 查詢聯絡方式。",
        "「設立日期 == 最後異動日期」代表公司剛成立且尚未有其他異動，是最新的潛在客戶。",
        "主要營業項目可幫助判斷是否需要網站（如：零售業、餐飲業、服務業機率較高）。",
        "建議優先鎖定：資本額 50 萬~500 萬、服務業/零售業/餐飲業類型的新公司。",
    ]
    for i, note in enumerate(notes2, 17):
        ws2.cell(row=i, column=1, value=f"• {note}").font = Font(name="微軟正黑體", color="C00000")
        ws2.merge_cells(f"A{i}:D{i}")

    wb.save(filename)
    return filename


# ─────────────────────────────────────────
# 程式入口
# ─────────────────────────────────────────

if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="從 GCIS 抓取新成立公司名單，做為網頁設計開發信名單"
    )
    parser.add_argument(
        "--days",
        type=int,
        default=7,
        help="往回查幾天的異動記錄（預設 7 天）",
    )
    parser.add_argument(
        "--new-within",
        type=int,
        default=90,
        dest="new_within",
        help="設立日期在幾天內算新公司（預設 90 天）",
    )
    parser.add_argument(
        "--output",
        type=str,
        default="",
        help="輸出檔案名稱（預設自動產生）",
    )
    args = parser.parse_args()

    today_str = datetime.today().strftime("%Y%m%d")
    if not args.output:
        args.output = f"新成立公司_{today_str}_近{args.days}天.xlsx"

    new_within = args.new_within

    print("=" * 55)
    print("  GCIS 新成立公司抓取工具")
    print(f"  查詢異動記錄：近 {args.days} 天（從昨天往前）")
    print(f"  新公司定義：設立日期在 {new_within} 天內")
    print(f"  輸出檔案：{args.output}")
    print("=" * 55)
    print("  程式啟動中，正在連線政府資料庫...")
    print("=" * 55)

    start_time = datetime.now()

    data = fetch_new_companies(
        days_back=args.days,
        new_within=new_within,
    )

    elapsed = int((datetime.now() - start_time).total_seconds())
    mins, secs = divmod(elapsed, 60)

    print(f"\n{'='*55}")
    print(f"  所有日期查詢完畢！")
    print(f"  共花費：{mins} 分 {secs} 秒")
    print(f"  總計找到：{len(data)} 家近期新成立公司")
    print(f"{'='*55}")

    if data:
        output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), args.output)
        print(f"\n  [步驟 3/3] 正在整理資料並產生 Excel 報表...")
        export_to_excel(data, output_path)
        print(f"\n  ========================")
        print(f"  完成！檔案已儲存至：")
        print(f"  {output_path}")
        print(f"  ========================")
        print(f"\n  下一步：開啟 Excel，針對各公司搜尋聯絡方式（Google / Facebook）")
    else:
        print("\n  查無符合條件的公司。")
        print("  建議嘗試：python find_new_companies.py --days 14 --new-within 180")
