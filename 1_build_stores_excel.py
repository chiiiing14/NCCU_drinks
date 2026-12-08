import pandas as pd
import json
from datetime import datetime

SOURCE_MENU_FILE = "手搖飲菜單價目表_五十嵐_得正_清心福全_龍角.xlsx"
OUTPUT_STORES_FILE = "stores.xlsx"

# 政大周邊四家連鎖門市真實基本資訊（搭配菜單 Excel 中的 4 個品牌）
NCCU_BRAND_META = {
    "五十嵐": {
        "store_id": "nccu_50lan",
        "name": "50嵐 政大店",
        "address": "台北市文山區指南路二段64號",
        "latitude": 24.9881,
        "longitude": 121.5753,
        "rating": 4.3,
        "review_count": 420,
        "category": "奶茶",
        "google_maps_url": "https://maps.google.com/?q=50嵐+政大店"
    },
    "得正": {
        "store_id": "nccu_dejeng",
        "name": "得正#政大計畫",
        "address": "台北市文山區指南路二段43號",
        "latitude": 24.9886,
        "longitude": 121.5748,
        "rating": 4.6,
        "review_count": 185,
        "category": "特調",
        "google_maps_url": "https://maps.google.com/?q=得正+政大計畫"
    },
    "清心福全": {
        "store_id": "nccu_chingshin",
        "name": "清心福全 政大店",
        "address": "台北市文山區指南路二段99號",
        "latitude": 24.9877,
        "longitude": 121.5758,
        "rating": 4.1,
        "review_count": 230,
        "category": "果茶",
        "google_maps_url": "https://maps.google.com/?q=清心福全+政大店"
    },
    "龍角": {
        "store_id": "nccu_dragonhorn",
        "name": "龍角 Dragon Horn 政大店",
        "address": "台北市文山區指南路二段113號",
        "latitude": 24.9875,
        "longitude": 121.5761,
        "rating": 4.5,
        "review_count": 160,
        "category": "奶茶",
        "google_maps_url": "https://maps.google.com/?q=龍角+政大店"
    }
}

def extract_tags_from_menu(df: pd.DataFrame, brand: str) -> list:
    """根據 Excel 菜單的系列分類、品名與備註自動萃取店家標籤"""
    tags = set()
    all_text = " ".join(
        df["系列分類"].fillna("").astype(str) + " " +
        df["飲品名稱"].fillna("").astype(str) + " " +
        df["備註 / 特色說明"].fillna("").astype(str)
    )

    if "無咖啡因" in all_text:
        tags.add("無咖啡因")
    if any(k in all_text for k in ["果茶", "鮮果", "檸檬", "柚", "百香果", "芒果", "芭樂"]):
        tags.add("水果")
    if any(k in all_text for k in ["芝士", "奶蓋", "瑪奇朵"]):
        tags.add("芝士奶蓋")
    if any(k in all_text for k in ["珍珠", "波霸", "芋圓", "茶凍", "仙草凍"]):
        tags.add("珍珠有料")
    if any(k in all_text for k in ["拿鐵", "鮮奶", "醇奶"]):
        tags.add("鮮奶系列")
    if "咖啡" in all_text:
        tags.add("咖啡")
    if "免費加" in all_text:
        tags.add("免費加料")
    # 皆有 35~40 元純茶，預設具備無糖純茶友善特性
    tags.add("無糖友善")
    return sorted(list(tags))

def build_excel():
    stores_rows = []
    menu_rows = []
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    for brand, meta in NCCU_BRAND_META.items():
        # 讀取對應品牌分頁（標題列在第 4 列，即 skiprows=3）
        df = pd.read_excel(SOURCE_MENU_FILE, sheet_name=brand, skiprows=3)
        df = df[df["編號"] != "統計"].dropna(subset=["飲品名稱"]).copy()

        # 清理價格欄位
        df["price_m"] = pd.to_numeric(df["中杯 (M)"], errors="coerce")
        df["price_l"] = pd.to_numeric(df["大杯 (L)"], errors="coerce")

        # 依大杯平均價決定 price_level (1=$, 2=$$, 3=$$$)
        avg_l = df["price_l"].mean()
        if avg_l <= 61.0:
            price_level = 1
        elif avg_l <= 63.0:
            price_level = 2
        else:
            price_level = 3

        tags = extract_tags_from_menu(df, brand)

        stores_rows.append({
            "store_id": meta["store_id"],
            "brand": brand,
            "name": meta["name"],
            "address": meta["address"],
            "latitude": meta["latitude"],
            "longitude": meta["longitude"],
            "rating": meta["rating"],
            "review_count": meta["review_count"],
            "category": meta["category"],
            "price_level": price_level,
            "avg_price_l": round(avg_l, 1),
            "item_count": len(df),
            "tags": json.dumps(tags, ensure_ascii=False),
            "google_maps_url": meta["google_maps_url"],
            "last_updated": now_str
        })

        # 整理飲品明細
        for _, r in df.iterrows():
            menu_rows.append({
                "store_id": meta["store_id"],
                "brand": brand,
                "series": str(r["系列分類"]).strip(),
                "drink_name": str(r["飲品名稱"]).strip(),
                "price_m": None if pd.isna(r["price_m"]) else int(r["price_m"]),
                "price_l": None if pd.isna(r["price_l"]) else int(r["price_l"]),
                "note": "" if pd.isna(r["備註 / 特色說明"]) else str(r["備註 / 特色說明"]).strip()
            })

    df_stores = pd.DataFrame(stores_rows)
    df_menu = pd.DataFrame(menu_rows)

    with pd.ExcelWriter(OUTPUT_STORES_FILE, engine="openpyxl") as writer:
        df_stores.to_excel(writer, sheet_name="stores", index=False)
        df_menu.to_excel(writer, sheet_name="menu_items", index=False)

    print(f"[成功] 已解析 {SOURCE_MENU_FILE} 並產出 {OUTPUT_STORES_FILE}")
    print(f"       共建立 {len(df_stores)} 家門市、{len(df_menu)} 筆真實飲品價目資料。")

if __name__ == "__main__":
    build_excel()