import os
import math
import pandas as pd
from typing import List, Optional
from fastapi import FastAPI, HTTPException, Query
from fastapi.responses import HTMLResponse
import uvicorn

app = FastAPI(title="政大附近手搖飲料店心理測驗系統")

# 原始 Excel 檔名與政大校門口中心座標
EXCEL_FILE = "手搖飲菜單價目表_五十嵐_得正_清心福全_龍角.xlsx"
NCCU_LAT = 24.9875
NCCU_LON = 121.5760

# 政大周邊四家門市的基本資料（寫在程式裡，讀取最穩定、不怕漏檔）
STORES_INFO = [
    {
        "store_id": "50lan",
        "sheet_name": "五十嵐",
        "name": "50嵐 政大店",
        "address": "台北市文山區指南路二段47號",
        "latitude": 24.9883,
        "longitude": 121.5762,
        "rating": 4.3,
        "review_count": 320,
        "category": "純茶與經典奶茶",
        "tags": ["無糖友善", "珍珠有料", "鮮奶系列", "無咖啡因"],
        "google_maps_url": "https://www.google.com/maps/search/?api=1&query=50嵐+政大店"
    },
    {
        "store_id": "dejeng",
        "sheet_name": "得正",
        "name": "得正#政大計畫",
        "address": "台北市文山區指南路二段55號",
        "latitude": 24.9885,
        "longitude": 121.5764,
        "rating": 4.5,
        "review_count": 210,
        "category": "烏龍茶與芝士奶蓋",
        "tags": ["無糖友善", "芝士奶蓋", "水果", "無咖啡因"],
        "google_maps_url": "https://www.google.com/maps/search/?api=1&query=得正+政大計畫"
    },
    {
        "store_id": "chingshin",
        "sheet_name": "清心福全",
        "name": "清心福全 政大店",
        "address": "台北市文山區指南路二段31號",
        "latitude": 24.9879,
        "longitude": 121.5759,
        "rating": 4.1,
        "review_count": 230,
        "category": "果茶與特調",
        "tags": ["無糖友善", "水果", "珍珠有料", "無咖啡因"],
        "google_maps_url": "https://www.google.com/maps/search/?api=1&query=清心福全+政大店"
    },
    {
        "store_id": "dragonhorn",
        "sheet_name": "龍角",
        "name": "龍角 Dragon Horn 政大店",
        "address": "台北市文山區指南路二段25號",
        "latitude": 24.9877,
        "longitude": 121.5758,
        "rating": 4.5,
        "review_count": 160,
        "category": "職人鮮奶與咖啡",
        "tags": ["珍珠有料", "鮮奶系列", "咖啡", "無咖啡因"],
        "google_maps_url": "https://www.google.com/maps/search/?api=1&query=龍角+政大店"
    }
]

# 全域變數：啟動時把 Excel 菜單讀進這裡
ALL_MENUS = {}


# =====================================================================
# 1. 啟動時直接讀取 Excel 各分頁菜單
# =====================================================================
@app.on_event("startup")
def load_menus():
    global ALL_MENUS
    for store in STORES_INFO:
        sheet = store["sheet_name"]
        # header=3 代表標題在第 4 列（索引從 0 開始算）
        df = pd.read_excel(EXCEL_FILE, sheet_name=sheet, header=3)
        # 過濾掉沒有飲品名稱的空列或合計列
        df = df[df["飲品名稱"].notna()]
        df = df[df["編號"].notna()]

        menu_list = []
        for _, row in df.iterrows():
            # 處理價格（去除 $ 符號並轉為整數，若為空值則記為 None）
            pm = str(row["中杯 (M)"]).replace("$", "").strip()
            pl = str(row["大杯 (L)"]).replace("$", "").strip()
            price_m = int(float(pm)) if pm.replace(".", "").isdigit() else None
            price_l = int(float(pl)) if pl.replace(".", "").isdigit() else None

            note = "" if pd.isna(row["備註 / 特色說明"]) else str(row["備註 / 特色說明"]).strip()

            menu_list.append({
                "series": str(row["系列分類"]).strip(),
                "drink_name": str(row["飲品名稱"]).strip(),
                "price_m": price_m,
                "price_l": price_l,
                "note": note
            })
        ALL_MENUS[store["store_id"]] = menu_list
        print(f"[載入成功] {store['name']} 共 {len(menu_list)} 款飲品")


# =====================================================================
# 2. Haversine 公式：計算與政大校門口的距離（公里）
# =====================================================================
def calculate_distance(lat1, lon1, lat2, lon2):
    R = 6371.0
    d_lat = math.radians(lat2 - lat1)
    d_lon = math.radians(lon2 - lon1)
    a = (math.sin(d_lat / 2) ** 2 +
         math.cos(math.radians(lat1)) * math.cos(math.radians(lat2)) *
         math.sin(d_lon / 2) ** 2)
    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))
    return round(R * c, 3)


# =====================================================================
# 3. 判斷飲品是否「無咖啡因」
# =====================================================================
def is_caffeine_free(drink):
    series = drink["series"]
    name = drink["drink_name"]
    note = drink["note"]

    # 若系列或備註直接寫明「無咖啡因」或「純鮮奶」，直接通過
    if "無咖啡因" in series or "無咖啡因" in note or "純鮮奶" in note:
        return True

    # 只要品名含有茶葉或咖啡字眼，就一律視為有咖啡因並排除
    caffeine_words = [
        "紅茶", "綠茶", "烏龍", "青茶", "四季", "觀音", "普洱",
        "抹茶", "焙茶", "咖啡", "拿鐵", "奶綠", "奶紅", "奶茶", "瑪奇朵", "阿華田"
    ]
    for word in caffeine_words:
        if word in name:
            return False

    return True


# =====================================================================
# 4. 網頁首頁
# =====================================================================
@app.get("/", response_class=HTMLResponse)
def homepage():
    with open("index.html", "r", encoding="utf-8") as f:
        return f.read()


# =====================================================================
# 5. 心理測驗結果推薦 API
# =====================================================================
@app.get("/api/stores")
def get_recommendations(
    min_rating: Optional[float] = Query(None),
    max_distance_km: Optional[float] = Query(None),
    max_drink_price: Optional[int] = Query(None),
    preferences: Optional[List[str]] = Query(None),
    sort: str = Query("recommend")
):
    keyword_map = {
        "無糖友善": ["紅茶", "綠茶", "烏龍", "青茶", "四季", "觀音", "普洱", "蕎麥"],
        "水果": ["檸檬", "柚", "果", "梅", "百香", "芒果", "芭樂", "橙", "荔枝", "旺來"],
        "芝士奶蓋": ["芝士", "奶蓋", "瑪奇朵"],
        "珍珠有料": ["珍珠", "波霸", "芋圓", "凍", "椰果", "布丁"],
        "鮮奶系列": ["鮮奶", "拿鐵", "醇奶"],
        "無咖啡因": ["無咖啡因", "冬瓜", "蜜茶", "蕎麥", "牛奶", "檸檬汁", "柚子茶"],
        "咖啡": ["咖啡", "美式", "拿鐵"]
    }

    no_caffeine = bool(preferences and "無咖啡因" in preferences)
    results = []

    for info in STORES_INFO:
        store = info.copy()
        dist = calculate_distance(NCCU_LAT, NCCU_LON, store["latitude"], store["longitude"])
        store["distance_km"] = dist

        # 店家基本條件過濾
        if min_rating is not None and store["rating"] < min_rating:
            continue
        if max_distance_km is not None and dist > max_distance_km:
            continue

        # 過濾該店菜單（預算 + 無咖啡因）
        raw_menu = ALL_MENUS.get(store["store_id"], [])
        valid_drinks = []
        for drink in raw_menu:
            # 檢查預算
            if max_drink_price is not None:
                pl = drink["price_l"]
                pm = drink["price_m"]
                if pl is not None and pl > max_drink_price:
                    if pm is None or pm > max_drink_price:
                        continue
                elif pl is None and (pm is None or pm > max_drink_price):
                    continue

            # 檢查無咖啡因
            if no_caffeine and not is_caffeine_free(drink):
                continue

            valid_drinks.append(drink)

        if len(valid_drinks) == 0:
            continue

        # 找出最多 3 杯推薦飲品
        search_keywords = []
        if preferences:
            for p in preferences:
                if no_caffeine and p == "無糖友善":
                    continue
                if p in keyword_map:
                    search_keywords.extend(keyword_map[p])

        rec_drinks = []
        for drink in valid_drinks:
            full_text = f"{drink['series']} {drink['drink_name']} {drink['note']}"
            for kw in search_keywords:
                if kw in full_text:
                    price_str = f"L:${drink['price_l']}" if drink["price_l"] else f"M:${drink['price_m']}"
                    label = f"{drink['drink_name']}({price_str})"
                    if label not in rec_drinks:
                        rec_drinks.append(label)
                    break
            if len(rec_drinks) >= 3:
                break

        # 若沒匹配到關鍵字，從合格菜單裡補前 3 杯
        if len(rec_drinks) == 0:
            for drink in valid_drinks[:3]:
                price_str = f"L:${drink['price_l']}" if drink["price_l"] else f"M:${drink['price_m']}"
                rec_drinks.append(f"{drink['drink_name']}({price_str})")

        store["recommended_drinks"] = rec_drinks

        # 計算加權推薦分數（距離 35% + 評分 35% + 標籤 30%）
        dist_score = 1.0 / (1.0 + dist)
        rating_score = store["rating"] / 5.0

        matched_tags = []
        if preferences:
            for p in preferences:
                if p in store["tags"]:
                    matched_tags.append(p)
            pref_score = len(matched_tags) / len(preferences)
            total_score = (0.35 * dist_score) + (0.35 * rating_score) + (0.30 * pref_score)
        else:
            total_score = (0.5 * dist_score) + (0.5 * rating_score)

        store["score"] = round(total_score, 3)

        # 推薦原因
        reasons = []
        if matched_tags:
            reasons.append("符合(" + "、".join(matched_tags) + ")")
        if dist <= 0.15:
            reasons.append("校門口步行 2 分鐘內")
        if store["rating"] >= 4.4:
            reasons.append("政大人高分推薦")
        store["recommend_reason"] = "、".join(reasons) if reasons else "綜合條件均衡"

        results.append(store)

    if sort == "recommend":
        results.sort(key=lambda x: x["score"], reverse=True)
    else:
        results.sort(key=lambda x: x["distance_km"])

    return {"stores": results}


# =====================================================================
# 6. 單一店家完整菜單 API
# =====================================================================
@app.get("/api/stores/{store_id}")
def get_store_detail(store_id: str):
    for info in STORES_INFO:
        if info["store_id"] == store_id:
            store = info.copy()
            store["distance_km"] = calculate_distance(NCCU_LAT, NCCU_LON, store["latitude"], store["longitude"])
            store["menu"] = ALL_MENUS.get(store_id, [])
            return store
    raise HTTPException(status_code=404, detail="找不到該店家")


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    uvicorn.run("app:app", host="0.0.0.0", port=port)
    