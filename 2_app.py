import os
import math
import json
import sqlite3
import pandas as pd
from typing import List, Optional
from fastapi import FastAPI, HTTPException, Query
from fastapi.responses import HTMLResponse
import uvicorn

# 建立 FastAPI 網站應用程式
app = FastAPI(title="政大附近手搖飲料店心理測驗推薦系統")

# 檔案名稱與政大校門口中心座標設定
DB_NAME = "nccu_drinks.db"
EXCEL_FILE = "stores.xlsx"
NCCU_LAT = 24.9875
NCCU_LON = 121.5760


# =====================================================================
# 1. 啟動時自動將 Excel 匯入 SQLite 資料庫
# =====================================================================
@app.on_event("startup")
def load_excel_to_db():
    try:
        df_stores = pd.read_excel(EXCEL_FILE, sheet_name="stores")
        df_menu = pd.read_excel(EXCEL_FILE, sheet_name="menu_items")
    except FileNotFoundError:
        print("找不到 stores.xlsx，請先執行 python3 1_build_stores_excel.py")
        return

    # 把空的備註欄位補成空字串，避免程式讀取時出錯
    df_menu["note"] = df_menu["note"].fillna("")

    # 連線到 SQLite 並寫入兩張資料表：stores（店家）和 menu_items（菜單）
    conn = sqlite3.connect(DB_NAME)
    df_stores.to_sql("stores", conn, if_exists="replace", index=False)
    df_menu.to_sql("menu_items", conn, if_exists="replace", index=False)
    conn.close()
    print("資料庫建立完成！已匯入店家與菜單資料。")


# =====================================================================
# 2. Haversine 公式：計算兩組經緯度之間的距離（單位：公里）
# =====================================================================
def calculate_distance(lat1, lon1, lat2, lon2):
    R = 6371.0  # 地球半徑（公里）
    d_lat = math.radians(lat2 - lat1)
    d_lon = math.radians(lon2 - lon1)
    a = (math.sin(d_lat / 2) ** 2 +
         math.cos(math.radians(lat1)) * math.cos(math.radians(lat2)) *
         math.sin(d_lon / 2) ** 2)
    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))
    distance = R * c
    return round(distance, 3)


# =====================================================================
# 3. 輔助函式：判斷這杯飲料「有沒有咖啡因」
# =====================================================================
def is_caffeine_free(drink):
    series = str(drink["series"])
    name = str(drink["drink_name"])
    note = str(drink["note"])

    # 1. 如果菜單備註或系列明確寫「無咖啡因」或「純鮮奶」，直接通過
    if "無咖啡因" in series or "無咖啡因" in note or "純鮮奶" in note:
        return True

    # 2. 檢查飲品名稱是否包含茶葉或咖啡關鍵字，只要有就代表「有咖啡因」
    tea_and_coffee_words = [
        "紅茶", "綠茶", "烏龍", "青茶", "四季", "觀音", "普洱",
        "抹茶", "焙茶", "咖啡", "拿鐵", "奶綠", "奶紅", "奶茶", "瑪奇朵", "阿華田"
    ]
    for word in tea_and_coffee_words:
        if word in name:
            return False  # 含有茶或咖啡，排除！

    return True  # 都沒有含茶或咖啡，屬於無咖啡因飲品


# =====================================================================
# 4. 網頁首頁路由：回傳 index.html 心理測驗畫面
# =====================================================================
@app.get("/", response_class=HTMLResponse)
def show_homepage():
    with open("index.html", "r", encoding="utf-8") as file:
        return file.read()


# =====================================================================
# 5. 核心 API：依心理測驗條件篩選店家、計算分數並推薦飲品
# =====================================================================
@app.get("/api/stores")
def search_stores(
    min_rating: Optional[float] = Query(None),
    max_distance_km: Optional[float] = Query(None),
    price_level_min: Optional[int] = Query(None),
    price_level_max: Optional[int] = Query(None),
    max_drink_price: Optional[int] = Query(None),
    category: Optional[str] = Query(None),
    preferences: Optional[List[str]] = Query(None),
    sort: str = Query("recommend")
):
    # 從 SQLite 資料庫撈出所有店家與菜單
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()

    cursor.execute("SELECT * FROM stores")
    all_stores = cursor.fetchall()

    cursor.execute("SELECT * FROM menu_items")
    all_menus = cursor.fetchall()
    conn.close()

    # 每個喜好標籤對應的菜單搜尋關鍵字
    keyword_map = {
        "無糖友善": ["紅茶", "綠茶", "烏龍", "青茶", "四季", "觀音", "普洱", "蕎麥"],
        "水果": ["檸檬", "柚", "果", "梅", "百香", "芒果", "芭樂", "橙", "荔枝", "旺來"],
        "芝士奶蓋": ["芝士", "奶蓋", "瑪奇朵"],
        "珍珠有料": ["珍珠", "波霸", "芋圓", "凍", "椰果", "布丁"],
        "鮮奶系列": ["鮮奶", "拿鐵", "醇奶"],
        "無咖啡因": ["無咖啡因", "冬瓜", "蜜茶", "蕎麥", "牛奶", "檸檬汁", "柚子茶"],
        "咖啡": ["咖啡", "美式", "拿鐵"]
    }

    # 檢查使用者是不是有選「不要咖啡因」
    no_caffeine_needed = False
    if preferences and "無咖啡因" in preferences:
        no_caffeine_needed = True

    result_list = []

    # 逐一檢查每一家飲料店
    for row in all_stores:
        store = dict(row)

        # (A) 計算這家店距離政大校門口幾公里
        dist = calculate_distance(NCCU_LAT, NCCU_LON, store["latitude"], store["longitude"])
        store["distance_km"] = dist

        # 把標籤文字轉成 Python 清單
        if store["tags"]:
            store["tags"] = json.loads(store["tags"])
        else:
            store["tags"] = []

        # (B) 基本條件篩選（不符合就跳過這家店）
        if min_rating is not None and store["rating"] < min_rating:
            continue
        if max_distance_km is not None and dist > max_distance_km:
            continue
        if price_level_min is not None and store["price_level"] < price_level_min:
            continue
        if price_level_max is not None and store["price_level"] > price_level_max:
            continue
        if category and category != "全部" and store["category"] != category:
            continue

        # (C) 撈出屬於這家店的菜單，並依「預算」和「無咖啡因」過濾
        valid_drinks = []
        for item in all_menus:
            drink = dict(item)
            if drink["store_id"] != store["store_id"]:
                continue

            # 檢查單杯預算上限
            if max_drink_price is not None:
                price_l = drink["price_l"]
                price_m = drink["price_m"]
                # 如果大杯超過預算（或沒有大杯且中杯也超過預算），就跳過這杯
                if price_l is not None and price_l > max_drink_price:
                    if price_m is None or price_m > max_drink_price:
                        continue
                elif price_l is None and (price_m is None or price_m > max_drink_price):
                    continue

            # 如果使用者選了「不要咖啡因」，過濾掉所有茶類跟咖啡
            if no_caffeine_needed and not is_caffeine_free(drink):
                continue

            valid_drinks.append(drink)

        # 如果這家店沒有任何飲料符合預算或無咖啡因條件，就跳過這家店
        if len(valid_drinks) == 0:
            continue

        # (D) 挑選最多 3 款最適合的推薦飲品
        recommended_drinks = []
        search_keywords = []

        if preferences:
            for pref in preferences:
                # 如果要無咖啡因，就不再用「無糖友善」去搜茶葉，避免搜出紅茶綠茶
                if no_caffeine_needed and pref == "無糖友善":
                    continue
                if pref in keyword_map:
                    search_keywords.extend(keyword_map[pref])

        # 先找符合關鍵字的飲品
        for drink in valid_drinks:
            full_text = str(drink["series"]) + " " + str(drink["drink_name"]) + " " + str(drink["note"])
            for kw in search_keywords:
                if kw in full_text:
                    price_text = f"L:${int(drink['price_l'])}" if drink["price_l"] else f"M:${int(drink['price_m'])}"
                    drink_label = f"{drink['drink_name']}({price_text})"
                    if drink_label not in recommended_drinks:
                        recommended_drinks.append(drink_label)
                    break
            if len(recommended_drinks) >= 3:
                break

        # 如果上面沒湊滿 3 杯，從「已通過無咖啡因與預算過濾」的菜單裡補上招牌或前幾款
        if len(recommended_drinks) == 0:
            for drink in valid_drinks[:3]:
                price_text = f"L:${int(drink['price_l'])}" if drink["price_l"] else f"M:${int(drink['price_m'])}"
                recommended_drinks.append(f"{drink['drink_name']}({price_text})")

        store["recommended_drinks"] = recommended_drinks

        # (E) 計算加權推薦分數（距離 35% + 評價 35% + 喜好標籤 30%）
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

        # (F) 組合推薦原因文字
        reasons = []
        if len(matched_tags) > 0:
            reasons.append("符合標籤(" + ", ".join(matched_tags) + ")")
        if dist <= 0.15:
            reasons.append("走路 2 分鐘內抵達")
        if store["rating"] >= 4.4:
            reasons.append("政大人高分推薦")

        if len(reasons) > 0:
            store["recommend_reason"] = "、".join(reasons)
        else:
            store["recommend_reason"] = "綜合條件均衡"

        result_list.append(store)

    # (G) 依分數高到低，或距離近到遠排序
    if sort == "recommend":
        result_list.sort(key=lambda x: x["score"], reverse=True)
    else:
        result_list.sort(key=lambda x: x["distance_km"])

    return {"stores": result_list}


# =====================================================================
# 6. 單一店家詳細菜單 API（點擊卡片時呼叫）
# =====================================================================
@app.get("/api/stores/{store_id}")
def get_store_menu(store_id: str):
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()

    cursor.execute("SELECT * FROM stores WHERE store_id = ?", (store_id,))
    row = cursor.fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="找不到該店家")

    store = dict(row)
    store["distance_km"] = calculate_distance(NCCU_LAT, NCCU_LON, store["latitude"], store["longitude"])
    store["tags"] = json.loads(store["tags"]) if store["tags"] else []

    cursor.execute("SELECT series, drink_name, price_m, price_l, note FROM menu_items WHERE store_id = ?", (store_id,))
    menu_list = []
    for m in cursor.fetchall():
        menu_list.append(dict(m))
    store["menu"] = menu_list
    conn.close()

    return store


# =====================================================================
# 7. 啟動伺服器
# =====================================================================
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    uvicorn.run("2_app:app", host="0.0.0.0", port=port)