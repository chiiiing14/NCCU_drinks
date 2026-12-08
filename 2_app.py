import math
import json
import sqlite3
import pandas as pd
from typing import List, Optional
from fastapi import FastAPI, HTTPException, Query
from fastapi.responses import HTMLResponse
import uvicorn

app = FastAPI(title="政大附近手搖飲料店篩選與距離推薦系統")

DB_NAME = "nccu_drinks.db"
EXCEL_FILE = "stores.xlsx"

# 政大校門口中心座標
NCCU_CENTER_LAT = 24.9875
NCCU_CENTER_LON = 121.5760

def init_db_from_excel():
    """啟動時讀取 stores.xlsx 並將 stores 與 menu_items 寫入 SQLite"""
    try:
        df_stores = pd.read_excel(EXCEL_FILE, sheet_name="stores")
        df_menu = pd.read_excel(EXCEL_FILE, sheet_name="menu_items")
    except FileNotFoundError:
        print(f"[警告] 找不到 {EXCEL_FILE}，請先執行 1_build_stores_excel.py")
        return

    conn = sqlite3.connect(DB_NAME)
    df_stores.to_sql("stores", conn, if_exists="replace", index=False)
    df_menu.to_sql("menu_items", conn, if_exists="replace", index=False)
    conn.close()
    print(f"[成功] 已匯入 {len(df_stores)} 家門市與 {len(df_menu)} 款飲品至 SQLite ({DB_NAME})")

@app.on_event("startup")
def startup_event():
    init_db_from_excel()

def haversine_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """規格 5.2：Haversine 距離計算（公里）"""
    R = 6371.0
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    delta_phi = math.radians(lat2 - lat1)
    delta_lambda = math.radians(lon2 - lon1)

    a = math.sin(delta_phi / 2.0) ** 2 + \
        math.cos(phi1) * math.cos(phi2) * math.sin(delta_lambda / 2.0) ** 2
    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))
    return round(R * c, 3)

@app.get("/", response_class=HTMLResponse)
def serve_frontend():
    with open("index.html", "r", encoding="utf-8") as f:
        return f.read()

@app.get("/api/stores")
def get_stores(
    min_rating: Optional[float] = Query(None, description="最低評價"),
    max_distance_km: Optional[float] = Query(None, description="距離上限(公里)"),
    price_level_min: Optional[int] = Query(None, description="最低價錢等級 (1-3)"),
    price_level_max: Optional[int] = Query(None, description="最高價錢等級 (1-3)"),
    max_drink_price: Optional[int] = Query(None, description="單杯預算上限(元)"),
    category: Optional[str] = Query(None, description="飲料種類"),
    preferences: Optional[List[str]] = Query(None, description="喜好標籤清單"),
    sort: str = Query("distance", description="排序方式: distance 或 recommend")
):
    """規格 7.1：取得店家列表（含篩選、菜單匹配與推薦排序）"""
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM stores")
    store_rows = cursor.fetchall()

    cursor.execute("SELECT * FROM menu_items")
    menu_rows = [dict(r) for r in cursor.fetchall()]
    conn.close()

    results = []
    w1, w2, w3 = 0.4, 0.4, 0.2

    # 標籤與菜單關鍵字對照，用來找出該店具體符合喜好的飲品
    pref_keywords = {
        "無糖友善": ["紅茶", "綠茶", "烏龍", "青茶", "四季", "觀音", "普洱", "蕎麥"],
        "水果": ["檸檬", "柚", "果", "梅", "百香", "芒果", "芭樂", "橙", "荔枝", "旺來"],
        "芝士奶蓋": ["芝士", "奶蓋", "瑪奇朵"],
        "珍珠有料": ["珍珠", "波霸", "芋圓", "凍", "椰果", "布丁"],
        "鮮奶系列": ["鮮奶", "拿鐵", "醇奶"],
        "無咖啡因": ["無咖啡因", "冬瓜", "蜜茶", "蕎麥", "牛奶", "檸檬汁", "柚子茶"],
        "咖啡": ["咖啡", "美式", "拿鐵"]
    }

    for row in store_rows:
        store = dict(row)
        dist_km = haversine_km(NCCU_CENTER_LAT, NCCU_CENTER_LON, store["latitude"], store["longitude"])
        store["distance_km"] = dist_km

        try:
            store_tags = json.loads(store["tags"]) if store["tags"] else []
        except Exception:
            store_tags = []
        store["tags"] = store_tags

        # 篩選店家層級條件
        if min_rating is not None and store["rating"] < min_rating:
            continue
        if max_distance_km is not None and dist_km > max_distance_km:
            continue
        if price_level_min is not None and store["price_level"] < price_level_min:
            continue
        if price_level_max is not None and store["price_level"] > price_level_max:
            continue
        if category and category != "全部" and store["category"] != category:
            continue

        # 篩選該店的菜單品項
        store_menu = [m for m in menu_rows if m["store_id"] == store["store_id"]]
        if max_drink_price is not None:
            store_menu = [
                m for m in store_menu
                if (m["price_l"] is not None and m["price_l"] <= max_drink_price) or
                   (m["price_m"] is not None and m["price_m"] <= max_drink_price)
            ]
            # 若該店沒有任何飲品符合單杯預算，則排除此店
            if not store_menu:
                continue

        # 計算推薦分數
        distance_score = 1.0 / (1.0 + dist_km)
        rating_score = store["rating"] / 5.0

        matched_prefs = []
        recommended_drinks = []

        if preferences and len(preferences) > 0:
            matched_prefs = [p for p in preferences if p in store_tags]
            preference_score = len(matched_prefs) / len(preferences)

            # 從真實菜單中挑出符合使用者喜好的具體飲品（最多取 3 款）
            keywords = []
            for p in preferences:
                keywords.extend(pref_keywords.get(p, [p]))
            for m in store_menu:
                text = f"{m['series']} {m['drink_name']} {m['note']}"
                if any(kw in text for kw in keywords):
                    price_display = f"L:${m['price_l']}" if m["price_l"] else f"M:${m['price_m']}"
                    recommended_drinks.append(f"{m['drink_name']}({price_display})")
                if len(recommended_drinks) >= 3:
                    break
        else:
            preference_score = 0.0
            # 若無勾選喜好，挑選備註有「招牌」或「人氣」的飲品
            for m in store_menu:
                if any(k in m["note"] for k in ["招牌", "人氣", "第一名", "TOP"]):
                    price_display = f"L:${m['price_l']}" if m["price_l"] else f"M:${m['price_m']}"
                    recommended_drinks.append(f"{m['drink_name']}({price_display})")
                if len(recommended_drinks) >= 3:
                    break

        if not preferences:
            final_score = 0.5 * distance_score + 0.5 * rating_score
        else:
            final_score = (w1 * distance_score) + (w2 * rating_score) + (w3 * preference_score)

        store["score"] = round(final_score, 3)
        store["recommended_drinks"] = recommended_drinks

        reasons = []
        if matched_prefs:
            reasons.append(f"符合標籤({', '.join(matched_prefs)})")
        if dist_km <= 0.15:
            reasons.append("極近距離")
        if store["rating"] >= 4.4:
            reasons.append("高評價")
        store["recommend_reason"] = "、".join(reasons) if reasons else "綜合條件均衡"

        results.append(store)

    if sort == "recommend":
        results.sort(key=lambda x: x["score"], reverse=True)
    else:
        results.sort(key=lambda x: x["distance_km"])

    return {"stores": results}

@app.get("/api/stores/{store_id}")
def get_store_detail(store_id: str):
    """規格 7.2：取得單一店家詳細資訊與完整價目表"""
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM stores WHERE store_id = ?", (store_id,))
    row = cursor.fetchone()

    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="找不到該店家")

    store = dict(row)
    store["distance_km"] = haversine_km(NCCU_CENTER_LAT, NCCU_CENTER_LON, store["latitude"], store["longitude"])
    try:
        store["tags"] = json.loads(store["tags"]) if store["tags"] else []
    except Exception:
        store["tags"] = []

    cursor.execute("SELECT series, drink_name, price_m, price_l, note FROM menu_items WHERE store_id = ?", (store_id,))
    store["menu"] = [dict(m) for m in cursor.fetchall()]
    conn.close()

    return store

if __name__ == "__main__":
    uvicorn.run("2_app:app", host="127.0.0.1", port=8000, reload=True)