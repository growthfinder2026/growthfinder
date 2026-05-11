import os
import json
import time
from datetime import datetime, timezone
from dateutil.relativedelta import relativedelta

import requests
from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


# =========================
# CONFIG
# =========================

load_dotenv()

API_KEY = os.getenv("YOUTUBE_API_KEY")
BASE_URL = "https://www.googleapis.com/youtube/v3"

DAILY_QUOTA_LIMIT = 9000
SEARCH_COST = 100
CHANNELS_COST = 1

MIN_SUBSCRIBERS = 20_000
MAX_SUBSCRIBERS = 400_000
MAX_VIDEOS = 150
TARGET_CHANNELS = 300

OUTPUT_JSON = "qualifying_channels.json"
PROGRESS_JSON = "progress.json"
REPORT_JSON = "niche_report.json"
OUTPUT_EXCEL = "niche_report.xlsx"

NOW = datetime.now(timezone.utc)
TWELVE_MONTHS_AGO = NOW - relativedelta(months=12)
PUBLISHED_AFTER = TWELVE_MONTHS_AGO.isoformat().replace("+00:00", "Z")


KEYWORDS = {
    "Finance": [
        "personal finance tips", "stock market for beginners", "crypto investing",
        "real estate tips", "passive income ideas", "how to save money",
        "dividend stocks", "side hustle ideas", "financial independence", "budget tips"
    ],
    "Tech/AI": [
        "AI tools tutorial", "ChatGPT tips", "productivity apps",
        "coding for beginners", "tech explained", "AI automation",
        "software tutorial", "machine learning basics", "no code tutorial", "tech tips"
    ],
    "Health/Fitness": [
        "weight loss tips", "home workout routine", "gym beginner",
        "meal prep ideas", "healthy eating", "mental health tips",
        "yoga for beginners", "running for beginners", "build muscle fast",
        "healthy recipes easy"
    ],
    "Lifestyle": [
        "minimalist lifestyle", "morning routine", "self improvement tips",
        "stoicism explained", "journaling tips", "productivity tips",
        "digital nomad life", "van life tour", "tiny house tour", "slow living"
    ],
    "Business": [
        "dropshipping tutorial", "Amazon FBA beginner", "print on demand",
        "freelancing tips", "how to start agency", "SaaS startup",
        "ecommerce tips", "online business ideas", "how to grow youtube",
        "personal brand tips"
    ],
    "Education": [
        "book summary", "learn language fast", "study tips",
        "history explained", "science explained", "philosophy explained",
        "economics explained", "law explained", "psychology explained",
        "facts explained"
    ],
    "Entertainment": [
        "chess tips beginner", "guitar lessons beginner", "drawing tutorial",
        "photography tips beginner", "film explained", "anime explained",
        "true crime story", "mystery explained", "comedy", "gaming tips"
    ],
    "Creative": [
        "interior design tips", "outfit ideas", "makeup tutorial",
        "hair care tips", "skincare routine", "DIY home",
        "home organization", "thrift haul", "art tutorial", "graphic design tutorial"
    ],
    "Travel/Food": [
        "travel vlog", "budget travel tips", "food review",
        "street food tour", "restaurant review", "cooking easy",
        "baking beginner", "international food", "city tour", "solo travel tips"
    ]
}


# =========================
# FILE HELPERS
# =========================

def load_json(path, default):
    try:
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception as e:
        print(f"⚠️ Không đọc được {path}: {e}")
    return default


def save_json(path, data):
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Không lưu được {path}: {e}")


# =========================
# PROGRESS
# =========================

progress = load_json(PROGRESS_JSON, {
    "units_used": 0,
    "completed_keywords": [],
    "validated_channel_ids": [],
    "found_channel_ids": []
})

channels = load_json(OUTPUT_JSON, [])

completed_keywords = set(progress.get("completed_keywords", []))
validated_channel_ids = set(progress.get("validated_channel_ids", []))
found_channel_ids = set(progress.get("found_channel_ids", []))


def print_quota():
    print(f"📊 Units used: {progress['units_used']}/{DAILY_QUOTA_LIMIT}")


def can_spend(cost):
    return progress["units_used"] + cost <= DAILY_QUOTA_LIMIT


def spend(cost):
    progress["units_used"] += cost
    print_quota()
    save_progress()


def save_progress():
    progress["completed_keywords"] = list(completed_keywords)
    progress["validated_channel_ids"] = list(validated_channel_ids)
    progress["found_channel_ids"] = list(found_channel_ids)
    save_json(PROGRESS_JSON, progress)


# =========================
# API CALLS
# =========================

def youtube_get(endpoint, params, cost):
    if not API_KEY:
        print("❌ Thiếu YOUTUBE_API_KEY trong file .env")
        return None

    if not can_spend(cost):
        print("⛔ Đã đạt giới hạn quota. Thoát an toàn.")
        return None

    try:
        params["key"] = API_KEY
        url = f"{BASE_URL}/{endpoint}"
        response = requests.get(url, params=params, timeout=20)
        spend(cost)

        if response.status_code != 200:
            print(f"⚠️ API lỗi {response.status_code}: {response.text[:300]}")
            return None

        return response.json()

    except Exception as e:
        print(f"⚠️ Lỗi API: {e}")
        return None


def search_recent_videos(keyword):
    print(f"🔎 Đang tìm video cho keyword: {keyword}")

    data = youtube_get(
        "search",
        {
            "part": "snippet",
            "type": "video",
            "q": keyword,
            "publishedAfter": PUBLISHED_AFTER,
            "order": "viewCount",
            "maxResults": 50,
            "relevanceLanguage": "en",
            "regionCode": "US"
        },
        SEARCH_COST
    )

    if not data:
        return []

    channel_ids = []

    for item in data.get("items", []):
        snippet = item.get("snippet", {})
        channel_id = snippet.get("channelId")

        if channel_id and channel_id not in found_channel_ids:
            channel_ids.append(channel_id)
            found_channel_ids.add(channel_id)

    save_progress()
    return channel_ids


def validate_channels(channel_ids, category):
    valid_channels = []

    new_ids = [
        cid for cid in channel_ids
        if cid not in validated_channel_ids
    ]

    for i in range(0, len(new_ids), 50):
        batch = new_ids[i:i + 50]

        if not batch:
            continue

        data = youtube_get(
            "channels",
            {
                "part": "snippet,statistics",
                "id": ",".join(batch),
                "maxResults": 50
            },
            CHANNELS_COST
        )

        if not data:
            continue

        for item in data.get("items", []):
            try:
                channel_id = item.get("id")
                snippet = item.get("snippet", {})
                stats = item.get("statistics", {})

                title = snippet.get("title", "")
                published_at = snippet.get("publishedAt", "")
                published_dt = datetime.fromisoformat(
                    published_at.replace("Z", "+00:00")
                )

                subscribers = int(stats.get("subscriberCount", 0))
                videos = int(stats.get("videoCount", 0))

                age_months = max(
                    1,
                    (NOW.year - published_dt.year) * 12 + NOW.month - published_dt.month
                )

                hot_score = round(subscribers / age_months, 2)
                efficiency = round(subscribers / videos, 2) if videos > 0 else subscribers

                is_valid = (
                    published_dt >= TWELVE_MONTHS_AGO
                    and MIN_SUBSCRIBERS <= subscribers <= MAX_SUBSCRIBERS
                    and videos <= MAX_VIDEOS
                )

                validated_channel_ids.add(channel_id)

                if is_valid:
                    channel_data = {
                        "name": title,
                        "category": category,
                        "subscribers": subscribers,
                        "videos": videos,
                        "age_months": age_months,
                        "hot_score_sub_per_month": hot_score,
                        "efficiency_sub_per_video": efficiency,
                        "url": f"https://www.youtube.com/channel/{channel_id}",
                        "channel_id": channel_id,
                        "published_at": published_at
                    }

                    print(f"✅ Đạt: {title} | {subscribers:,} subs | {videos} videos")
                    valid_channels.append(channel_data)

            except Exception as e:
                print(f"⚠️ Lỗi xử lý channel: {e}")

        save_progress()

    return valid_channels


# =========================
# SAVE RESULTS
# =========================

def merge_unique_channels(existing, new):
    seen = {ch.get("channel_id") for ch in existing}
    for ch in new:
        if ch.get("channel_id") not in seen:
            existing.append(ch)
            seen.add(ch.get("channel_id"))
    return existing


def save_reports(channels):
    save_json(OUTPUT_JSON, channels)
    save_json(REPORT_JSON, channels)
    export_excel(channels)


def export_excel(channels):
    try:
        channels = sorted(
            channels,
            key=lambda x: int(x.get("subscribers", 0)),
            reverse=True
        )

        wb = Workbook()
        ws = wb.active
        ws.title = "All Channels"

        headers = [
            "Name",
            "Category",
            "Subscribers",
            "Videos",
            "Age (Mo)",
            "Hot_Score (Sub/Mo)",
            "Efficiency (Sub/Vid)",
            "URL"
        ]

        ws.append(headers)

        for ch in channels:
            subscribers = int(ch.get("subscribers", 0))
            videos = int(ch.get("videos", 0))
            age_months = max(float(ch.get("age_months", 1)), 1)

            hot_score = round(subscribers / age_months, 2)
            efficiency = round(subscribers / videos, 2) if videos > 0 else subscribers

            ws.append([
                ch.get("name", ""),
                ch.get("category", ""),
                subscribers,
                videos,
                age_months,
                hot_score,
                efficiency,
                ch.get("url", "")
            ])

        style_excel_sheet(ws)

        summary_ws = wb.create_sheet("Niche Summary")
        create_summary_sheet(summary_ws, channels)

        wb.save(OUTPUT_EXCEL)
        print(f"📁 Đã xuất Excel: {OUTPUT_EXCEL}")

    except Exception as e:
        print(f"⚠️ Lỗi xuất Excel: {e}")


def style_excel_sheet(ws):
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    header_font = Font(bold=True)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for row in range(2, ws.max_row + 1):
        ws[f"C{row}"].number_format = "#,##0"
        ws[f"D{row}"].number_format = "#,##0"
        ws[f"E{row}"].number_format = "0.0"
        ws[f"F{row}"].number_format = "#,##0.00"
        ws[f"G{row}"].number_format = "#,##0.00"

    if ws.max_row > 1:
        table_ref = f"A1:H{ws.max_row}"
        table = Table(displayName="AllChannelsTable", ref=table_ref)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium9",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False
        )
        ws.add_table(table)

    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)

        for cell in col:
            value = str(cell.value) if cell.value is not None else ""
            max_length = max(max_length, len(value))

        ws.column_dimensions[col_letter].width = min(max_length + 3, 50)

    ws.freeze_panes = "A2"


def create_summary_sheet(ws, channels):
    headers = [
        "Niche",
        "Total Channels",
        "Avg Subscribers",
        "Avg Videos",
        "Avg Age",
        "Avg Hot Score",
        "Avg Efficiency"
    ]

    ws.append(headers)

    summary = {}

    for ch in channels:
        category = ch.get("category", "Unknown")

        if category not in summary:
            summary[category] = {
                "count": 0,
                "subscribers": 0,
                "videos": 0,
                "age": 0,
                "hot_score": 0,
                "efficiency": 0
            }

        subscribers = int(ch.get("subscribers", 0))
        videos = int(ch.get("videos", 0))
        age = float(ch.get("age_months", 1))
        hot_score = float(ch.get("hot_score_sub_per_month", subscribers / max(age, 1)))
        efficiency = float(ch.get("efficiency_sub_per_video", subscribers / max(videos, 1)))

        summary[category]["count"] += 1
        summary[category]["subscribers"] += subscribers
        summary[category]["videos"] += videos
        summary[category]["age"] += age
        summary[category]["hot_score"] += hot_score
        summary[category]["efficiency"] += efficiency

    rows = []

    for niche, data in summary.items():
        count = data["count"]

        rows.append([
            niche,
            count,
            round(data["subscribers"] / count, 2),
            round(data["videos"] / count, 2),
            round(data["age"] / count, 2),
            round(data["hot_score"] / count, 2),
            round(data["efficiency"] / count, 2)
        ])

    rows.sort(key=lambda x: x[1], reverse=True)

    for row in rows:
        ws.append(row)

    header_fill = PatternFill("solid", fgColor="FCE4D6")
    header_font = Font(bold=True)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for row in range(2, ws.max_row + 1):
        ws[f"C{row}"].number_format = "#,##0.00"
        ws[f"D{row}"].number_format = "#,##0.00"
        ws[f"E{row}"].number_format = "0.00"
        ws[f"F{row}"].number_format = "#,##0.00"
        ws[f"G{row}"].number_format = "#,##0.00"

    if ws.max_row > 1:
        table_ref = f"A1:G{ws.max_row}"
        table = Table(displayName="NicheSummaryTable", ref=table_ref)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium4",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False
        )
        ws.add_table(table)

    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)

        for cell in col:
            value = str(cell.value) if cell.value is not None else ""
            max_length = max(max_length, len(value))

        ws.column_dimensions[col_letter].width = min(max_length + 3, 45)

    ws.freeze_panes = "A2"


# =========================
# MAIN
# =========================

def main():
    global channels

    print("🚀 Bắt đầu chạy niche_finder.py")
    print(f"📅 Lọc channel tạo sau: {PUBLISHED_AFTER}")

    if not API_KEY:
        print("❌ Chưa có YOUTUBE_API_KEY trong file .env")
        return

    try:
        for category, keyword_list in KEYWORDS.items():
            for keyword in keyword_list:
                keyword_key = f"{category}::{keyword}"

                if keyword_key in completed_keywords:
                    print(f"⏭️ Bỏ qua keyword đã xong: {keyword}")
                    continue

                if len(channels) >= TARGET_CHANNELS:
                    print(f"🎯 Đã đạt mục tiêu {TARGET_CHANNELS} channels.")
                    save_reports(channels)
                    return

                if not can_spend(SEARCH_COST):
                    print("⛔ Không đủ quota để search tiếp.")
                    save_reports(channels)
                    return

                video_channel_ids = search_recent_videos(keyword)

                if video_channel_ids:
                    valid = validate_channels(video_channel_ids, category)
                    channels = merge_unique_channels(channels, valid)
                    save_reports(channels)

                completed_keywords.add(keyword_key)
                save_progress()

                print(f"📌 Tổng channel đạt chuẩn hiện tại: {len(channels)}")
                time.sleep(1)

        print("✅ Hoàn tất toàn bộ keyword.")
        save_reports(channels)

    except KeyboardInterrupt:
        print("\n⛔ Người dùng dừng chương trình.")
        save_reports(channels)

    except Exception as e:
        print(f"⚠️ Lỗi không mong muốn: {e}")
        save_reports(channels)


if __name__ == "__main__":
    main()