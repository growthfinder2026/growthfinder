import os
import json
import subprocess
import pandas as pd
import streamlit as st


st.set_page_config(
    page_title="GrowthFinder",
    page_icon="📺",
    layout="wide"
)


OUTPUT_EXCEL = "niche_report.xlsx"
CHANNELS_JSON = "qualifying_channels.json"
PROGRESS_JSON = "progress.json"


def load_json(path, default):
    try:
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return default


def load_channels():
    data = load_json(CHANNELS_JSON, [])
    if not data:
        return pd.DataFrame()

    df = pd.DataFrame(data)

    rename_map = {
        "name": "Channel Name",
        "category": "Niche",
        "subscribers": "Subscribers",
        "videos": "Videos",
        "age_months": "Age",
        "hot_score_sub_per_month": "Hot Score",
        "efficiency_sub_per_video": "Efficiency",
        "url": "URL"
    }

    df = df.rename(columns=rename_map)

    keep_cols = [
        "Channel Name",
        "Niche",
        "Subscribers",
        "Videos",
        "Age",
        "Hot Score",
        "Efficiency",
        "URL"
    ]

    existing_cols = [c for c in keep_cols if c in df.columns]
    return df[existing_cols]


def load_progress():
    return load_json(PROGRESS_JSON, {
        "units_used": 0,
        "completed_keywords": [],
        "validated_channel_ids": [],
        "found_channel_ids": []
    })


def run_finder():
    try:
        subprocess.run(
            ["python", "niche_finder.py"],
            check=False,
            shell=True
        )
    except Exception as e:
        st.error(f"Lỗi khi chạy niche_finder.py: {e}")


# =========================
# HEADER
# =========================

st.markdown("""
<style>
.main {
    background-color: #f8fafc;
}
.card {
    background: white;
    padding: 22px;
    border-radius: 16px;
    box-shadow: 0 4px 14px rgba(0,0,0,0.08);
    border: 1px solid #e5e7eb;
}
.big-number {
    font-size: 34px;
    font-weight: 800;
}
.small-text {
    color: #6b7280;
    font-size: 14px;
}
</style>
""", unsafe_allow_html=True)


st.title("📺 GrowthFinder")
st.caption("YouTube niche discovery dashboard")


progress = load_progress()
df = load_channels()

qualified_count = len(df)
units_used = progress.get("units_used", 0)
keywords_done = len(progress.get("completed_keywords", []))
validated_total = len(progress.get("validated_channel_ids", []))

target_channels = 300
daily_quota = 9000
total_keywords = 90


# =========================
# TOP METRICS
# =========================

col1, col2, col3, col4 = st.columns(4)

with col1:
    st.markdown(
        f"""
        <div class="card">
            <div class="small-text">QUALIFIED CHANNELS</div>
            <div class="big-number">{qualified_count}</div>
            <div class="small-text">Target: {target_channels}</div>
        </div>
        """,
        unsafe_allow_html=True
    )

with col2:
    st.markdown(
        f"""
        <div class="card">
            <div class="small-text">QUOTA UNITS</div>
            <div class="big-number">{units_used}</div>
            <div class="small-text">/ {daily_quota}</div>
        </div>
        """,
        unsafe_allow_html=True
    )

with col3:
    st.markdown(
        f"""
        <div class="card">
            <div class="small-text">KEYWORDS DONE</div>
            <div class="big-number">{keywords_done}</div>
            <div class="small-text">/ {total_keywords}</div>
        </div>
        """,
        unsafe_allow_html=True
    )

with col4:
    st.markdown(
        f"""
        <div class="card">
            <div class="small-text">VALIDATED TOTAL</div>
            <div class="big-number">{validated_total}</div>
            <div class="small-text">IDs Checked</div>
        </div>
        """,
        unsafe_allow_html=True
    )


st.divider()


# =========================
# SEARCH STRATEGY
# =========================

left, right = st.columns([2, 1])

with left:
    st.subheader("Search Strategy")
    st.write("Video-first discovery engine targeting emerging niches.")

    quota_percent = min(units_used / daily_quota, 1)
    st.progress(quota_percent)

    st.caption(f"Daily budget usage: {quota_percent * 100:.1f}%")

    if st.button("▶ Start Discovery", type="primary"):
        with st.spinner("Đang chạy niche_finder.py..."):
            run_finder()
        st.success("Đã chạy xong. Bấm Refresh để cập nhật dữ liệu.")

    if st.button("🔄 Refresh Dashboard"):
        st.rerun()

with right:
    st.subheader("Target Criteria")

    st.info("Channel Age: < 12 months")
    st.info("Subscribers: 20K — 400K")
    st.info("Content Volume: ≤ 150 videos")


st.divider()


# =========================
# DOWNLOAD
# =========================

col_a, col_b = st.columns([1, 3])

with col_a:
    if os.path.exists(OUTPUT_EXCEL):
        with open(OUTPUT_EXCEL, "rb") as f:
            st.download_button(
                label="⬇ Download Excel",
                data=f,
                file_name="niche_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
    else:
        st.warning("Chưa có file Excel.")


# =========================
# TABLE
# =========================

st.subheader("Discovered Channels")

if df.empty:
    st.warning("Chưa có dữ liệu channel.")
else:
    sort_col = st.selectbox(
        "Sort by",
        ["Subscribers", "Hot Score", "Efficiency", "Age", "Videos"],
        index=0
    )

    ascending = st.checkbox("Sort ascending", value=False)

    if sort_col in df.columns:
        df = df.sort_values(by=sort_col, ascending=ascending)

    st.dataframe(
        df,
        use_container_width=True,
        hide_index=True
    )


# =========================
# NICHE SUMMARY
# =========================

st.divider()
st.subheader("Niche Summary")

if not df.empty and "Niche" in df.columns:
    summary = df.groupby("Niche").agg(
        Total_Channels=("Channel Name", "count"),
        Avg_Subscribers=("Subscribers", "mean"),
        Avg_Videos=("Videos", "mean"),
        Avg_Age=("Age", "mean"),
        Avg_Hot_Score=("Hot Score", "mean"),
        Avg_Efficiency=("Efficiency", "mean")
    ).reset_index()

    summary = summary.sort_values("Total_Channels", ascending=False)

    st.dataframe(
        summary,
        use_container_width=True,
        hide_index=True
    )