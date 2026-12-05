"""
================================================================================
YOUTUBE SHORTS OUTLIER & VIRAL HOOK ANALYZER — PRO EDITION
================================================================================
Công cụ nghiên cứu đối thủ, săn video Outlier, giải mã Hook 3-4 giây đầu,
phân tích từ khóa ngách và tạo kịch bản YouTube Shorts chuẩn thị trường Mỹ (US).
Chạy trực tiếp trên Google Colab (Cloudflare Tunnel), Streamlit Cloud hoặc PC.
================================================================================
"""

import io
import math
import re
import time
from collections import Counter
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import altair as alt
import numpy as np
import pandas as pd
import streamlit as st
import yt_dlp
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from youtube_transcript_api import YouTubeTranscriptApi

try:
    from google import genai
    HAS_GENAI = True
except ImportError:
    HAS_GENAI = False


# ==============================================================================
# 1. CẤU HÌNH TRANG & GIAO DIỆN TÙY CHỈNH (CUSTOM CSS)
# ==============================================================================
st.set_page_config(
    page_title="Shorts Outlier & Viral Hook Analyzer Pro",
    page_icon="🔥",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    /* Nền & khoảng cách tổng thể */
    .block-container {
        padding-top: 1.4rem;
        padding-bottom: 3rem;
        max-width: 1450px;
    }

    /* Header Banner */
    .hero-banner {
        background: linear-gradient(135deg, #0f172a 0%, #1e1b4b 50%, #3b0764 100%);
        border: 1px solid rgba(255, 255, 255, 0.12);
        border-radius: 18px;
        padding: 24px 28px;
        margin-bottom: 1.4rem;
        box-shadow: 0 10px 30px rgba(0, 0, 0, 0.25);
    }
    .hero-title {
        font-size: 2rem;
        font-weight: 800;
        color: #ffffff;
        margin: 0 0 6px 0;
        letter-spacing: -0.5px;
    }
    .hero-subtitle {
        font-size: 0.98rem;
        color: #cbd5e1;
        margin: 0;
        line-height: 1.5;
    }
    .hero-badge {
        display: inline-block;
        background: rgba(239, 68, 68, 0.2);
        border: 1px solid rgba(239, 68, 68, 0.5);
        color: #fca5a5;
        font-size: 0.75rem;
        font-weight: 700;
        padding: 3px 10px;
        border-radius: 999px;
        margin-bottom: 10px;
        text-transform: uppercase;
        letter-spacing: 0.8px;
    }

    /* KPI Metric Cards */
    .kpi-card {
        background: rgba(30, 41, 59, 0.65);
        border: 1px solid rgba(148, 163, 184, 0.18);
        border-radius: 14px;
        padding: 16px 18px;
        text-align: left;
        transition: transform 0.2s ease, border-color 0.2s ease;
    }
    .kpi-card:hover {
        transform: translateY(-2px);
        border-color: rgba(244, 63, 94, 0.45);
    }
    .kpi-label {
        font-size: 0.8rem;
        color: #94a3b8;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        margin-bottom: 4px;
    }
    .kpi-value {
        font-size: 1.7rem;
        font-weight: 800;
        color: #f8fafc;
        line-height: 1.15;
    }
    .kpi-sub {
        font-size: 0.78rem;
        color: #64748b;
        margin-top: 4px;
    }

    /* Video Gallery Cards */
    .video-card {
        background: rgba(15, 23, 42, 0.82);
        border: 1px solid rgba(148, 163, 184, 0.2);
        border-radius: 16px;
        padding: 14px;
        margin-bottom: 14px;
        transition: border-color 0.2s ease, box-shadow 0.2s ease;
    }
    .video-card:hover {
        border-color: rgba(244, 63, 94, 0.55);
        box-shadow: 0 6px 22px rgba(0, 0, 0, 0.28);
    }
    .video-title {
        font-size: 0.96rem;
        font-weight: 700;
        color: #f1f5f9;
        line-height: 1.38;
        margin: 8px 0 6px 0;
        min-height: 2.7em;
    }
    .video-title a {
        color: #f1f5f9 !important;
        text-decoration: none;
    }
    .video-title a:hover {
        color: #fb7185 !important;
        text-decoration: underline;
    }
    .video-meta {
        font-size: 0.82rem;
        color: #94a3b8;
        margin-bottom: 8px;
    }

    /* Tier Badges */
    .badge-mega {
        display: inline-block;
        background: linear-gradient(90deg, #dc2626, #ea580c);
        color: #ffffff;
        font-weight: 800;
        font-size: 0.78rem;
        padding: 3px 10px;
        border-radius: 999px;
    }
    .badge-super {
        display: inline-block;
        background: linear-gradient(90deg, #7c3aed, #db2777);
        color: #ffffff;
        font-weight: 800;
        font-size: 0.78rem;
        padding: 3px 10px;
        border-radius: 999px;
    }
    .badge-high {
        display: inline-block;
        background: linear-gradient(90deg, #0284c7, #2563eb);
        color: #ffffff;
        font-weight: 700;
        font-size: 0.78rem;
        padding: 3px 10px;
        border-radius: 999px;
    }
    .badge-good {
        display: inline-block;
        background: rgba(16, 185, 129, 0.22);
        border: 1px solid rgba(16, 185, 129, 0.5);
        color: #6ee7b7;
        font-weight: 700;
        font-size: 0.78rem;
        padding: 2px 9px;
        border-radius: 999px;
    }

    /* Tag Pills */
    .tag-pill {
        display: inline-block;
        background: rgba(99, 102, 241, 0.16);
        border: 1px solid rgba(129, 140, 248, 0.35);
        color: #c7d2fe;
        font-size: 0.72rem;
        font-weight: 600;
        padding: 2px 8px;
        border-radius: 6px;
        margin: 2px 4px 2px 0;
    }

    /* Hook Box */
    .hook-box {
        background: rgba(245, 158, 11, 0.1);
        border-left: 3px solid #f59e0b;
        border-radius: 6px;
        padding: 8px 10px;
        margin-top: 8px;
        font-size: 0.84rem;
        color: #fef3c7;
        line-height: 1.45;
    }
    .hook-box-label {
        font-size: 0.7rem;
        font-weight: 800;
        color: #fbbf24;
        text-transform: uppercase;
        letter-spacing: 0.6px;
        margin-bottom: 3px;
    }

    /* Script Vault Card */
    .script-card {
        background: rgba(15, 23, 42, 0.85);
        border: 1px solid rgba(148, 163, 184, 0.22);
        border-radius: 14px;
        padding: 16px 20px;
        margin-bottom: 14px;
    }

    /* Welcome Feature Card */
    .feature-box {
        background: rgba(30, 41, 59, 0.5);
        border: 1px solid rgba(148, 163, 184, 0.18);
        border-radius: 14px;
        padding: 18px;
        height: 100%;
    }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


# ==============================================================================
# 2. KHỞI TẠO SESSION STATE
# ==============================================================================
DEFAULT_STATE = {
    "df_outliers": pd.DataFrame(),
    "df_all_videos": pd.DataFrame(),
    "df_benchmarks": pd.DataFrame(),
    "scan_logs": [],
    "scan_timestamp": None,
    "ip_blocked_warning": False,
    "ai_report": "",
    "ai_last_mode": "",
}
for k, v in DEFAULT_STATE.items():
    if k not in st.session_state:
        st.session_state[k] = v


# ==============================================================================
# 3. CÁC HÀM XỬ LÝ DỮ LIỆU, PHÂN TÍCH OUTLIER, HOOK & XUẤT EXCEL
# ==============================================================================
STOPWORDS_EN = {
    "the", "a", "an", "and", "or", "but", "in", "on", "at", "to", "for", "of",
    "with", "by", "from", "up", "about", "into", "over", "after", "is", "are",
    "was", "were", "be", "been", "being", "have", "has", "had", "do", "does",
    "did", "will", "would", "shall", "should", "can", "could", "may", "might",
    "must", "this", "that", "these", "those", "it", "its", "he", "she", "they",
    "them", "his", "her", "their", "we", "our", "you", "your", "i", "my", "me",
    "so", "if", "as", "out", "just", "not", "no", "all", "one", "shorts",
    "short", "youtube", "video", "viral", "fyp", "trending", "part", "ep",
    "episode", "like", "get", "got", "make", "made", "than", "then", "there",
    "here", "when", "where", "who", "what", "why", "how", "which", "very",
    "really", "actually", "literally", "ever", "more", "most", "some", "any",
    "only", "still", "even", "back", "down", "off", "too", "also", "because",
    "while", "during", "before", "through", "between", "under", "again",
}

VIRAL_PATTERNS = {
    "❓ Tò mò / Câu hỏi": [
        r"\?", r"\bwhy\b", r"\bhow\b", r"\bwhat if\b", r"\bwhat happens\b",
        r"\bdid you know\b", r"\bthe truth\b", r"\bexplained\b", r"\breason\b",
        r"\bweird\b", r"\bmystery\b", r"\bsecret\b", r"\bhidden\b",
    ],
    "😱 Sốc / Cảnh báo / Tiêu cực": [
        r"\bnever\b", r"\bstop\b", r"\bmistake\b", r"\bdanger", r"\billegal\b",
        r"\bdark\b", r"\bscary\b", r"\bterrifying\b", r"\bdeadly\b", r"\bworst\b",
        r"\bdestroy", r"\bruin", r"\bbanned\b", r"\bwrong\b", r"\bcrazy\b",
        r"\binsane\b", r"\bnobody\b", r"\bshocking\b", r"\bdon't\b", r"\bdont\b",
    ],
    "🔢 Con số / Tiền bạc / Danh sách": [
        r"\$\d+", r"\b\d+%", r"\b\d+\s*(million|billion|thousand|k|m|b)\b",
        r"\btop\s*\d+\b", r"\b\d+\s*(things|ways|facts|tips|tricks|reasons|facts)\b",
        r"\bmoney\b", r"\bexpensive\b", r"\brichest\b", r"\bworth\b", r"\bcost\b",
    ],
    "🏆 Cực đoan / So sánh (vs)": [
        r"\bvs\.?\b", r"\bversus\b", r"\bbiggest\b", r"\bsmallest\b", r"\bfastest\b",
        r"\bslowest\b", r"\blargest\b", r"\brarest\b", r"\bhardest\b", r"\beasiest\b",
        r"\bworld'?s\b", r"\bonly\b", r"\bfirst\b", r"\blast\b", r"\bcheapest\b",
        r"\bstrongest\b", r"\bmost\b", r"\bextreme\b",
    ],
    "⏱️ Thời gian / Thử thách": [
        r"\b\d+\s*(sec|second|seconds|min|minute|minutes|hour|hours|day|days|week|weeks|month|months|year|years)\b",
        r"\b24\s*h", r"\bchallenge\b", r"\buntil\b", r"\bsurvive\b", r"\btried\b",
        r"\btested\b", r"\bexperiment\b",
    ],
    "📖 Kể chuyện / POV": [
        r"\bpov\b", r"\bstory\b", r"\bwhen you\b", r"\bimagine\b",
        r"\bhe didn'?t know\b", r"\bshe didn'?t know\b", r"\bwait until\b",
        r"\bwatch till\b", r"\bwait for\b", r"\bthis man\b", r"\bthis guy\b",
        r"\bthis girl\b", r"\bhappened\b",
    ],
}


def sanitize_excel_text(value) -> str:
    """Loại bỏ ký tự điều khiển không hợp lệ trong XML của Excel."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    text = str(value)
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)


def format_compact_number(num: float) -> str:
    """Hiển thị số lượng gọn đẹp kiểu YouTube (1.2M, 450K)."""
    if num is None or (isinstance(num, float) and math.isnan(num)):
        return "0"
    num = float(num)
    if num >= 1_000_000_000:
        return f"{num / 1_000_000_000:.2f}B"
    if num >= 1_000_000:
        return f"{num / 1_000_000:.2f}M"
    if num >= 1_000:
        return f"{num / 1_000:.1f}K"
    return f"{int(num):,}"


def normalize_channel_base_url(raw_url: str) -> str:
    """Chuẩn hóa URL kênh YouTube về dạng gốc sạch sẽ."""
    url = raw_url.strip()
    if not url:
        return ""
    # Nếu người dùng chỉ nhập @handle
    if url.startswith("@"):
        url = f"https://www.youtube.com/{url}"
    elif not url.startswith("http://") and not url.startswith("https://"):
        if "youtube.com" in url or "youtu.be" in url:
            url = f"https://{url}"
        else:
            url = f"https://www.youtube.com/@{url.lstrip('/')}"
    # Xóa query string và dấu / cuối
    url = url.split("?")[0].rstrip("/")
    for suffix in [
        "/shorts", "/videos", "/featured", "/streams",
        "/playlists", "/community", "/about", "/podcasts",
    ]:
        if url.lower().endswith(suffix):
            url = url[:-len(suffix)]
            break
    return url


def classify_outlier_tier(score: float) -> Tuple[str, str]:
    """Phân hạng cấp độ Outlier + class CSS tương ứng."""
    if score >= 10.0:
        return "🔥 MEGA VIRAL (10x+)", "badge-mega"
    if score >= 5.0:
        return "⚡ SUPER OUTLIER (5x-10x)", "badge-super"
    if score >= 2.5:
        return "🚀 HIGH OUTLIER (2.5x-5x)", "badge-high"
    return "📈 ABOVE AVERAGE", "badge-good"


def detect_viral_patterns(title: str, hook: str = "") -> List[str]:
    """Tự động gắn nhãn tâm lý Viral dựa trên Tiêu đề + Hook 3-4s."""
    combined = f"{title or ''} {hook or ''}".lower()
    matched = []
    for label, regex_list in VIRAL_PATTERNS.items():
        for pattern in regex_list:
            if re.search(pattern, combined):
                matched.append(label)
                break
    return matched if matched else ["🎯 Tự nhiên / Khác"]


def extract_top_keywords(titles: List[str], top_n: int = 20) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Trích xuất Từ đơn (Unigrams) và Cụm 2 từ (Bigrams) xuất hiện nhiều nhất trong tiêu đề Outlier."""
    unigrams = Counter()
    bigrams = Counter()

    for title in titles:
        if not title:
            continue
        clean = re.sub(r"#\w+", "", str(title).lower())  # Bỏ hashtag #shorts
        words = re.findall(r"[a-z0-9']+", clean)
        filtered = [w.strip("'") for w in words if len(w.strip("'")) >= 3 and w.strip("'") not in STOPWORDS_EN and not w.isdigit()]
        unigrams.update(filtered)
        for i in range(len(filtered) - 1):
            phrase = f"{filtered[i]} {filtered[i+1]}"
            bigrams[phrase] += 1

    df_uni = pd.DataFrame(unigrams.most_common(top_n), columns=["Từ khóa", "Số lần xuất hiện"])
    df_bi = pd.DataFrame(
        [(k, v) for k, v in bigrams.most_common(top_n) if v >= 2],
        columns=["Cụm từ (2 từ)", "Số lần xuất hiện"],
    )
    return df_uni, df_bi


def fetch_channel_tab_videos(
    base_url: str,
    tab: str,
    max_videos: Optional[int],
) -> Tuple[str, List[Dict], Optional[str]]:
    """Quét danh sách video từ tab /shorts hoặc /videos của một kênh bằng yt-dlp."""
    target_url = f"{base_url}/{tab}"
    ydl_opts = {
        "extract_flat": True,
        "quiet": True,
        "ignoreerrors": True,
        "no_warnings": True,
        "skip_download": True,
    }
    if max_videos is not None and max_videos > 0:
        ydl_opts["playlistend"] = int(max_videos)

    try:
        with yt_dlp.YoutubeDL(ydl_opts) as ydl:
            info = ydl.extract_info(target_url, download=False)
    except Exception as exc:
        return base_url.split("/")[-1], [], f"Lỗi kết nối yt-dlp: {exc}"

    if not info or "entries" not in info or not info["entries"]:
        return base_url.split("/")[-1], [], f"Không tìm thấy video nào trong tab /{tab}"

    channel_name = (
        info.get("channel")
        or info.get("uploader")
        or info.get("title", "").replace(" - Shorts", "").replace(" - Videos", "")
        or base_url.split("/")[-1]
    )

    records = []
    for idx, entry in enumerate(info["entries"], start=1):
        if not entry or not isinstance(entry, dict):
            continue
        vid_id = entry.get("id")
        raw_views = entry.get("view_count")
        title = entry.get("title") or ""
        duration = entry.get("duration")

        if not vid_id or raw_views is None:
            continue
        try:
            views = int(float(raw_views))
        except (ValueError, TypeError):
            continue
        if views <= 0:
            continue

        is_short = (tab == "shorts")
        watch_url = (
            f"https://www.youtube.com/shorts/{vid_id}"
            if is_short
            else f"https://www.youtube.com/watch?v={vid_id}"
        )
        thumb_url = f"https://i.ytimg.com/vi/{vid_id}/hqdefault.jpg"

        records.append({
            "Video ID": vid_id,
            "Kênh": channel_name,
            "Loại": "Shorts" if is_short else "Long-form",
            "Thứ tự mới nhất": idx,
            "Tiêu đề": title.strip(),
            "Views": views,
            "Thời lượng (s)": int(duration) if isinstance(duration, (int, float)) else None,
            "Link": watch_url,
            "Thumbnail": thumb_url,
        })

    return channel_name, records, None


def fetch_transcript_safe(
    video_id: str,
    languages: List[str],
    hook_seconds: float = 4.0,
) -> Dict:
    """
    Bóc phụ đề/lời thoại an toàn, tương thích cả youtube-transcript-api v1.x và v0.6.x.
    Tự động phân biệt lỗi 'không có phụ đề' vs 'IP Cloud bị YouTube chặn'.
    """
    try:
        ytt = YouTubeTranscriptApi()
        if hasattr(ytt, "fetch"):
            fetched = ytt.fetch(video_id, languages=languages)
            raw_segments = fetched.to_raw_data()
        else:
            raw_segments = YouTubeTranscriptApi.get_transcript(video_id, languages=languages)

        if not raw_segments:
            return {
                "hook": "",
                "script": "",
                "word_count": 0,
                "status": "no_transcript",
                "note": "Không có phụ đề",
            }

        clean_segments = []
        hook_parts = []
        for seg in raw_segments:
            txt = str(seg.get("text", "")).replace("\n", " ").strip()
            # Xóa các thẻ [Music], [Applause]
            txt = re.sub(r"\[.*?\]", "", txt).strip()
            if not txt:
                continue
            clean_segments.append(txt)
            start_t = float(seg.get("start", 0.0))
            if start_t <= hook_seconds:
                hook_parts.append(txt)

        full_script = re.sub(r"\s+", " ", " ".join(clean_segments)).strip()
        hook_text = re.sub(r"\s+", " ", " ".join(hook_parts)).strip()
        if not hook_text and full_script:
            hook_text = " ".join(full_script.split()[:18])

        word_count = len(full_script.split()) if full_script else 0
        return {
            "hook": hook_text,
            "script": full_script,
            "word_count": word_count,
            "status": "ok",
            "note": "Thành công",
        }

    except Exception as exc:
        err_msg = str(exc)
        err_low = err_msg.lower()
        if any(k in err_low for k in ["ipblocked", "requestblocked", "blocking requests", "too many requests", "429", "cloud provider"]):
            return {
                "hook": "",
                "script": "",
                "word_count": 0,
                "status": "ip_blocked",
                "note": "IP Cloud tạm bị YouTube chặn bóc phụ đề",
            }
        return {
            "hook": "",
            "script": "",
            "word_count": 0,
            "status": "no_transcript",
            "note": "Video không có lời thoại / tắt phụ đề",
        }


def build_styled_excel(
    df_outliers: pd.DataFrame,
    df_benchmarks: pd.DataFrame,
    df_uni: pd.DataFrame,
    df_bi: pd.DataFrame,
) -> bytes:
    """Tạo file Excel (.xlsx) 4 sheet chuẩn đẹp, có định dạng màu sắc và độ rộng cột tự động."""
    output = io.BytesIO()

    # Chuẩn bị bản sao sạch cho Excel
    export_cols = [
        "Kênh", "Loại", "Cấp độ", "Outlier (x)", "Views", "Median Kênh",
        "Tiêu đề", "Mẫu Viral", "Hook (3-4s đầu)", "Kịch bản đầy đủ",
        "Số từ", "Trạng thái lời thoại", "Link",
    ]
    avail_cols = [c for c in export_cols if c in df_outliers.columns]
    df_sheet1 = df_outliers[avail_cols].copy()
    for col in df_sheet1.select_dtypes(include=["object"]).columns:
        df_sheet1[col] = df_sheet1[col].apply(sanitize_excel_text)

    # Sheet 2: Kho Hook & Kịch bản (chỉ lấy các video có lời thoại)
    if "Số từ" in df_sheet1.columns:
        df_sheet2 = df_sheet1[df_sheet1["Số từ"] > 0][
            [c for c in ["Kênh", "Outlier (x)", "Views", "Tiêu đề", "Mẫu Viral", "Hook (3-4s đầu)", "Kịch bản đầy đủ", "Số từ", "Link"] if c in df_sheet1.columns]
        ].copy()
    else:
        df_sheet2 = pd.DataFrame()

    # Sheet 3: Benchmarks kênh
    df_sheet3 = df_benchmarks.copy()
    for col in df_sheet3.select_dtypes(include=["object"]).columns:
        df_sheet3[col] = df_sheet3[col].apply(sanitize_excel_text)

    # Sheet 4: Từ khóa & Cụm từ thắng lớn
    df_sheet4 = pd.concat(
        [
            df_uni.reset_index(drop=True),
            pd.DataFrame({"  ": [""] * max(len(df_uni), len(df_bi))}),
            df_bi.reset_index(drop=True),
        ],
        axis=1,
    )

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_sheet1.to_excel(writer, sheet_name="1_Top_Outliers", index=False)
        if not df_sheet2.empty:
            df_sheet2.to_excel(writer, sheet_name="2_Kho_Hook_KichBan", index=False)
        df_sheet3.to_excel(writer, sheet_name="3_ChiSo_CacKenh", index=False)
        df_sheet4.to_excel(writer, sheet_name="4_TuKhoa_Ngach", index=False)

        # Định dạng chuyên nghiệp từng sheet
        header_fill = PatternFill(start_color="1E1B4B", end_color="1E1B4B", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        mega_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
        super_fill = PatternFill(start_color="F3E8FF", end_color="F3E8FF", fill_type="solid")
        thin_side = Side(border_style="thin", color="E2E8F0")
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        for sheet_name, ws in writer.sheets.items():
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            # Header style
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = cell_border
            ws.row_dimensions[1].height = 28

            # Body style & độ rộng cột
            col_names = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
            outlier_col_idx = (col_names.index("Outlier (x)") + 1) if "Outlier (x)" in col_names else None

            for row_idx in range(2, ws.max_row + 1):
                row_fill = None
                if outlier_col_idx and sheet_name in ("1_Top_Outliers", "2_Kho_Hook_KichBan"):
                    val = ws.cell(row=row_idx, column=outlier_col_idx).value
                    if isinstance(val, (int, float)):
                        if val >= 10.0:
                            row_fill = mega_fill
                        elif val >= 5.0:
                            row_fill = super_fill

                for col_idx in range(1, ws.max_column + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    cell.border = cell_border
                    cell.font = Font(name="Calibri", size=10)
                    col_header = col_names[col_idx - 1]
                    if col_header in ("Views", "Median Kênh", "Tổng video quét", "Số Outlier", "Views cao nhất", "Trung bình Views"):
                        cell.number_format = "#,##0"
                        cell.alignment = Alignment(horizontal="right", vertical="top")
                    elif col_header in ("Outlier (x)", "Tỷ lệ Viral (%)"):
                        cell.number_format = "0.00"
                        cell.alignment = Alignment(horizontal="center", vertical="top")
                    elif col_header in ("Tiêu đề", "Hook (3-4s đầu)", "Kịch bản đầy đủ", "Mẫu Viral"):
                        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="top")
                    if row_fill:
                        cell.fill = row_fill

            # Tự chỉnh chiều rộng cột hợp lý
            custom_widths = {
                "Kênh": 18,
                "Loại": 11,
                "Cấp độ": 24,
                "Outlier (x)": 13,
                "Views": 15,
                "Median Kênh": 15,
                "Tiêu đề": 42,
                "Mẫu Viral": 28,
                "Hook (3-4s đầu)": 45,
                "Kịch bản đầy đủ": 60,
                "Số từ": 10,
                "Trạng thái lời thoại": 22,
                "Link": 38,
            }
            for col_idx in range(1, ws.max_column + 1):
                col_letter = get_column_letter(col_idx)
                header_val = str(col_names[col_idx - 1] or "")
                if header_val in custom_widths:
                    ws.column_dimensions[col_letter].width = custom_widths[header_val]
                else:
                    max_len = max(
                        len(header_val),
                        *[len(str(ws.cell(row=r, column=col_idx).value or "")) for r in range(2, min(ws.max_row + 1, 50))],
                    )
                    ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 36)

    output.seek(0)
    return output.getvalue()


def build_ai_prompt(
    df_top: pd.DataFrame,
    mode: str,
    custom_note: str = "",
) -> str:
    """Tạo Prompt chuyên sâu cho từng chế độ phân tích chiến lược YouTube Shorts US."""
    lines = []
    for idx, (_, row) in enumerate(df_top.iterrows(), start=1):
        entry = (
            f"{idx}. [{row['Outlier (x)']}x | {format_compact_number(row['Views'])} views "
            f"(Median kênh: {format_compact_number(row['Median Kênh'])})] "
            f"Kênh: {row['Kênh']} | Loại: {row['Loại']}\n"
            f"   - Tiêu đề: {row['Tiêu đề']}\n"
            f"   - Mẫu tâm lý: {row.get('Mẫu Viral', '')}"
        )
        hook = str(row.get("Hook (3-4s đầu)", "")).strip()
        script = str(row.get("Kịch bản đầy đủ", "")).strip()
        if hook:
            entry += f"\n   - Hook 3-4s đầu: \"{hook}\""
        if script:
            short_script = script[:650] + ("..." if len(script) > 650 else "")
            entry += f"\n   - Kịch bản: \"{short_script}\""
        lines.append(entry)

    dataset_block = "\n\n".join(lines)
    extra_instruction = (
        f"\n\n**Yêu cầu bổ sung từ tôi (Creator):** {custom_note.strip()}"
        if custom_note.strip()
        else ""
    )

    if mode == "🎯 Khai thác Chủ đề & Ngách con (Topic Mining)":
        task = """
Hãy đóng vai Giám đốc Nội dung YouTube Shorts chuyên thị trường Mỹ (US) và phân tích dữ liệu trên bằng TIẾNG VIỆT (giữ nguyên các tiêu đề/ví dụ tiếng Anh chuẩn gu Mỹ):

1. **Top 5 Ngách con / Chủ đề (Sub-topics) đạt Outlier cao nhất:** Nhóm các video trên thành các cụm chủ đề rõ ràng. Giải thích ngắn gọn tại sao khán giả Mỹ cực kỳ dễ dừng lướt (stop scrolling) với các chủ đề này.
2. **Giải phẫu công thức tạo Viral (Viral Formula):** Điểm chung về góc nhìn (angle), cảm xúc kích hoạt (tò mò, sợ hãi, sốc, tranh cãi, thỏa mãn...), và độ dài/nhịp điệu.
3. **15 Ý tưởng YouTube Shorts mới có tiềm năng Outlier cao:**
   - Với mỗi ý tưởng, ghi rõ: **Tiêu đề tiếng Anh (chuẩn US)** | **Câu Hook 3 giây đầu (tiếng Anh)** | **Giải thích ý tưởng ngắn gọn (tiếng Việt)** | **Gợi ý hình ảnh 3 giây đầu để giữ chân người xem**.
"""
    elif mode == "🪝 Giải mã Công thức Hook 3s đầu (Hook Blueprint)":
        task = """
Hãy đóng vai chuyên gia tối ưu tỷ lệ Xem vs Lướt đi (Viewed vs Swiped Away > 80%) cho YouTube Shorts thị trường Mỹ. Phân tích dữ liệu trên bằng TIẾNG VIỆT:

1. **Bóc tách 6 công thức Hook mở đầu mạnh nhất** rút ra từ danh sách tiêu đề & lời thoại trên.
2. **Tạo bộ 10 Khuôn mẫu Hook điền vào chỗ trống (Fill-in-the-Blank Templates bằng tiếng Anh)** để tôi có thể áp dụng hàng loạt cho các video mới (kèm 1 ví dụ cụ thể cho mỗi khuôn mẫu).
3. **Phân tích nhịp giữ chân (Retention Structure):** Từ các kịch bản trên (hoặc cấu trúc chủ đề), cách mở vấn đề -> đẩy cao trào -> tạo vòng lặp (loop ending) như thế nào để tăng Average Percentage Viewed > 100%?
4. **Những sai lầm cần tránh** khi làm Hook cho khán giả Mỹ (dài dòng, giới thiệu thừa thãi, từ ngữ không tự nhiên...).
"""
    elif mode == "✍️ Viết 5 Kịch bản Shorts hoàn chỉnh (US Script Writer)":
        task = """
Dựa trên các chủ đề và công thức Outlier mạnh nhất trong dữ liệu trên, hãy viết cho tôi **5 Kịch bản YouTube Shorts hoàn chỉnh** (dài khoảng 45–55 giây, ~110–140 từ tiếng Anh mỗi kịch bản) chuẩn giọng điệu tự nhiên của người Mỹ (ngắn gọn, sắc bén, nhịp nhanh, không văn vở kiểu sách giáo khoa).

Mỗi kịch bản trình bày rõ ràng theo cấu trúc:
- **Tiêu đề tiếng Anh (Tối ưu tìm kiếm & tò mò)**
- **[0-3s] VISUAL + HOOK (Tiếng Anh):** Mô tả cảnh mở đầu gây chú ý + câu thoại Hook cực dính.
- **[3-45s] BODY SCRIPT (Tiếng Anh):** Kịch bản đọc voiceover chia từng đoạn ngắn (kèm gợi ý cảnh quay/B-roll trong ngoặc vuông `[...]`).
- **[45-55s] PAYOFF & LOOP ENDING (Tiếng Anh):** Câu kết bất ngờ hoặc câu nối mượt quay lại đầu video (loop) để kéo thêm lượt xem lặp lại.
- **Tóm tắt ý đồ & bản dịch nhanh (Tiếng Việt).**
"""
    else:  # Phân tích lỗ hổng đối thủ
        task = """
Hãy đóng vai Chiến lược gia Tăng trưởng Kênh YouTube mới tại thị trường Mỹ (0 subscribers). Dựa trên dữ liệu Outlier từ các kênh đối thủ trên, hãy phân tích bằng TIẾNG VIỆT:

1. **Điểm yếu & Lỗ hổng nội dung (Content Gaps):** Đối thủ đang làm tốt điều gì, và còn những góc khai thác/ngách phụ nào đang có nhu cầu cao nhưng họ chưa đào sâu?
2. **Chiến lược "Đứng trên vai người khổng lồ" (Remake thông minh không vi phạm bản quyền):** Cách nâng cấp (upgrade) 5 ý tưởng Outlier mạnh nhất trong danh sách trên thành phiên bản hay hơn, dễ viral hơn cho kênh mới.
3. **Kế hoạch 14 ngày test kênh US (14-Day Launch Roadmap):** Gợi ý lịch đăng, 7 chủ đề đầu tiên nên ưu tiên làm trước để thuật toán nhanh chóng nhận diện đúng tệp khán giả Hoa Kỳ.
"""

    return f"""Dưới đây là dữ liệu Top {len(df_top)} video đạt chỉ số Outlier cao nhất (lượt xem vượt trội so với trung vị của kênh) được quét thực tế từ YouTube:

{dataset_block}

---
{task.strip()}{extra_instruction}
"""


# ==============================================================================
# 4. GIAO DIỆN HEADER CHÍNH
# ==============================================================================
st.markdown(
    """
    <div class="hero-banner">
        <div class="hero-badge">🔥 PRO ANALYTICS • YOUTUBE SHORTS US RESEARCH</div>
        <h1 class="hero-title">YouTube Shorts Outlier &amp; Viral Hook Analyzer</h1>
        <p class="hero-subtitle">
            Quét hàng loạt kênh đối thủ • Tính điểm <b>Outlier chuẩn Trung vị (Median)</b> • Tự động gắn nhãn tâm lý Viral •
            Bóc tách <b>Hook 3–4 giây đầu &amp; Kịch bản</b> • Xuất Excel 4 sheet &amp; Phân tích chiến lược bằng AI.
        </p>
    </div>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 5. SIDEBAR — BẢNG ĐIỀU KHIỂN QUÉT KÊNH
# ==============================================================================
with st.sidebar:
    st.markdown("## ⚙️ Bảng Điều Khiển")

    raw_channels = st.text_area(
        "📺 Danh sách kênh YouTube (mỗi dòng 1 kênh):",
        value="https://www.youtube.com/@ZachDFilms\nhttps://www.youtube.com/@DylanPage",
        height=135,
        placeholder="https://www.youtube.com/@TenKenh1\n@TenKenh2\nhttps://www.youtube.com/channel/UC...",
        help="Hỗ trợ link kênh đầy đủ, link /shorts, link /channel/... hoặc chỉ cần gõ @handle.",
    )

    scan_mode = st.selectbox(
        "🎬 Loại video cần quét:",
        options=[
            "YouTube Shorts (Khuyên dùng)",
            "Video dài (Long-form)",
            "Cả hai (Shorts + Video dài)",
        ],
        index=0,
    )

    scan_all_videos = st.checkbox(
        "Quét TOÀN BỘ video trên kênh (chậm hơn với kênh >1.000 video)",
        value=False,
    )
    if not scan_all_videos:
        max_videos = st.slider(
            "Số video gần nhất mỗi kênh:",
            min_value=30,
            max_value=500,
            value=150,
            step=10,
            help="150–250 video gần nhất thường phản ánh chính xác nhất xu hướng hiện tại của kênh.",
        )
    else:
        max_videos = None

    st.markdown("---")
    st.markdown("### 🎯 Bộ lọc tìm Outlier")

    col_f1, col_f2 = st.columns(2)
    with col_f1:
        min_outlier = st.number_input(
            "Outlier tối thiểu (x):",
            min_value=1.2,
            max_value=50.0,
            value=2.5,
            step=0.5,
            help="Ví dụ 2.5x = video có views gấp ít nhất 2.5 lần trung vị của kênh đó.",
        )
    with col_f2:
        min_views = st.number_input(
            "Views tối thiểu:",
            min_value=0,
            max_value=100_000_000,
            value=50_000,
            step=10_000,
            help="Lọc bỏ các video quá ít lượt xem.",
        )

    st.markdown("---")
    st.markdown("### 🎙️ Bóc Hook & Kịch bản (Transcript)")

    enable_transcript = st.toggle(
        "Tự động bóc Hook 3–4s & Kịch bản",
        value=True,
        help="Lấy lời thoại thực tế của các video Outlier cao nhất để học cấu trúc Hook.",
    )
    if enable_transcript:
        top_n_transcript = st.slider(
            "Số Top Outlier muốn bóc lời thoại:",
            min_value=5,
            max_value=40,
            value=15,
            step=5,
        )
        hook_window = st.slider(
            "Độ dài đoạn Hook đầu (giây):",
            min_value=3.0,
            max_value=6.0,
            value=4.0,
            step=0.5,
        )
        lang_input = st.text_input(
            "Ngôn ngữ phụ đề ưu tiên:",
            value="en, en-US, en-GB, vi",
            help="Ngăn cách bằng dấu phẩy. Mặc định ưu tiên tiếng Anh (US/UK) trước.",
        )
    else:
        top_n_transcript = 0
        hook_window = 4.0
        lang_input = "en, en-US, en-GB, vi"

    st.markdown("---")
    st.markdown("### 🤖 Cấu hình AI (Tùy chọn)")
    gemini_api_key = st.text_input(
        "Gemini API Key (Miễn phí):",
        type="password",
        placeholder="Để trống nếu muốn copy Prompt miễn phí",
        help="Lấy key miễn phí tại aistudio.google.com/apikey. Nếu bỏ trống, Tab AI vẫn tự tạo Prompt chuẩn để bạn copy dùng bên ngoài.",
    )
    gemini_model = st.selectbox(
        "Model Gemini:",
        options=["gemini-2.5-flash", "gemini-2.5-pro"],
        index=0,
    )

    st.markdown("")
    run_scan_btn = st.button(
        "🚀 BẮT ĐẦU QUÉT & PHÂN TÍCH",
        type="primary",
        use_container_width=True,
    )

    if not st.session_state.df_outliers.empty:
        if st.button("🗑️ Xóa dữ liệu hiện tại", use_container_width=True):
            for k, v in DEFAULT_STATE.items():
                st.session_state[k] = v.copy() if isinstance(v, (pd.DataFrame, list)) else v
            st.rerun()


# ==============================================================================
# 6. TIẾN TRÌNH QUÉT KÊNH & XỬ LÝ DỮ LIỆU
# ==============================================================================
if run_scan_btn:
    # Làm sạch danh sách kênh đầu vào
    raw_lines = [line.strip() for line in raw_channels.splitlines() if line.strip()]
    unique_channels = []
    seen_ch = set()
    for line in raw_lines:
        norm = normalize_channel_base_url(line)
        if norm and norm.lower() not in seen_ch:
            seen_ch.add(norm.lower())
            unique_channels.append(norm)

    if not unique_channels:
        st.error("⚠️ Vui lòng nhập ít nhất 1 đường link kênh YouTube ở thanh bên trái!")
        st.stop()

    tabs_to_scan = (
        ["shorts"]
        if scan_mode == "YouTube Shorts (Khuyên dùng)"
        else ["videos"]
        if scan_mode == "Video dài (Long-form)"
        else ["shorts", "videos"]
    )

    total_tasks = len(unique_channels) * len(tabs_to_scan)
    progress_bar = st.progress(0, text="🔄 Đang khởi tạo trình quét YouTube...")
    status_container = st.status("🔍 Đang quét dữ liệu từ các kênh YouTube...", expanded=True)

    all_videos_frames = []
    outlier_frames = []
    benchmark_rows = []
    logs = []
    task_done = 0

    with status_container:
        for ch_base in unique_channels:
            for tab in tabs_to_scan:
                task_done += 1
                pct = min(int((task_done / (total_tasks + 1)) * 65), 65)
                progress_bar.progress(pct, text=f"🔍 Đang quét ({task_done}/{total_tasks}): {ch_base}/{tab}")
                st.write(f"📡 Đang quét **{ch_base}/{tab}** ...")

                ch_name, records, err = fetch_channel_tab_videos(ch_base, tab, max_videos)
                if err:
                    msg = f"⚠️ `{ch_base}/{tab}`: {err}"
                    st.warning(msg)
                    logs.append(msg)
                    continue

                if len(records) < 3:
                    msg = f"⚠️ **{ch_name}** (`/{tab}`): Chỉ có {len(records)} video hợp lệ (cần tối thiểu 3 video để tính trung vị)."
                    st.warning(msg)
                    logs.append(msg)
                    continue

                df_ch = pd.DataFrame(records)
                median_views = float(df_ch["Views"].median())
                mean_views = float(df_ch["Views"].mean())
                p75_views = float(df_ch["Views"].quantile(0.75))
                max_v = int(df_ch["Views"].max())

                if median_views <= 0:
                    continue

                df_ch["Median Kênh"] = int(median_views)
                df_ch["Mean Kênh"] = int(mean_views)
                df_ch["Outlier (x)"] = (df_ch["Views"] / median_views).round(2)

                tiers = df_ch["Outlier (x)"].apply(classify_outlier_tier)
                df_ch["Cấp độ"] = tiers.apply(lambda x: x[0])
                df_ch["Badge CSS"] = tiers.apply(lambda x: x[1])

                all_videos_frames.append(df_ch)

                df_ch_out = df_ch[
                    (df_ch["Outlier (x)"] >= min_outlier) & (df_ch["Views"] >= min_views)
                ].copy()
                outlier_frames.append(df_ch_out)

                viral_rate = round((len(df_ch_out) / len(df_ch)) * 100, 1)
                benchmark_rows.append({
                    "Kênh": ch_name,
                    "Loại": "Shorts" if tab == "shorts" else "Long-form",
                    "Tổng video quét": len(df_ch),
                    "Median Kênh": int(median_views),
                    "Trung bình Views": int(mean_views),
                    "P75 Views": int(p75_views),
                    "Views cao nhất": max_v,
                    "Số Outlier": len(df_ch_out),
                    "Tỷ lệ Viral (%)": viral_rate,
                })

                ok_msg = (
                    f"✅ **{ch_name}** (`/{tab}`): Quét **{len(df_ch)}** video | "
                    f"Median: **{format_compact_number(median_views)}** | "
                    f"Tìm thấy **{len(df_ch_out)}** Outlier (≥ {min_outlier}x)"
                )
                st.write(ok_msg)
                logs.append(ok_msg)

        # Gộp kết quả Outlier
        if outlier_frames:
            df_outliers = (
                pd.concat(outlier_frames, ignore_index=True)
                .drop_duplicates(subset=["Video ID"])
                .sort_values(by=["Outlier (x)", "Views"], ascending=[False, False])
                .reset_index(drop=True)
            )
        else:
            df_outliers = pd.DataFrame()

        df_all_videos = (
            pd.concat(all_videos_frames, ignore_index=True)
            if all_videos_frames
            else pd.DataFrame()
        )
        df_benchmarks = pd.DataFrame(benchmark_rows)

        # Khởi tạo cột Transcript & Mẫu Viral
        ip_blocked_flag = False
        if not df_outliers.empty:
            df_outliers["Hook (3-4s đầu)"] = ""
            df_outliers["Kịch bản đầy đủ"] = ""
            df_outliers["Số từ"] = 0
            df_outliers["Trạng thái lời thoại"] = "Chưa bóc"

            # Bóc Transcript cho Top N Outlier
            if enable_transcript and top_n_transcript > 0:
                langs = [l.strip() for l in lang_input.split(",") if l.strip()]
                if not langs:
                    langs = ["en", "en-US", "en-GB", "vi"]

                limit_n = min(top_n_transcript, len(df_outliers))
                st.write(f"🎙️ Đang bóc Hook {hook_window}s đầu & Kịch bản cho **Top {limit_n}** video Outlier...")
                consecutive_ip_blocks = 0

                for i in range(limit_n):
                    pct = 65 + int(((i + 1) / limit_n) * 32)
                    progress_bar.progress(pct, text=f"🎙️ Đang bóc lời thoại video {i + 1}/{limit_n}...")

                    if consecutive_ip_blocks >= 3:
                        ip_blocked_flag = True
                        df_outliers.loc[i:, "Trạng thái lời thoại"] = "Bỏ qua (IP Cloud bị chặn)"
                        st.warning(
                            "⚠️ IP máy chủ Cloud hiện tại tạm bị YouTube giới hạn lấy phụ đề tự động. "
                            "Tool đã dừng bóc phụ đề để tiết kiệm thời gian — toàn bộ dữ liệu Outlier & Tiêu đề vẫn đầy đủ 100%!"
                        )
                        break

                    vid_id = df_outliers.loc[i, "Video ID"]
                    res = fetch_transcript_safe(vid_id, languages=langs, hook_seconds=hook_window)

                    df_outliers.loc[i, "Hook (3-4s đầu)"] = res["hook"]
                    df_outliers.loc[i, "Kịch bản đầy đủ"] = res["script"]
                    df_outliers.loc[i, "Số từ"] = res["word_count"]
                    df_outliers.loc[i, "Trạng thái lời thoại"] = res["note"]

                    if res["status"] == "ip_blocked":
                        consecutive_ip_blocks += 1
                    else:
                        consecutive_ip_blocks = 0

                    time.sleep(0.25)

            # Gắn nhãn mẫu tâm lý Viral (kết hợp cả Tiêu đề + Hook vừa bóc!)
            patterns_list = [
                detect_viral_patterns(r["Tiêu đề"], r["Hook (3-4s đầu)"])
                for _, r in df_outliers.iterrows()
            ]
            df_outliers["Danh sách nhãn"] = patterns_list
            df_outliers["Mẫu Viral"] = [" • ".join(p) for p in patterns_list]

        progress_bar.progress(100, text="✅ Hoàn tất quét & phân tích!")
        status_container.update(
            label=f"✅ Hoàn tất! Tìm thấy {len(df_outliers)} video Outlier từ {len(df_benchmarks)} bảng kênh.",
            state="complete",
            expanded=False,
        )

    # Lưu kết quả vào Session State
    st.session_state.df_outliers = df_outliers
    st.session_state.df_all_videos = df_all_videos
    st.session_state.df_benchmarks = df_benchmarks
    st.session_state.scan_logs = logs
    st.session_state.scan_timestamp = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    st.session_state.ip_blocked_warning = ip_blocked_flag
    st.session_state.ai_report = ""

    time.sleep(0.4)
    progress_bar.empty()


# ==============================================================================
# 7. HIỂN THỊ DASHBOARD KẾT QUẢ (5 TABS)
# ==============================================================================
df_out = st.session_state.df_outliers
df_all = st.session_state.df_all_videos
df_bench = st.session_state.df_benchmarks

if not df_out.empty:
    # Thông báo nhẹ nếu IP Cloud bị giới hạn phụ đề
    if st.session_state.ip_blocked_warning:
        st.info(
            "💡 **Mẹo nhỏ:** IP Google Colab phiên này tạm bị YouTube giới hạn bóc phụ đề tự động. "
            "Tuy nhiên toàn bộ **Tiêu đề, Views, Điểm Outlier, Mẫu Viral, Từ khóa & AI Phân tích** vẫn hoạt động hoàn hảo 100%!"
        )

    # ---------------- KPI METRICS BAR ----------------
    total_scanned = len(df_all)
    total_outliers = len(df_out)
    max_outlier_val = float(df_out["Outlier (x)"].max())
    avg_outlier_views = float(df_out["Views"].mean())
    scripts_extracted = int((df_out["Số từ"] > 0).sum()) if "Số từ" in df_out.columns else 0

    k1, k2, k3, k4, k5 = st.columns(5)
    with k1:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Tổng Video Đã Quét</div>
                <div class="kpi-value">{total_scanned:,}</div>
                <div class="kpi-sub">Từ {df_bench['Kênh'].nunique()} kênh YouTube</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k2:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Video Outlier Đạt Chuẩn</div>
                <div class="kpi-value" style="color:#fb7185;">{total_outliers:,}</div>
                <div class="kpi-sub">Tỷ lệ lọc: {(total_outliers / max(total_scanned, 1) * 100):.1f}%</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k3:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Đỉnh Outlier Cao Nhất</div>
                <div class="kpi-value" style="color:#fbbf24;">{max_outlier_val:.1f}x</div>
                <div class="kpi-sub">Gấp {max_outlier_val:.1f} lần trung vị kênh</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k4:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Views TB Nhóm Outlier</div>
                <div class="kpi-value" style="color:#38bdf8;">{format_compact_number(avg_outlier_views)}</div>
                <div class="kpi-sub">Cao nhất: {format_compact_number(df_out['Views'].max())}</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with k5:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Kịch Bản Đã Bóc</div>
                <div class="kpi-value" style="color:#34d399;">{scripts_extracted}</div>
                <div class="kpi-sub">Cập nhật: {st.session_state.scan_timestamp or ''}</div>
            </div>""",
            unsafe_allow_html=True,
        )

    st.markdown("")

    # ---------------- THANH LỌC TƯƠNG TÁC TOÀN CỤC ----------------
    with st.expander("🔎 Bộ Lọc & Sắp Xếp Nhanh (Áp dụng cho tất cả các Tab bên dưới)", expanded=True):
        fc1, fc2, fc3, fc4 = st.columns([1.4, 1.3, 1.3, 1.2])
        with fc1:
            sel_channels = st.multiselect(
                "Chọn Kênh:",
                options=sorted(df_out["Kênh"].unique().tolist()),
                default=sorted(df_out["Kênh"].unique().tolist()),
            )
        with fc2:
            sel_tiers = st.multiselect(
                "Cấp độ Outlier:",
                options=df_out["Cấp độ"].unique().tolist(),
                default=df_out["Cấp độ"].unique().tolist(),
            )
        with fc3:
            all_pattern_tags = sorted(
                list({tag for sublist in df_out["Danh sách nhãn"] for tag in sublist})
            )
            sel_patterns = st.multiselect(
                "Lọc theo Mẫu Viral:",
                options=all_pattern_tags,
                default=[],
                placeholder="Tất cả mẫu tâm lý...",
            )
        with fc4:
            sort_option = st.selectbox(
                "Sắp xếp theo:",
                options=[
                    "Outlier Score (Cao → Thấp)",
                    "Lượt xem Views (Cao → Thấp)",
                    "Độ dài kịch bản (Nhiều từ nhất)",
                    "Video mới đăng gần đây",
                ],
                index=0,
            )

        search_kw = st.text_input(
            "Tìm từ khóa trong Tiêu đề / Hook / Kịch bản:",
            placeholder="Ví dụ: money, airplane, shark, secret, never...",
        )

    # Áp dụng bộ lọc
    df_view = df_out.copy()
    if sel_channels:
        df_view = df_view[df_view["Kênh"].isin(sel_channels)]
    if sel_tiers:
        df_view = df_view[df_view["Cấp độ"].isin(sel_tiers)]
    if sel_patterns:
        df_view = df_view[
            df_view["Danh sách nhãn"].apply(lambda tags: any(t in tags for t in sel_patterns))
        ]
    if search_kw.strip():
        kw_low = search_kw.strip().lower()
        df_view = df_view[
            df_view["Tiêu đề"].str.lower().str.contains(kw_low, na=False)
            | df_view["Hook (3-4s đầu)"].str.lower().str.contains(kw_low, na=False)
            | df_view["Kịch bản đầy đủ"].str.lower().str.contains(kw_low, na=False)
        ]

    if sort_option == "Outlier Score (Cao → Thấp)":
        df_view = df_view.sort_values(by=["Outlier (x)", "Views"], ascending=[False, False])
    elif sort_option == "Lượt xem Views (Cao → Thấp)":
        df_view = df_view.sort_values(by=["Views", "Outlier (x)"], ascending=[False, False])
    elif sort_option == "Độ dài kịch bản (Nhiều từ nhất)":
        df_view = df_view.sort_values(by=["Số từ", "Outlier (x)"], ascending=[False, False])
    else:
        df_view = df_view.sort_values(by=["Thứ tự mới nhất", "Outlier (x)"], ascending=[True, False])

    df_view = df_view.reset_index(drop=True)

    # Tính từ khóa từ tập df_view hiện tại
    df_uni_kw, df_bi_kw = extract_top_keywords(df_view["Tiêu đề"].tolist(), top_n=20)

    # ---------------- 5 TABS CHỨC NĂNG ----------------
    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        f"🎬 Gallery Outlier ({len(df_view)})",
        "📊 Bảng Dữ Liệu & Xuất Excel",
        "📈 Biểu Đồ & Từ Khóa Ngách",
        f"🪝 Kho Hook & Kịch Bản ({int((df_view['Số từ'] > 0).sum()) if not df_view.empty else 0})",
        "🤖 AI Chiến Lược & Viết Kịch Bản US",
    ])

    # ==========================================================================
    # TAB 1: GALLERY VIDEO OUTLIER (CARD GRID VIEW)
    # ==========================================================================
    with tab1:
        if df_view.empty:
            st.warning("Không có video nào khớp với bộ lọc hiện tại. Hãy nới lỏng bộ lọc phía trên!")
        else:
            items_per_page = 12
            total_pages = max(1, math.ceil(len(df_view) / items_per_page))
            p_col1, p_col2 = st.columns([3, 1])
            with p_col1:
                st.caption(
                    f"Đang hiển thị **{len(df_view)}** video Outlier (mỗi trang {items_per_page} video). "
                    f"Bấm vào tiêu đề để mở trực tiếp trên YouTube."
                )
            with p_col2:
                current_page = st.number_input(
                    "Trang:",
                    min_value=1,
                    max_value=total_pages,
                    value=1,
                    step=1,
                    key="gallery_page",
                )

            start_idx = (current_page - 1) * items_per_page
            page_df = df_view.iloc[start_idx : start_idx + items_per_page]

            cols_per_row = 3
            for row_start in range(0, len(page_df), cols_per_row):
                cols = st.columns(cols_per_row)
                chunk = page_df.iloc[row_start : row_start + cols_per_row]
                for col_i, (_, v) in enumerate(chunk.iterrows()):
                    with cols[col_i]:
                        badge_html = f'<span class="{v["Badge CSS"]}">{v["Outlier (x)"]:.1f}x • {v["Cấp độ"]}</span>'
                        tags_html = "".join([f'<span class="tag-pill">{t}</span>' for t in v["Danh sách nhãn"]])
                        safe_title = v["Tiêu đề"].replace("<", "&lt;").replace(">", "&gt;")

                        hook_html = ""
                        if str(v["Hook (3-4s đầu)"]).strip():
                            safe_hook = str(v["Hook (3-4s đầu)"]).replace("<", "&lt;").replace(">", "&gt;")
                            hook_html = f"""
                            <div class="hook-box">
                                <div class="hook-box-label">🪝 Hook 3–4s đầu</div>
                                “{safe_hook}”
                            </div>
                            """

                        st.markdown('<div class="video-card">', unsafe_allow_html=True)
                        st.image(v["Thumbnail"], use_container_width=True)
                        st.markdown(
                            f"""
                            <div style="margin-top:8px;">{badge_html}</div>
                            <div class="video-title">
                                <a href="{v['Link']}" target="_blank">{safe_title} ↗</a>
                            </div>
                            <div class="video-meta">
                                📺 <b>{v['Kênh']}</b> • 👁️ <b>{format_compact_number(v['Views'])}</b>
                                (Median: {format_compact_number(v['Median Kênh'])})
                            </div>
                            <div>{tags_html}</div>
                            {hook_html}
                            """,
                            unsafe_allow_html=True,
                        )

                        if str(v["Kịch bản đầy đủ"]).strip():
                            with st.expander(f"📄 Xem toàn bộ kịch bản ({v['Số từ']} từ)"):
                                st.write(v["Kịch bản đầy đủ"])

                        st.markdown("</div>", unsafe_allow_html=True)

    # ==========================================================================
    # TAB 2: BẢNG DỮ LIỆU & XUẤT EXCEL CHUYÊN NGHIỆP
    # ==========================================================================
    with tab2:
        if df_view.empty:
            st.warning("Không có dữ liệu để hiển thị.")
        else:
            dl1, dl2, dl3 = st.columns([1.4, 1.4, 2.2])
            with dl1:
                excel_bytes = build_styled_excel(df_view, df_bench, df_uni_kw, df_bi_kw)
                st.download_button(
                    label="📥 Tải Báo Cáo Excel Pro (.xlsx — 4 Sheet)",
                    data=excel_bytes,
                    file_name=f"shorts_outliers_pro_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                )
            with dl2:
                csv_cols = [
                    "Kênh", "Loại", "Cấp độ", "Outlier (x)", "Views", "Median Kênh",
                    "Tiêu đề", "Mẫu Viral", "Hook (3-4s đầu)", "Kịch bản đầy đủ", "Link",
                ]
                csv_data = df_view[[c for c in csv_cols if c in df_view.columns]].to_csv(
                    index=False
                ).encode("utf-8-sig")
                st.download_button(
                    label="📄 Tải File CSV Nhanh (.csv)",
                    data=csv_data,
                    file_name=f"shorts_outliers_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
                    mime="text/csv",
                    use_container_width=True,
                )
            with dl3:
                st.caption(
                    "File Excel gồm 4 sheet tự định dạng đẹp: **1_Top_Outliers**, "
                    "**2_Kho_Hook_KichBan**, **3_ChiSo_CacKenh**, **4_TuKhoa_Ngach**."
                )

            display_cols = [
                "Kênh", "Loại", "Cấp độ", "Outlier (x)", "Views", "Median Kênh",
                "Tiêu đề", "Mẫu Viral", "Hook (3-4s đầu)", "Số từ", "Link",
            ]
            max_bar_val = float(df_view["Outlier (x)"].max()) if not df_view.empty else 10.0
            st.dataframe(
                df_view[display_cols],
                use_container_width=True,
                height=560,
                column_config={
                    "Outlier (x)": st.column_config.ProgressColumn(
                        "Outlier (x)",
                        format="%.2fx",
                        min_value=0.0,
                        max_value=max(max_bar_val, 5.0),
                    ),
                    "Views": st.column_config.NumberColumn("Views", format="%d"),
                    "Median Kênh": st.column_config.NumberColumn("Median Kênh", format="%d"),
                    "Link": st.column_config.LinkColumn("Mở YouTube", display_text="Xem Video ↗"),
                },
            )

    # ==========================================================================
    # TAB 3: BIỂU ĐỒ PHÂN TÍCH & TỪ KHÓA NGÁCH
    # ==========================================================================
    with tab3:
        if df_view.empty:
            st.warning("Không đủ dữ liệu để vẽ biểu đồ.")
        else:
            st.subheader("1️⃣ Bảng So Sánh Hiệu Suất Các Kênh (Benchmarks)")
            st.dataframe(
                df_bench,
                use_container_width=True,
                column_config={
                    "Median Kênh": st.column_config.NumberColumn(format="%d"),
                    "Trung bình Views": st.column_config.NumberColumn(format="%d"),
                    "P75 Views": st.column_config.NumberColumn(format="%d"),
                    "Views cao nhất": st.column_config.NumberColumn(format="%d"),
                    "Tỷ lệ Viral (%)": st.column_config.ProgressColumn(
                        "Tỷ lệ Viral (%)", format="%.1f%%", min_value=0, max_value=100
                    ),
                },
            )

            st.markdown("---")
            ch_left, ch_right = st.columns(2)

            with ch_left:
                st.subheader("2️⃣ Phân Bố Độ Bùng Nổ (Views vs Outlier)")
                scatter_df = pd.DataFrame({
                    "views": df_view["Views"],
                    "outlier_score": df_view["Outlier (x)"],
                    "channel": df_view["Kênh"],
                    "title": df_view["Tiêu đề"],
                })
                scatter_chart = (
                    alt.Chart(scatter_df)
                    .mark_circle(size=95, opacity=0.82)
                    .encode(
                        x=alt.X("views:Q", title="Lượt xem (Views)", scale=alt.Scale(type="log")),
                        y=alt.Y("outlier_score:Q", title="Điểm Outlier (x lần Median)"),
                        color=alt.Color("channel:N", title="Kênh"),
                        tooltip=[
                            alt.Tooltip("channel:N", title="Kênh"),
                            alt.Tooltip("title:N", title="Tiêu đề"),
                            alt.Tooltip("views:Q", title="Views", format=","),
                            alt.Tooltip("outlier_score:Q", title="Outlier (x)", format=".2f"),
                        ],
                    )
                    .properties(height=360)
                    .interactive()
                )
                st.altair_chart(scatter_chart, use_container_width=True)

            with ch_right:
                st.subheader("3️⃣ Công Thức Tâm Lý Viral Hiệu Quả Nhất")
                pat_records = []
                for _, row in df_view.iterrows():
                    for tag in row["Danh sách nhãn"]:
                        pat_records.append({"pattern": tag, "score": row["Outlier (x)"]})
                df_pat = pd.DataFrame(pat_records)
                df_pat_agg = (
                    df_pat.groupby("pattern", as_index=False)
                    .agg(count=("score", "count"), avg_score=("score", "mean"))
                    .sort_values("count", ascending=False)
                )
                pat_chart = (
                    alt.Chart(df_pat_agg)
                    .mark_bar(cornerRadiusEnd=6)
                    .encode(
                        x=alt.X("count:Q", title="Số lượng video Outlier"),
                        y=alt.Y("pattern:N", sort="-x", title=""),
                        color=alt.Color("avg_score:Q", title="Outlier TB (x)", scale=alt.Scale(scheme="inferno")),
                        tooltip=[
                            alt.Tooltip("pattern:N", title="Mẫu tâm lý"),
                            alt.Tooltip("count:Q", title="Số video"),
                            alt.Tooltip("avg_score:Q", title="Outlier TB (x)", format=".2f"),
                        ],
                    )
                    .properties(height=360)
                )
                st.altair_chart(pat_chart, use_container_width=True)

            st.markdown("---")
            st.subheader("4️⃣ Từ Khóa & Cụm Từ Xuất Hiện Nhiều Nhất Trong Tiêu Đề Outlier")
            kw1, kw2 = st.columns(2)
            with kw1:
                if not df_uni_kw.empty:
                    uni_plot = df_uni_kw.head(15).rename(columns={"Từ khóa": "word", "Số lần xuất hiện": "freq"})
                    c_uni = (
                        alt.Chart(uni_plot)
                        .mark_bar(color="#38bdf8", cornerRadiusEnd=5)
                        .encode(
                            x=alt.X("freq:Q", title="Số lần xuất hiện"),
                            y=alt.Y("word:N", sort="-x", title="Top 15 Từ đơn"),
                            tooltip=["word:N", "freq:Q"],
                        )
                        .properties(height=360)
                    )
                    st.altair_chart(c_uni, use_container_width=True)
                else:
                    st.info("Chưa đủ tiêu đề để thống kê từ đơn.")

            with kw2:
                if not df_bi_kw.empty:
                    bi_plot = df_bi_kw.head(15).rename(columns={"Cụm từ (2 từ)": "phrase", "Số lần xuất hiện": "freq"})
                    c_bi = (
                        alt.Chart(bi_plot)
                        .mark_bar(color="#f43f5e", cornerRadiusEnd=5)
                        .encode(
                            x=alt.X("freq:Q", title="Số lần xuất hiện"),
                            y=alt.Y("phrase:N", sort="-x", title="Top Cụm 2 từ (Ngách con)"),
                            tooltip=["phrase:N", "freq:Q"],
                        )
                        .properties(height=360)
                    )
                    st.altair_chart(c_bi, use_container_width=True)
                else:
                    st.info("Chưa có cụm 2 từ nào lặp lại ≥ 2 lần trong danh sách đang lọc.")

    # ==========================================================================
    # TAB 4: KHO HOOK & KỊCH BẢN VIRAL (SCRIPT VAULT)
    # ==========================================================================
    with tab4:
        df_scripts = df_view[df_view["Số từ"] > 0].copy() if not df_view.empty else pd.DataFrame()
        if df_scripts.empty:
            st.info(
                "Hiện chưa có video nào bóc được lời thoại trong danh sách đang lọc "
                "(do bạn tắt tùy chọn bóc lời thoại, video không có phụ đề, hoặc IP Cloud tạm bị YouTube giới hạn).\n\n"
                "👉 Bạn vẫn có thể sang **Tab 5 (AI Chiến Lược)** để phân tích sâu chủ đề & viết kịch bản từ Tiêu đề + Mẫu Viral!"
            )
        else:
            avg_words = int(df_scripts["Số từ"].mean())
            med_words = int(df_scripts["Số từ"].median())
            st.success(
                f"🎙️ Đã thu thập **{len(df_scripts)}** kịch bản thắng lớn | "
                f"Độ dài trung bình: **{avg_words} từ/Short** (Trung vị: **{med_words} từ** — khoảng {round(med_words / 2.6)} giây đọc chuẩn Mỹ)."
            )

            # Khung copy nhanh toàn bộ Hook
            all_hooks_text = "\n".join(
                [
                    f"[{r['Outlier (x)']}x | {format_compact_number(r['Views'])}] ({r['Kênh']}): \"{r['Hook (3-4s đầu)']}\""
                    for _, r in df_scripts.iterrows()
                ]
            )
            with st.expander("📋 Copy nhanh danh sách toàn bộ Hook 3–4 giây đầu để nghiên cứu"):
                st.code(all_hooks_text, language="text")

            # Hiển thị chi tiết từng kịch bản
            for _, row in df_scripts.iterrows():
                st.markdown(
                    f"""
                    <div class="script-card">
                        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
                            <div>
                                <span class="{row['Badge CSS']}">{row['Outlier (x)']:.1f}x Outlier</span>
                                <span style="color:#94a3b8; font-size:0.86rem; margin-left:8px;">
                                    📺 <b>{row['Kênh']}</b> • 👁️ <b>{format_compact_number(row['Views'])}</b> • 📝 <b>{row['Số từ']} từ</b>
                                </span>
                            </div>
                            <a href="{row['Link']}" target="_blank" style="color:#38bdf8; font-size:0.85rem; font-weight:600; text-decoration:none;">
                                Mở Short trên YouTube ↗
                            </a>
                        </div>
                        <div style="font-size:1.05rem; font-weight:700; color:#f8fafc; margin-top:8px;">
                            {row['Tiêu đề']}
                        </div>
                        <div class="hook-box">
                            <div class="hook-box-label">🪝 Hook mở đầu (3–4s đầu)</div>
                            “{row['Hook (3-4s đầu)']}”
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                with st.expander("📖 Đọc toàn bộ kịch bản (Full Script)"):
                    st.write(row["Kịch bản đầy đủ"])

    # ==========================================================================
    # TAB 5: AI CHIẾN LƯỢC NỘI DUNG & VIẾT KỊCH BẢN US
    # ==========================================================================
    with tab5:
        if df_view.empty:
            st.warning("Chưa có dữ liệu Outlier để gửi cho AI phân tích.")
        else:
            st.subheader("🤖 Trợ Lý AI Phân Tích Outlier & Sáng Tạo Nội Dung US")
            ai_c1, ai_c2 = st.columns([2.2, 1.3])
            with ai_c1:
                ai_mode = st.selectbox(
                    "Chọn chế độ phân tích chuyên sâu:",
                    options=[
                        "🎯 Khai thác Chủ đề & Ngách con (Topic Mining)",
                        "🪝 Giải mã Công thức Hook 3s đầu (Hook Blueprint)",
                        "✍️ Viết 5 Kịch bản Shorts hoàn chỉnh (US Script Writer)",
                        "🕵️ Phân tích Lỗ hổng Đối thủ & Kế hoạch 14 ngày",
                    ],
                )
            with ai_c2:
                max_ai_videos = min(35, len(df_view))
                if max_ai_videos > 1:
                    top_k_ai = st.slider(
                        "Số Top video gửi cho AI đọc:",
                        min_value=1,
                        max_value=max_ai_videos,
                        value=min(15, max_ai_videos),
                    )
                else:
                    top_k_ai = max_ai_videos
                    st.info(f"Đang chọn {top_k_ai} video duy nhất để phân tích.")

            custom_note = st.text_input(
                "Yêu cầu riêng cho kênh của bạn (tùy chọn):",
                placeholder="Ví dụ: Kênh của tôi làm dạng faceless kể chuyện nhanh giống Zach D Films, nhắm khán giả Mỹ 18-34 tuổi...",
            )

            generated_prompt = build_ai_prompt(df_view.head(top_k_ai), ai_mode, custom_note)

            btn_ai1, btn_ai2 = st.columns(2)
            with btn_ai1:
                run_gemini_btn = st.button(
                    "✨ Chạy Phân Tích Bằng Gemini AI Ngay",
                    type="primary",
                    use_container_width=True,
                )
            with btn_ai2:
                show_prompt_btn = st.button(
                    "📋 Hiện Prompt Để Copy (Miễn Phí, Không Cần API Key)",
                    use_container_width=True,
                )

            if run_gemini_btn:
                if not HAS_GENAI:
                    st.error("Thư viện `google-genai` chưa được cài đặt.")
                elif not gemini_api_key.strip():
                    st.warning(
                        "⚠️ Bạn chưa nhập **Gemini API Key** ở thanh bên trái! "
                        "Bạn có thể dán Key vào sidebar, HOẶC bấm nút **Hiện Prompt Để Copy** bên cạnh để dùng miễn phí."
                    )
                else:
                    with st.spinner(f"🤖 Đang gửi {top_k_ai} video Outlier sang {gemini_model} để phân tích..."):
                        try:
                            client = genai.Client(api_key=gemini_api_key.strip())
                            resp = client.models.generate_content(
                                model=gemini_model,
                                contents=generated_prompt,
                            )
                            st.session_state.ai_report = resp.text or ""
                            st.session_state.ai_last_mode = ai_mode
                        except Exception as exc:
                            st.error(f"❌ Lỗi khi gọi Gemini API: {exc}")

            if st.session_state.ai_report:
                st.markdown("---")
                st.markdown(f"### 📝 Kết Quả Phân Tích: {st.session_state.ai_last_mode}")
                st.markdown(st.session_state.ai_report)
                st.download_button(
                    label="💾 Tải Báo Cáo AI (.md)",
                    data=st.session_state.ai_report.encode("utf-8"),
                    file_name=f"ai_strategy_{datetime.now().strftime('%Y%m%d_%H%M')}.md",
                    mime="text/markdown",
                )

            if show_prompt_btn or not gemini_api_key.strip():
                with st.expander("📋 Prompt Đã Đóng Gói Sẵn (Bấm biểu tượng Copy ở góc trên phải khung đen)", expanded=show_prompt_btn):
                    st.caption("Copy toàn bộ đoạn dưới đây dán vào ChatGPT / Gemini / Claude để nhận phân tích miễn phí:")
                    st.code(generated_prompt, language="markdown")


# ==============================================================================
# 8. MÀN HÌNH CHÀO MỪNG KHI CHƯA QUÉT DỮ LIỆU
# ==============================================================================
else:
    st.markdown("### 👋 Hướng dẫn sử dụng nhanh trong 3 bước")
    w1, w2, w3 = st.columns(3)
    with w1:
        st.markdown(
            """
            <div class="feature-box">
                <h4>1️⃣ Dán link kênh đối thủ</h4>
                <p style="color:#cbd5e1; font-size:0.9rem;">
                    Nhập danh sách 1 hoặc nhiều kênh YouTube US ở thanh bên trái
                    (hỗ trợ link đầy đủ hoặc gõ <code>@TenKenh</code>). Chọn quét <b>Shorts</b> và mức Outlier mong muốn (khuyên dùng <b>2.5x – 3.0x</b>).
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with w2:
        st.markdown(
            """
            <div class="feature-box">
                <h4>2️⃣ Quét Outlier &amp; Bóc Hook 3s</h4>
                <p style="color:#cbd5e1; font-size:0.9rem;">
                    Bấm nút <b>🚀 BẮT ĐẦU QUÉT</b>. Tool sẽ tính <b>Trung vị (Median)</b> từng kênh,
                    lọc ra các video bùng nổ gấp nhiều lần bình thường, gắn nhãn tâm lý Viral và bóc lời thoại mở đầu.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with w3:
        st.markdown(
            """
            <div class="feature-box">
                <h4>3️⃣ Xuất Excel &amp; Tạo Kịch Bản US</h4>
                <p style="color:#cbd5e1; font-size:0.9rem;">
                    Tải file <b>Excel Pro 4 Sheet</b> về lưu trữ, soi biểu đồ từ khóa ngách và dùng
                    <b>Tab AI</b> để biến dữ liệu đối thủ thành hàng chục ý tưởng &amp; kịch bản Shorts tiếng Anh chuẩn Mỹ.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    if st.session_state.scan_logs:
        st.warning("Lần quét gần nhất không tìm thấy video Outlier nào khớp điều kiện lọc. Hãy thử hạ **Outlier tối thiểu** hoặc **Views tối thiểu** xuống!")
        with st.expander("Xem nhật ký quét gần nhất"):
            for log_line in st.session_state.scan_logs:
                st.write(log_line)
