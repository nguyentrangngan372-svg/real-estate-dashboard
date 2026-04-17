import io
import os
from datetime import datetime
from typing import List, Optional, Tuple

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

PDF_AVAILABLE = True
try:
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer
except Exception:
    PDF_AVAILABLE = False


# =========================================================
# CONFIG
# =========================================================
st.set_page_config(
    page_title="Nền tảng phân tích đầu tư bất động sản",
    page_icon="🏙️",
    layout="wide",
)

TEN_FILE_MAC_DINH = "Data giá chung cư tổng.xlsx"
SHEET_MAC_DINH = 0

if "watchlist" not in st.session_state:
    st.session_state.watchlist = []

st.markdown(
    """
<style>
.hero-tag-link {
    text-decoration: none !important;
}

.hero-tag-link:hover .hero-tag {
    transform: translateY(-2px);
    background: rgba(255,255,255,0.26);
    box-shadow: 0 10px 24px rgba(15,23,42,0.18);
}

.hero-tag {
    transition: all 0.25s ease;
    cursor: default;
}
html, body, [class*="css"] {
    font-family: 'Segoe UI', sans-serif;
}
/* ===== Fix text trong các ô input màu trắng ở sidebar ===== */
section[data-testid="stSidebar"] .stSelectbox label,
section[data-testid="stSidebar"] .stMultiSelect label,
section[data-testid="stSidebar"] .stSlider label,
section[data-testid="stSidebar"] .stRadio label,
section[data-testid="stSidebar"] .stFileUploader label,
section[data-testid="stSidebar"] .stCheckbox label {
    color: #ffffff !important;
    font-weight: 600;
}

/* Text bên trong ô selectbox / multiselect */
section[data-testid="stSidebar"] div[data-baseweb="select"] * {
    color: #111827 !important;
}
/* Fix chữ Upload trong file uploader */
section[data-testid="stSidebar"] .stFileUploader button,
section[data-testid="stSidebar"] .stFileUploader button span,
section[data-testid="stSidebar"] .stFileUploader button p,
section[data-testid="stSidebar"] .stFileUploader button div {
    color: #111827 !important;
    font-weight: 700 !important;
}

/* Nền nút upload */
section[data-testid="stSidebar"] .stFileUploader button {
    background: #f8fafc !important;
    border: 1px solid #cbd5e1 !important;
    border-radius: 12px !important;
}
/* Ô selectbox / multiselect nền trắng */
section[data-testid="stSidebar"] div[data-baseweb="select"] > div {
    background: rgba(255,255,255,0.96) !important;
    border-radius: 14px !important;
    border: 1px solid rgba(255,255,255,0.15) !important;
    min-height: 48px !important;
}

/* Placeholder text */
section[data-testid="stSidebar"] input::placeholder,
section[data-testid="stSidebar"] textarea::placeholder {
    color: #6b7280 !important;
    opacity: 1 !important;
}

/* Text trong uploader */
section[data-testid="stSidebar"] .stFileUploader div,
section[data-testid="stSidebar"] .stFileUploader small,
section[data-testid="stSidebar"] .stFileUploader span {
    color: #111827 !important;
}

/* Text trong multiselect tag */
section[data-testid="stSidebar"] span[data-baseweb="tag"] {
    background: #dbeafe !important;
    color: #1e3a8a !important;
    border-radius: 999px !important;
}

/* Text trong dropdown menu xổ xuống */
div[role="listbox"] *,
ul[role="listbox"] * {
    color: #111827 !important;
}

/* Slider number */
section[data-testid="stSidebar"] .stSlider div {
    color: white !important;
}

/* Checkbox tick */
section[data-testid="stSidebar"] input[type="checkbox"] + div {
    color: white !important;
}
.stApp {
    background: linear-gradient(180deg, #f4f7fb 0%, #edf2fa 100%);
}

.block-container {
    max-width: 1480px;
    padding-top: 1rem;
    padding-bottom: 2rem;
}

section[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #0f172a 0%, #1e3a8a 100%);
    border-right: 1px solid rgba(255,255,255,0.08);
}

section[data-testid="stSidebar"] * {
    color: white !important;
}

.hero-wrap {
    position: relative;
    background:
        linear-gradient(120deg, rgba(8,15,40,0.84), rgba(37,99,235,0.62), rgba(168,85,247,0.45)),
        url("https://images.unsplash.com/photo-1486406146926-c627a92ad1ab?auto=format&fit=crop&w=1600&q=80");
    background-size: cover;
    background-position: center;
    border-radius: 30px;
    padding: 34px 38px;
    min-height: 210px;
    box-shadow: 0 24px 60px rgba(15,23,42,0.18);
    margin-bottom: 24px;
    overflow: hidden;
}

.hero-wrap::before {
    content: "";
    position: absolute;
    inset: 0;
    background:
        linear-gradient(
            135deg,
            rgba(255,255,255,0.06) 0%,
            rgba(255,255,255,0.00) 35%,
            rgba(255,255,255,0.04) 100%
        );
    pointer-events: none;
}

.hero-wrap > * {
    position: relative;
    z-index: 1;
}

.hero-title {
    font-size: 50px;
    font-weight: 800;
    color: white;
    line-height: 1.08;
    margin-bottom: 10px;
    text-shadow: 0 4px 16px rgba(0,0,0,0.18);
}

.hero-subtitle {
    font-size: 22px;
    color: rgba(255,255,255,0.92);
    margin-bottom: 26px;
    text-shadow: 0 2px 10px rgba(0,0,0,0.14);
}

.hero-tag {
    display: inline-flex;
    align-items: center;
    gap: 8px;
    padding: 10px 18px;
    border-radius: 999px;
    background: rgba(255,255,255,0.14);
    backdrop-filter: blur(8px);
    color: white;
    font-size: 14px;
    font-weight: 700;
    margin-right: 10px;
    border: 1px solid rgba(255,255,255,0.08);
    box-shadow: 0 8px 20px rgba(15,23,42,0.12);
}

.kpi-card {
    border-radius: 24px;
    padding: 22px;
    color: #ffffff;
    min-height: 150px;
    position: relative;
    overflow: hidden;
    margin-bottom: 12px;
    transition: transform 0.28s ease, box-shadow 0.28s ease;
    cursor: default;
    border: 1px solid rgba(255,255,255,0.10);
    box-shadow:
        0 12px 24px rgba(15,23,42,0.14),
        inset 0 1px 0 rgba(255,255,255,0.12);
    isolation: isolate;
}

.kpi-card:hover {
    transform: translateY(-8px) scale(1.03);
    box-shadow:
        0 22px 40px rgba(15,23,42,0.20),
        inset 0 1px 0 rgba(255,255,255,0.16);
}

.kpi-card::before {
    content: "";
    position: absolute;
    width: 180px;
    height: 180px;
    right: -70px;
    top: -40px;
    background: rgba(255,255,255,0.06);
    border-radius: 50%;
    transition: transform 0.28s ease, background 0.28s ease;
    z-index: 0;
}

.kpi-card::after {
    content: "";
    position: absolute;
    inset: 0;
    background: linear-gradient(
        180deg,
        rgba(255,255,255,0.03) 0%,
        rgba(255,255,255,0.00) 45%,
        rgba(255,255,255,0.02) 100%
    );
    z-index: 0;
    pointer-events: none;
}

.kpi-card:hover::before {
    transform: scale(1.08);
    background: rgba(255,255,255,0.08);
}

.kpi-card > * {
    position: relative;
    z-index: 1;
}

.kpi-red {
    background: linear-gradient(135deg, #ff5f6d 0%, #ef4444 100%);
}

.kpi-blue {
    background: linear-gradient(135deg, #3b82f6 0%, #2563eb 100%);
}

.kpi-purple {
    background: linear-gradient(135deg, #8b5cf6 0%, #7c3aed 100%);
}

.kpi-green {
    background: linear-gradient(135deg, #22c55e 0%, #16a34a 100%);
}

.kpi-yellow {
    background: linear-gradient(135deg, #fbbf24 0%, #f59e0b 100%);
}

.kpi-icon {
    width: 54px;
    height: 54px;
    border-radius: 50%;
    background: rgba(255,255,255,0.16);
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 26px;
    margin-bottom: 14px;
}

.kpi-sub {
    color: rgba(255,255,255,0.92);
    font-size: 18px;
    font-weight: 700;
    margin-bottom: 8px;
}

.kpi-value {
    color: #ffffff;
    font-size: 46px;
    font-weight: 800;
    line-height: 1;
    text-shadow: 0 2px 10px rgba(0,0,0,0.10);
}

.kpi-note {
    color: rgba(255,255,255,0.90);
    font-size: 13px;
    margin-top: 10px;
    line-height: 1.6;
}

.the-card {
    background: white;
    border-radius: 22px;
    padding: 18px 20px;
    box-shadow: 0 10px 28px rgba(15,23,42,0.08);
    border: 1px solid rgba(15,23,42,0.05);
    margin-bottom: 14px;
}

.card-title {
    font-size: 14px;
    color: #64748b;
    margin-bottom: 8px;
    font-weight: 700;
}

.card-value {
    font-size: 30px;
    font-weight: 800;
    line-height: 1.1;
    color: #111827;
}

.card-note {
    font-size: 14px;
    color: #475569;
    line-height: 1.75;
    margin-top: 8px;
}

.section-title {
    font-size: 24px;
    font-weight: 800;
    margin-top: 18px;
    margin-bottom: 14px;
    color: #111827;
}

.top-card {
    background: white;
    border-radius: 24px;
    padding: 24px 20px 22px 20px;
    box-shadow: 0 10px 28px rgba(15,23,42,0.08);
    min-height: 280px;
    margin-bottom: 18px;
    transition:
        transform 0.28s ease,
        box-shadow 0.28s ease;
    position: relative;
    overflow: hidden;
}

.top-card:hover {
    transform: translateY(-10px) scale(1.02);
    box-shadow: 0 22px 42px rgba(15,23,42,0.14);
}

.top-card.green:hover {
    box-shadow:
        0 22px 42px rgba(34,197,94,0.16),
        0 0 0 1px rgba(34,197,94,0.10);
}

.top-card.blue:hover {
    box-shadow:
        0 22px 42px rgba(37,99,235,0.16),
        0 0 0 1px rgba(37,99,235,0.10);
}

.top-card.red:hover {
    box-shadow:
        0 22px 42px rgba(239,68,68,0.16),
        0 0 0 1px rgba(239,68,68,0.10);
}

.top-name {
    margin-bottom: 18px;
}

.top-metric {
    margin-bottom: 12px;
}

.top-card.green {
    border-top: 6px solid #22c55e;
}

.top-card.blue {
    border-top: 6px solid #2563eb;
}

.top-card.red {
    border-top: 6px solid #ef4444;
}

.top-title {
    font-size: 15px;
    font-weight: 700;
    color: #6b7280;
    margin-bottom: 10px;
}

.top-name {
    font-size: 30px;
    font-weight: 800;
    color: #111827;
    margin-bottom: 12px;
}

.top-metric {
    font-size: 15px;
    color: #374151;
    margin-bottom: 8px;
    line-height: 1.7;
}

.badge{
    display:inline-block;
    padding:6px 10px;
    border-radius:999px;
    font-size:12px;
    font-weight:700;
    margin-right:6px;
    margin-bottom: 4px;
}
.badge-green{background:#ecfff3;color:#059669;}
.badge-yellow{background:#fff7e6;color:#b45309;}
.badge-red{background:#ffecec;color:#dc2626;}
.badge-blue{background:#e8f0ff;color:#1d4ed8;}

.tag {
    display: inline-block;
    padding: 8px 12px;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 700;
    margin-right: 8px;
    margin-top: 6px;
}
.tag-green { background: #ecfdf5; color: #15803d; }
.tag-blue { background: #eff6ff; color: #1d4ed8; }
.tag-red { background: #fef2f2; color: #dc2626; }

.info-box {
    background: #ffffff;
    border-left: 4px solid #2563eb;
    padding: 14px 16px;
    border-radius: 14px;
    color: #334155;
    line-height: 1.6;
    min-height: 82px;
    margin-bottom: 12px;
    box-shadow: 0 6px 18px rgba(15,23,42,0.06);
    font-size: 13px;
}
.info-box b {
    color: #1e3a8a;
}
.warn-box {
    background: #fff8e8;
    border-left: 5px solid #f59e0b;
    padding: 18px;
    border-radius: 16px;
    color: #8a5a00;
    line-height: 1.7;
    min-height: 120px;
}
.good-box {
    background: #eefcf5;
    border-left: 5px solid #22c55e;
    padding: 18px;
    border-radius: 16px;
    color: #0b7a45;
    line-height: 1.7;
    min-height: 120px;
}

.ai-box {
    background: linear-gradient(135deg, #eff6ff 0%, #dbeafe 100%);
    border-radius: 22px;
    padding: 24px;
    box-shadow: 0 10px 28px rgba(37,99,235,0.12);
    border: 1px solid rgba(37,99,235,0.10);
    margin-bottom: 18px;
}
.ai-title {
    font-size: 18px;
    font-weight: 800;
    color: #1e3a8a;
    margin-bottom: 12px;
}

.portfolio-card {
    background: white;
    border-radius: 22px;
    padding: 18px;
    box-shadow: 0 10px 28px rgba(15,23,42,0.08);
    border-left: 6px solid #2563eb;
    min-height: 220px;
    margin-bottom: 14px;
}

.watch-item {
    display: inline-block;
    background: white;
    padding: 10px 14px;
    border-radius: 999px;
    box-shadow: 0 6px 18px rgba(15,23,42,0.08);
    margin-right: 10px;
    margin-bottom: 10px;
    font-size: 13px;
    font-weight: 700;
}

.footer-note {
    text-align: center;
    color: #6b7280;
    font-size: 13px;
    margin-top: 24px;
    padding-bottom: 20px;
}

div[data-baseweb="tab-list"] {
    gap: 8px;
}
button[data-baseweb="tab"] {
    background: white !important;
    border-radius: 14px !important;
    padding: 10px 18px !important;
    border: 1px solid rgba(0,0,0,0.06) !important;
    box-shadow: 0 4px 10px rgba(15,23,42,0.05);
}
button[data-baseweb="tab"][aria-selected="true"] {
    background: linear-gradient(135deg, #2563eb 0%, #60a5fa 100%) !important;
    color: white !important;
}
</style>
""",
    unsafe_allow_html=True,
)


# =========================================================
# LOAD DATA
# =========================================================
@st.cache_data
def doc_file_mac_dinh(ten_file: str = TEN_FILE_MAC_DINH, sheet_name: int = SHEET_MAC_DINH) -> pd.DataFrame:
    return pd.read_excel(ten_file, sheet_name=sheet_name)


@st.cache_data
def doc_file_upload(file_upload) -> pd.DataFrame:
    if file_upload.name.lower().endswith(".csv"):
        return pd.read_csv(file_upload)
    return pd.read_excel(file_upload)


# =========================================================
# UTILITIES
# =========================================================
def chuan_hoa_thang_diem(series: pd.Series, dao_nguoc: bool = False) -> pd.Series:
    s = pd.to_numeric(series, errors="coerce")
    min_val = s.min()
    max_val = s.max()

    if pd.isna(min_val) or pd.isna(max_val) or max_val == min_val:
        ket_qua = pd.Series([50.0] * len(s), index=s.index)
    else:
        ket_qua = (s - min_val) / (max_val - min_val) * 100

    if dao_nguoc:
        ket_qua = 100 - ket_qua

    return ket_qua.round(2)


def nhan_dien_va_chuan_hoa_ten_cot(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    lower_cols = {str(c).strip().lower(): c for c in df.columns}
    doi_ten = {}

    ung_vien = {
        "nam": ["năm", "year", "nam"],
        "khu_vuc": ["quận", "district", "khu vực", "tỉnh", "thành phố", "province", "city", "khu_vuc"],
        "du_an": ["dự án", "project", "du_an"],
        "gia": ["giá (triệu/m2)", "giá (triệu/m²)", "giá", "avg price", "price", "gia"],
        "dien_tich": ["diện tích (m2)", "diện tích", "area", "dien_tich"],
        "phong_ngu": ["số phòng ngủ", "phòng ngủ", "bedrooms", "phong_ngu"],
        "phap_ly": ["giấy tờ pháp lý", "pháp lý", "legal", "phap_ly"],
        "loai_hinh": ["loại hình chung cư", "loại hình", "property type", "loai_hinh"],
    }

    for ten_chuan, danh_sach in ung_vien.items():
        for alias in danh_sach:
            if alias in lower_cols:
                doi_ten[lower_cols[alias]] = ten_chuan
                break

    return df.rename(columns=doi_ten)


def kiem_tra_cot_bat_buoc(df: pd.DataFrame) -> List[str]:
    bat_buoc = ["nam", "khu_vuc", "gia"]
    return [c for c in bat_buoc if c not in df.columns]


def tao_toa_do_ha_noi() -> pd.DataFrame:
    return pd.DataFrame(
        {
            "khu_vuc": [
                "Ba Đình", "Hoàn Kiếm", "Tây Hồ", "Long Biên", "Cầu Giấy",
                "Đống Đa", "Hai Bà Trưng", "Hoàng Mai", "Thanh Xuân",
                "Nam Từ Liêm", "Bắc Từ Liêm", "Hà Đông"
            ],
            "lat": [
                21.0356, 21.0285, 21.0702, 21.0481, 21.0362,
                21.0180, 21.0041, 20.9740, 20.9967,
                21.0128, 21.0715, 20.9525
            ],
            "lon": [
                105.8142, 105.8542, 105.8183, 105.8888, 105.7906,
                105.8294, 105.8570, 105.8573, 105.8054,
                105.7705, 105.7653, 105.7567
            ],
        }
    )


def badge_class(text: str) -> str:
    text_lower = text.lower()
    if "top opportunity" in text_lower:
        return "badge-green"
    if "phòng thủ" in text_lower:
        return "badge-blue"
    if "thận trọng" in text_lower or "rủi ro" in text_lower:
        return "badge-red"
    return "badge-yellow"


def mo_ta_rui_ro(score: float) -> str:
    if score >= 70:
        return "Risk Score cao, phản ánh mức biến động lớn và cần kiểm soát tỷ trọng giải ngân."
    if score >= 40:
        return "Risk Score ở mức trung bình, phù hợp với chiến lược theo dõi hoặc giải ngân có chọn lọc."
    return "Risk Score thấp, phù hợp hơn với định hướng phòng thủ và kiểm soát rủi ro."


def mo_ta_co_hoi(score: float) -> str:
    if score >= 70:
        return "Opportunity Score cao, cho thấy khu vực đang có mức hấp dẫn đầu tư tốt hơn mặt bằng chung."
    if score >= 40:
        return "Opportunity Score ở mức trung bình, phù hợp với chiến lược theo dõi và chọn lọc cơ hội."
    return "Opportunity Score còn hạn chế, cần thêm động lực tăng trưởng để trở nên hấp dẫn hơn."


def nhan_dinh_quadrant(risk_score: float, opp_score: float) -> str:
    if opp_score >= 70 and risk_score < 60:
        return "Top Opportunity"
    if opp_score >= 60 and risk_score >= 60:
        return "Cơ hội cao nhưng cần thận trọng"
    if opp_score < 50 and risk_score < 40:
        return "Khu vực phòng thủ"
    return "Khu vực cần theo dõi"


def xep_hang_rui_ro(score: float) -> str:
    if score < 30:
        return "Thấp"
    if score < 70:
        return "Trung bình"
    return "Cao"


def xep_hang_co_hoi(score: float) -> str:
    if score < 40:
        return "Thấp"
    if score < 70:
        return "Trung bình"
    return "Cao"


def lay_muc_tieu_dau_tu_goi_y(muc_tieu: str) -> dict:
    mapping = {
        "Tăng trưởng tài sản": {
            "mo_ta": "ưu tiên khu vực có Opportunity Score cao, tốc độ tăng trưởng tốt và còn dư địa tăng giá.",
        },
        "Dòng tiền ổn định": {
            "mo_ta": "ưu tiên khu vực có thanh khoản khá, Risk Score vừa phải và xu hướng giá ổn định hơn.",
        },
        "Giữ tài sản an toàn": {
            "mo_ta": "ưu tiên khu vực có Risk Score thấp, độ ổn định cao và phù hợp với chiến lược bảo toàn vốn.",
        },
        "Cân bằng tăng trưởng & an toàn": {
            "mo_ta": "ưu tiên sự cân bằng giữa Opportunity Score, Risk Score, thanh khoản và mức độ ổn định.",
        },
        "Lướt sóng ngắn hạn": {
            "mo_ta": "ưu tiên khu vực có Opportunity Score cao, thanh khoản tốt và động lượng tăng trưởng mạnh hơn.",
        },
    }
    return mapping.get(muc_tieu, {"mo_ta": "ưu tiên sự cân bằng giữa cơ hội và rủi ro."})


def tao_ly_do_noi_bat(row: pd.Series) -> List[str]:
    ly_do = []
    if row["diem_co_hoi"] >= 70:
        ly_do.append("Opportunity Score đang ở vùng cao")
    if row["diem_rui_ro"] < 40:
        ly_do.append("Risk Score đang ở vùng thấp")
    if row["diem_thanh_khoan"] >= 60:
        ly_do.append("Thanh khoản khá, thuận tiện vào và ra vị thế")
    if row["diem_gia_tri"] >= 60:
        ly_do.append("Mặt bằng giá chưa tăng quá cao so với các khu vực khác, vẫn còn dư địa tăng trưởng")
    if row["diem_tang_truong"] >= 60:
        ly_do.append("Tốc độ tăng trưởng giá đang tích cực")
    return ly_do[:3]


def tao_rui_ro_can_theo_doi(row: pd.Series) -> List[str]:
    canh_bao = []
    if row["diem_rui_ro"] >= 70:
        canh_bao.append("Risk Score cao")
    if row["do_lech_xu_huong"] > 8:
        canh_bao.append("Có dấu hiệu lệch khỏi xu hướng chung")
    if row["diem_bien_dong"] >= 70:
        canh_bao.append("Biến động giá ở mức lớn")
    if row["diem_gia_tri"] < 40:
        canh_bao.append("Mặt bằng giá hiện đã ở vùng tương đối cao")
    return canh_bao[:3]


def doi_tuong_phu_hop(row: pd.Series) -> str:
    if row["diem_rui_ro"] < 30 and row["diem_on_dinh"] >= 60:
        return "Phù hợp hơn với nhà đầu tư mới, nhà đầu tư dài hạn hoặc nhóm ưu tiên giữ tài sản."
    if row["diem_co_hoi"] >= 70 and row["diem_rui_ro"] < 60:
        return "Phù hợp với nhà đầu tư cân bằng, ưu tiên tăng trưởng nhưng vẫn cần kiểm soát rủi ro."
    return "Phù hợp hơn với nhà đầu tư chấp nhận biến động lớn hoặc đang theo chiến lược linh hoạt hơn."


def chien_luoc_giai_ngan(row: pd.Series) -> str:
    if row["diem_rui_ro"] < 35:
        return "Có thể giải ngân theo hướng tích lũy từng phần, ưu tiên nắm giữ trung và dài hạn."
    if row["diem_rui_ro"] < 60:
        return "Nên giải ngân theo từng đợt, kết hợp quan sát thanh khoản và xu hướng giá ngắn hạn."
    return "Chỉ nên giải ngân với tỷ trọng kiểm soát, ưu tiên chờ tín hiệu xác nhận trước khi tăng vị thế."


def thoi_diem_theo_doi(row: pd.Series) -> str:
    if row["diem_co_hoi"] >= 70 and row["diem_rui_ro"] < 50:
        return "Có thể đưa vào danh sách ưu tiên theo dõi ngay và xem xét giải ngân sớm."
    if row["diem_co_hoi"] >= 50:
        return "Nên tiếp tục theo dõi sát trong ngắn hạn để chờ điểm vào phù hợp."
    return "Chưa phải nhóm ưu tiên giải ngân, phù hợp hơn với vai trò theo dõi dự phòng."


def bang_giai_thich_chi_so() -> pd.DataFrame:
    return pd.DataFrame(
        {
            "Chỉ số": [
                "Risk Score",
                "Opportunity Score",
                "Điểm tăng trưởng",
                "Điểm thanh khoản",
                "Điểm giá trị",
                "Điểm ổn định",
                "CAGR",
                "Độ lệch xu hướng",
            ],
            "Ý nghĩa": [
                "Đo mức độ rủi ro tổng hợp của khu vực dựa trên biến động giá, lệch xu hướng và tăng trưởng bất thường.",
                "Đo mức độ hấp dẫn đầu tư tổng hợp dựa trên tăng trưởng, CAGR, thanh khoản, giá trị và độ ổn định.",
                "Phản ánh tốc độ tăng giá gần đây của khu vực.",
                "Phản ánh mức độ sôi động của thị trường và số lượng listing.",
                "Cho biết mặt bằng giá hiện tại còn hấp dẫn hay đã cao.",
                "Cho biết mức độ ổn định của khu vực.",
                "Phản ánh tốc độ tăng trưởng bình quân năm của giá.",
                "Phản ánh giá hiện tại lệch khỏi xu hướng bao nhiêu.",
            ],
            "Cách đọc": [
                "Càng thấp càng an toàn hơn.",
                "Càng cao càng hấp dẫn hơn.",
                "Điểm cao nghĩa là khu vực đang tăng giá nhanh hơn.",
                "Điểm cao nghĩa là thị trường sôi động hơn.",
                "Điểm cao nghĩa là giá còn tương đối dễ tiếp cận hơn.",
                "Điểm cao nghĩa là biến động thấp hơn.",
                "CAGR cao cho thấy xu hướng tăng bền hơn.",
                "Độ lệch cao có thể cho thấy tăng nóng hoặc bất thường.",
            ],
        }
    )


def thong_diep_khau_vi(khau_vi: str) -> str:
    if khau_vi == "Thận trọng":
        return "Với khẩu vị thận trọng, nên ưu tiên các khu vực có Risk Score thấp, thanh khoản ổn định và tốc độ tăng trưởng không quá nóng."
    if khau_vi == "Mạo hiểm":
        return "Với khẩu vị mạo hiểm, có thể chấp nhận các khu vực có biến động lớn hơn để đổi lấy khả năng tăng trưởng mạnh hơn trong tương lai."
    return "Với khẩu vị cân bằng, chiến lược phù hợp là kết hợp giữa Opportunity Score cao và Risk Score đang ở mức có thể kiểm soát."


def danh_gia_tam_ly_thi_truong(avg_opp: float, avg_risk: float, avg_liquidity: float) -> str:
    if avg_opp >= 70 and avg_risk < 45:
        return "Tích cực"
    if avg_opp >= 55 and avg_risk < 60:
        return "Khá tích cực"
    if avg_risk >= 70:
        return "Thận trọng"
    return "Trung tính"


def danh_gia_dinh_gia(avg_value: float) -> str:
    if avg_value >= 70:
        return "Hấp dẫn"
    if avg_value >= 45:
        return "Tương đối hợp lý"
    return "Khá cao"


def muc_do_hanh_dong(row: pd.Series) -> str:
    if row["diem_co_hoi"] >= 70 and row["diem_rui_ro"] < 45:
        return "Nên ưu tiên giải ngân từng phần"
    if row["diem_co_hoi"] >= 55 and row["diem_rui_ro"] < 60:
        return "Nên đưa vào danh sách theo dõi sát"
    if row["diem_rui_ro"] >= 70:
        return "Nên thận trọng, chỉ phù hợp tỷ trọng thấp"
    return "Nên quan sát thêm trước khi giải ngân"


def tong_ket_nhanh(summary_df: pd.DataFrame) -> dict:
    top_opp = summary_df.sort_values("diem_co_hoi", ascending=False).iloc[0]
    top_safe = summary_df.sort_values("diem_rui_ro", ascending=True).iloc[0]
    top_liq = summary_df.sort_values("diem_thanh_khoan", ascending=False).iloc[0]
    return {
        "top_opp": top_opp,
        "top_safe": top_safe,
        "top_liq": top_liq,
    }


def nhan_xet_duoi_bieu_do(summary_df: pd.DataFrame) -> str:
    top_opp = summary_df.sort_values("diem_co_hoi", ascending=False).head(2)["khu_vuc"].tolist()
    top_risk = summary_df.sort_values("diem_rui_ro", ascending=False).iloc[0]
    top_safe = summary_df.sort_values("diem_rui_ro", ascending=True).iloc[0]
    return (
        f"{', '.join(top_opp)} hiện là nhóm nổi bật hơn về Opportunity Score. "
        f"{top_safe['khu_vuc']} phù hợp hơn với định hướng phòng thủ nhờ Risk Score thấp hơn. "
        f"{top_risk['khu_vuc']} đang có mức biến động cao hơn mặt bằng chung nên cần kiểm soát tỷ trọng giải ngân."
    )


def render_watchlist_cards(wl_df: pd.DataFrame):
    if wl_df.empty:
        st.info("Watchlist hiện chưa có khu vực nào.")
        return

    html = ""
    for _, row in wl_df.iterrows():
        html += f"""
        <div style="
            display:inline-block;
            background:white;
            padding:12px 14px;
            border-radius:16px;
            box-shadow:0 6px 18px rgba(15,23,42,0.08);
            margin-right:10px;
            margin-bottom:10px;
            min-width:220px;
            border-left:5px solid #2563eb;
        ">
            <div style="font-weight:800;font-size:15px;color:#111827;">📌 {row['khu_vuc']}</div>
            <div style="font-size:13px;color:#475569;margin-top:6px;">
                Opportunity: <b>{row['diem_co_hoi']:.1f}</b><br>
                Risk: <b>{row['diem_rui_ro']:.1f}</b><br>
                Giá TB: <b>{row['gia_trung_binh']:.1f} tr/m²</b>
            </div>
        </div>
        """
    st.markdown(html, unsafe_allow_html=True)


def render_onboarding_box():
    st.markdown(
        """
        <div style="
            background:linear-gradient(135deg,#ffffff 0%,#f8fbff 100%);
            border-radius:20px;
            padding:18px 20px;
            box-shadow:0 8px 24px rgba(15,23,42,0.08);
            border:1px solid rgba(37,99,235,0.08);
            margin-bottom:14px;
        ">
            <div style="font-size:18px;font-weight:800;color:#1e3a8a;margin-bottom:10px;">Bắt đầu trong 30 giây</div>
            <div style="font-size:14px;line-height:1.8;color:#334155;">
                1. Chọn <b>mục tiêu đầu tư</b> ở sidebar.<br>
                2. Chọn <b>khẩu vị rủi ro</b> trong tab Khuyến nghị đầu tư.<br>
                3. Xem <b>Top Opportunity</b> và <b>Khu vực phòng thủ</b> ở đầu màn hình chính.<br>
                4. Đọc <b>khuyến nghị phân bổ vốn</b> để ra quyết định nhanh hơn.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# =========================================================
# DATA PROCESSING
# =========================================================
def xu_ly_du_lieu(df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    df = nhan_dien_va_chuan_hoa_ten_cot(df)
    thieu = kiem_tra_cot_bat_buoc(df)
    if thieu:
        raise ValueError(f"Thiếu cột bắt buộc: {', '.join(thieu)}")

    df = df.copy()
    df["nam"] = pd.to_numeric(df["nam"], errors="coerce")
    df["gia"] = pd.to_numeric(df["gia"], errors="coerce")

    for cot_tuy_chon in ["dien_tich", "phong_ngu"]:
        if cot_tuy_chon in df.columns:
            df[cot_tuy_chon] = pd.to_numeric(df[cot_tuy_chon], errors="coerce")

    df["khu_vuc"] = df["khu_vuc"].astype(str).str.strip()

    for cot_text in ["du_an", "phap_ly", "loai_hinh"]:
        if cot_text in df.columns:
            df[cot_text] = df[cot_text].astype(str).str.strip()

    df = df.dropna(subset=["nam", "khu_vuc", "gia"]).copy()
    df = df.sort_values(["khu_vuc", "nam"]).reset_index(drop=True)

    nhom = ["khu_vuc", "nam"]

    if "du_an" in df.columns:
        tong_hop = (
            df.groupby(nhom, dropna=False)
            .agg(
                gia_trung_binh=("gia", "mean"),
                so_listing=("gia", "size"),
                so_du_an=("du_an", pd.Series.nunique),
            )
            .reset_index()
        )
    else:
        tong_hop = (
            df.groupby(nhom, dropna=False)
            .agg(
                gia_trung_binh=("gia", "mean"),
                so_listing=("gia", "size"),
            )
            .reset_index()
        )
        tong_hop["so_du_an"] = tong_hop["so_listing"]

    if "dien_tich" in df.columns:
        dt_tb = df.groupby(nhom, dropna=False)["dien_tich"].mean().reset_index(name="dien_tich_tb")
        tong_hop = tong_hop.merge(dt_tb, on=nhom, how="left")
    else:
        tong_hop["dien_tich_tb"] = np.nan

    chuoi_nam = tong_hop.sort_values(["khu_vuc", "nam"]).copy()
    chuoi_nam["tang_truong_yoy"] = chuoi_nam.groupby("khu_vuc")["gia_trung_binh"].pct_change() * 100
    chuoi_nam["ma_2_nam"] = chuoi_nam.groupby("khu_vuc")["gia_trung_binh"].transform(
        lambda s: s.rolling(2, min_periods=1).mean()
    )
    chuoi_nam["do_lech_xu_huong"] = np.where(
        chuoi_nam["ma_2_nam"] != 0,
        (chuoi_nam["gia_trung_binh"] - chuoi_nam["ma_2_nam"]) / chuoi_nam["ma_2_nam"] * 100,
        0,
    )
    chuoi_nam["gia_toc_tang_truong"] = chuoi_nam.groupby("khu_vuc")["tang_truong_yoy"].diff()

    bien_dong_map = chuoi_nam.groupby("khu_vuc")["tang_truong_yoy"].std().fillna(0).to_dict()

    cagr_map = {}
    for khu_vuc, g in chuoi_nam.groupby("khu_vuc"):
        g = g.sort_values("nam")
        gia_dau = g["gia_trung_binh"].iloc[0]
        gia_cuoi = g["gia_trung_binh"].iloc[-1]
        so_nam = int(g["nam"].iloc[-1] - g["nam"].iloc[0])
        if gia_dau > 0 and so_nam > 0:
            cagr_map[khu_vuc] = ((gia_cuoi / gia_dau) ** (1 / so_nam) - 1) * 100
        else:
            cagr_map[khu_vuc] = 0

    latest = chuoi_nam.groupby("khu_vuc", as_index=False).tail(1).copy()
    latest["bien_dong"] = latest["khu_vuc"].map(bien_dong_map).fillna(0)
    latest["cagr"] = latest["khu_vuc"].map(cagr_map).fillna(0)

    latest["diem_tang_truong"] = chuan_hoa_thang_diem(latest["tang_truong_yoy"].fillna(0))
    latest["diem_cagr"] = chuan_hoa_thang_diem(latest["cagr"].fillna(0))
    latest["diem_thanh_khoan"] = chuan_hoa_thang_diem(latest["so_listing"].fillna(0))
    latest["diem_gia_tri"] = chuan_hoa_thang_diem(latest["gia_trung_binh"], dao_nguoc=True)
    latest["diem_bien_dong"] = chuan_hoa_thang_diem(latest["bien_dong"].fillna(0))
    latest["diem_do_lech"] = chuan_hoa_thang_diem(latest["do_lech_xu_huong"].abs().fillna(0))
    latest["diem_gia_toc"] = chuan_hoa_thang_diem(latest["gia_toc_tang_truong"].abs().fillna(0))
    latest["diem_on_dinh"] = 100 - latest["diem_bien_dong"]

    latest["diem_rui_ro"] = (
        0.50 * latest["diem_bien_dong"]
        + 0.30 * latest["diem_do_lech"]
        + 0.20 * latest["diem_gia_toc"]
    ).round(1)

    latest["diem_co_hoi"] = (
        0.30 * latest["diem_tang_truong"]
        + 0.25 * latest["diem_cagr"]
        + 0.20 * latest["diem_thanh_khoan"]
        + 0.15 * latest["diem_gia_tri"]
        + 0.10 * latest["diem_on_dinh"]
    ).round(1)

    latest["muc_rui_ro"] = latest["diem_rui_ro"].apply(xep_hang_rui_ro)
    latest["muc_co_hoi"] = latest["diem_co_hoi"].apply(xep_hang_co_hoi)
    latest["khuyen_nghi"] = latest.apply(lambda row: nhan_dinh_quadrant(row["diem_rui_ro"], row["diem_co_hoi"]), axis=1)

    return df, chuoi_nam.reset_index(drop=True), latest.sort_values("diem_co_hoi", ascending=False).reset_index(drop=True)


def tao_khuyen_nghi_phan_bo(summary_df: pd.DataFrame, von: float, khau_vi: str, muc_tieu: str, top_n: int = 3):
    df = summary_df.copy()

    if muc_tieu == "Tăng trưởng tài sản":
        df["diem_phan_bo"] = (
            0.45 * df["diem_co_hoi"]
            + 0.20 * df["diem_tang_truong"]
            + 0.15 * df["diem_cagr"]
            + 0.10 * df["diem_thanh_khoan"]
            + 0.10 * (100 - df["diem_rui_ro"])
        )
    elif muc_tieu == "Dòng tiền ổn định":
        df["diem_phan_bo"] = (
            0.35 * (100 - df["diem_rui_ro"])
            + 0.30 * df["diem_thanh_khoan"]
            + 0.20 * df["diem_co_hoi"]
            + 0.15 * df["diem_on_dinh"]
        )
    elif muc_tieu == "Giữ tài sản an toàn":
        df["diem_phan_bo"] = (
            0.45 * (100 - df["diem_rui_ro"])
            + 0.25 * df["diem_on_dinh"]
            + 0.20 * df["diem_gia_tri"]
            + 0.10 * df["diem_thanh_khoan"]
        )
    elif muc_tieu == "Lướt sóng ngắn hạn":
        df["diem_phan_bo"] = (
            0.35 * df["diem_co_hoi"]
            + 0.25 * df["diem_tang_truong"]
            + 0.20 * df["diem_thanh_khoan"]
            + 0.20 * df["diem_do_lech"]
        )
    else:
        df["diem_phan_bo"] = (
            0.35 * df["diem_co_hoi"]
            + 0.30 * (100 - df["diem_rui_ro"])
            + 0.20 * df["diem_thanh_khoan"]
            + 0.15 * df["diem_gia_tri"]
        )

    if khau_vi == "Thận trọng":
        df["diem_phan_bo"] = 0.85 * df["diem_phan_bo"] + 0.15 * (100 - df["diem_rui_ro"])
    elif khau_vi == "Mạo hiểm":
        df["diem_phan_bo"] = 0.85 * df["diem_phan_bo"] + 0.15 * df["diem_co_hoi"]

    picks = df.sort_values("diem_phan_bo", ascending=False).head(top_n).copy()
    tong_diem = picks["diem_phan_bo"].sum()

    if tong_diem <= 0:
        picks["ty_trong"] = 1 / len(picks)
    else:
        picks["ty_trong"] = picks["diem_phan_bo"] / tong_diem

    picks["von_phan_bo"] = picks["ty_trong"] * von
    picks["loi_suat_ky_vong"] = picks["cagr"].clip(lower=0)
    picks["chi_phi_rui_ro"] = (0.55 * picks["bien_dong"] + 0.20 * picks["do_lech_xu_huong"].abs().fillna(0)).clip(lower=0)
    picks["loi_suat_sau_rui_ro"] = picks["loi_suat_ky_vong"] - picks["chi_phi_rui_ro"]

    loi_suat_danh_muc = float((picks["ty_trong"] * picks["loi_suat_ky_vong"]).sum())
    risk_danh_muc = float((picks["ty_trong"] * picks["diem_rui_ro"]).sum())

    return picks, loi_suat_danh_muc, risk_danh_muc


def tinh_kich_ban_danh_muc(portfolio_df: pd.DataFrame, von: float, so_nam: int):
    if portfolio_df.empty:
        return pd.DataFrame()

    avg_return = float((portfolio_df["ty_trong"] * portfolio_df["loi_suat_ky_vong"]).sum())
    avg_risk = float((portfolio_df["ty_trong"] * portfolio_df["diem_rui_ro"]).sum())

    kich_ban = {
        "Thận trọng": max(avg_return - 0.6 * avg_risk / 10, -10),
        "Cơ sở": max(avg_return - 0.3 * avg_risk / 10, -5),
        "Lạc quan": max(avg_return + 0.2 * avg_risk / 10, 0),
    }

    out = []
    for ten, ty_le in kich_ban.items():
        out.append(
            {
                "Kịch bản": ten,
                "Lợi suất danh nghĩa (%)": round(ty_le, 2),
                "Giá trị ước tính cuối kỳ": von * ((1 + ty_le / 100) ** so_nam),
            }
        )
    return pd.DataFrame(out)


# =========================================================
# ADVISORY TEXT
# =========================================================
def tao_nhan_dinh_thi_truong(summary_df: pd.DataFrame) -> str:
    if summary_df.empty:
        return "Chưa có dữ liệu để đưa ra nhận định."

    top_co_hoi = summary_df.sort_values("diem_co_hoi", ascending=False).iloc[0]
    top_rui_ro = summary_df.sort_values("diem_rui_ro", ascending=False).iloc[0]
    top_an_toan = summary_df.sort_values("diem_rui_ro", ascending=True).iloc[0]

    return (
        f"Trong danh sách khu vực đang phân tích, {top_co_hoi['khu_vuc']} hiện nổi bật nhất về Opportunity Score nhờ tốc độ tăng trưởng tích cực, "
        f"thanh khoản khá và cấu trúc chỉ số cho thấy dư địa tăng giá vẫn còn. "
        f"Ở chiều ngược lại, {top_rui_ro['khu_vuc']} là khu vực có Risk Score cao hơn mặt bằng chung, phản ánh mức biến động lớn hơn hoặc dấu hiệu lệch khỏi xu hướng. "
        f"Đối với nhà đầu tư ưu tiên sự ổn định, {top_an_toan['khu_vuc']} phù hợp hơn nhờ Risk Score thấp và mặt bằng dao động giá ôn hòa hơn. "
        f"Xét trên góc nhìn tư vấn, chiến lược hợp lý ở giai đoạn hiện tại là ưu tiên các khu vực có Opportunity Score cao nhưng Risk Score vẫn đang được kiểm soát, "
        f"đồng thời hạn chế giải ngân quá tập trung vào các khu vực đã xuất hiện tín hiệu biến động mạnh."
    )


def tao_khuyen_nghi_ai(
    portfolio_df: pd.DataFrame,
    khau_vi: str,
    muc_tieu: str,
    von: float,
    so_nam_nam_giu: int,
    tong_gia_tri_cuoi_ky: float,
) -> str:
    if portfolio_df.empty:
        return "Chưa đủ dữ liệu để tạo khuyến nghị."

    muc_tieu_info = lay_muc_tieu_dau_tu_goi_y(muc_tieu)
    top1 = portfolio_df.iloc[0]
    ds_khu = ", ".join(portfolio_df["khu_vuc"].tolist())

    ly_do = tao_ly_do_noi_bat(top1)
    ly_do_text = "; ".join(ly_do) if ly_do else "đang có cấu trúc chỉ số tổng thể tốt"

    canh_bao = tao_rui_ro_can_theo_doi(top1)
    canh_bao_text = "; ".join(canh_bao) if canh_bao else "chưa có tín hiệu cảnh báo lớn"

    return (
        f"Đối với nhà đầu tư có khẩu vị {khau_vi.lower()} và mục tiêu {muc_tieu.lower()}, danh mục hiện tại nên ưu tiên {ds_khu}. "
        f"Trong đó, {top1['khu_vuc']} là khu vực nổi bật nhất do Opportunity Score đang ở mức {top1['diem_co_hoi']:.1f} "
        f"trong khi Risk Score vẫn ở mức {top1['diem_rui_ro']:.1f}. "
        f"Khu vực này phù hợp để phân bổ khoảng {top1['ty_trong'] * 100:.1f}% tổng vốn. "
        f"Ngoài Opportunity Score cao, khu vực này còn có thanh khoản ở mức {top1['diem_thanh_khoan']:.1f}/100, "
        f"CAGR khoảng {top1['cagr']:.1f}% và mặt bằng giá chưa tăng quá cao so với các khu vực khác, vẫn còn dư địa tăng trưởng. "
        f"Nếu đứng ở góc độ tư vấn đầu tư, chúng tôi sẽ ưu tiên giải ngân trước vào {top1['khu_vuc']}, sau đó phân bổ dần sang các khu vực còn lại để cân bằng giữa tăng trưởng và kiểm soát rủi ro. "
        f"{thong_diep_khau_vi(khau_vi)} "
        f"Những yếu tố nổi bật của khu vực dẫn đầu hiện tại gồm: {ly_do_text}. "
        f"Rủi ro cần theo dõi gồm: {canh_bao_text}. "
        f"Theo kịch bản cơ sở, danh mục có thể đạt khoảng {tong_gia_tri_cuoi_ky:,.0f} VND sau {so_nam_nam_giu} năm. "
        f"Nguyên tắc cốt lõi của chiến lược này là {muc_tieu_info['mo_ta']}"
    )


# =========================================================
# REPORTING
# =========================================================
def tao_bao_cao_text(
    summary_df: pd.DataFrame,
    portfolio_df: pd.DataFrame,
    khau_vi: str,
    muc_tieu: str,
    von: float,
    so_nam_nam_giu: int,
    tong_gia_tri_cuoi_ky: float,
) -> str:
    now_str = datetime.now().strftime("%d/%m/%Y %H:%M")
    top_co_hoi = summary_df.sort_values("diem_co_hoi", ascending=False).iloc[0]
    top_an_toan = summary_df.sort_values("diem_rui_ro", ascending=True).iloc[0]

    report = []
    report.append("BÁO CÁO TÓM TẮT TƯ VẤN BẤT ĐỘNG SẢN")
    report.append(f"Thời điểm xuất báo cáo: {now_str}")
    report.append("")
    report.append("1. TỔNG QUAN NHANH")
    report.append(f"- Top Opportunity: {top_co_hoi['khu_vuc']} ({top_co_hoi['diem_co_hoi']:.1f})")
    report.append(f"- Khu vực phòng thủ: {top_an_toan['khu_vuc']} ({top_an_toan['diem_rui_ro']:.1f})")
    report.append("")
    report.append("2. HỒ SƠ NHÀ ĐẦU TƯ")
    report.append(f"- Khẩu vị rủi ro: {khau_vi}")
    report.append(f"- Mục tiêu đầu tư: {muc_tieu}")
    report.append(f"- Vốn đầu tư: {von:,.0f} VND")
    report.append(f"- Thời gian nắm giữ: {so_nam_nam_giu} năm")
    report.append("")
    report.append("3. DANH MỤC GỢI Ý")
    for _, row in portfolio_df.iterrows():
        report.append(
            f"- {row['khu_vuc']}: tỷ trọng {row["ty_trong"] * 100:.1f}%, "
            f"Opportunity Score {row['diem_co_hoi']:.1f}, Risk Score {row['diem_rui_ro']:.1f}, "
            f"vốn phân bổ {row['von_phan_bo']:,.0f} VND"
        )
    report.append("")
    report.append("4. KHUYẾN NGHỊ ĐẦU TƯ")
    report.append(
        tao_khuyen_nghi_ai(
            portfolio_df=portfolio_df,
            khau_vi=khau_vi,
            muc_tieu=muc_tieu,
            von=von,
            so_nam_nam_giu=so_nam_nam_giu,
            tong_gia_tri_cuoi_ky=tong_gia_tri_cuoi_ky,
        )
    )
    return "\n".join(report)


def dang_ky_font_pdf() -> str:
    if not PDF_AVAILABLE:
        return "Helvetica"

    ung_vien = [
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\tahoma.ttf",
        r"C:\Windows\Fonts\calibri.ttf",
        r"C:\Windows\Fonts\times.ttf",
    ]
    for path in ung_vien:
        if os.path.exists(path):
            try:
                pdfmetrics.registerFont(TTFont("BaoCaoFont", path))
                return "BaoCaoFont"
            except Exception:
                continue
    return "Helvetica"


def tao_bao_cao_pdf(
    summary_df: pd.DataFrame,
    portfolio_df: pd.DataFrame,
    khau_vi: str,
    muc_tieu: str,
    von: float,
    so_nam_nam_giu: int,
    tong_gia_tri_cuoi_ky: float,
):
    if not PDF_AVAILABLE:
        return None

    buffer = io.BytesIO()
    font_name = dang_ky_font_pdf()

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=36,
        leftMargin=36,
        topMargin=42,
        bottomMargin=36,
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "TieuDe",
        parent=styles["Heading1"],
        fontName=font_name,
        fontSize=16,
        leading=20,
        alignment=TA_CENTER,
        spaceAfter=10,
    )
    heading_style = ParagraphStyle(
        "Muc",
        parent=styles["Heading2"],
        fontName=font_name,
        fontSize=12,
        leading=15,
        alignment=TA_LEFT,
        spaceAfter=6,
        spaceBefore=6,
    )
    body_style = ParagraphStyle(
        "NoiDung",
        parent=styles["Normal"],
        fontName=font_name,
        fontSize=10.5,
        leading=14,
        alignment=TA_LEFT,
        spaceAfter=4,
    )

    now_str = datetime.now().strftime("%d/%m/%Y %H:%M")
    top_co_hoi = summary_df.sort_values("diem_co_hoi", ascending=False).iloc[0]
    top_an_toan = summary_df.sort_values("diem_rui_ro", ascending=True).iloc[0]

    story = []
    story.append(Paragraph("BÁO CÁO TƯ VẤN BẤT ĐỘNG SẢN", title_style))
    story.append(Paragraph(f"Thời điểm xuất báo cáo: {now_str}", body_style))
    story.append(Spacer(1, 8))

    story.append(Paragraph("1. Tổng quan nhanh", heading_style))
    story.append(Paragraph(f"- Top Opportunity: <b>{top_co_hoi['khu_vuc']}</b> ({top_co_hoi['diem_co_hoi']:.1f})", body_style))
    story.append(Paragraph(f"- Khu vực phòng thủ: <b>{top_an_toan['khu_vuc']}</b> ({top_an_toan['diem_rui_ro']:.1f})", body_style))

    story.append(Paragraph("2. Hồ sơ nhà đầu tư", heading_style))
    story.append(Paragraph(f"- Khẩu vị rủi ro: <b>{khau_vi}</b>", body_style))
    story.append(Paragraph(f"- Mục tiêu đầu tư: <b>{muc_tieu}</b>", body_style))
    story.append(Paragraph(f"- Vốn đầu tư: <b>{von:,.0f} VND</b>", body_style))
    story.append(Paragraph(f"- Thời gian nắm giữ: <b>{so_nam_nam_giu} năm</b>", body_style))

    story.append(Paragraph("3. Danh mục gợi ý", heading_style))
    for _, row in portfolio_df.iterrows():
        story.append(Paragraph(
            f"- <b>{row['khu_vuc']}</b>: tỷ trọng {row["ty_trong"] * 100:.1f}%, "
            f"Opportunity Score {row['diem_co_hoi']:.1f}, Risk Score {row['diem_rui_ro']:.1f}, "
            f"vốn phân bổ {row['von_phan_bo']:,.0f} VND",
            body_style
        ))

    story.append(Paragraph("4. Khuyến nghị đầu tư", heading_style))
    story.append(Paragraph(
        tao_khuyen_nghi_ai(
            portfolio_df=portfolio_df,
            khau_vi=khau_vi,
            muc_tieu=muc_tieu,
            von=von,
            so_nam_nam_giu=so_nam_nam_giu,
            tong_gia_tri_cuoi_ky=tong_gia_tri_cuoi_ky,
        ),
        body_style
    ))

    doc.build(story)
    buffer.seek(0)
    return buffer


# =========================================================
# HERO
# =========================================================
st.markdown(
    """
<div class="hero-wrap">
    <div class="hero-title">🏙️ Nền tảng phân tích đầu tư bất động sản</div>
    <div class="hero-subtitle">Investment Intelligence Platform</div>
    <div>
        <span class="hero-tag">⭐ AI Recommendation Engine</span>
        <span class="hero-tag">📑 Export PDF</span>
        <span class="hero-tag">📌 Add to Watchlist</span>
    </div>
</div>
""",
    unsafe_allow_html=True,
)

render_onboarding_box()

# =========================================================
# SIDEBAR
# =========================================================
with st.sidebar:
    st.header("📂 Nguồn dữ liệu")
    file_upload = st.file_uploader("Tải lên file CSV / Excel nếu muốn thay dữ liệu", type=["csv", "xlsx", "xls"])
    dung_file_mac_dinh = st.checkbox("Dùng file nguồn có sẵn trong folder", value=True)

    st.markdown("---")
    st.header("🎛 Tùy chọn hiển thị")
    che_do_hien_thi = st.radio(
        "Chế độ hiển thị",
        ["Nhà đầu tư mới", "Chuyên sâu"],
        index=0
    )

    st.markdown("---")
    st.header("🎯 Bộ lọc tổng")

# =========================================================
# READ / PREP DATA
# =========================================================
raw_df: Optional[pd.DataFrame] = None
thong_bao_doc_file = ""

try:
    if file_upload is not None:
        raw_df = doc_file_upload(file_upload)
        thong_bao_doc_file = "Đang dùng file do người dùng tải lên."
    elif dung_file_mac_dinh:
        raw_df = doc_file_mac_dinh()
        thong_bao_doc_file = f"Đang dùng file mặc định trong folder: {TEN_FILE_MAC_DINH}"
    else:
        st.error("Bạn chưa chọn dữ liệu. Hãy tick dùng file mặc định hoặc tải file mới lên.")
        st.stop()

    raw_df, chuoi_nam_df, tong_hop_df = xu_ly_du_lieu(raw_df)
except FileNotFoundError:
    st.error(f"Không tìm thấy file mặc định '{TEN_FILE_MAC_DINH}'. Hãy copy file này vào cùng folder với app.py rồi chạy lại.")
    st.stop()
except Exception as e:
    st.error(f"Không thể xử lý dữ liệu. Chi tiết lỗi: {e}")
    st.stop()

st.success(thong_bao_doc_file)

with st.sidebar:
    ds_khu_vuc = sorted(tong_hop_df["khu_vuc"].dropna().unique().tolist())
    khu_vuc_chon = st.multiselect("Chọn khu vực / tỉnh / quận", options=ds_khu_vuc, default=ds_khu_vuc)

    if not chuoi_nam_df.empty:
        nam_min = int(chuoi_nam_df["nam"].min())
        nam_max = int(chuoi_nam_df["nam"].max())
        khoang_nam = st.slider("Khoảng năm phân tích", min_value=nam_min, max_value=nam_max, value=(nam_min, nam_max))
    else:
        khoang_nam = None

    if "loai_hinh" in raw_df.columns:
        ds_loai_hinh = sorted([x for x in raw_df["loai_hinh"].dropna().unique().tolist() if str(x).strip()])
        loai_hinh_chon = st.multiselect("Loại hình", options=ds_loai_hinh, default=ds_loai_hinh)
    else:
        loai_hinh_chon = []

    if "phong_ngu" in raw_df.columns and raw_df["phong_ngu"].notna().any():
        pn_min = int(raw_df["phong_ngu"].min())
        pn_max = int(raw_df["phong_ngu"].max())
        khoang_phong_ngu = st.slider("Số phòng ngủ", min_value=pn_min, max_value=pn_max, value=(pn_min, pn_max))
    else:
        khoang_phong_ngu = None

    muc_rui_ro_chon = st.selectbox("Lọc theo Risk Score", ["Tất cả", "Thấp", "Trung bình", "Cao"], index=0)

    muc_tieu_dau_tu = st.selectbox(
        "Mục tiêu đầu tư",
        [
            "Tăng trưởng tài sản",
            "Dòng tiền ổn định",
            "Giữ tài sản an toàn",
            "Cân bằng tăng trưởng & an toàn",
            "Lướt sóng ngắn hạn",
        ],
        index=0,
    )

# =========================================================
# FILTER DATA
# =========================================================
raw_loc = raw_df[raw_df["khu_vuc"].isin(khu_vuc_chon)].copy()
chuoi_nam_loc = chuoi_nam_df[chuoi_nam_df["khu_vuc"].isin(khu_vuc_chon)].copy()
tong_hop_loc = tong_hop_df[tong_hop_df["khu_vuc"].isin(khu_vuc_chon)].copy()

if khoang_nam is not None:
    raw_loc = raw_loc[(raw_loc["nam"] >= khoang_nam[0]) & (raw_loc["nam"] <= khoang_nam[1])]
    chuoi_nam_loc = chuoi_nam_loc[(chuoi_nam_loc["nam"] >= khoang_nam[0]) & (chuoi_nam_loc["nam"] <= khoang_nam[1])]

if loai_hinh_chon:
    raw_loc = raw_loc[raw_loc["loai_hinh"].isin(loai_hinh_chon)]

if khoang_phong_ngu is not None and "phong_ngu" in raw_loc.columns:
    raw_loc = raw_loc[(raw_loc["phong_ngu"] >= khoang_phong_ngu[0]) & (raw_loc["phong_ngu"] <= khoang_phong_ngu[1])]

if muc_rui_ro_chon != "Tất cả":
    tong_hop_loc = tong_hop_loc[tong_hop_loc["muc_rui_ro"] == muc_rui_ro_chon]
    chuoi_nam_loc = chuoi_nam_loc[chuoi_nam_loc["khu_vuc"].isin(tong_hop_loc["khu_vuc"].tolist())]
    raw_loc = raw_loc[raw_loc["khu_vuc"].isin(tong_hop_loc["khu_vuc"].tolist())]

if tong_hop_loc.empty:
    st.warning("Không có dữ liệu phù hợp với bộ lọc hiện tại.")
    st.stop()

# =========================================================
# KPI
# =========================================================
cagr_tb = float(tong_hop_loc["cagr"].mean())
thanh_khoan_tb = float(tong_hop_loc["diem_thanh_khoan"].mean())
avg_risk = float(tong_hop_loc["diem_rui_ro"].mean())
avg_opp = float(tong_hop_loc["diem_co_hoi"].mean())
avg_value = float(tong_hop_loc["diem_gia_tri"].mean())

k1, k2, k3, k4, k5 = st.columns(5)

k1.markdown(f"""
<div class="kpi-card kpi-red">
    <div class="kpi-title">Risk Score</div>
    <div class="kpi-value">{avg_risk:.1f}</div>
    <div class="kpi-note">Mức độ biến động và rủi ro tổng hợp của danh mục</div>
</div>
""", unsafe_allow_html=True)

k2.markdown(f"""
<div class="kpi-card kpi-blue">
    <div class="kpi-title">Opportunity Score</div>
    <div class="kpi-value">{avg_opp:.1f}</div>
    <div class="kpi-note">Mức hấp dẫn đầu tư tổng thể của danh mục hiện tại</div>
</div>
""", unsafe_allow_html=True)

k3.markdown(f"""
<div class="kpi-card kpi-purple">
    <div class="kpi-title">CAGR trung bình</div>
    <div class="kpi-value">{cagr_tb:.1f}%</div>
    <div class="kpi-note">Tốc độ tăng trưởng giá bình quân năm</div>
</div>
""", unsafe_allow_html=True)

k4.markdown(f"""
<div class="kpi-card kpi-green">
    <div class="kpi-title">Thanh khoản</div>
    <div class="kpi-value">{thanh_khoan_tb:.1f}</div>
    <div class="kpi-note">Mức độ sôi động và linh hoạt vào/ra vị thế</div>
</div>
""", unsafe_allow_html=True)

k5.markdown(f"""
<div class="kpi-card kpi-yellow">
    <div class="kpi-title">Số khu vực</div>
    <div class="kpi-value">{tong_hop_loc['khu_vuc'].nunique()}</div>
    <div class="kpi-note">Tổng số khu vực trong phạm vi phân tích hiện tại</div>
</div>
""", unsafe_allow_html=True)

quick = tong_ket_nhanh(tong_hop_loc)
tam_ly = danh_gia_tam_ly_thi_truong(avg_opp, avg_risk, thanh_khoan_tb)
dinh_gia = danh_gia_dinh_gia(avg_value)

qs1, qs2, qs3, qs4 = st.columns(4)

qs1.markdown(f"""
<div class="the-card" style="border-left:6px solid #22c55e;">
    <div class="card-title">Top Opportunity</div>
    <div class="card-value" style="font-size:24px;">{quick['top_opp']['khu_vuc']}</div>
    <div class="card-note">Opportunity Score: <b>{quick['top_opp']['diem_co_hoi']:.1f}</b></div>
</div>
""", unsafe_allow_html=True)

qs2.markdown(f"""
<div class="the-card" style="border-left:6px solid #2563eb;">
    <div class="card-title">Khu vực phòng thủ</div>
    <div class="card-value" style="font-size:24px;">{quick['top_safe']['khu_vuc']}</div>
    <div class="card-note">Risk Score: <b>{quick['top_safe']['diem_rui_ro']:.1f}</b></div>
</div>
""", unsafe_allow_html=True)

qs3.markdown(f"""
<div class="the-card" style="border-left:6px solid #7c3aed;">
    <div class="card-title">Tâm lý thị trường</div>
    <div class="card-value" style="font-size:24px;">{tam_ly}</div>
    <div class="card-note">Thanh khoản: <b>{thanh_khoan_tb:.1f}/100</b></div>
</div>
""", unsafe_allow_html=True)

qs4.markdown(f"""
<div class="the-card" style="border-left:6px solid #f59e0b;">
    <div class="card-title">Định giá hiện tại</div>
    <div class="card-value" style="font-size:24px;">{dinh_gia}</div>
    <div class="card-note">Giá trị tương đối: <b>{avg_value:.1f}/100</b></div>
</div>
""", unsafe_allow_html=True)

# =========================================================
# TOP 3
# =========================================================
sorted_df = tong_hop_loc.sort_values(["diem_co_hoi", "diem_rui_ro"], ascending=[False, True]).reset_index(drop=True)
top_opp = sorted_df.iloc[0]
top_watch = sorted_df.iloc[1] if len(sorted_df) > 1 else top_opp
top_safe = tong_hop_loc.sort_values("diem_rui_ro", ascending=True).iloc[0]

st.markdown('<div class="section-title">Top 3 khu vực cần chú ý</div>', unsafe_allow_html=True)
c1, c2, c3 = st.columns(3, gap="large")

c1.markdown(f"""
<div class="top-card green">
    <div class="top-title">Top Opportunity</div>
    <div class="top-name">{top_opp['khu_vuc']}</div>
    <div class="top-metric">Opportunity: <b>{top_opp['diem_co_hoi']:.1f}</b></div>
    <div class="top-metric">Risk: <b>{top_opp['diem_rui_ro']:.1f}</b></div>
    <div class="top-metric"><b>Hành động:</b> {muc_do_hanh_dong(top_opp)}</div>
    <div class="top-metric"><b>Phù hợp:</b> {doi_tuong_phu_hop(top_opp)}</div>
    <span class="tag tag-green">Phù hợp đầu tư tăng trưởng</span>
    <span class="tag tag-blue">Thanh khoản tốt</span>
</div>
""", unsafe_allow_html=True)

c2.markdown(f"""
<div class="top-card blue">
    <div class="top-title">Khu vực cần theo dõi</div>
    <div class="top-name">{top_watch['khu_vuc']}</div>
    <div class="top-metric">Opportunity: <b>{top_watch['diem_co_hoi']:.1f}</b></div>
    <div class="top-metric">Risk: <b>{top_watch['diem_rui_ro']:.1f}</b></div>
    <div class="top-metric"><b>Hành động:</b> {muc_do_hanh_dong(top_watch)}</div>
    <div class="top-metric"><b>Phù hợp:</b> {doi_tuong_phu_hop(top_watch)}</div>
    <span class="tag tag-blue">Nên theo dõi sát</span>
</div>
""", unsafe_allow_html=True)

c3.markdown(f"""
<div class="top-card red">
    <div class="top-title">Khu vực phòng thủ</div>
    <div class="top-name">{top_safe['khu_vuc']}</div>
    <div class="top-metric">Opportunity: <b>{top_safe['diem_co_hoi']:.1f}</b></div>
    <div class="top-metric">Risk: <b>{top_safe['diem_rui_ro']:.1f}</b></div>
    <div class="top-metric"><b>Hành động:</b> {muc_do_hanh_dong(top_safe)}</div>
    <div class="top-metric"><b>Phù hợp:</b> {doi_tuong_phu_hop(top_safe)}</div>
    <span class="tag tag-red">Ưu tiên an toàn</span>
</div>
""", unsafe_allow_html=True)

# =========================================================
# TABS
# =========================================================
tab1, tab2, tab3 = st.tabs(
    ["Màn hình chính", "Khuyến nghị đầu tư", "Chi tiết & giải thích"]
)

# =========================================================
# TAB 1
# =========================================================
with tab1:
    st.markdown('<div class="section-title">Tổng quan thị trường</div>', unsafe_allow_html=True)

    st.markdown(f"""
<div class="the-card">
    <div class="card-title">Nhận định tổng quan</div>
    <div class="card-note">
        {tao_nhan_dinh_thi_truong(tong_hop_loc)}
    </div>
</div>
""", unsafe_allow_html=True)

    top_left, top_right = st.columns([1.1, 0.9])

    with top_left:
        toa_do_df = tao_toa_do_ha_noi()
        ban_do_df = tong_hop_loc.merge(toa_do_df, on="khu_vuc", how="left")
        ban_do_plot = ban_do_df.dropna(subset=["lat", "lon"]).copy()

        if not ban_do_plot.empty:
            fig_map = px.scatter_mapbox(
                ban_do_plot,
                lat="lat",
                lon="lon",
                size="gia_trung_binh",
                color="diem_co_hoi",
                hover_name="khu_vuc",
                hover_data={
                    "gia_trung_binh": ":.1f",
                    "diem_co_hoi": ":.1f",
                    "diem_rui_ro": ":.1f",
                    "lat": False,
                    "lon": False,
                },
                color_continuous_scale="YlOrRd",
                zoom=10,
                center={"lat": 21.0285, "lon": 105.8542},
                title="Bản đồ Hà Nội theo Opportunity Score",
                height=500,
            )
            fig_map.update_layout(
                mapbox_style="carto-positron",
                margin=dict(l=0, r=0, t=50, b=0),
                paper_bgcolor="rgba(0,0,0,0)",
            )
            st.plotly_chart(fig_map, use_container_width=True)
            st.markdown(
                """
                <div class="info-box">
                <b>Cách đọc:</b> Màu càng nóng thì Opportunity Score càng cao. Kích thước điểm càng lớn thì mặt bằng giá càng cao.
                </div>
                """,
                unsafe_allow_html=True,
            )
        else:
            st.info("Chưa map được tên khu vực với tọa độ Hà Nội trong dữ liệu hiện tại.")

    with top_right:
        fig_scatter = px.scatter(
            tong_hop_loc,
            x="diem_rui_ro",
            y="diem_co_hoi",
            size="so_listing",
            color="khu_vuc",
            hover_name="khu_vuc",
            hover_data={
                "gia_trung_binh": ":.1f",
                "tang_truong_yoy": ":.1f",
            },
            title="Risk Score và Opportunity Score",
        )
        fig_scatter.add_hline(y=70, line_dash="dot")
        fig_scatter.add_vline(x=30, line_dash="dot")
        fig_scatter.add_vline(x=70, line_dash="dot")
        fig_scatter.update_layout(
            height=500,
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
        )
        st.plotly_chart(fig_scatter, use_container_width=True)
        st.markdown(
            """
            <div class="info-box">
            <b>Cách đọc:</b> Các điểm nằm phía trên bên trái thường là nhóm hấp dẫn hơn vì Opportunity Score cao nhưng Risk Score chưa quá lớn.
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown("### So sánh trực diện Opportunity Score và Risk Score")

    bar_compare_df = tong_hop_loc.sort_values("diem_co_hoi", ascending=False).copy()
    fig_compare = go.Figure()
    fig_compare.add_trace(go.Bar(x=bar_compare_df["khu_vuc"], y=bar_compare_df["diem_co_hoi"], name="Opportunity Score"))
    fig_compare.add_trace(go.Bar(x=bar_compare_df["khu_vuc"], y=bar_compare_df["diem_rui_ro"], name="Risk Score"))

    fig_compare.update_layout(
        barmode="group",
        title="So sánh trực diện các chỉ số chính",
        xaxis_title="Khu vực",
        yaxis_title="Điểm",
        height=470,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
    )
    st.plotly_chart(fig_compare, use_container_width=True)

    st.markdown(
        f"""
        <div class="info-box">
        <b>Kết luận nhanh:</b> {nhan_xet_duoi_bieu_do(tong_hop_loc)}
        </div>
        """,
        unsafe_allow_html=True,
    )

    best_area = tong_hop_loc.sort_values(["diem_co_hoi", "diem_rui_ro"], ascending=[False, True]).iloc[0]
    worst_area = tong_hop_loc.sort_values("diem_rui_ro", ascending=False).iloc[0]

    b1, b2 = st.columns(2)
    with b1:
        st.markdown(
            f"""
            <div class="good-box">
            <b>Nhận định tích cực:</b> {best_area['khu_vuc']} hiện là khu vực cân bằng tốt giữa Opportunity Score và Risk Score, phù hợp để đưa vào danh sách ưu tiên theo dõi hoặc xem xét giải ngân.
            </div>
            """,
            unsafe_allow_html=True,
        )
    with b2:
        st.markdown(
            f"""
            <div class="warn-box">
            <b>Điểm cần lưu ý:</b> {worst_area['khu_vuc']} hiện có Risk Score cao nhất trong nhóm đang phân tích, phù hợp hơn với nhà đầu tư chấp nhận biến động lớn hoặc chiến lược linh hoạt hơn.
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown("### Đánh giá tư vấn theo khu vực")
    top_reason_df = tong_hop_loc.sort_values(["diem_co_hoi", "diem_rui_ro"], ascending=[False, True]).head(min(3, len(tong_hop_loc)))
    cols_reason = st.columns(len(top_reason_df))

    for col, (_, row) in zip(cols_reason, top_reason_df.iterrows()):
        with col:
            ly_do_html = "<br>".join([f"- {x}" for x in tao_ly_do_noi_bat(row)]) or "- Cấu trúc chỉ số tổng thể cân bằng"
            canh_bao_html = "<br>".join([f"- {x}" for x in tao_rui_ro_can_theo_doi(row)]) or "- Chưa có cảnh báo lớn"
            st.markdown(f"""
<div class="the-card">
    <div class="card-title">{row['khu_vuc']}</div>
    <div class="card-note">
        <span class="badge {badge_class(row['khuyen_nghi'])}">{row['khuyen_nghi']}</span><br><br>
        <b>Lý do nổi bật</b><br>{ly_do_html}<br><br>
        <b>Rủi ro cần theo dõi</b><br>{canh_bao_html}<br><br>
        <b>Đối tượng phù hợp</b><br>{doi_tuong_phu_hop(row)}
    </div>
</div>
""", unsafe_allow_html=True)

    if che_do_hien_thi == "Chuyên sâu":
        with st.expander("Phân tích nâng cao"):
            e1, e2 = st.columns([1.02, 1.02], gap="medium")

            with e1:
                ds_radar = tong_hop_loc["khu_vuc"].tolist()
                mac_dinh_radar = ds_radar[: min(3, len(ds_radar))]
                radar_chon = st.multiselect(
                    "Chọn khu vực để so sánh radar",
                    ds_radar,
                    default=mac_dinh_radar,
                    key="chon_radar",
                )

                radar_fig = go.Figure()
                nhan_radar = ["Opportunity", "Risk nghịch đảo", "Thanh khoản", "Giá trị", "Ổn định"]

                for khu in radar_chon:
                    dong = tong_hop_loc[tong_hop_loc["khu_vuc"] == khu].iloc[0]
                    values = [
                        dong["diem_co_hoi"],
                        100 - dong["diem_rui_ro"],
                        dong["diem_thanh_khoan"],
                        dong["diem_gia_tri"],
                        dong["diem_on_dinh"],
                    ]

                    radar_fig.add_trace(
                        go.Scatterpolar(
                            r=values + [values[0]],
                            theta=nhan_radar + [nhan_radar[0]],
                            fill="toself",
                            name=khu,
                        )
                    )

                radar_fig.update_layout(
                    title="Radar hồ sơ đầu tư",
                    height=470,
                    width=470,
                    margin=dict(l=10, r=10, t=55, b=10),
                    polar=dict(
                        bgcolor="rgba(0,0,0,0)",
                        radialaxis=dict(
                            visible=True,
                            range=[0, 100],
                            tickfont=dict(size=10),
                            gridcolor="rgba(120,120,120,0.25)",
                            linecolor="rgba(120,120,120,0.25)"
                        ),
                        angularaxis=dict(
                            tickfont=dict(size=11)
                        )
                    ),
                    legend=dict(
                        orientation="h",
                        yanchor="bottom",
                        y=1.10,
                        xanchor="center",
                        x=0.5,
                        font=dict(size=11)
                    ),
                    paper_bgcolor="rgba(0,0,0,0)",
                )
                st.plotly_chart(radar_fig, use_container_width=True)
                st.markdown(
                    """
                    <div class="info-box">
                    <b>Cách đọc:</b> Khu vực tốt không nhất thiết mạnh ở mọi chỉ số. Nên ưu tiên các khu vực có Opportunity Score cao nhưng Risk Score vẫn ở mức có thể kiểm soát.
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

            with e2:
                heat_df = tong_hop_loc[
                    ["khu_vuc", "diem_co_hoi", "diem_rui_ro", "diem_tang_truong", "diem_thanh_khoan", "diem_gia_tri", "diem_on_dinh"]
                ].copy().set_index("khu_vuc")

                fig_heat = px.imshow(
                    heat_df,
                    aspect="auto",
                    text_auto=True,
                    color_continuous_scale="Blues",
                    title="Heatmap tín hiệu đầu tư",
                )
                fig_heat.update_layout(
                    height=470,
                    margin=dict(l=10, r=10, t=55, b=10),
                    coloraxis_colorbar=dict(
                        title="Điểm",
                        thickness=10,
                        len=0.78
                    ),
                    paper_bgcolor="rgba(0,0,0,0)",
                )
                fig_heat.update_xaxes(tickfont=dict(size=10))
                fig_heat.update_yaxes(tickfont=dict(size=10))
                st.plotly_chart(fig_heat, use_container_width=True)
                st.markdown(
                    """
                    <div class="info-box">
                    <b>Cách đọc:</b> Heatmap giúp nhìn nhanh khu vực nào nổi bật ở từng chỉ số và khu vực nào đang có cấu trúc cân bằng hơn.
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

            st.markdown("### Xu hướng giá theo thời gian")
            tc1, tc2 = st.columns([2, 1])
            with tc1:
                mac_dinh_xu_huong = tong_hop_loc.sort_values("diem_co_hoi", ascending=False)["khu_vuc"].head(4).tolist()
                khu_vuc_xu_huong = st.multiselect(
                    "Chọn khu vực để so sánh trên biểu đồ xu hướng giá",
                    options=sorted(chuoi_nam_loc["khu_vuc"].dropna().unique().tolist()),
                    default=mac_dinh_xu_huong,
                    key="loc_xu_huong",
                )
            with tc2:
                chon_nhanh = st.selectbox(
                    "Chọn nhanh",
                    options=["Tùy chọn thủ công", "Top 3 Opportunity", "Top 3 Risk thấp", "Top 5 Opportunity"],
                    index=0,
                    key="chon_nhanh_xu_huong",
                )

            if chon_nhanh == "Top 3 Opportunity":
                khu_vuc_xu_huong = tong_hop_loc.sort_values("diem_co_hoi", ascending=False)["khu_vuc"].head(3).tolist()
            elif chon_nhanh == "Top 3 Risk thấp":
                khu_vuc_xu_huong = tong_hop_loc.sort_values("diem_rui_ro", ascending=True)["khu_vuc"].head(3).tolist()
            elif chon_nhanh == "Top 5 Opportunity":
                khu_vuc_xu_huong = tong_hop_loc.sort_values("diem_co_hoi", ascending=False)["khu_vuc"].head(5).tolist()

            xu_huong_plot = chuoi_nam_loc[chuoi_nam_loc["khu_vuc"].isin(khu_vuc_xu_huong)].copy()
            if not xu_huong_plot.empty:
                fig_trend = px.line(
                    xu_huong_plot,
                    x="nam",
                    y="gia_trung_binh",
                    color="khu_vuc",
                    markers=True,
                    title="Xu hướng giá theo thời gian",
                )
                fig_trend.update_layout(
                    legend_title_text="Khu vực",
                    xaxis_title="Năm",
                    yaxis_title="Giá trung bình",
                    hovermode="x unified",
                    height=460,
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(0,0,0,0)",
                )
                st.plotly_chart(fig_trend, use_container_width=True)
                st.markdown(
                    """
                    <div class="info-box">
                    <b>Cách đọc:</b> Biểu đồ xu hướng giá giúp đánh giá khu vực nào đang tăng trưởng ổn định, khu vực nào có dấu hiệu tăng nóng hoặc chững lại.
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

            st.markdown("### Nhận định tổng quan khu vực")
            for _, row in tong_hop_loc.sort_values("diem_co_hoi", ascending=False).head(5).iterrows():
                st.markdown(f"""
<div class="the-card">
    <div class="card-title">{row['khu_vuc']}</div>
    <div class="card-note">
        Opportunity Score: <b>{row['diem_co_hoi']:.1f}</b> | Risk Score: <b>{row['diem_rui_ro']:.1f}</b><br><br>
        - Thanh khoản: <b>{row['diem_thanh_khoan']:.1f}/100</b><br>
        - CAGR: <b>{row['cagr']:.1f}%</b><br>
        - Độ ổn định: <b>{row['diem_on_dinh']:.1f}/100</b><br>
        - Giá trị tương đối: <b>{row['diem_gia_tri']:.1f}/100</b><br><br>
        <b>Đối tượng phù hợp:</b> {doi_tuong_phu_hop(row)}<br>
        <b>Chiến lược giải ngân:</b> {chien_luoc_giai_ngan(row)}<br>
        <b>Thời điểm theo dõi:</b> {thoi_diem_theo_doi(row)}
    </div>
</div>
""", unsafe_allow_html=True)

# =========================================================
# TAB 2
# =========================================================
with tab2:
    if st.session_state.get("jump_section") == "ai":
        st.info("Bạn đang ở mục AI Recommendation Engine")

    st.subheader("Khuyến nghị đầu tư")
    st.markdown('<div class="section-title">Khuyến nghị đầu tư</div>', unsafe_allow_html=True)
    st.info(f"🎯 Mục tiêu đầu tư đang chọn: **{muc_tieu_dau_tu}** — {lay_muc_tieu_dau_tu_goi_y(muc_tieu_dau_tu)['mo_ta']}")

    rc1, rc2, rc3, rc4 = st.columns(4)
    with rc1:
        von = st.number_input("Nguồn vốn đầu tư (VND)", min_value=10000000.0, value=1000000000.0, step=50000000.0)
    with rc2:
        so_nam_nam_giu = st.slider("Thời gian nắm giữ (năm)", min_value=1, max_value=10, value=3)
    with rc3:
        khau_vi = st.selectbox(
            "Khẩu vị rủi ro",
            ["Thận trọng", "Cân bằng", "Mạo hiểm"],
            index=1,
            help="Thận trọng: ưu tiên an toàn. Cân bằng: kết hợp giữa tăng trưởng và an toàn. Mạo hiểm: chấp nhận biến động để kỳ vọng lợi nhuận cao hơn."
        )
    with rc4:
        so_khu_vuc_phan_bo = st.slider("Số khu vực phân bổ", min_value=2, max_value=min(8, len(tong_hop_loc)), value=min(3, len(tong_hop_loc)))

    portfolio_df, loi_suat_danh_muc, risk_danh_muc = tao_khuyen_nghi_phan_bo(
        tong_hop_loc, von, khau_vi, muc_tieu_dau_tu, top_n=so_khu_vuc_phan_bo
    )

    portfolio_df = portfolio_df.copy()
    portfolio_df["gia_tri_sau_nam_giu"] = portfolio_df["von_phan_bo"] * (
        (1 + portfolio_df["loi_suat_sau_rui_ro"] / 100).clip(lower=0.01) ** so_nam_nam_giu
    )
    tong_gia_tri_cuoi_ky = float(portfolio_df["gia_tri_sau_nam_giu"].sum())

    st.markdown(
        f"""
        <div class="ai-box">
            <div class="ai-title">AI Investment Advisory</div>
            <div style="line-height:1.85;color:#334155;font-size:14px;">
                {tao_khuyen_nghi_ai(
                    portfolio_df=portfolio_df,
                    khau_vi=khau_vi,
                    muc_tieu=muc_tieu_dau_tu,
                    von=von,
                    so_nam_nam_giu=so_nam_nam_giu,
                    tong_gia_tri_cuoi_ky=tong_gia_tri_cuoi_ky,
                )}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    d1, d2, d3, d4 = st.columns(4)
    d1.metric("Lợi suất kỳ vọng danh mục", f"{loi_suat_danh_muc:.1f}%")
    d2.metric("Risk Score TB danh mục", f"{risk_danh_muc:.1f}")
    d3.metric("Giá trị kỳ vọng cuối kỳ", f"{tong_gia_tri_cuoi_ky:,.0f} VND")
    d4.metric("Khẩu vị hiện tại", khau_vi)

    st.markdown("### Phân bổ vốn đề xuất")
    for _, row in portfolio_df.iterrows():
        st.markdown(f"""
<div class="portfolio-card">
    <div class="card-title">{row['khu_vuc']}</div>
    <div class="card-note">
        <span class="badge {badge_class(row['khuyen_nghi'])}">{row['khuyen_nghi']}</span><br><br>
        - Phân bổ đề xuất: <b>{row['von_phan_bo']:,.0f} VND</b><br>
        - Tỷ trọng gợi ý: <b>{row["ty_trong"] * 100:.1f}%</b><br>
        - Opportunity Score: <b>{row['diem_co_hoi']:.1f}</b><br>
        - Risk Score: <b>{row['diem_rui_ro']:.1f}</b><br><br>
        <b>Lý do nổi bật:</b> {"; ".join(tao_ly_do_noi_bat(row)) if tao_ly_do_noi_bat(row) else "Cấu trúc chỉ số tổng thể tốt"}<br>
        <b>Đối tượng phù hợp:</b> {doi_tuong_phu_hop(row)}<br>
        <b>Chiến lược giải ngân:</b> {chien_luoc_giai_ngan(row)}<br>
        <b>Thời điểm theo dõi:</b> {thoi_diem_theo_doi(row)}
    </div>
</div>
""", unsafe_allow_html=True)

    c_viz1, c_viz2 = st.columns(2)
    with c_viz1:
        fig_pie = px.pie(
            portfolio_df,
            names="khu_vuc",
            values="von_phan_bo",
            title="Tỷ trọng phân bổ vốn",
        )
        fig_pie.update_layout(height=460, paper_bgcolor="rgba(0,0,0,0)")
        st.plotly_chart(fig_pie, use_container_width=True)
        st.markdown(
            """
            <div class="info-box">
            <b>Cách đọc:</b> Biểu đồ thể hiện tỷ trọng vốn nên phân bổ vào từng khu vực trong danh mục.
            </div>
            """,
            unsafe_allow_html=True,
        )

    with c_viz2:
        fig_future = px.bar(
            portfolio_df,
            x="khu_vuc",
            y="gia_tri_sau_nam_giu",
            color="khu_vuc",
            text_auto=True,
            title=f"Giá trị kỳ vọng sau {so_nam_nam_giu} năm",
        )
        fig_future.update_layout(
            height=460,
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
        )
        st.plotly_chart(fig_future, use_container_width=True)
        st.markdown(
            """
            <div class="info-box">
            <b>Cách đọc:</b> Biểu đồ cho thấy quy mô giá trị ước tính của từng phần phân bổ sau thời gian nắm giữ.
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.markdown("### Kịch bản thị trường")
    kich_ban_df = tinh_kich_ban_danh_muc(portfolio_df, von, so_nam_nam_giu)

    if not kich_ban_df.empty:
        fig_kb = px.bar(
            kich_ban_df,
            x="Kịch bản",
            y="Giá trị ước tính cuối kỳ",
            text_auto=True,
            title="Mô phỏng giá trị danh mục theo kịch bản",
        )

        fig_kb.update_traces(
            textposition="outside",
            hovertemplate="<b>%{x}</b><br>Giá trị cuối kỳ: %{y:,.0f} VNĐ<extra></extra>"
        )

        gia_tri_than_trong = kich_ban_df.loc[
            kich_ban_df["Kịch bản"] == "Thận trọng",
            "Giá trị ước tính cuối kỳ"
        ].values[0]

        gia_tri_co_so = kich_ban_df.loc[
            kich_ban_df["Kịch bản"] == "Cơ sở",
            "Giá trị ước tính cuối kỳ"
        ].values[0]

        gia_tri_lac_quan = kich_ban_df.loc[
            kich_ban_df["Kịch bản"] == "Lạc quan",
            "Giá trị ước tính cuối kỳ"
        ].values[0]

        fig_kb.add_annotation(
            x="Thận trọng",
            y=gia_tri_than_trong * 0.08,
            text="CAGR -2%",
            showarrow=False,
            font=dict(size=18, color="#ef4444", family="Montserrat"),
        )

        fig_kb.add_annotation(
            x="Cơ sở",
            y=gia_tri_co_so * 0.08,
            text="CAGR hiện tại",
            showarrow=False,
            font=dict(size=18, color="#f59e0b", family="Montserrat"),
        )

        fig_kb.add_annotation(
            x="Lạc quan",
            y=gia_tri_lac_quan * 0.08,
            text="CAGR +3%",
            showarrow=False,
            font=dict(size=18, color="#10b981", family="Montserrat"),
        )

        fig_kb.update_layout(
            height=470,
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            margin=dict(t=80, b=80),
        )

    st.plotly_chart(fig_kb, use_container_width=True)

    st.markdown(
        """
        <div style="
            background:white;
            border-radius:18px;
            padding:18px 22px;
            box-shadow:0 8px 20px rgba(15,23,42,0.06);
            border-left:5px solid #2563eb;
            margin-top:14px;
            margin-bottom:14px;
        ">
            <div style="font-size:18px;font-weight:800;color:#1e293b;margin-bottom:10px;">
                Giải thích các kịch bản
            </div>
            <div style="font-size:14px;line-height:1.9;color:#475569;">
                <b>Thận trọng:</b> giả định tăng trưởng thấp hơn mặt bằng hiện tại, thể hiện bằng mức <b>CAGR -2%</b>.<br><br>
                <b>Cơ sở:</b> giả định thị trường đi theo xu hướng hiện tại, dùng <b>CAGR hiện tại</b> của danh mục.<br><br>
                <b>Lạc quan:</b> giả định thị trường phục hồi mạnh hơn, dùng mức <b>CAGR +3%</b>.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.markdown(
            """
            <div class="info-box">
            <b>Cách đọc:</b> Đây là mô phỏng đơn giản theo ba kịch bản để giúp người dùng hình dung biên độ kết quả đầu tư.
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown("### Watchlist")
    watch_khu = st.selectbox("Chọn khu vực để thêm vào watchlist", options=tong_hop_loc["khu_vuc"].tolist(), key="watch_select")
    add_col, clear_col = st.columns(2)
    with add_col:
        if st.button("➕ Thêm vào watchlist"):
            if watch_khu and watch_khu not in st.session_state.watchlist:
                st.session_state.watchlist.append(watch_khu)
    with clear_col:
        if st.button("🗑 Xóa watchlist"):
            st.session_state.watchlist = []

    if st.session_state.watchlist:
        wl_df = tong_hop_loc[tong_hop_loc["khu_vuc"].isin(st.session_state.watchlist)].copy()
        render_watchlist_cards(wl_df)

    bao_cao_text = tao_bao_cao_text(
        summary_df=tong_hop_loc,
        portfolio_df=portfolio_df,
        khau_vi=khau_vi,
        muc_tieu=muc_tieu_dau_tu,
        von=von,
        so_nam_nam_giu=so_nam_nam_giu,
        tong_gia_tri_cuoi_ky=tong_gia_tri_cuoi_ky,
    )

    ex1, ex2 = st.columns(2)
    with ex1:
        st.download_button(
            label="📄 Xuất báo cáo TXT",
            data=bao_cao_text.encode("utf-8"),
            file_name="bao_cao_tu_van_bat_dong_san.txt",
            mime="text/plain",
        )

    with ex2:
        if PDF_AVAILABLE:
            bao_cao_pdf = tao_bao_cao_pdf(
                summary_df=tong_hop_loc,
                portfolio_df=portfolio_df,
                khau_vi=khau_vi,
                muc_tieu=muc_tieu_dau_tu,
                von=von,
                so_nam_nam_giu=so_nam_nam_giu,
                tong_gia_tri_cuoi_ky=tong_gia_tri_cuoi_ky,
            )
            st.download_button(
                label="📑 Xuất báo cáo PDF",
                data=bao_cao_pdf,
                file_name="bao_cao_tu_van_bat_dong_san.pdf",
                mime="application/pdf",
            )
        else:
            st.warning("Chưa cài reportlab nên chưa xuất được PDF. Có thể cài bằng: python -m pip install reportlab")

# =========================================================
# TAB 3
# =========================================================
with tab3:
    st.markdown('<div class="section-title">Chi tiết & giải thích</div>', unsafe_allow_html=True)
    st.dataframe(bang_giai_thich_chi_so(), use_container_width=True, hide_index=True)

    st.markdown("### Công thức tính các chỉ số cốt lõi")
    st.latex(r"Risk\ Score = 0.5 \times Biến\ động + 0.3 \times Độ\ lệch\ xu\ hướng + 0.2 \times Gia\ tốc\ tăng\ trưởng")
    st.latex(r"Opportunity\ Score = 0.30 \times Tăng\ trưởng + 0.25 \times CAGR + 0.20 \times Thanh\ khoản + 0.15 \times Giá\ trị + 0.1 \times Ổn\ định")

    st.markdown("### Logic tính điểm theo từng mục tiêu đầu tư")
    st.markdown("- **Tăng trưởng tài sản**: `0.45×Opportunity + 0.20×Tăng trưởng + 0.15×CAGR + 0.10×Thanh khoản + 0.10×(100-Risk)`")
    st.markdown("- **Dòng tiền ổn định**: `0.35×(100-Risk) + 0.30×Thanh khoản + 0.20×Opportunity + 0.15×Ổn định`")
    st.markdown("- **Giữ tài sản an toàn**: `0.45×(100-Risk) + 0.25×Ổn định + 0.20×Giá trị + 0.10×Thanh khoản`")
    st.markdown("- **Lướt sóng ngắn hạn**: `0.35×Opportunity + 0.25×Tăng trưởng + 0.20×Thanh khoản + 0.20×Độ lệch xu hướng`")
    st.markdown("- **Cân bằng tăng trưởng & an toàn**: `0.35×Opportunity + 0.30×(100-Risk) + 0.20×Thanh khoản + 0.15×Giá trị`")

    st.markdown("### Ghi chú theo chế độ hiển thị")
    st.markdown("- **Nhà đầu tư mới**: ưu tiên biểu đồ chính, đi thẳng vào khuyến nghị và giảm bớt nhiễu thông tin.")
    st.markdown("- **Chuyên sâu**: bổ sung radar, heatmap, xu hướng giá, nhận xét tổng quan khu vực và so sánh chi tiết.")

    if che_do_hien_thi == "Chuyên sâu":
        st.markdown("### Bảng dữ liệu phân tích")
        cot_hien_thi = [
            "khu_vuc", "nam", "gia_trung_binh", "tang_truong_yoy", "cagr", "bien_dong",
            "diem_rui_ro", "diem_co_hoi", "muc_rui_ro", "muc_co_hoi", "khuyen_nghi"
        ]
        st.dataframe(tong_hop_loc[cot_hien_thi].round(2), use_container_width=True, hide_index=True)

        st.markdown("### So sánh chi tiết theo khu vực")
        khu_vuc_compare = st.multiselect(
            "Chọn 2–4 khu vực để so sánh chi tiết",
            options=ds_khu_vuc,
            default=ds_khu_vuc[: min(3, len(ds_khu_vuc))],
            key="chon_compare",
        )

        compare_df = tong_hop_loc[tong_hop_loc["khu_vuc"].isin(khu_vuc_compare)].copy()
        if not compare_df.empty:
            cols_compare = st.columns(len(compare_df))
            for col, (_, row) in zip(cols_compare, compare_df.iterrows()):
                with col:
                    st.markdown(f"""
<div class="the-card">
    <div class="card-title">{row['khu_vuc']}</div>
    <div class="card-note">
        <span class="badge {badge_class(row['khuyen_nghi'])}">{row['khuyen_nghi']}</span><br><br>
        - Giá trung bình: <b>{row['gia_trung_binh']:.1f} tr/m²</b><br>
        - Opportunity Score: <b>{row['diem_co_hoi']:.1f}</b><br>
        - Risk Score: <b>{row['diem_rui_ro']:.1f}</b><br>
        - Thanh khoản: <b>{row['diem_thanh_khoan']:.1f}</b><br>
        - CAGR: <b>{row['cagr']:.1f}%</b><br>
        - Độ ổn định: <b>{row['diem_on_dinh']:.1f}</b>
    </div>
</div>
""", unsafe_allow_html=True)

    st.markdown("### Cách chuẩn bị file nguồn")
    st.markdown(
        f"- Copy file Excel vào cùng folder với `app.py` và đặt tên là **{TEN_FILE_MAC_DINH}** nếu muốn app tự đọc file có sẵn.  \n"
        "- Hoặc tải file mới lên từ sidebar.  \n"
        "- App hiện đang tự nhận các cột như: **Năm, Quận, Dự án, Giá (triệu/m2), Diện tích (m2), Số phòng ngủ, Giấy tờ pháp lý**."
    )

with st.expander("Xem dữ liệu gốc đã nạp"):
    st.dataframe(raw_loc, use_container_width=True, hide_index=True)

st.markdown(
    """
    <div class="footer-note">
    Built for Real Estate Investment Intelligence • Risk Score & Opportunity Score powered
    </div>
    """,
    unsafe_allow_html=True,
)
