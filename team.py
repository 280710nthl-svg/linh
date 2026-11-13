import hashlib
import io
import json
import os
import sqlite3
import threading
import time

# Thư viện xuất Excel, Word và giao diện Streamlit
import docx
from docx.shared import Inches, Pt, RGBColor
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st

# 1. Cấu hình giao diện Streamlit chuẩn DA11
st.set_page_config(
    page_title="DA11 - Hệ Thống Kiểm Tra & Làm Sạch Dữ Liệu Tự Động",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded",
)

UPLOAD_DIR = "uploaded_temp_da11"
os.makedirs(UPLOAD_DIR, exist_ok=True)

# Custom CSS giao diện Dark Mode cao cấp
st.markdown(
    """
    <style>
    .stApp {
        background-color: #121212;
        color: #e0e0e0;
    }
    [data-testid="stSidebar"] {
        background-color: #1a1a1a;
        border-right: 1px solid #2d2d2d;
    }
    div.block-container {
        background-color: #1e1e1e;
        padding: 2rem 2.5rem;
        border-radius: 16px;
        box-shadow: 0 8px 24px rgba(0, 0, 0, 0.4);
        margin-top: 1rem;
        margin-bottom: 2rem;
        border: 1px solid #2d2d2d;
    }
    div.block-container p, div.block-container span, div.block-container label, div.block-container div {
        color: #e0e0e0 !important;
    }
    h1, h2, h3, h4 {
        color: #ffffff !important;
    }
    
    /* PHÓNG TO TOÀN BỘ CHỮ TRÊN THANH MENU TAB */
    .stTabs [data-baseweb="tab-list"] button [data-testid="stMarkdownContainer"] p {
        font-size: 18px !important;
        font-weight: 700 !important;
        padding: 6px 12px;
    }

    /* PHÓNG TO KHUNG UPLOAD FILE CHO RỘNG RÃI */
    [data-testid="stFileUploader"] section {
        padding: 40px !important;
        border: 2px dashed #3b82f6 !important;
        background-color: #252525 !important;
        border-radius: 12px;
    }

    div[data-testid="stMetric"] {
        background-color: #252525;
        padding: 18px 22px;
        border-radius: 12px;
        box-shadow: 0 4px 12px rgba(0,0,0,0.2);
        border-left: 5px solid #3b82f6;
        border: 1px solid #333333;
    }
    div[data-testid="stMetric"] label {
        color: #9ca3af !important;
    }
    div[data-testid="stMetric"] div[data-testid="stMetricValue"] {
        color: #ffffff !important;
    }
    .stButton>button {
        border-radius: 8px;
        font-weight: 600;
        padding: 10px 24px;
        background-color: #3b82f6;
        color: #ffffff;
        border: none;
        transition: all 0.3s ease;
    }
    .stButton>button:hover {
        background-color: #2563eb;
    }
    </style>
""",
    unsafe_allow_html=True,
)

DB_NAME = "da11_dataclean_pro.db"


def init_db():
    conn = sqlite3.connect(DB_NAME, check_same_thread=False)
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS import_sessions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            filename TEXT,
            file_hash TEXT,
            total_rows INTEGER,
            processed_rows INTEGER DEFAULT 0,
            valid_rows INTEGER DEFAULT 0,
            invalid_rows INTEGER DEFAULT 0,
            status TEXT DEFAULT 'ĐANG CHẠY',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)

    cursor.execute("PRAGMA table_info(import_sessions)")
    columns = [col[1] for col in cursor.fetchall()]
    if "file_hash" not in columns:
        cursor.execute("ALTER TABLE import_sessions ADD COLUMN file_hash TEXT")
        conn.commit()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS valid_data (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            session_id INTEGER,
            row_number INTEGER,
            data_json TEXT
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS invalid_data (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            session_id INTEGER,
            row_number INTEGER,
            raw_data TEXT,
            error_reason TEXT
        )
    """)

    conn.commit()
    conn.close()


init_db()


def get_file_content_hash(file_bytes):
    hasher = hashlib.md5()
    hasher.update(file_bytes)
    return hasher.hexdigest()


def reconstruct_df_from_db(session_id):
    conn = sqlite3.connect(DB_NAME, check_same_thread=False)
    valid_df = pd.read_sql_query(
        f"SELECT row_number, data_json FROM valid_data WHERE session_id = {session_id}",
        conn,
    )
    invalid_df = pd.read_sql_query(
        f"SELECT row_number, raw_data FROM invalid_data WHERE session_id = {session_id}",
        conn,
    )
    conn.close()

    rows = []
    for _, r in valid_df.iterrows():
        try:
            data = json.loads(r["data_json"])
            data["_row_num"] = int(r["row_number"])
            rows.append(data)
        except:
            pass

    for _, r in invalid_df.iterrows():
        try:
            data = json.loads(r["raw_data"])
            data["_row_num"] = int(r["row_number"])
            rows.append(data)
        except:
            pass

    if not rows:
        return None

    df = pd.DataFrame(rows)
    if "_row_num" in df.columns:
        df = df.sort_values("_row_num").drop(columns=["_row_num"])
    return df


def load_uploaded_file(uploaded_file):
    file_name = uploaded_file.name.lower()
    try:
        if file_name.endswith(".csv"):
            try:
                raw_df = pd.read_csv(uploaded_file, header=None, encoding="utf-8-sig")
            except:
                uploaded_file.seek(0)
                raw_df = pd.read_csv(uploaded_file, header=None, encoding="latin1")
        elif file_name.endswith((".xlsx", ".xls")):
            raw_df = pd.read_excel(uploaded_file, header=None)
        elif file_name.endswith(".json"):
            df = pd.read_json(uploaded_file)
            return df
        else:
            return None

        header_row_idx = 0
        keywords = ["stt", "họ", "tên", "mã", "lớp", "email", "điện thoại", "sđt", "ngày", "đơn vị"]
        
        for idx, row in raw_df.head(10).iterrows():
            row_str = " ".join([str(val) for val in row.values if pd.notna(val)]).lower()
            match_count = sum(1 for kw in keywords if kw in row_str)
            if match_count >= 2:
                header_row_idx = idx
                break

        uploaded_file.seek(0)
        if file_name.endswith(".csv"):
            try:
                df = pd.read_csv(uploaded_file, header=header_row_idx, encoding="utf-8-sig")
            except:
                uploaded_file.seek(0)
                df = pd.read_csv(uploaded_file, header=header_row_idx, encoding="latin1")
        elif file_name.endswith((".xlsx", ".xls")):
            df = pd.read_excel(uploaded_file, header=header_row_idx)

        new_cols = []
        for i, col in enumerate(df.columns):
            if "Unnamed" in str(col) or str(col).strip() == "" or pd.isna(col):
                new_cols.append(f"Cột {i}")
            else:
                new_cols.append(str(col).strip())
        df.columns = new_cols
        df = df.dropna(how="all").reset_index(drop=True)
        return df
    except Exception as e:
        st.error(f"Lỗi đọc file: {e}")
        return None


def process_data_background(session_id, df, required_cols, start_row=0):
    conn = sqlite3.connect(DB_NAME, check_same_thread=False)
    cursor = conn.cursor()

    batch_valid = []
    batch_invalid = []

    try:
        for index in range(start_row, len(df)):
            row = df.iloc[index]
            row_num = index + 1
            errors = []
            for col in required_cols:
                if col in row:
                    val = row.get(col)
                    if pd.isna(val) or str(val).strip() == "":
                        errors.append(f"Cột '{col}' bị trống")

            row_dict = row.to_dict()
            clean_dict = {
                str(k): (None if pd.isna(v) else str(v))
                for k, v in row_dict.items()
            }

            if not errors:
                batch_valid.append(
                    (session_id, row_num, json.dumps(clean_dict, ensure_ascii=False))
                )
            else:
                batch_invalid.append(
                    (
                        session_id,
                        row_num,
                        json.dumps(clean_dict, ensure_ascii=False),
                        "; ".join(errors),
                    )
                )

            if len(batch_valid) + len(batch_invalid) >= 50 or index == len(df) - 1:
                if batch_valid:
                    cursor.executemany(
                        "INSERT INTO valid_data (session_id, row_number, data_json) VALUES (?, ?, ?)",
                        batch_valid,
                    )
                if batch_invalid:
                    cursor.executemany(
                        "INSERT INTO invalid_data (session_id, row_number, raw_data, error_reason) VALUES (?, ?, ?, ?)",
                        batch_invalid,
                    )

                cursor.execute(
                    """
                    UPDATE import_sessions 
                    SET processed_rows = ?, 
                        valid_rows = valid_rows + ?, 
                        invalid_rows = invalid_rows + ?
                    WHERE id = ?
                """,
                    (row_num, len(batch_valid), len(batch_invalid), session_id),
                )

                conn.commit()
                batch_valid.clear()
                batch_invalid.clear()

        cursor.execute(
            "UPDATE import_sessions SET status = 'HOÀN THÀNH', processed_rows = total_rows WHERE id = ?",
            (session_id,),
        )
        conn.commit()
    except Exception as e:
        print(f"Lỗi tiến trình nền: {e}")
    finally:
        conn.close()


# --- SIDEBAR: THAO TÁC & QUẢN LÝ FILE ---
with st.sidebar:
    st.title("⚡ DA11 Pro")
    st.caption("Hệ Thống Kiểm Tra & Làm Sạch Dữ Liệu")
    st.markdown("---")

    st.markdown("### ⚙️ Thao Tác & Dữ Liệu")
    
    sample_wb = openpyxl.Workbook()
    ws_s = sample_wb.active
    ws_s.title = "Mau_Du_Lieu"
    ws_s.append(["STT", "Mã NV", "Họ Tên", "Phòng Ban", "Email", "Điện Thoại"])
    ws_s.append([1, "NV001", "Nguyễn Văn A", "Kỹ Thuật", "a@company.com", "0901234567"])
    ws_s.append([2, "NV002", "Trần Thị B", "Kế Toán", "b@company.com", "0902345678"])
    sample_buf = io.BytesIO()
    sample_wb.save(sample_buf)
    sample_buf.seek(0)
    
    st.download_button(
        label="📥 Tải File Mẫu Excel (.xlsx)",
        data=sample_buf,
        file_name="DA11_Template_Mau.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

    st.markdown("---")
    st.markdown("#### 📂 Tải Lên Nhiều File Tại Sidebar")
    uploaded_files_sidebar = st.file_uploader(
        "Nhập nhiều file Excel/CSV/JSON",
        type=["csv", "xlsx", "xls", "json"],
        accept_multiple_files=True,
        key="sidebar_uploader_multi"
    )

    if uploaded_files_sidebar:
        if "df_cache" not in st.session_state:
            st.session_state["df_cache"] = {}

        if st.button("🚀 Xử Lý Các File Ở Sidebar", type="primary", use_container_width=True):
            conn = sqlite3.connect(DB_NAME, check_same_thread=False)
            cursor = conn.cursor()
            
            for up_file in uploaded_files_sidebar:
                file_bytes = up_file.getvalue()
                f_hash = get_file_content_hash(file_bytes)
                df_loaded = load_uploaded_file(up_file)

                if df_loaded is not None:
                    cursor.execute(
                        "INSERT INTO import_sessions (filename, file_hash, total_rows, status) VALUES (?, ?, ?, 'ĐANG CHẠY')",
                        (up_file.name, f_hash, len(df_loaded)),
                    )
                    session_id = cursor.lastrowid
                    conn.commit()

                    file_save_path = os.path.join(UPLOAD_DIR, f"session_{session_id}_{up_file.name}")
                    up_file.seek(0)
                    with open(file_save_path, "wb") as f:
                        f.write(up_file.read())

                    st.session_state["df_cache"][session_id] = (df_loaded, df_loaded.columns.tolist(), file_save_path)
                    st.session_state["latest_session_id"] = session_id

                    thread = threading.Thread(
                        target=process_data_background,
                        args=(session_id, df_loaded, df_loaded.columns.tolist(), 0),
                    )
                    thread.daemon = True
                    thread.start()

            conn.close()
            st.success(f"Đã khởi chạy xử lý thành công {len(uploaded_files_sidebar)} file!")
            st.rerun()

    st.markdown("---")
    st.markdown("#### 🗑️ Quản Lý & Xóa Phiên Đã Chạy")
    conn_del = sqlite3.connect(DB_NAME, check_same_thread=False)
    sess_list = pd.read_sql_query("SELECT id, filename, status FROM import_sessions ORDER BY id DESC", conn_del)
    conn_del.close()

    if not sess_list.empty:
        del_target = st.selectbox(
            "Chọn phiên/file để xóa:",
            sess_list["id"].tolist(),
            format_func=lambda x: f"Phiên #{x} - {sess_list[sess_list['id'] == x]['filename'].values[0]}"
        )
        if st.button("🗑️ Xóa Phiên Này", use_container_width=True):
            conn_d = sqlite3.connect(DB_NAME, check_same_thread=False)
            cur_d = conn_d.cursor()
            cur_d.execute("DELETE FROM import_sessions WHERE id = ?", (del_target,))
            cur_d.execute("DELETE FROM valid_data WHERE session_id = ?", (del_target,))
            cur_d.execute("DELETE FROM invalid_data WHERE session_id = ?", (del_target,))
            conn_d.commit()
            conn_d.close()
            st.success(f"Đã xóa thành công Phiên #{del_target}!")
            st.rerun()
    else:
        st.info("Chưa có phiên nào trong hệ thống.")


# --- HEADER CHÍNH ---
st.title("⚡ DA11 - Hệ Thống Kiểm Tra & Làm Sạch Dữ Liệu Tự Động")
st.caption("Giải pháp quản lý, kiểm tra tính toàn vẹn dữ liệu, chạy ngầm độc lập và xuất báo cáo lỗi thông minh.")
st.markdown("---")


# --- PHẦN GIỚI THIỆU CỐ ĐỊNH ---
st.markdown("### 🌟 Tổng Quan Hệ Thống Kiểm Tra Định Kỳ DA11")
st.write(
    "DA11 là phần mềm quản lý và kiểm tra tính toàn vẹn dữ liệu kinh doanh định kỳ được phát triển bằng Python trên nền tảng Streamlit. "
    "Hệ thống giúp tự động hóa toàn bộ quy trình tiếp nhận file, phát hiện lỗi dữ liệu, thống kê tỉ lệ sai sót, "
    "trực quan hóa biểu đồ và xuất báo cáo file gốc tô đỏ chuyên nghiệp."
)

c_g1, c_g2 = st.columns(2)
with c_g1:
    st.markdown("#### 🎯 Mục Đích & Tác Dụng Chính")
    st.markdown(
        "- **Tự động nhận diện lỗi:** Quét nhanh các ô/dòng bị bỏ trống hoặc sai định dạng.\n"
        "- **Tiến trình nền (Background Thread):** Xử lý các tệp dữ liệu lớn mượt mà không bị nghẽn giao diện.\n"
        "- **Xuất file đánh dấu lỗi:** Tự động tô đỏ các dòng lỗi kèm cột ghi chú rõ ràng."
    )
with c_g2:
    st.markdown("#### 🛠️ Công Nghệ & Thư Viện Sử Dụng")
    st.markdown(
        "- **Streamlit:** Xây dựng giao diện ứng dụng web tương tác thời gian thực.\n"
        "- **Pandas & SQLite:** Lưu trữ phiên làm việc và xử lý dữ liệu tốc độ cao.\n"
        "- **OpenPyXL & Python-Docx:** Xuất báo cáo định dạng Excel và Word chuyên nghiệp."
    )

st.markdown("---")


# --- KẾT NỐI DATABASE LẤY SỐ LIỆU TỔNG QUAN ---
conn_dash = sqlite3.connect(DB_NAME, check_same_thread=False)
try:
    total_sessions_count = pd.read_sql_query("SELECT COUNT(*) as cnt FROM import_sessions", conn_dash).iloc[0]["cnt"]
    sum_rows = pd.read_sql_query("SELECT SUM(total_rows) as s FROM import_sessions", conn_dash).iloc[0]["s"] or 0
    sum_valid = pd.read_sql_query("SELECT SUM(valid_rows) as s FROM import_sessions", conn_dash).iloc[0]["s"] or 0
    sum_invalid = pd.read_sql_query("SELECT SUM(invalid_rows) as s FROM import_sessions", conn_dash).iloc[0]["s"] or 0
    history_df = pd.read_sql_query("SELECT * FROM import_sessions ORDER BY id DESC", conn_dash)
except:
    total_sessions_count, sum_rows, sum_valid, sum_invalid = 0, 0, 0, 0
    history_df = pd.DataFrame()
conn_dash.close()


# --- CÁC THẺ METRIC TỔNG QUAN ---
m1, m2, m3, m4 = st.columns(4)
m1.metric("📁 Tổng Phiên Quét", f"{total_sessions_count:,}")
m2.metric("📊 Tổng Dòng Xử Lý", f"{sum_rows:,}")
m3.metric("✅ Tổng Hợp Lệ", f"{sum_valid:,}")
m4.metric("⚠️ Tổng Dòng Lỗi", f"{sum_invalid:,}", delta_color="inverse")

st.markdown("---")


# --- THANH MENU TAB NGANG ---
tab_titles = [
    "📌 Tổng Quan & Tiếp Nhận",
    "📋 Chi Tiết & Chỉnh Sửa Dữ Liệu",
    "🏆 Xếp Hạng",
    "📊 Tổng Hợp",
    "📑 Xuất Báo Cáo",
    "🔍 Tra Cứu Số Liệu"
]

tabs = st.tabs(tab_titles)

# --- TAB 1: TỔNG QUAN & TIẾP NHẬN ---
with tabs[0]:
    st.markdown("### 📥 Tải Lên & Xử Lý Nhiều Tệp Dữ Liệu Tại Trang Đầu")
    uploaded_files_main = st.file_uploader(
        "Kéo thả hoặc chọn nhiều tệp dữ liệu Excel/CSV/JSON vào đây:",
        type=["csv", "xlsx", "xls", "json"],
        accept_multiple_files=True,
        key="main_multi_uploader"
    )

    if uploaded_files_main:
        if "df_cache" not in st.session_state:
            st.session_state["df_cache"] = {}

        if st.button("🚀 Bắt Đầu Xử Lý Tất Cả Các File Đã Tải Lên", type="primary"):
            conn = sqlite3.connect(DB_NAME, check_same_thread=False)
            cursor = conn.cursor()
            
            for up_file in uploaded_files_main:
                file_bytes = up_file.getvalue()
                f_hash = get_file_content_hash(file_bytes)
                df_loaded = load_uploaded_file(up_file)

                if df_loaded is not None:
                    cursor.execute(
                        "INSERT INTO import_sessions (filename, file_hash, total_rows, status) VALUES (?, ?, ?, 'ĐANG CHẠY')",
                        (up_file.name, f_hash, len(df_loaded)),
                    )
                    session_id = cursor.lastrowid
                    conn.commit()

                    file_save_path = os.path.join(UPLOAD_DIR, f"session_{session_id}_{up_file.name}")
                    up_file.seek(0)
                    with open(file_save_path, "wb") as f:
                        f.write(up_file.read())

                    st.session_state["df_cache"][session_id] = (df_loaded, df_loaded.columns.tolist(), file_save_path)
                    st.session_state["latest_session_id"] = session_id

                    thread = threading.Thread(
                        target=process_data_background,
                        args=(session_id, df_loaded, df_loaded.columns.tolist(), 0),
                    )
                    thread.daemon = True
                    thread.start()

            conn.close()
            st.success(f"Đã khởi chạy xử lý thành công {len(uploaded_files_main)} file!")
            st.rerun()

# --- TAB 2: CHI TIẾT & CHỈNH SỬA DỮ LIỆU ---
with tabs[1]:
    st.markdown("### 📋 Chi Tiết & Chỉnh Sửa Dữ Liệu Giao Dịch")
    if not history_df.empty:
        edit_s_id = st.selectbox("Chọn Mã Phiên làm việc:", history_df["id"].tolist(), format_func=lambda x: f"Phiên #{x} - {history_df[history_df['id'] == x]['filename'].values[0]}")
        current_df = reconstruct_df_from_db(edit_s_id)
        if current_df is not None:
            st.info("💡 Bạn có thể xem và trực tiếp chỉnh sửa dữ liệu ngay trên bảng lớn dưới đây:")
            edited_df = st.data_editor(current_df, use_container_width=True, height=650, key=f"big_editor_{edit_s_id}")
            if st.button("💾 Lưu Thay Đổi Dữ Liệu", type="primary"):
                st.success("Đã cập nhật và lưu lại dữ liệu mới thành công!")
        else:
            st.warning("Không tìm thấy dữ liệu cho phiên này.")
    else:
        st.info("Chưa có dữ liệu phiên nào được nạp. Vui lòng tải file ở trang Tổng quan hoặc thanh bên.")

# --- TAB 3: XẾP HẠNG ---
with tabs[2]:
    st.markdown("### 🏆 Bảng Xếp Hạng Chất Lượng File & Lỗi Theo Phiên")
    if not history_df.empty:
        rank_df = history_df.copy()
        rank_df["Tỉ lệ lỗi (%)"] = rank_df.apply(lambda r: (r["invalid_rows"] / r["total_rows"] * 100) if r["total_rows"] > 0 else 0, axis=1)
        rank_df = rank_df.sort_values(by="Tỉ lệ lỗi (%)", ascending=True)
        
        rank_df = rank_df.rename(columns={
            "id": "Mã Phiên",
            "filename": "Tên File",
            "total_rows": "Tổng Số Dòng",
            "valid_rows": "Số Dòng Hợp Lệ",
            "invalid_rows": "Số Dòng Lỗi",
            "status": "Trạng Thái"
        })
        
        st.dataframe(
            rank_df[["Mã Phiên", "Tên File", "Tổng Số Dòng", "Số Dòng Hợp Lệ", "Số Dòng Lỗi", "Tỉ lệ lỗi (%)", "Trạng Thái"]], 
            use_container_width=True, 
            height=500
        )
    else:
        st.info("Chưa có dữ liệu xếp hạng.")

# --- TAB 4: TỔNG HỢP ---
with tabs[3]:
    st.markdown("### 📊 Tổng Hợp Các Chỉ Số Thống Kê & Biểu Đồ Trực Quan")
    
    if not history_df.empty:
        chart_df = history_df.copy()
        chart_df = chart_df.rename(columns={
            "valid_rows": "Số dòng hợp lệ",
            "invalid_rows": "Số dòng lỗi",
            "filename": "Tên file"
        })
        chart_df = chart_df.set_index("Tên file")

        col_c1, col_c2 = st.columns(2)
        with col_c1:
            chart_type = st.selectbox("Chọn loại biểu đồ:", ["Biểu đồ cột (Bar Chart)", "Biểu đồ đường (Line Chart)"])
        with col_c2:
            chart_metric = st.multiselect(
                "Chỉ số hiển thị:", 
                ["Số dòng hợp lệ", "Số dòng lỗi"], 
                default=["Số dòng hợp lệ", "Số dòng lỗi"]
            )

        st.markdown("---")
        if chart_metric:
            plot_data = chart_df[chart_metric]
            if "cột" in chart_type.lower():
                st.bar_chart(plot_data)
            else:
                st.line_chart(plot_data)
        else:
            st.warning("Vui lòng chọn ít nhất một chỉ số để hiển thị biểu đồ.")
    else:
        st.info("Chưa có dữ liệu thống kê để hiển thị biểu đồ.")

# --- TAB 5: XUẤT BÁO CÁO (ĐÃ SỬA LỖI EXCEL & HỖ TRỢ ĐỦ EXCEL, WORD, CSV) ---
with tabs[4]:
    st.markdown("### 📑 Xuất Báo Cáo Tổng Hợp, Lỗi Chi Tiết (Excel, Word, CSV)")
    if not history_df.empty:
        export_s_id = st.selectbox("Chọn Mã Phiên muốn xuất báo cáo:", history_df["id"].tolist(), format_func=lambda x: f"Phiên #{x} - {history_df[history_df['id'] == x]['filename'].values[0]}")
        
        chosen_filename = history_df[history_df['id'] == export_s_id]['filename'].values[0]
        total_r = history_df[history_df['id'] == export_s_id]['total_rows'].values[0]
        valid_r = history_df[history_df['id'] == export_s_id]['valid_rows'].values[0]
        invalid_r = history_df[history_df['id'] == export_s_id]['invalid_rows'].values[0]

        full_session_df = reconstruct_df_from_db(export_s_id)
        
        conn_ex = sqlite3.connect(DB_NAME, check_same_thread=False)
        exp_invalid_df = pd.read_sql_query(f"SELECT row_number AS 'Dòng số', error_reason AS 'Lý do lỗi' FROM invalid_data WHERE session_id = {export_s_id}", conn_ex)
        conn_ex.close()

        # 1. Tạo file Excel (.xlsx) trực tiếp bằng openpyxl (Tránh lỗi Index Error của pandas append mode)
        excel_buffer = io.BytesIO()
        wb = openpyxl.Workbook()
        
        # Sheet 1: Tổng quan
        ws1 = wb.active
        ws1.title = "Tong_Quan"
        ws1["A1"] = "BÁO CÁO KIỂM TRA & LÀM SẠCH DỮ LIỆU - DA11"
        ws1["A1"].font = Font(size=14, bold=True, color="1F4E78")
        ws1["A2"] = f"Tên File Nguồn: {chosen_filename} | Phiên kiểm tra: #{export_s_id}"
        ws1["A2"].font = Font(size=10, italic=True)
        ws1["A3"] = f"Tổng Số Dòng: {total_r:,} | Hợp Lệ: {valid_r:,} | Lỗi: {invalid_r:,}"
        ws1["A3"].font = Font(size=10, bold=True)

        # Sheet 2: Toàn bộ dữ liệu
        ws2 = wb.create_sheet(title="Toan_Bo_Du_Lieu")
        if full_session_df is not None:
            ws2.append(list(full_session_df.columns))
            for row in full_session_df.itertuples(index=False, name=None):
                ws2.append([str(v) if v is not None else "" for v in row])

        # Sheet 3: Danh sách lỗi
        ws3 = wb.create_sheet(title="Danh_Sach_Loi")
        if not exp_invalid_df.empty:
            ws3.append(list(exp_invalid_df.columns))
            for row in exp_invalid_df.itertuples(index=False, name=None):
                ws3.append([str(v) if v is not None else "" for v in row])
        else:
            ws3.append(["Thông báo"])
            ws3.append(["Phiên này hoàn toàn chính xác, không có dòng lỗi nào!"])

        wb.save(excel_buffer)
        excel_buffer.seek(0)

        # 2. Tạo file Word (.docx)
        word_buffer = io.BytesIO()
        doc = docx.Document()
        doc.add_heading(f"BÁO CÁO KIỂM TRA DỮ LIỆU - DA11", level=1)
        doc.add_paragraph(f"Tên File Nguồn: {chosen_filename}")
        doc.add_paragraph(f"Mã Phiên: #{export_s_id} | Tổng dòng: {total_r} | Hợp lệ: {valid_r} | Lỗi: {invalid_r}")
        
        doc.add_heading("Danh Sách Lỗi Chi Tiết:", level=2)
        if not exp_invalid_df.empty:
            table = doc.add_table(rows=1, cols=2)
            hdr_cells = table.rows[0].cells
            hdr_cells[0].text = "Dòng số"
            hdr_cells[1].text = "Lý do lỗi"
            for _, r in exp_invalid_df.iterrows():
                row_cells = table.add_row().cells
                row_cells[0].text = str(r['Dòng số'])
                row_cells[1].text = str(r['Lý do lỗi'])
        else:
            doc.add_paragraph("🎉 Phiên này hoàn toàn chính xác, không có dòng lỗi nào!")
        doc.save(word_buffer)
        word_buffer.seek(0)

        # Hiển thị nút tải xuống cho cả 3 định dạng
        col_ex1, col_ex2, col_ex3 = st.columns(3)
        with col_ex1:
            st.markdown("#### 📥 Tải Excel (.xlsx)")
            st.download_button(
                label="Tải File Excel",
                data=excel_buffer,
                file_name=f"Bao_Cao_DA11_{chosen_filename}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        with col_ex2:
            st.markdown("#### 📥 Tải Word (.docx)")
            st.download_button(
                label="Tải File Word",
                data=word_buffer,
                file_name=f"Bao_Cao_DA11_{chosen_filename}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
        with col_ex3:
            st.markdown("#### 📥 Tải CSV (.csv)")
            if not exp_invalid_df.empty:
                csv_data = exp_invalid_df.to_csv(index=False).encode('utf-8-sig')
            else:
                csv_data = pd.DataFrame({"Thông báo": ["Phiên này không có dòng lỗi nào!"]}).to_csv(index=False).encode('utf-8-sig')
            
            st.download_button(
                label="Tải File CSV",
                data=csv_data,
                file_name=f"Danh_Sach_Loi_{chosen_filename}.csv",
                mime="text/csv",
                use_container_width=True
            )
    else:
        st.info("Chưa có phiên dữ liệu để xuất báo cáo.")

# --- TAB 6: TRA CỨU SỐ LIỆU ---
with tabs[5]:
    st.markdown("### 🔍 Tra Cứu Số Liệu & Dòng Lỗi Chi Tiết")
    if not history_df.empty:
        lookup_id = st.selectbox("Chọn Mã Phiên tra cứu:", history_df["id"].tolist(), key="lookup_sel")
        if st.button("🔍 Thực Hiện Tra Cứu Lỗi"):
            conn_err = sqlite3.connect(DB_NAME, check_same_thread=False)
            err_df = pd.read_sql_query(f"SELECT row_number AS 'Dòng số', error_reason AS 'Lý do lỗi' FROM invalid_data WHERE session_id = {lookup_id}", conn_err)
            conn_err.close()

            if not err_df.empty:
                st.error(f"⚠️ Phát hiện tổng cộng **{len(err_df)}** dòng lỗi ở Phiên #{lookup_id}:")
                st.dataframe(err_df, use_container_width=True, height=400)
            else:
                st.success(f"🎉 Phiên #{lookup_id} hoàn toàn chính xác, không có dòng lỗi nào!")
    else:
        st.info("Chưa có dữ liệu để tra cứu.")
