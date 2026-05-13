import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import requests
import sqlite3
import json
import os
import urllib3
import base64
from io import BytesIO
from datetime import datetime
import plotly.express as px
from docx import Document

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

st.set_page_config(page_title="ESG Translation Platform", layout="wide")

APP_TITLE = "ESG Translation Platform"
SETTINGS_FILE = "app_settings.json"
DB_FILE = "esg_tool.db"
DEFAULT_DIFY_BASE_URL = "https://api-dify-stg.tccgroupholdings.com/v1"


# =========================
# CSS
# =========================
st.markdown("""
<style>
.block-container {
    padding-top: 1.5rem;
    padding-bottom: 2rem;
    max-width: 1400px;
}
h1, h2, h3 {
    color: #16324F;
}
[data-testid="stMetricValue"] {
    font-size: 2rem;
}
.small-note {
    color: #6B7280;
    font-size: 0.92rem;
}
.section-title {
    font-size: 1.05rem;
    font-weight: 700;
    color: #16324F;
    margin-bottom: 0.5rem;
}
.soft-panel {
    background: #ffffff;
    border: 1px solid #E6ECF2;
    border-radius: 16px;
    padding: 1rem 1rem 0.8rem 1rem;
    margin-bottom: 1rem;
}
</style>
""", unsafe_allow_html=True)


# =========================
# 設定檔
# =========================
def load_settings():
    if os.path.exists(SETTINGS_FILE):
        with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)

    return {
        "dify_base_url": DEFAULT_DIFY_BASE_URL,
        "dify_api_key": ""
    }


def save_settings(dify_base_url, dify_api_key):
    settings = {
        "dify_base_url": dify_base_url,
        "dify_api_key": dify_api_key
    }

    with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
        json.dump(settings, f, ensure_ascii=False, indent=2)


# =========================
# DB
# =========================
def init_db():
    conn = sqlite3.connect(DB_FILE)
    cur = conn.cursor()

    cur.execute("""
    CREATE TABLE IF NOT EXISTS translation_logs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        created_at TEXT,
        mode TEXT,
        chinese_text TEXT,
        english_text TEXT,
        term_count INTEGER,
        ok_count INTEGER,
        warning_count INTEGER,
        missing_count INTEGER,
        note TEXT
    )
    """)

    conn.commit()
    conn.close()


def insert_log(mode, chinese_text, english_text, term_count=0, ok_count=0, warning_count=0, missing_count=0, note=""):
    conn = sqlite3.connect(DB_FILE)
    cur = conn.cursor()

    cur.execute("""
    INSERT INTO translation_logs (
        created_at, mode, chinese_text, english_text,
        term_count, ok_count, warning_count, missing_count, note
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        mode,
        chinese_text,
        english_text,
        term_count,
        ok_count,
        warning_count,
        missing_count,
        note
    ))

    conn.commit()
    conn.close()


def get_recent_logs(limit=10):
    conn = sqlite3.connect(DB_FILE)
    df = pd.read_sql_query(f"""
        SELECT created_at, mode, chinese_text, english_text,
               term_count, ok_count, warning_count, missing_count, note
        FROM translation_logs
        ORDER BY id DESC
        LIMIT {limit}
    """, conn)
    conn.close()
    return df


def get_all_logs():
    conn = sqlite3.connect(DB_FILE)
    df = pd.read_sql_query("""
        SELECT *
        FROM translation_logs
        ORDER BY id DESC
    """, conn)
    conn.close()
    return df


def get_kpi_stats():
    conn = sqlite3.connect(DB_FILE)
    cur = conn.cursor()

    cur.execute("SELECT COUNT(*) FROM translation_logs WHERE mode IN ('翻譯', 'Word翻譯')")
    total_translation = cur.fetchone()[0]

    cur.execute("SELECT COUNT(*) FROM translation_logs WHERE mode IN ('校對', 'Word校對')")
    total_check = cur.fetchone()[0]

    cur.execute("SELECT COALESCE(SUM(warning_count), 0) FROM translation_logs")
    total_warning = cur.fetchone()[0]

    cur.execute("SELECT COALESCE(SUM(term_count), 0) FROM translation_logs")
    total_terms = cur.fetchone()[0]

    cur.execute("SELECT COALESCE(SUM(ok_count), 0) FROM translation_logs")
    total_ok = cur.fetchone()[0]

    cur.execute("SELECT COALESCE(SUM(missing_count), 0) FROM translation_logs")
    total_missing = cur.fetchone()[0]

    conn.close()

    return total_translation, total_check, total_warning, total_terms, total_ok, total_missing


# =========================
# 基本函式
# =========================
def load_dictionary(uploaded_file):
    df = pd.read_excel(uploaded_file)

    required_cols = ["類別", "中文", "英文"]
    for col in required_cols:
        if col not in df.columns:
            raise ValueError(f"Excel 缺少必要欄位：{col}")

    if "說明/備註" not in df.columns:
        df["說明/備註"] = ""

    return df.fillna("")


def build_term_prompt(dictionary_df):
    term_lines = []

    for _, row in dictionary_df.iterrows():
        zh = str(row["中文"]).strip()
        en = str(row["英文"]).strip()

        if zh and en:
            term_lines.append(f"- {zh} = {en}")

    return "\n".join(term_lines)


def translate_with_dify(chinese_text, dictionary_df, dify_api_key, dify_base_url):
    term_prompt = build_term_prompt(dictionary_df)
    url = f"{dify_base_url.rstrip('/')}/workflows/run"

    headers = {
        "Authorization": f"Bearer {dify_api_key}",
        "Content-Type": "application/json"
    }

    payload = {
        "inputs": {
            "input": chinese_text,
            "term_list": term_prompt
        },
        "response_mode": "blocking",
        "user": "esg-translation-tool"
    }

    response = requests.post(
        url,
        headers=headers,
        json=payload,
        timeout=120,
        verify=False
    )
    response.raise_for_status()

    data = response.json()

    if "data" in data and isinstance(data["data"], dict):
        workflow_data = data["data"]

        if workflow_data.get("status") == "failed":
            error_msg = workflow_data.get("error", "Dify workflow failed")
            raise RuntimeError(error_msg)

        outputs = workflow_data.get("outputs", {})
        if isinstance(outputs, dict) and "answer" in outputs:
            return outputs["answer"]

    raise RuntimeError(f"Dify 回傳格式異常：{data}")


def check_translation(chinese_text, english_text, dictionary_df):
    results = []
    english_lower = english_text.lower()

    for _, row in dictionary_df.iterrows():
        category = str(row["類別"]).strip()
        zh_term = str(row["中文"]).strip()
        en_term = str(row["英文"]).strip()
        note = str(row["說明/備註"]).strip()

        if zh_term and zh_term in chinese_text:
            if en_term and en_term.lower() in english_lower:
                status = "OK"
                comment = "已使用標準用語"
            else:
                status = "Warning"
                comment = "未偵測標準英文，請確認是否為其他譯法或漏譯"

            results.append({
                "狀態": status,
                "類別": category,
                "中文詞": zh_term,
                "標準英文": en_term,
                "說明": comment,
                "備註": note
            })

    return pd.DataFrame(results)


def to_excel(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="結果")
    return output.getvalue()


def highlight_status(row):
    if row["狀態"] == "OK":
        return ["background-color: #d4edda"] * len(row)
    elif row["狀態"] == "Warning":
        return ["background-color: #fff3cd"] * len(row)
    elif row["狀態"] == "Missing":
        return ["background-color: #f8d7da"] * len(row)
    return [""] * len(row)


def build_daily_usage_chart(log_df):
    if log_df.empty:
        return None

    df = log_df.copy()
    df["date"] = pd.to_datetime(df["created_at"]).dt.date
    daily = df.groupby(["date", "mode"]).size().reset_index(name="count")

    fig = px.bar(
        daily,
        x="date",
        y="count",
        color="mode",
        barmode="group",
        title="最近使用量",
        labels={"date": "日期", "count": "次數", "mode": "模式"}
    )
    fig.update_layout(height=350)
    return fig


def build_qa_pie_chart(total_ok, total_warning, total_missing):
    data = pd.DataFrame({
        "狀態": ["OK", "Warning", "Missing"],
        "數量": [total_ok, total_warning, total_missing]
    })

    fig = px.pie(
        data,
        names="狀態",
        values="數量",
        title="QA 結果分布"
    )
    fig.update_layout(height=350)
    return fig


def render_copy_button(text, button_text="📋 一鍵複製結果"):
    encoded_text = base64.b64encode(text.encode("utf-8")).decode("utf-8")

    html_code = f"""
    <html>
    <body>
        <button
            onclick="copyText()"
            style="
                background:#16324F;
                color:white;
                border:none;
                border-radius:10px;
                padding:10px 16px;
                font-size:14px;
                cursor:pointer;
            ">
            {button_text}
        </button>
        <span id="copy-msg" style="margin-left:12px;color:#2E7D32;font-size:14px;"></span>

        <script>
        function copyText() {{
            const encoded = "{encoded_text}";
            const text = decodeURIComponent(escape(window.atob(encoded)));

            navigator.clipboard.writeText(text).then(function() {{
                document.getElementById("copy-msg").innerText = "已複製到剪貼簿";
                setTimeout(function() {{
                    document.getElementById("copy-msg").innerText = "";
                }}, 2000);
            }});
        }}
        </script>
    </body>
    </html>
    """

    components.html(html_code, height=55)


# =========================
# Word 功能
# =========================
def iter_paragraphs_in_table(table):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                yield paragraph
            for nested_table in cell.tables:
                yield from iter_paragraphs_in_table(nested_table)


def iter_all_paragraphs(doc):
    for paragraph in doc.paragraphs:
        yield paragraph

    for table in doc.tables:
        yield from iter_paragraphs_in_table(table)

    for section in doc.sections:
        for paragraph in section.header.paragraphs:
            yield paragraph
        for table in section.header.tables:
            yield from iter_paragraphs_in_table(table)

        for paragraph in section.footer.paragraphs:
            yield paragraph
        for table in section.footer.tables:
            yield from iter_paragraphs_in_table(table)


def extract_docx_text(uploaded_docx):
    doc = Document(uploaded_docx)
    texts = []

    for paragraph in iter_all_paragraphs(doc):
        text = paragraph.text.strip()
        if text:
            texts.append(text)

    return "\n".join(texts)


def replace_paragraph_text_keep_format(paragraph, new_text):
    if not paragraph.runs:
        paragraph.add_run(new_text)
        return

    paragraph.runs[0].text = new_text

    for run in paragraph.runs[1:]:
        run.text = ""


def translate_docx_keep_layout(uploaded_docx, dictionary_df, dify_api_key, dify_base_url, progress_bar=None, status_text=None):
    doc = Document(uploaded_docx)

    paragraphs = []
    for paragraph in iter_all_paragraphs(doc):
        original_text = paragraph.text.strip()
        if original_text:
            paragraphs.append(paragraph)

    total = len(paragraphs)
    translated_count = 0

    if total == 0:
        output = BytesIO()
        doc.save(output)
        output.seek(0)
        return output, translated_count

    for idx, paragraph in enumerate(paragraphs, start=1):
        original_text = paragraph.text.strip()

        translated_text = translate_with_dify(
            original_text,
            dictionary_df,
            dify_api_key,
            dify_base_url
        )

        replace_paragraph_text_keep_format(paragraph, translated_text)
        translated_count += 1

        if progress_bar:
            progress_bar.progress(idx / total)
        if status_text:
            status_text.text(f"正在翻譯第 {idx} / {total} 段文字...")

    output = BytesIO()
    doc.save(output)
    output.seek(0)

    return output, translated_count


# =========================
# 初始化
# =========================
init_db()
settings = load_settings()

all_logs = get_all_logs()
recent_logs = get_recent_logs(limit=10)

total_translation, total_check, total_warning, total_terms, total_ok, total_missing = get_kpi_stats()

if "latest_translation" not in st.session_state:
    st.session_state.latest_translation = ""

if "dictionary_df" not in st.session_state:
    st.session_state.dictionary_df = None

if "dictionary_file_name" not in st.session_state:
    st.session_state.dictionary_file_name = ""


# =========================
# Header
# =========================
st.markdown(f"# {APP_TITLE}")
st.markdown(
    """
    <div class='small-note'>
    結合 ESG 標準術語庫、AI 翻譯、用語校對與紀錄管理的一站式平台
    <br><br>
    本平台專為 ESG／年報／永續揭露情境設計，協助使用者將中文內容翻譯為正式、專業、自然流暢且適合對外揭露之英文內容，
    並優先套用企業 ESG 標準術語，以提升跨文件用語一致性與翻譯品質。
    </div>
    """,
    unsafe_allow_html=True
)

st.divider()

# =========================
# 全站共用術語庫
# =========================
st.markdown("### ESG 標準用語庫")

uploaded_global_dict = st.file_uploader(
    "上傳一次 ESG 標準用語資料庫 Excel，後續所有功能共用此資料庫",
    type=["xlsx"],
    key="global_dictionary"
)

if uploaded_global_dict is not None:
    try:
        dictionary_df = load_dictionary(uploaded_global_dict)
        st.session_state.dictionary_df = dictionary_df
        st.session_state.dictionary_file_name = uploaded_global_dict.name
        st.success(f"已載入術語庫：{uploaded_global_dict.name}，共 {len(dictionary_df)} 筆")
    except Exception as e:
        st.session_state.dictionary_df = None
        st.session_state.dictionary_file_name = ""
        st.error(f"術語庫載入失敗：{e}")
else:
    if st.session_state.dictionary_df is not None:
        st.info(f"目前已載入術語庫：{st.session_state.dictionary_file_name}，共 {len(st.session_state.dictionary_df)} 筆")
    else:
        st.warning("請先上傳 ESG 標準用語庫，翻譯與校對功能才可使用。")

st.divider()

tab1, tab2, tab3, tab4 = st.tabs([
    "🌐 翻譯中心",
    "🔍 校對中心",
    "📊 Dashboard",
    "⚙️ 系統設定"
])


# =========================
# Tab 1 翻譯中心
# =========================
with tab1:
    st.subheader("AI 翻譯中心")

    left, right = st.columns([1, 1])

    with left:
        st.markdown("<div class='soft-panel'>", unsafe_allow_html=True)
        st.markdown("### 單段文字翻譯")

        chinese_text_translate = st.text_area(
            "貼上中文原文",
            height=260,
            key="translate_zh"
        )

        run_translate = st.button("開始翻譯", use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    with right:
        st.markdown("<div class='soft-panel'>", unsafe_allow_html=True)
        st.markdown("<div class='section-title'>翻譯結果</div>", unsafe_allow_html=True)

        if st.session_state.latest_translation:
            render_copy_button(st.session_state.latest_translation)
            st.text_area(
                "英文翻譯結果",
                value=st.session_state.latest_translation,
                height=300,
                key="translation_result_display"
            )
        else:
            st.info("尚未產生翻譯結果。")
        st.markdown("</div>", unsafe_allow_html=True)

    if run_translate:
        dify_base_url = settings.get("dify_base_url", "")
        dify_api_key = settings.get("dify_api_key", "")
        dictionary_df = st.session_state.dictionary_df

        if dictionary_df is None:
            st.error("請先於頁面上方上傳 ESG 標準用語庫")
        elif not dify_base_url.strip():
            st.error("請先到『系統設定』儲存 Dify Base URL")
        elif not dify_api_key.strip():
            st.error("請先到『系統設定』儲存 Dify API Key")
        elif not chinese_text_translate.strip():
            st.error("請先貼上中文原文")
        else:
            try:
                term_count = len(dictionary_df)

                with st.spinner("Dify 翻譯中..."):
                    translation = translate_with_dify(
                        chinese_text_translate,
                        dictionary_df,
                        dify_api_key,
                        dify_base_url
                    )

                st.session_state.latest_translation = translation

                insert_log(
                    mode="翻譯",
                    chinese_text=chinese_text_translate,
                    english_text=translation,
                    term_count=term_count,
                    note="Dify translation"
                )

                st.success("翻譯完成，並已儲存紀錄")
                st.rerun()

            except requests.exceptions.HTTPError as e:
                try:
                    error_detail = e.response.json()
                except Exception:
                    error_detail = e.response.text
                st.error(f"Dify API 錯誤：{error_detail}")
            except Exception as e:
                st.error(f"翻譯時發生錯誤：{e}")

    st.divider()

    st.subheader("Word 文件翻譯")

    st.info("此功能會盡量保留原 Word 格式，但中英文字長度不同，頁面仍可能自動重排；文字框、SmartArt、批註、修訂模式等複雜內容可能無法完整處理。")

    st.markdown("<div class='soft-panel'>", unsafe_allow_html=True)

    uploaded_docx = st.file_uploader(
        "上傳中文 Word 檔案（.docx）",
        type=["docx"],
        key="word_translate_docx"
    )

    run_word_translate = st.button("開始翻譯 Word", use_container_width=True)

    if run_word_translate:
        dify_base_url = settings.get("dify_base_url", "")
        dify_api_key = settings.get("dify_api_key", "")
        dictionary_df = st.session_state.dictionary_df

        if dictionary_df is None:
            st.error("請先於頁面上方上傳 ESG 標準用語庫")
        elif not dify_base_url.strip():
            st.error("請先到『系統設定』儲存 Dify Base URL")
        elif not dify_api_key.strip():
            st.error("請先到『系統設定』儲存 Dify API Key")
        elif uploaded_docx is None:
            st.error("請先上傳 Word 檔案")
        else:
            try:
                progress_bar = st.progress(0)
                status_text = st.empty()

                with st.spinner("Word 文件翻譯中，段落較多時需要較久時間..."):
                    translated_docx, translated_count = translate_docx_keep_layout(
                        uploaded_docx,
                        dictionary_df,
                        dify_api_key,
                        dify_base_url,
                        progress_bar=progress_bar,
                        status_text=status_text
                    )

                status_text.text("Word 翻譯完成")
                st.success(f"Word 翻譯完成，共翻譯 {translated_count} 個段落 / 儲存格 / 頁首頁尾文字。")

                st.download_button(
                    label="⬇️ 下載英文 Word 檔",
                    data=translated_docx,
                    file_name=f"translated_{uploaded_docx.name}",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )

                insert_log(
                    mode="Word翻譯",
                    chinese_text=f"Word file: {uploaded_docx.name}",
                    english_text="Translated Word document generated.",
                    term_count=len(dictionary_df),
                    note=f"Translated {translated_count} paragraphs/cells"
                )

            except requests.exceptions.HTTPError as e:
                try:
                    error_detail = e.response.json()
                except Exception:
                    error_detail = e.response.text
                st.error(f"Dify API 錯誤：{error_detail}")
            except Exception as e:
                st.error(f"Word 翻譯時發生錯誤：{e}")

    st.markdown("</div>", unsafe_allow_html=True)


# =========================
# Tab 2 校對中心
# =========================
with tab2:
    st.subheader("英文用語校對中心")

    st.markdown("<div class='soft-panel'>", unsafe_allow_html=True)
    st.markdown("### 單段文字校對")

    c1, c2 = st.columns(2)
    with c1:
        chinese_text_check = st.text_area(
            "中文原文",
            height=220,
            key="check_zh"
        )
    with c2:
        english_text_check = st.text_area(
            "英文譯文",
            height=220,
            key="check_en"
        )

    run_check = st.button("開始校對", use_container_width=True)

    if run_check:
        dictionary_df = st.session_state.dictionary_df

        if dictionary_df is None:
            st.error("請先於頁面上方上傳 ESG 標準用語庫")
        elif not chinese_text_check.strip():
            st.error("請先貼上中文原文")
        elif not english_text_check.strip():
            st.error("請先貼上英文譯文")
        else:
            try:
                result_df = check_translation(
                    chinese_text_check,
                    english_text_check,
                    dictionary_df
                )

                ok_count = (result_df["狀態"] == "OK").sum() if not result_df.empty else 0
                warning_count = (result_df["狀態"] == "Warning").sum() if not result_df.empty else 0
                missing_count = (result_df["狀態"] == "Missing").sum() if not result_df.empty else 0
                term_count = len(result_df)

                m1, m2, m3 = st.columns(3)
                m1.metric("✅ OK", ok_count)
                m2.metric("⚠️ Warning", warning_count)
                m3.metric("❌ Missing", missing_count)

                if result_df.empty:
                    st.info("未偵測到中文原文中有對應的標準術語。")
                else:
                    styled_df = result_df.style.apply(highlight_status, axis=1)
                    st.dataframe(styled_df, use_container_width=True)

                    excel_data = to_excel(result_df)
                    st.download_button(
                        label="⬇️ 下載校對結果 Excel",
                        data=excel_data,
                        file_name="ESG_校對結果.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )

                insert_log(
                    mode="校對",
                    chinese_text=chinese_text_check,
                    english_text=english_text_check,
                    term_count=term_count,
                    ok_count=int(ok_count),
                    warning_count=int(warning_count),
                    missing_count=int(missing_count),
                    note="Rule-based terminology QA"
                )

                st.success("校對完成，並已儲存紀錄")

            except Exception as e:
                st.error(f"校對時發生錯誤：{e}")

    st.markdown("</div>", unsafe_allow_html=True)

    st.divider()

    st.subheader("中英 Word 文件校對")

    st.markdown("<div class='soft-panel'>", unsafe_allow_html=True)

    wc1, wc2 = st.columns(2)

    with wc1:
        uploaded_chinese_docx = st.file_uploader(
            "上傳中文 Word 檔案（.docx）",
            type=["docx"],
            key="word_check_chinese"
        )

    with wc2:
        uploaded_english_docx = st.file_uploader(
            "上傳英文 Word 檔案（.docx）",
            type=["docx"],
            key="word_check_english"
        )

    run_word_check = st.button("開始 Word 校對", use_container_width=True)

    if run_word_check:
        dictionary_df = st.session_state.dictionary_df

        if dictionary_df is None:
            st.error("請先於頁面上方上傳 ESG 標準用語庫")
        elif uploaded_chinese_docx is None:
            st.error("請先上傳中文 Word 檔案")
        elif uploaded_english_docx is None:
            st.error("請先上傳英文 Word 檔案")
        else:
            try:
                chinese_docx_text = extract_docx_text(uploaded_chinese_docx)
                english_docx_text = extract_docx_text(uploaded_english_docx)

                result_df = check_translation(
                    chinese_docx_text,
                    english_docx_text,
                    dictionary_df
                )

                ok_count = (result_df["狀態"] == "OK").sum() if not result_df.empty else 0
                warning_count = (result_df["狀態"] == "Warning").sum() if not result_df.empty else 0
                missing_count = (result_df["狀態"] == "Missing").sum() if not result_df.empty else 0
                term_count = len(result_df)

                m1, m2, m3 = st.columns(3)
                m1.metric("✅ OK", ok_count)
                m2.metric("⚠️ Warning", warning_count)
                m3.metric("❌ Missing", missing_count)

                if result_df.empty:
                    st.info("未偵測到中文 Word 中有對應的標準術語。")
                else:
                    styled_df = result_df.style.apply(highlight_status, axis=1)
                    st.dataframe(styled_df, use_container_width=True)

                    excel_data = to_excel(result_df)
                    st.download_button(
                        label="⬇️ 下載 Word 校對結果 Excel",
                        data=excel_data,
                        file_name="ESG_Word_校對結果.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )

                insert_log(
                    mode="Word校對",
                    chinese_text=f"Chinese Word: {uploaded_chinese_docx.name}",
                    english_text=f"English Word: {uploaded_english_docx.name}",
                    term_count=term_count,
                    ok_count=int(ok_count),
                    warning_count=int(warning_count),
                    missing_count=int(missing_count),
                    note="Word terminology QA"
                )

                st.success("Word 校對完成，並已儲存紀錄")

            except Exception as e:
                st.error(f"Word 校對時發生錯誤：{e}")

    st.markdown("</div>", unsafe_allow_html=True)


# =========================
# Tab 3 Dashboard
# =========================
with tab3:
    st.subheader("Dashboard")

    k1, k2, k3, k4 = st.columns(4)
    with k1:
        st.metric("累計翻譯次數", total_translation)
    with k2:
        st.metric("累計校對次數", total_check)
    with k3:
        st.metric("累計 Warning", total_warning)
    with k4:
        st.metric("累計術語命中數", total_terms)

    st.divider()

    d1, d2 = st.columns(2)

    with d1:
        pie_fig = build_qa_pie_chart(total_ok, total_warning, total_missing)
        st.plotly_chart(pie_fig, use_container_width=True)

    with d2:
        usage_fig = build_daily_usage_chart(all_logs)
        if usage_fig:
            st.plotly_chart(usage_fig, use_container_width=True)
        else:
            st.info("目前尚無足夠紀錄可繪製使用量圖表。")

    st.markdown("### 最近操作紀錄")
    if recent_logs.empty:
        st.info("目前尚無操作紀錄。")
    else:
        st.dataframe(recent_logs, use_container_width=True)


# =========================
# Tab 4 系統設定
# =========================
with tab4:
    st.subheader("系統設定")

    st.markdown("<div class='soft-panel'>", unsafe_allow_html=True)
    st.markdown("### Dify 連線設定")
    dify_base_url_input = st.text_input(
        "Dify Base URL",
        value=settings.get("dify_base_url", DEFAULT_DIFY_BASE_URL)
    )

    dify_api_key_input = st.text_input(
        "Dify API Key",
        value=settings.get("dify_api_key", ""),
        type="password"
    )

    save_btn = st.button("儲存設定")
    if save_btn:
        save_settings(dify_base_url_input, dify_api_key_input)
        settings = load_settings()
        st.success("設定已儲存，下次開啟將自動帶入")

    st.divider()
    st.markdown("### 使用說明")
    st.markdown("""
    1. 先到此頁儲存 Dify Base URL 與 API Key  
    2. 到頁面上方上傳一次 ESG 標準用語庫  
    3. 到「翻譯中心」可進行單段翻譯與 Word 文件翻譯  
    4. 到「校對中心」可進行單段校對與中英 Word 文件校對  
    5. 到「Dashboard」查看累計成果與最近紀錄  
    """)

    st.markdown("</div>", unsafe_allow_html=True)