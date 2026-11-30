# * 11301310 增加補財庫每頁外框
import base64
import copy
import io
from pathlib import Path
import zipfile

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Emu
import pandas as pd
import requests
import streamlit as st

OUTFRAME_FILENAME = "bucaiku_outframe.docx"

st.set_page_config(
    page_title="補運補財庫疏文自動產出系統 (A3)",
    page_icon="🏮",
    layout="wide",
)

# 1. 管理員密碼驗證
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    st.title("🏮 補運補財庫疏文自動產出系統 (A3)")
    pwd = st.text_input("請輸入管理員密碼", type="password")
    if st.button("登入系統"):
        if pwd == st.secrets["ADMIN_PASSWORD"]:
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("密碼錯誤，請重新輸入。")
    st.stop()

# 2. 讀取 Secrets 設定
gas_secrets = st.secrets.get("gas", {})
BUYUNA3_GAS_URL = gas_secrets.get("BUYUNA3_GAS_URL")
BUCAIKUA3_GAS_URL = gas_secrets.get("BUCAIKUA3_GAS_URL")

BUYUNA3_SHEET_ID = st.secrets["sheets"]["BUYUNA3_SHEET_ID"]
BUCAIKUA3_SHEET_ID = st.secrets["sheets"]["BUCAIKUA3_SHEET_ID"]
OUTPUT_FOLDER_ID = st.secrets["drive"]["OUTPUT_FOLDER_ID"]

# 選項路由設定表：(GAS網址, 試算表ID, 工作表名稱, 疏文範本ID)
CONFIG_MAP = {
    "補運": {
        "三月全家補運": (
            BUYUNA3_GAS_URL,
            BUYUNA3_SHEET_ID,
            "三月全家補運總表",
            st.secrets["templates"]["FAMILY_BUYUNA3_DOC_ID"],
        ),
        "六月補運": (
            BUYUNA3_GAS_URL,
            BUYUNA3_SHEET_ID,
            "六月補運總表",
            st.secrets["templates"]["BUYUNA3_DOC_ID"],
        ),
        "九月補運": (
            BUYUNA3_GAS_URL,
            BUYUNA3_SHEET_ID,
            "九月補運總表",
            st.secrets["templates"]["BUYUNA3_DOC_ID"],
        ),
    },
    "補財庫": {
        "三月補財庫": (
            BUCAIKUA3_GAS_URL,
            BUCAIKUA3_SHEET_ID,
            "三月補財庫總表",
            st.secrets["templates"]["BUCAIKUA3_DOC_ID"],
        ),
        "六月補財庫": (
            BUCAIKUA3_GAS_URL,
            BUCAIKUA3_SHEET_ID,
            "六月補財庫總表",
            st.secrets["templates"]["BUCAIKUA3_DOC_ID"],
        ),
        "九月補財庫": (
            BUCAIKUA3_GAS_URL,
            BUCAIKUA3_SHEET_ID,
            "九月補財庫總表",
            st.secrets["templates"]["BUCAIKUA3_DOC_ID"],
        ),
    },
}


# * 11301310 增加補財庫每頁外框
def _resolve_outframe_path() -> Path | None:
    candidates = [
        Path(__file__).resolve().parent / OUTFRAME_FILENAME,
        Path.cwd() / OUTFRAME_FILENAME,
    ]
    for p in candidates:
        if p.exists() and p.is_file():
            return p
    return None


# * 11301310 增加補財庫每頁外框
def _extract_floating_drawings(outframe_path: Path) -> list:
    drawings = []
    try:
        frame_doc = Document(str(outframe_path))
        containers = [frame_doc.element.body]
        for section in frame_doc.sections:
            try:
                containers.append(section.header._element)
            except Exception:
                pass
        for container in containers:
            for drawing in container.findall(f".//{qn('w:drawing')}"):
                drawings.append(copy.deepcopy(drawing))
    except Exception:
        pass
    return drawings


# * 11301310 增加補財庫每頁外框
def _safe_set_length_attr(dst_sec, attr_name: str, val) -> None:
    if val is None:
        return
    try:
        setattr(dst_sec, attr_name, Emu(int(round(float(val)))))
    except Exception:
        pass


# * 11301310 增加補財庫每頁外框
def _copy_page_setup(src_doc: Document, dst_doc: Document) -> None:
    if not src_doc.sections or not dst_doc.sections:
        return
    src_sec = src_doc.sections[0]
    dst_sec = dst_doc.sections[0]

    try:
        dst_sec.orientation = src_sec.orientation
    except Exception:
        pass

    for attr in (
        "page_width",
        "page_height",
        "top_margin",
        "bottom_margin",
        "left_margin",
        "right_margin",
        "header_distance",
        "footer_distance",
    ):
        try:
            val = getattr(src_sec, attr, None)
            _safe_set_length_attr(dst_sec, attr, val)
        except Exception:
            pass


# * 11301310 增加補財庫每頁外框
def _attach_drawings_to_paragraph(paragraph, drawings: list) -> None:
    if not drawings:
        return
    try:
        run = paragraph.add_run()
        for d in drawings:
            run._r.append(copy.deepcopy(d))
    except Exception:
        pass


# * 11301310 增加補財庫每頁外框
def merge_bucaiku_docx_with_outframe(
    generated_files: list[dict], merged_filename: str
) -> tuple[bytes, str | None]:
    outframe_path = _resolve_outframe_path()
    drawings = _extract_floating_drawings(outframe_path) if outframe_path else []

    merged_doc = None
    doc_url = None
    page_anchor_paragraphs = []

    for idx, f_item in enumerate(generated_files):
        if not doc_url and f_item.get("docUrl"):
            doc_url = f_item.get("docUrl")

        raw_bytes = base64.b64decode(f_item["docxBase64"])
        src_doc = Document(io.BytesIO(raw_bytes))

        if merged_doc is None:
            merged_doc = Document(io.BytesIO(raw_bytes))
            _copy_page_setup(src_doc, merged_doc)
            first_para = (
                merged_doc.paragraphs[0]
                if merged_doc.paragraphs
                else merged_doc.add_paragraph()
            )
            page_anchor_paragraphs.append(first_para)
        else:
            merged_doc.add_page_break()
            anchor_para = merged_doc.add_paragraph()
            page_anchor_paragraphs.append(anchor_para)

            for child in src_doc.element.body:
                tag = child.tag
                if tag == qn("w:p"):
                    merged_doc.element.body.append(copy.deepcopy(child))
                elif tag == qn("w:tbl"):
                    merged_doc.element.body.append(copy.deepcopy(child))

    if merged_doc is not None and drawings:
        for p in page_anchor_paragraphs:
            _attach_drawings_to_paragraph(p, drawings)

    out_buf = io.BytesIO()
    if merged_doc is not None:
        merged_doc.save(out_buf)
    else:
        fallback_doc = Document()
        if drawings:
            _attach_drawings_to_paragraph(fallback_doc.add_paragraph(), drawings)
        fallback_doc.save(out_buf)

    return out_buf.getvalue(), doc_url


st.title("📜 補運補財庫疏文自動產出系統 (A3)")

# 3. 雙層下拉選單
col1, col2 = st.columns(2)
with col1:
    category = st.selectbox("1️⃣ 選擇科儀類別", ["補運", "補財庫"])
with col2:
    sub_options = list(CONFIG_MAP[category].keys())
    selected_event = st.selectbox("2️⃣ 選擇場次與疏文類型", sub_options)

gas_url, sheet_id, sheet_name, template_id = CONFIG_MAP[category][selected_event]

# 4. 讀取資料按鈕
if st.button("🔄 讀取試算表名單", type="primary"):
    if not gas_url:
        st.error(f"尚未設定「{category}」對應的 GAS Web App 網址，請檢查 secrets.toml。")
    else:
        with st.spinner(f"正在從「{sheet_name}」載入資料..."):
            try:
                resp = requests.post(
                    gas_url,
                    json={
                        "action": "get_records",
                        "sheetId": sheet_id,
                        "sheetName": sheet_name,
                    },
                    timeout=60,
                )
                if not resp.text or not resp.text.strip().startswith("{"):
                    st.error(f"非 JSON 回應 | HTTP {resp.status_code} | URL: {gas_url}")
                    st.code(resp.text[:500] if resp.text else "(空回應)")
                    st.stop()
                res = resp.json()
                if res.get("status") == "success":
                    st.session_state.records = res["records"]
                    st.session_state.current_event = selected_event
                    st.session_state.pop("last_generated_files", None)
                else:
                    st.error(f"讀取失敗：{res.get('message')}")
            except Exception as e:
                st.error(f"連線發生錯誤：{e}")

# 5. 顯示資料表並勾選要產出的名單
if "records" in st.session_state and st.session_state.get("current_event") == selected_event:
    df = pd.DataFrame(st.session_state.records)
    if df.empty:
        st.warning("目前工作表中沒有資料。")
    else:
        df.insert(0, "勾選產出", True)
        display_cols = [c for c in df.columns if c != "_rowIndex"]
        edited_df = st.data_editor(
            df[display_cols],
            use_container_width=True,
            hide_index=True,
            key=f"editor_{category}_{selected_event}",
            column_config={
                "勾選產出": st.column_config.CheckboxColumn("勾選產出", default=True)
            },
        )

        selected_rows = (
            edited_df[edited_df["勾選產出"] == True]
            .drop(columns=["勾選產出"])
            .to_dict("records")
        )
        st.write(f"已勾選 **{len(selected_rows)}** 筆資料準備產出單一合併疏文。")

        # 6. 執行單一文件合併產出
        if st.button("🖨️ 產出 A3 Word 疏文（單一合併檔）", disabled=len(selected_rows) == 0):
            if not gas_url:
                st.error(f"尚未設定「{category}」對應的 GAS Web App 網址，請檢查 secrets.toml。")
            else:
                with st.spinner("正在整合至單一 A3 文件並匯出 Word，請稍候..."):
                    try:
                        gen_resp = requests.post(
                            gas_url,
                            json={
                                "action": "generate_suwen",
                                "templateId": template_id,
                                "folderId": OUTPUT_FOLDER_ID,
                                "titlePrefix": f"{category}_{selected_event}",
                                "records": selected_rows,
                            },
                            timeout=180,
                        )
                        if not gen_resp.text or not gen_resp.text.strip().startswith("{"):
                            st.error(
                                f"產出非 JSON 回應 | HTTP {gen_resp.status_code} | URL: {gas_url}"
                            )
                            st.code(gen_resp.text[:500] if gen_resp.text else "(空回應)")
                            st.stop()
                        gen_res = gen_resp.json()

                        if gen_res.get("status") == "success":
                            raw_files = gen_res.get("files", [])
                            # * 11301310 增加補財庫每頁外框
                            if category == "補財庫" and raw_files:
                                merged_name = f"{category}_{selected_event}_合併疏文_{len(selected_rows)}筆.docx"
                                merged_bytes, first_doc_url = merge_bucaiku_docx_with_outframe(
                                    raw_files, merged_name
                                )
                                if not _resolve_outframe_path():
                                    st.warning(
                                        f"⚠️ 找不到 `{OUTFRAME_FILENAME}`，已合併疏文但未附加外部浮動圖片外框。"
                                    )
                                st.session_state.last_generated_files = [
                                    {
                                        "fileName": merged_name,
                                        "docxBase64": base64.b64encode(merged_bytes).decode("utf-8"),
                                        "docUrl": first_doc_url,
                                    }
                                ]
                            else:
                                st.session_state.last_generated_files = raw_files
                        else:
                            st.error(f"產出失敗：{gen_res.get('message')}")
                    except Exception as e:
                        st.error(f"產出連線發生錯誤：{e}")

        # 7. 下載與檢視產出結果
        generated_files = st.session_state.get("last_generated_files") or []
        if generated_files:
            st.success(f"✅ 已完成合併產出（共 {len(generated_files)} 份檔案）！")
            if len(generated_files) == 1:
                f_item = generated_files[0]
                file_bytes = base64.b64decode(f_item["docxBase64"])
                st.download_button(
                    label=f"⬇️ 下載 {f_item['fileName']}",
                    data=file_bytes,
                    file_name=f_item["fileName"],
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
                if f_item.get("docUrl"):
                    st.link_button("📄 在 Google 文件中開啟合併檔", f_item["docUrl"])
            else:
                zip_buffer = io.BytesIO()
                with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                    for f_item in generated_files:
                        zf.writestr(f_item["fileName"], base64.b64decode(f_item["docxBase64"]))
                st.download_button(
                    label=f"📦 打包下載全部 {len(generated_files)} 份疏文 (.zip)",
                    data=zip_buffer.getvalue(),
                    file_name=f"{selected_event}_疏文批次檔.zip",
                    mime="application/zip",
                )