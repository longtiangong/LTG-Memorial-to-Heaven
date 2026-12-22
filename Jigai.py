import base64
import hmac
import io
import zipfile

import pandas as pd
import requests
import streamlit as st

st.set_page_config(
    page_title="十二月祭改疏文自動產出系統",
    page_icon="🏮",
    layout="wide",
)

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    st.title("📜 十二月祭改疏文自動產出系統")
    admin_password = st.secrets.get("ADMIN_PASSWORD")
    if not isinstance(admin_password, str) or not admin_password:
        st.error(
            "請先在本機 .streamlit/secrets.toml 或正式環境的 Secrets "
            "設定 ADMIN_PASSWORD。"
        )
        st.stop()

    entered_password = st.text_input("管理員密碼", type="password")
    if st.button("登入系統"):
        if hmac.compare_digest(
            entered_password.encode("utf-8"),
            admin_password.encode("utf-8"),
        ):
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("管理員密碼不正確。")
    st.stop()

st.title("📜 十二月祭改疏文自動產出系統")

gas_secrets = st.secrets.get("gas", {})
sheet_secrets = st.secrets.get("sheets", {})
template_secrets = st.secrets.get("templates", {})
drive_secrets = st.secrets.get("drive", {})

gas_url = gas_secrets.get("JIGAIA3_GAS_URL", "")
sheet_id = sheet_secrets.get("JIGAIA3_SHEET_ID", "")
template_id = template_secrets.get("JIGAIA3_DOC_ID", "")
output_folder_id = drive_secrets.get("OUTPUT_FOLDER_ID", "")
sheet_name = "十二月祭改總表"


def post_gas(payload, timeout):
    try:
        response = requests.post(gas_url, json=payload, timeout=timeout)
    except requests.RequestException as error:
        st.error(f"連線至祭改 GAS 發生錯誤：{error}")
        return None

    try:
        result = response.json()
    except ValueError:
        st.error(f"GAS 回應不是有效的 JSON（HTTP {response.status_code}）。")
        st.code(response.text[:500] if response.text else "(空回應)")
        return None

    if not isinstance(result, dict):
        st.error("GAS 回應格式錯誤：預期 JSON 物件。")
        st.code(result)
        return None

    if not response.ok:
        st.error(f"GAS 請求失敗（HTTP {response.status_code}）。")
        st.code(result)
        return None

    return result


if st.button("🔄 讀取試算表名單", type="primary"):
    missing_settings = [
        name
        for name, value in (
            ("gas.JIGAIA3_GAS_URL", gas_url),
            ("sheets.JIGAIA3_SHEET_ID", sheet_id),
        )
        if not value
    ]
    if missing_settings:
        st.error(f"請先設定 Secrets：{', '.join(missing_settings)}")
    else:
        with st.spinner(f"正在從「{sheet_name}」載入資料..."):
            result = post_gas(
                {
                    "action": "get_records",
                    "sheetId": sheet_id,
                    "sheetName": sheet_name,
                },
                timeout=60,
            )
        if result is not None:
            if result.get("status") == "success":
                records = result.get("records")
                if isinstance(records, list) and all(
                    isinstance(record, dict) for record in records
                ):
                    st.session_state.records = records
                    st.session_state.pop("last_generated_files", None)
                else:
                    st.error("GAS 回應格式錯誤：records 必須是資料物件清單。")
            else:
                st.error(f"讀取失敗：{result.get('message', '未知錯誤')}")

if "records" in st.session_state:
    df = pd.DataFrame(st.session_state.records)
    if df.empty:
        st.warning("目前工作表中沒有資料。")
    else:
        df.insert(0, "勾選產出", True)
        edited_df = st.data_editor(
            df,
            use_container_width=True,
            hide_index=True,
            key="jigaia3_records_editor",
            column_config={
                "勾選產出": st.column_config.CheckboxColumn(
                    "勾選產出",
                    default=True,
                )
            },
        )
        selected_rows = (
            edited_df[edited_df["勾選產出"]]
            .drop(columns=["勾選產出"])
            .to_dict("records")
        )
        st.write(f"已勾選 **{len(selected_rows)}** 筆資料準備產出合併疏文。")

        if st.button(
            "🖨️ 產出 A4 橫式 Word 疏文（單一合併檔）",
            disabled=len(selected_rows) == 0,
        ):
            missing_settings = [
                name
                for name, value in (
                    ("gas.JIGAIA3_GAS_URL", gas_url),
                    ("templates.JIGAIA3_DOC_ID", template_id),
                    ("drive.OUTPUT_FOLDER_ID", output_folder_id),
                )
                if not value
            ]
            if missing_settings:
                st.error(f"請先設定 Secrets：{', '.join(missing_settings)}")
            else:
                with st.spinner(
                    "正在產生 Google A4 直向文件並匯出 A4 橫向 Word，請稍候..."
                ):
                    result = post_gas(
                        {
                            "action": "generate_suwen",
                            "templateId": template_id,
                            "folderId": output_folder_id,
                            "titlePrefix": "十二月祭改",
                            "records": selected_rows,
                        },
                        timeout=300,
                    )
                if result is not None:
                    if result.get("status") == "success":
                        files = result.get("files")
                        if isinstance(files, list) and files and all(
                            isinstance(file, dict)
                            and isinstance(file.get("fileName"), str)
                            and isinstance(file.get("docxBase64"), str)
                            for file in files
                        ):
                            st.session_state.last_generated_files = files
                        else:
                            st.error(
                                "GAS 回應格式錯誤：files 必須包含檔名和 Word 檔案資料。"
                            )
                    else:
                        st.error(f"產出失敗：{result.get('message', '未知錯誤')}")

        generated_files = st.session_state.get("last_generated_files", [])
        if generated_files:
            st.success(f"✅ 已完成合併產出（共 {len(generated_files)} 份檔案）！")
            if len(generated_files) == 1:
                generated_file = generated_files[0]
                file_bytes = base64.b64decode(generated_file["docxBase64"])
                st.download_button(
                    label=f"⬇️ 下載 {generated_file['fileName']}",
                    data=file_bytes,
                    file_name=generated_file["fileName"],
                    mime=(
                        "application/vnd.openxmlformats-officedocument."
                        "wordprocessingml.document"
                    ),
                )
                if generated_file.get("docUrl"):
                    st.link_button(
                        "📄 在 Google 文件中開啟合併檔",
                        generated_file["docUrl"],
                    )
            else:
                zip_buffer = io.BytesIO()
                with zipfile.ZipFile(
                    zip_buffer,
                    "w",
                    zipfile.ZIP_DEFLATED,
                ) as zip_file:
                    for generated_file in generated_files:
                        zip_file.writestr(
                            generated_file["fileName"],
                            base64.b64decode(generated_file["docxBase64"]),
                        )
                st.download_button(
                    label=f"📦 打包下載全部 {len(generated_files)} 份疏文 (.zip)",
                    data=zip_buffer.getvalue(),
                    file_name="十二月祭改_疏文批次檔.zip",
                    mime="application/zip",
                )
