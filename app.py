import io
import re
import pandas as pd
import pdfplumber
import streamlit as st

st.set_page_config(
    page_title="GP Cargo 表格明細發票擷取工具", page_icon="🧾", layout="wide"
)
st.title("🧾 GP Cargo 表格明細發票自動轉 Excel 工具")
st.caption(
    "精準擷取 INVOICE #（如 1260915-M / 1260915-FP）、Invoice date、TOTAL 純數字，並完整展開所有 BOL 與 SKU！"
)


def parse_table_invoice(file_bytes, filename):
    """使用純文字區塊切分法解析 GP Cargo 表格明細發票"""
    full_text = ""
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            t = page.extract_text() or ""
            full_text += t + "\n"

    # ================= 1. INVOICE NUMBER =================
    # 必須包含至少一個連字號與數字（如 1260915-M, 1260915-FP, 091726-005），絕不抓 Delta 或 9805
    invoice_number = ""
    inv_match = re.search(
        r"\b(\d{6,8}\s*-\s*[A-Za-z0-9]{1,5})\b", full_text
    )
    if inv_match:
        invoice_number = re.sub(r"\s+", "", inv_match.group(1)).strip()
    else:
        inv_2_match = re.search(
            r"\b(\d{2}\s*-\s*\d{5,}[A-Za-z0-9\-]*)\b", full_text
        )
        if inv_2_match:
            invoice_number = re.sub(r"\s+", "", inv_2_match.group(1)).strip()

    # ================= 2. INVOICE DATE =================
    date_match = re.search(
        r"Invoice\s*date\s*[:：]?\s*([0-9]{1,2}/[0-9]{1,2}/[0-9]{4})",
        full_text,
        re.IGNORECASE,
    )
    if not date_match:
        date_match = re.search(
            r"\bDATE\s*\n?\s*([0-9]{1,2}/[0-9]{1,2}/[0-9]{4})",
            full_text,
            re.IGNORECASE,
        )
    invoice_date = date_match.group(1).strip() if date_match else ""

    # ================= 3. TOTAL AMOUNT =================
    total_match = re.search(
        r"TOTAL\s*[:：]?\s*\$?\s*([0-9]{1,3}(?:,[0-9]{3})*(?:\.[0-9]{2})?|\d+)",
        full_text,
        re.IGNORECASE,
    )
    total_amount = None
    if total_match:
        val_str = total_match.group(1).replace(",", "").strip()
        try:
            total_amount = float(val_str)
        except ValueError:
            total_amount = None

    # ================= 4. 切出明細區塊並逐列解析 BOL 與 SKU =================
    detail_items = []

    # 截取表頭 AMOUNT 之後、頁尾 TOTAL 之前的明細區文字
    body_match = re.search(
        r"DESCRIPTION\s+AMOUNT\s*\n(.*?)(?=\n\s*TOTAL\b|\n\s*Please make payment|$)",
        full_text,
        re.DOTALL | re.IGNORECASE,
    )
    body_text = body_match.group(1) if body_match else full_text

    # 依照每列開頭的「項次 (1~99) + 訂單編號 (含連字號或英數)」切分成獨立列區塊
    row_blocks = re.split(
        r"(?=\n?\s*\d{1,2}\s+[A-Za-z0-9]{2,}-\d+)", "\n" + body_text
    )

    for block in row_blocks:
        block = block.strip()
        if not block or not re.match(r"^\d{1,2}\s+[A-Za-z0-9]{2,}-\d+", block):
            continue

        # 把斷行的連字號料號接起來 (例如 CLSCU-AA401-\n001 -> CLSCU-AA401-001)
        block_clean = re.sub(r"-\s*\n\s*", "-", block)

        # 記錄說明欄內 DN# 後方的號碼，避免誤抓為 10 碼數字 SKU
        dn_in_desc = set(
            re.findall(r"DN#\s*(\d{8,12})", block_clean, flags=re.IGNORECASE)
        )

        # 移除左側說明欄內的 MBL# / HBL# / EN# / Invoice# / DN# 干擾字樣
        block_no_refs = re.sub(
            r"(?:MBL|HBL|EN|Invoice|DN)#\s*[A-Za-z0-9\-]+;?",
            " ",
            block_clean,
            flags=re.IGNORECASE,
        )

        # 1) 抓取 BOL（獨立欄位中的 3碼-7~9碼數字，如 695-56627351）
        bol_matches = re.findall(r"\b(\d{3}-\d{7,9})\b", block_no_refs)
        bol_str = " / ".join(dict.fromkeys(bol_matches))

        # 2) 抓取 SKU：
        # 情況 A：英數混合料號 (如 CLSCU-AA401-001)
        alpha_skus = re.findall(
            r"\b([A-Z]{3,}-[A-Z0-9]+-[A-Z0-9]+)\b", block_no_refs
        )
        # 情況 B：10 碼純數字料號 (如 0700091511, 3484170702)，排除說明欄已出現的 DN 號
        num_skus = [
            n
            for n in re.findall(r"\b(\d{10})\b", block_no_refs)
            if n not in dn_in_desc
        ]

        all_skus = list(dict.fromkeys(alpha_skus + num_skus))
        sku_str = " / ".join(all_skus)

        detail_items.append({"BOL": bol_str, "SKU": sku_str})

    if not detail_items:
        detail_items.append({"BOL": "", "SKU": ""})

    # 組裝展開列：第 1 列放主檔資訊，第 2 列起留空
    rows = []
    for i, item in enumerate(detail_items):
        if i == 0:
            rows.append({
                "FILENAME": filename,
                "INVOICE NUMBER": invoice_number,
                "INVOICE DATE": invoice_date,
                "TOTAL AMOUNT": total_amount,
                "BOL": item["BOL"],
                "SKU": item["SKU"],
            })
        else:
            rows.append({
                "FILENAME": "",
                "INVOICE NUMBER": "",
                "INVOICE DATE": "",
                "TOTAL AMOUNT": None,
                "BOL": item["BOL"],
                "SKU": item["SKU"],
            })

    return rows, full_text


# ==================== 操作介面 ====================
col1, col2 = st.columns(2)

with col1:
    st.markdown("### 步驟 1：(選填) 上傳先前整理好的 Excel")
    existing_file = st.file_uploader(
        "若要將新發票資料接續累加至既有 Excel，請在此上傳",
        type=["xlsx", "xls"],
        key="existing_excel",
    )

with col2:
    st.markdown("### 步驟 2：上傳 PDF 發票檔案")
    uploaded_files = st.file_uploader(
        "請選擇或拖曳 PDF 發票（支援多個檔案同時拖入）",
        type=["pdf"],
        accept_multiple_files=True,
        key="pdf_files",
    )

if uploaded_files:
    all_rows = []
    debug_texts = {}
    progress_bar = st.progress(0)

    for i, file in enumerate(uploaded_files):
        file_rows, raw_txt = parse_table_invoice(file.read(), file.name)
        all_rows.extend(file_rows)
        debug_texts[file.name] = raw_txt
        progress_bar.progress((i + 1) / len(uploaded_files))

    new_df = pd.DataFrame(all_rows)

    if existing_file:
        try:
            old_df = pd.read_excel(existing_file)
            final_df = pd.concat([old_df, new_df], ignore_index=True)
            st.success(
                f"🎉 成功解析 {len(uploaded_files)} 份發票（共展開 {len(new_df)} 列明細），並累加至現有 Excel！目前共 {len(final_df)} 列。"
            )
        except Exception as e:
            st.error(f"讀取既有 Excel 失敗: {e}")
            final_df = new_df
    else:
        final_df = new_df
        st.success(
            f"🎉 成功解析 {len(uploaded_files)} 份發票（共展開 {len(new_df)} 列明細資料）！"
        )

    st.subheader("📊 擷取結果預覽")
    st.dataframe(final_df, use_container_width=True)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        final_df.to_excel(writer, index=False, sheet_name="GP_Table_Invoices")
    excel_data = output.getvalue()

    st.download_button(
        label="📥 下載整理好的 Excel 檔案 (.xlsx)",
        data=excel_data,
        file_name="GP_Cargo_表格明細整理.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    with st.expander("🔍 檢視 PDF 原始抽出文字（除錯用）"):
        sel_file = st.selectbox("選擇檔案：", list(debug_texts.keys()))
        st.text_area("原始文字內容：", value=debug_texts[sel_file], height=220)
