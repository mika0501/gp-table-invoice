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
    "專為表格明細型發票（如 1260915-M）設計：自動提取 INVOICE #、Invoice date、TOTAL 純數字，並將每列 BOL 與 SKU 往下展開！"
)


def clean_sku_text(raw_sku):
    """清理 SKU 欄位文字：去除 SKU# 前綴、合併斷行連字號（如 CLSCU-AA401-\\n001）"""
    if not raw_sku:
        return ""
    text = re.sub(r"-\s*\n\s*", "-", str(raw_sku))
    lines = [
        re.sub(r"^SKU#?\s*", "", line.strip(), flags=re.IGNORECASE)
        for line in text.splitlines()
        if line.strip()
    ]
    return " / ".join(lines)


def clean_bol_text(raw_bol):
    """清理 BOL 欄位文字"""
    if not raw_bol:
        return ""
    lines = [line.strip() for line in str(raw_bol).splitlines() if line.strip()]
    return " / ".join(lines)


def parse_table_invoice(file_bytes, filename):
    """解析表格型 GP Cargo 發票，回傳多列明細"""
    full_text = ""
    detail_items = []

    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            t = page.extract_text(x_tolerance=4, y_tolerance=4) or ""
            full_text += t + "\n"

            tables = page.extract_tables()
            for table in tables:
                bol_col = -1
                sku_col = -1
                for row in table:
                    if not row:
                        continue
                    row_clean = [(c or "").strip().upper() for c in row]
                    if any("BOL" in c for c in row_clean) and any("SKU" in c for c in row_clean):
                        for idx, col_name in enumerate(row_clean):
                            if "BOL" in col_name:
                                bol_col = idx
                            elif "SKU" in col_name:
                                sku_col = idx
                        continue

                    if sku_col != -1 and len(row) > sku_col:
                        raw_bol = row[bol_col] if (bol_col != -1 and len(row) > bol_col) else ""
                        raw_sku = row[sku_col]
                        bol_val = clean_bol_text(raw_bol)
                        sku_val = clean_sku_text(raw_sku)
                        if bol_val or sku_val:
                            detail_items.append({"BOL": bol_val, "SKU": sku_val})

    # 1. INVOICE NUMBER (相容 1260915-M, 091726-005, 26-100508 等格式)
    invoice_number = ""
    inv_m_match = re.search(r"\b(\d{6,8}-[A-Za-z0-9]+)\b", full_text)
    if inv_m_match:
        invoice_number = inv_m_match.group(1).strip()
    else:
        inv_2_match = re.search(r"\b(\d{2}-\d{5,}[A-Za-z0-9\-]*)\b", full_text)
        if inv_2_match:
            invoice_number = inv_2_match.group(1).strip()
        else:
            inv_lbl = re.search(
                r"INVOICE\s*#?\s*[:：]?\s*\n?\s*([A-Za-z0-9\-]+)",
                full_text,
                re.IGNORECASE,
            )
            if inv_lbl:
                invoice_number = inv_lbl.group(1).strip()

    # 2. INVOICE DATE (優先抓打勾/螢光筆處的 Invoice date:)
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

    # 3. TOTAL AMOUNT (轉為純數值 float / None)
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

    # 備援：若無格線導致 extract_tables 未抓到明細，改從文字逐行掃描
    if not detail_items:
        line_pattern = re.finditer(
            r"^\s*\d+\s+IB\d+-\d+\s+\S+\s+(?:(\d{3}-\d{7,})\s+)?(?:\d{8,}\s+)?([A-Z0-9\-]{6,})\s+\d+\s+",
            full_text,
            re.MULTILINE,
        )
        for m in line_pattern:
            detail_items.append({
                "BOL": (m.group(1) or "").strip(),
                "SKU": (m.group(2) or "").strip(),
            })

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

    return rows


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
    progress_bar = st.progress(0)

    for i, file in enumerate(uploaded_files):
        file_rows = parse_table_invoice(file.read(), file.name)
        all_rows.extend(file_rows)
        progress_bar.progress((i + 1) / len(uploaded_files))

    new_df = pd.DataFrame(all_rows)

    # 累加合併既有 Excel 邏輯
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

    # 預覽表格
    st.subheader("📊 擷取結果預覽")
    st.dataframe(final_df, use_container_width=True)

    # 匯出 Excel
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
