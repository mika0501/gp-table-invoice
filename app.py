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
    "精準鎖定 INVOICE #（如 1260915-M / 1260915-FP）、Invoice date、TOTAL 純數字，並完整展開所有 1~N 列 BOL 與 SKU！"
)


def parse_table_invoice(file_bytes, filename):
    """解析表格型 GP Cargo 發票（依據項次座標切分，支援任意訂單號格式與多行儲存格）"""
    full_text = ""
    all_words = []

    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page_idx, page in enumerate(pdf.pages):
            t = page.extract_text(x_tolerance=3, y_tolerance=3) or ""
            full_text += t + "\n"
            words = page.extract_words(x_tolerance=3, y_tolerance=3)
            for w in words:
                w["page"] = page_idx
                all_words.append(w)

    # ================= 1. INVOICE NUMBER =================
    invoice_number = ""
    inv_code_match = re.search(r"\b(\d{6,8}-[A-Za-z0-9]{1,5})\b", full_text)
    if inv_code_match:
        invoice_number = inv_code_match.group(1).strip()
    else:
        inv_2_match = re.search(r"\b(\d{2}-\d{5,}[A-Za-z0-9\-]*)\b", full_text)
        if inv_2_match:
            invoice_number = inv_2_match.group(1).strip()
        else:
            inv_below = re.search(
                r"INVOICE\s*#\s+DATE\s*\n\s*([A-Za-z0-9\-]+)",
                full_text,
                re.IGNORECASE,
            )
            if inv_below and inv_below.group(1).strip() != "9805":
                invoice_number = inv_below.group(1).strip()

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

    # ================= 4. 依據表頭 X 座標定位 BOL 與 SKU，並以左側項次切分列 =================
    detail_items = []
    if all_words:
        hash_x_range = None
        bol_x_range = None
        sku_x_range = None
        qty_x0 = None
        dn_x0 = None
        header_top_by_page = {}

        for w in all_words:
            txt_up = w["text"].upper()
            if txt_up == "#":
                hash_x_range = (w["x0"] - 10, w["x1"] + 15)
                header_top_by_page[w["page"]] = w["top"]
            elif txt_up in ("BOL", "BOL#"):
                bol_x_range = (w["x0"] - 15, w["x1"] + 65)
                header_top_by_page[w["page"]] = w["top"]
            elif txt_up in ("DN", "DN#"):
                dn_x0 = w["x0"]
            elif txt_up == "SKU":
                sku_x_range = (w["x0"] - 15, w["x1"] + 65)
                header_top_by_page[w["page"]] = w["top"]
            elif txt_up == "QTY":
                qty_x0 = w["x0"]

        if bol_x_range and dn_x0 and dn_x0 > bol_x_range[0]:
            bol_x_range = (bol_x_range[0], dn_x0 - 5)
        if sku_x_range and qty_x0 and qty_x0 > sku_x_range[0]:
            sku_x_range = (sku_x_range[0], qty_x0 - 5)

        # 尋找表格最左側項次數字 (1, 2, 3...) 作為每列錨點
        row_anchors = []
        for w in all_words:
            p_num = w["page"]
            min_y = header_top_by_page.get(p_num, 0) + 5
            if w["top"] > min_y and re.match(r"^\d{1,3}$", w["text"]):
                cx = (w["x0"] + w["x1"]) / 2
                if hash_x_range and (hash_x_range[0] <= cx <= hash_x_range[1]):
                    row_anchors.append((p_num, w["top"]))
                elif not hash_x_range and cx < 75:
                    row_anchors.append((p_num, w["top"]))

        # 備援：若左側沒有項次欄，改抓訂單號欄 (x0 介於 65~135) 的首行
        if not row_anchors:
            for w in all_words:
                p_num = w["page"]
                min_y = header_top_by_page.get(p_num, 0) + 5
                if w["top"] > min_y and re.match(r"^[A-Z]{2}\d+-\d+$", w["text"], re.IGNORECASE):
                    row_anchors.append((p_num, w["top"]))

        row_anchors.sort(key=lambda x: (x[0], x[1]))

        if row_anchors and sku_x_range:
            for idx, (p_num, y_start) in enumerate(row_anchors):
                if idx + 1 < len(row_anchors) and row_anchors[idx + 1][0] == p_num:
                    y_end = row_anchors[idx + 1][1] - 3
                else:
                    page_bottoms = [
                        w["top"] - 5
                        for w in all_words
                        if w["page"] == p_num
                        and w["top"] > y_start
                        and w["text"].upper() in ("TOTAL", "PLEASE")
                    ]
                    y_end = min(page_bottoms) if page_bottoms else (y_start + 130)

                row_words = [
                    w
                    for w in all_words
                    if w["page"] == p_num and (y_start - 4) <= w["top"] <= y_end
                ]
                row_words.sort(key=lambda w: (round(w["top"], 1), w["x0"]))

                bol_tokens = []
                if bol_x_range:
                    bol_tokens = [
                        w["text"].strip()
                        for w in row_words
                        if bol_x_range[0] <= (w["x0"] + w["x1"]) / 2 <= bol_x_range[1]
                    ]

                sku_tokens = [
                    w["text"].strip()
                    for w in row_words
                    if sku_x_range[0] <= (w["x0"] + w["x1"]) / 2 <= sku_x_range[1]
                ]

                bol_str = " / ".join(bol_tokens).strip()
                raw_sku_joined = "\n".join(sku_tokens)
                raw_sku_joined = re.sub(r"-\s*\n\s*", "-", raw_sku_joined)
                sku_lines = [
                    re.sub(r"^SKU#?\s*", "", line.strip(), flags=re.IGNORECASE)
                    for line in raw_sku_joined.splitlines()
                    if line.strip()
                ]
                sku_str = " / ".join(sku_lines)

                detail_items.append({"BOL": bol_str, "SKU": sku_str})

    if not detail_items:
        detail_items.append({"BOL": "", "SKU": ""})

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
