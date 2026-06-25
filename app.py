"""
Input Analyzation Dashboard
Streamlit UI wrapper around input_analyzation.process()

Run with:
    pip install streamlit pandas numpy openpyxl
    streamlit run app.py

Make sure input_analyzation.py is in the same folder as this file.
"""

import os
import tempfile
import traceback

import pandas as pd
import streamlit as st

import input_analyzation as core


st.set_page_config(page_title="Input Analyzation", layout="wide")


# ── Helpers ────────────────────────────────────────────────────────────────

def save_upload(uploaded_file, suffix=None):
    """Persist an uploaded file to a temp path and return the path."""
    if uploaded_file is None:
        return None
    if suffix is None:
        suffix = os.path.splitext(uploaded_file.name)[1]
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    tmp.write(uploaded_file.getvalue())
    tmp.close()
    return tmp.name


def uploader(label, key, file_types=("xlsx", "xls")):
    f = st.file_uploader(label, type=list(file_types), key=key)
    if f is not None:
        st.caption(f"✅ Uploaded: **{f.name}**")
    return f


# ── Header ─────────────────────────────────────────────────────────────────

st.title("Input Analyzation")

st.header("Select Country")
country = st.selectbox("Country", ["SG", "MY", "PH"], label_visibility="collapsed")

st.divider()

# ── File upload sections ────────────────────────────────────────────────────

col1, col2 = st.columns(2)

with col1:
    st.subheader("1. Content File")
    content_file = uploader("Upload Content File", "content")

    st.subheader("2. Ecom Tracker")
    ecom_file = uploader("Upload Ecom Tracker", "ecom")

    st.subheader("3. Inventory File")
    inventory_file = uploader("Upload Inventory File", "inventory", file_types=("xlsx", "xls", "csv"))

    st.subheader("4. Lazada SC")
    lazada_file = uploader("Upload Lazada SC", "lazada")

with col2:
    st.subheader("5. Shopee SC")
    st.caption("Accepts a mass-update ZIP (multiple files) or a single consolidated Shopee export (.xlsx/.csv)")
    shopee_zip_file = uploader("Upload Shopee SC", "shopee", file_types=("zip", "xlsx", "xls", "csv"))

    st.subheader("6. Zalora SC")
    zalora_file = uploader("Upload Zalora SC", "zalora")

    tiktok_active_file = None
    tiktok_inactive_file = None
    if country == "MY":
        st.subheader("7. TikTok SC")
        tiktok_active_file = uploader("Active", "tiktok_active")
        tiktok_inactive_file = uploader("Inactive", "tiktok_inactive")

st.divider()

# ── Validate required files ─────────────────────────────────────────────────

required = [content_file, ecom_file, inventory_file, lazada_file, shopee_zip_file, zalora_file]
if country == "MY":
    required += [tiktok_active_file, tiktok_inactive_file]

all_uploaded = all(f is not None for f in required)

if not all_uploaded:
    missing_count = sum(1 for f in required if f is None)
    st.info(f"Upload all mandatory files to enable processing ({missing_count} remaining).")

generate_clicked = st.button("Generate Output", type="primary", disabled=not all_uploaded)

# ── Output Section ──────────────────────────────────────────────────────────

st.header("Output")

if generate_clicked:
    tmp_paths = []
    try:
        with st.spinner("Processing files..."):
            content_path = save_upload(content_file)
            ecom_path = save_upload(ecom_file)
            inventory_path = save_upload(inventory_file)
            lazada_path = save_upload(lazada_file)
            shopee_zip_path = save_upload(shopee_zip_file)
            zalora_path = save_upload(zalora_file)
            tiktok_active_path = save_upload(tiktok_active_file) if country == "MY" else None
            tiktok_inactive_path = save_upload(tiktok_inactive_file) if country == "MY" else None

            tmp_paths = [p for p in [content_path, ecom_path, inventory_path, lazada_path,
                                      shopee_zip_path, zalora_path, tiktok_active_path,
                                      tiktok_inactive_path] if p]

            out_tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
            output_path = out_tmp.name
            out_tmp.close()

            core.process(
                country=country,
                content_path=content_path,
                ecom_path=ecom_path,
                inventory_path=inventory_path,
                lazada_path=lazada_path,
                shopee_zip_path=shopee_zip_path,
                zalora_path=zalora_path,
                tiktok_active_path=tiktok_active_path,
                tiktok_inactive_path=tiktok_inactive_path,
                output_path=output_path,
            )

            with open(output_path, "rb") as f:
                output_bytes = f.read()

        st.success("Output generated successfully.")

        st.download_button(
            label="⬇️ Download Input_Analyzation_Output.xlsx",
            data=output_bytes,
            file_name="Input_Analyzation_Output.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        # Preview both sheets
        try:
            xl = pd.ExcelFile(output_path)
            for sheet in xl.sheet_names:
                st.subheader(f"Preview: {sheet}")
                df_preview = xl.parse(sheet)
                st.dataframe(df_preview, use_container_width=True)
        except Exception:
            st.warning("Output file generated, but preview could not be rendered.")

        try:
            os.unlink(output_path)
        except Exception:
            pass

    except Exception as e:
        st.error(f"Processing failed: {e}")
        with st.expander("Error details"):
            st.code(traceback.format_exc())
    finally:
        for p in tmp_paths:
            try:
                os.unlink(p)
            except Exception:
                pass
else:
    st.caption("Results will appear here after clicking **Generate Output**.")
