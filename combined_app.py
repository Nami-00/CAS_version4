# combined_app.py
# ------------------------------------------------------------
# 目的：
#   ・既存の2種類の処理（PubChem版 / ChemicalBook+PubChem版）を
#     1つのStreamlitアプリ内で「タブ切り替え」で使い分ける。
#
# 使い方：
#   streamlit run combined_app.py
#
# ポイント：
#   ・既存ファイルの process_file() を直接呼び出すので、既存ロジックはそのまま利用可能
#   ・各タブでアップローダやダウンロードボタンの key を分け、ウィジェットの衝突を回避
#   ・処理中は spinner でユーザーに待機中であることを明示
# ------------------------------------------------------------

import io
import pandas as pd

# 既存モジュールから処理関数をインポート
#   - cas_lookup_app.py（PubChem版）: process_file(file) -> DataFrame
#   - cas_lookup_app_chemicalabook.py（ChemicalBook+PubChem版）: process_file(file) -> DataFrame
from cas_lookup_app import process_file as process_pubchem  # :contentReference[oaicite:2]{index=2}
from cas_lookup_app_chemicalabook import process_file as process_cb_pc  # :contentReference[oaicite:3]{index=3}

import streamlit as st

st.set_page_config(page_title="CAS 2モード検索アプリ", layout="wide")

st.title("CAS番号の示性式・分子量取得アプリ（2モード切替）")
st.caption(
    "左タブ：PubChemのみ / 右タブ：ChemicalBookで取得し、なければPubChemで補完（値が異なる場合は両方表示）"
)

tab_pubchem, tab_cbpc = st.tabs(["PubChem版", "ChemicalBook＋PubChem 版"])

# ============ タブ1：PubChem版 ============
with tab_pubchem:
    st.subheader("PubChem版")
    st.write(
        "Excel（.xlsx）の**1列目**にCAS番号を並べてアップロードしてください。"
        "PubChem PUG REST APIから示性式・分子量を取得します。"
    )
    uploaded_pubchem = st.file_uploader(
        "ファイルを選択（PubChem版）", type=["xlsx"], key="uploader_pubchem"
    )

    if uploaded_pubchem is not None:
        with st.spinner("PubChemで検索しています…"):
            df_pubchem = process_pubchem(uploaded_pubchem)  # 既存実装を呼ぶだけ
        st.success("完了：結果を表示します。")
        st.dataframe(df_pubchem, use_container_width=True)

        # ダウンロード用にメモリ上に保存
        buf_pubchem = io.BytesIO()
        with pd.ExcelWriter(buf_pubchem, engine="openpyxl") as writer:
            df_pubchem.to_excel(writer, index=False)
        st.download_button(
            label="Excelダウンロード（PubChem版）",
            data=buf_pubchem.getvalue(),
            file_name="cas_lookup_result_pubchem.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_pubchem",
        )

# ============ タブ2：ChemicalBook＋PubChem版 ============
with tab_cbpc:
    st.subheader("ChemicalBook＋PubChem 版")
    st.write(
        "まずChemicalBookから取得し、見つからない場合はPubChemで補完します。"
        "値が異なる場合は「ChemicalBook値 / PubChem値」の形式で表示し、URL列も追加します。"
    )
    uploaded_cbpc = st.file_uploader(
        "ファイルを選択（ChemicalBook＋PubChem 版）", type=["xlsx"], key="uploader_cbpc"
    )

    if uploaded_cbpc is not None:
        with st.spinner("ChemicalBook→PubChemの順に検索しています…（やや時間がかかる場合があります）"):
            df_cbpc = process_cb_pc(uploaded_cbpc)  # 既存実装を呼ぶだけ
        st.success("完了：結果を表示します。")
        st.dataframe(df_cbpc, use_container_width=True)

        buf_cbpc = io.BytesIO()
        with pd.ExcelWriter(buf_cbpc, engine="openpyxl") as writer:
            df_cbpc.to_excel(writer, index=False)
        st.download_button(
            label="Excelダウンロード（CB＋PubChem版）",
            data=buf_cbpc.getvalue(),
            file_name="cas_lookup_result_cb_pubchem.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_cbpc",
        )