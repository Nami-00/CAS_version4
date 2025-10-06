"""
Streamlit アプリ: CAS番号からChemSpider APIで示性式（分子式）と分子量を検索し、
Excelファイルに結果を付加してダウンロードできるようにします。
"""

import io
import os
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
from chemspipy import ChemSpider

# ChemSpider APIキー（環境変数から取得）
CHEMSPIDER_TOKEN = os.getenv("CHEMSPIDER_TOKEN", "ooc2CFxGWS6G6iha7SjKc8L302OGtw3p4H9Molss")
cs = ChemSpider(CHEMSPIDER_TOKEN)

def fetch_cas_info_from_chemspider(cas: str, manual_data: dict) -> tuple[str | None, float | None]:
    """
    個々のCAS番号についてChemSpider APIから示性式と分子量を取得します。
    情報が存在しない場合は (None, None) を返します。
    """
    # 手動データがある場合はそれを優先
    if cas in manual_data:
        return manual_data[cas]

    try:
        results = cs.filter(cas)
        for compound in results:
            try:
                compound_details = cs.get_compound(compound.csid)
                return (
                    compound_details.molecular_formula,
                    compound_details.molecular_weight,
                )
            except Exception:
                continue
    except Exception:
        pass
    return None, None

def process_file(file: io.BytesIO) -> pd.DataFrame:
    """
    アップロードされたExcelファイルを読み込み、CAS番号から
    ChemSpider APIで示性式・分子量を取得して新しい列として追加します。
    """
    df = pd.read_excel(file)
    if df.empty:
        return df
    cas_series = df.iloc[:, 0].astype(str).fillna("")

    # 既知のCAS番号について手動データを用意
    manual_data: dict[str, tuple[str | None, float | None]] = {
        "77536-66-4": ("Ca2Fe5H2O24Si8", 970.1),
        "77536-67-5": ("H2Mg7O24Si8", 780.82),
        "77536-68-6": ("Ca2H2Mg5O24Si8", 812.37),
        "13768-00-8": ("Fe2H16Mg3Na2O24Si8+14", 855.38),
        "17068-78-9": ("Fe7H2O24Si8", 1001.6),
        "12172-67-7": ("Ca2Fe5H2O24Si8", 970.1),
        "12172-73-5": ("Fe7H2O24Si8", 1001.6),
        "12001-28-4": ("Fe2H16Mg3Na2O24Si8+14", 855.38),
        "12001-29-5": ("H4Mg3O9Si2", 277.11),
        "1332-21-4": (None, None),
        "132207-32-0": ("Ca2H2Mg5O24Si8", 812.37),
        "132207-33-1": ("Fe2H16Mg3Na2O24Si8+14", 855.38),
        "14567-73-8": ("H4Mg3O9Si2", 277.11),
        "12185-10-3": ("P4", 123.8950480),
        "25512-42-9": ("C12H8Cl2", 223.09792),
    }

    formulas: list[str | None] = [None] * len(cas_series)
    weights: list[float | None] = [None] * len(cas_series)

    with ThreadPoolExecutor(max_workers=os.cpu_count() or 4) as executor:
        future_to_index = {}
        for idx, cas in enumerate(cas_series):
            if not cas:
                continue
            future = executor.submit(fetch_cas_info_from_chemspider, cas, manual_data)
            future_to_index[future] = idx

        for future in as_completed(future_to_index):
            idx = future_to_index[future]
            try:
                formula, weight = future.result()
            except Exception:
                formula, weight = None, None
            formulas[idx] = formula
            weights[idx] = weight

    df["示性式"] = formulas
    df["分子量"] = weights
    return df

def main():
    import streamlit as st

    st.title("CAS番号（ChemSpider API）による示性式・分子量取得アプリ")
    st.write(
        """
        Excelファイル（.xlsx）をアップロードすると、1列目のCAS番号をChemSpiderのAPIで検索して
        示性式（Molecular Formula）と分子量（Molecular Weight）を取得します。
        エクセルファイルの1列目にCAS番号のリストを作成してください（1行目は「CAS No.」項目名です）。
        """
    )

    uploaded_file = st.file_uploader("Excelファイルをアップロードしてください", type=["xlsx"])
    if uploaded_file is not None:
        with st.spinner("ファイルを処理しています..."):
            result_df = process_file(uploaded_file)
        st.success("処理が完了しました。下記に結果を表示します。")
        st.dataframe(result_df)

        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            result_df.to_excel(writer, index=False)
        st.download_button(
            label="結果をダウンロード",
            data=output.getvalue(),
            file_name="cas_lookup_result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

if __name__ == "__main__":
    main()