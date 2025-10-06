import io
import os
import pandas as pd
import requests
from concurrent.futures import ThreadPoolExecutor, as_completed
from functools import lru_cache
from chemspipy import ChemSpider

# ChemSpider APIキー（環境変数から取得）
CHEMSPIDER_TOKEN = os.getenv("CHEMSPIDER_TOKEN", "ooc2CFxGWS6G6iha7SjKc8L302OGtw3p4H9Molss")
cs = ChemSpider(CHEMSPIDER_TOKEN)


@lru_cache(maxsize=None)
def fetch_from_pubchem(identifier: str) -> tuple[str | None, float | None]:
    url = (
        f"https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/{identifier}/"
        "property/MolecularFormula,MolecularWeight/JSON"
    )
    try:
        response = requests.get(url, timeout=10)
        if response.status_code == 200:
            props = response.json().get("PropertyTable", {}).get("Properties", [])
            if props:
                formula = props[0].get("MolecularFormula")
                weight = props[0].get("MolecularWeight")
                try:
                    return formula, float(weight)
                except (ValueError, TypeError):
                    return formula, None
    except Exception:
        pass
    return None, None


@lru_cache(maxsize=None)
def fetch_from_chemspider(name: str) -> tuple[str | None, float | None, str | None]:
    try:
        results = cs.search(name)
        for compound in results:
            try:
                compound_details = cs.get_compound(compound.csid)
                return (
                    compound_details.molecular_formula,
                    compound_details.molecular_weight,
                    compound_details.common_name or compound_details.inchi_key,
                )
            except Exception:
                continue
    except Exception:
        pass
    return None, None, None


def process_file(file: io.BytesIO) -> pd.DataFrame:
    df = pd.read_excel(file)
    if df.empty:
        return df

    cas_list = df.iloc[:, 0].astype(str).fillna("")
    name_list = df.iloc[:, 1].astype(str).fillna("")

    formulas = [None] * len(df)
    weights = [None] * len(df)
    cas_found = [None] * len(df)
    status_notes = [""] * len(df)

    def resolve_entry(i):
        cas = cas_list[i]
        name = name_list[i]
        status = "ヒットせず"

        # --- CAS番号によるPubChem検索 ---
        if cas and cas.lower() != "nan":
            mf, mw = fetch_from_pubchem(cas)
            if mf or mw:
                status = "pubchem CAS検索ヒット"
                return i, mf, mw, cas, status

        # --- 化学物質名によるPubChem検索 ---
        if name and name.lower() != "nan":
            mf, mw = fetch_from_pubchem(name)
            if mf or mw:
                status = "pubchem化学物質名検索ヒット"
                return i, mf, mw, None, status

            # --- ChemSpiderによる検索 ---
            mf, mw, alt_cas = fetch_from_chemspider(name)
            if mf or mw:
                status = "chemspider化学物質名検索ヒット"
                return i, mf, mw, alt_cas, status

        return i, None, None, None, status

    with ThreadPoolExecutor(max_workers=os.cpu_count() or 4) as executor:
        futures = {executor.submit(resolve_entry, i): i for i in range(len(df))}
        for future in as_completed(futures):
            try:
                i, mf, mw, cas_resolved, note = future.result()
            except Exception:
                i, mf, mw, cas_resolved, note = futures[future], None, None, None, "ヒットせず"
            formulas[i] = mf
            weights[i] = mw
            cas_found[i] = cas_resolved
            status_notes[i] = note

    df["示性式"] = formulas
    df["分子量"] = weights
    df["検索されたCAS"] = cas_found
    df["検索ステータス"] = status_notes
    return df

def main():
    import streamlit as st

    st.title("CAS番号と化学物質名による示性式・分子量検索アプリ")
    st.write(
        """
    Excelファイル（.xlsx）をアップロードしてください。
    - 1列目にCAS番号
    - 2列目に化学物質名

    検索順序:
    1. PubChem CAS検索
    2. PubChem 名称検索
    3. ChemSpider 名称検索

    出力列: "示性式", "分子量", "検索されたCAS", "検索ステータス"
    """
    )

    uploaded_file = st.file_uploader("Excelファイルをアップロード", type=["xlsx"])
    if uploaded_file:
        with st.spinner("検索中..."):
            df_result = process_file(uploaded_file)
        st.success("検索完了！")
        st.dataframe(df_result)

        towrite = io.BytesIO()
        with pd.ExcelWriter(towrite, engine="openpyxl") as writer:
            df_result.to_excel(writer, index=False)

        st.download_button(
            label="Excel結果をダウンロード",
            data=towrite.getvalue(),
            file_name="cas_lookup_result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


if __name__ == "__main__":
    main()
