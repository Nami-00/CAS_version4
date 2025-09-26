import io
import pandas as pd
import requests
from chemspipy import ChemSpider
from concurrent.futures import ThreadPoolExecutor, as_completed

# ChemSpider APIキーをここに設定
CHEMSPIDER_API_KEY = "ooc2CFxGWS6G6iha7SjKc8L302OGtw3p4H9Molss"
cs = ChemSpider(CHEMSPIDER_API_KEY)


def fetch_from_pubchem(identifier: str) -> tuple[str | None, float | None]:
    """PubChemでCAS番号または化学名を検索して示性式・分子量を返す"""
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
                weight = float(props[0].get("MolecularWeight", 0.0))
                return formula, weight
    except Exception:
        pass
    return None, None


def fetch_from_chemspider(name: str) -> tuple[str | None, float | None, str | None]:
    """ChemSpiderで化学名検索し、示性式・分子量・CAS番号を返す（例外時はすべてNone）"""
    try:
        results = cs.search(name)
        if not results:
            return None, None, None
        compound = results[0]
        # 各属性取得（失敗時も例外出さずNone）
        formula = getattr(compound, "molecular_formula", None)
        weight = getattr(compound, "molecular_weight", None)
        cas = getattr(compound, "cas_number", None)
        return formula, weight, cas
    except Exception:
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

    def resolve_entry(i):
        cas = cas_list[i]
        name = name_list[i]
        if cas and cas.lower() != "nan":
            mf, mw = fetch_from_pubchem(cas)
            if mf and mw:
                return i, mf, mw, cas
        if name and name.lower() != "nan":
            mf, mw, cas_alt = fetch_from_chemspider(name)
            return i, mf, mw, cas_alt
        return i, None, None, None

    with ThreadPoolExecutor(max_workers=4) as executor:
        futures = {executor.submit(resolve_entry, i): i for i in range(len(df))}
        for future in as_completed(futures):
            try:
                i, mf, mw, cas_resolved = future.result()
            except Exception:
                i, mf, mw, cas_resolved = futures[future], None, None, None
            formulas[i] = mf
            weights[i] = mw
            cas_found[i] = cas_resolved

    df["示性式"] = formulas
    df["分子量"] = weights
    df["検索されたCAS"] = cas_found
    return df


def main():
    import streamlit as st

    st.title("CAS番号または化学名から示性式・分子量を取得")
    st.markdown(
        "1列目にCAS番号、2列目に化学物質名を入力したExcelファイル（.xlsx）をアップロードしてください。\n"
        "- PubChemで検索してヒットしない場合、ChemSpiderで化学名を検索します。\n"
        "- 結果は画面に表示され、ダウンロードも可能です。"
    )

    uploaded_file = st.file_uploader("Excelファイルをアップロード", type=["xlsx"])
    if uploaded_file is not None:
        with st.spinner("検索中..."):
            df_result = process_file(uploaded_file)
        st.success("処理完了！")
        st.dataframe(df_result)

        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df_result.to_excel(writer, index=False)
        st.download_button(
            label="結果をダウンロード",
            data=output.getvalue(),
            file_name="cas_lookup_result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


if __name__ == "__main__":
    main()
