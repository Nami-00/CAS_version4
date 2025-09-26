import io
import time
import requests
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed

# ChemSpider API key（ユーザーが取得したキーをここに設定）
CHEMSPIDER_API_KEY = "ooc2CFxGWS6G6iha7SjKc8L302OGtw3p4H9Molss"

# 手動定義データ（例: アスベスト）
manual_data = {
    "77536-66-4": ("Ca2Fe5H2O24Si8", 970.1),
    "1332-21-4": (None, None),
}

def fetch_from_pubchem(query):
    url = (
        f"https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/{query}/"
        "property/MolecularFormula,MolecularWeight,CanonicalSMILES/JSON"
    )
    try:
        r = requests.get(url, timeout=10)
        if r.status_code == 200:
            props = r.json().get("PropertyTable", {}).get("Properties", [])
            if props:
                return props[0].get("MolecularFormula"), props[0].get("MolecularWeight"), None
    except Exception:
        pass
    return None, None, None

def fetch_from_chemspider(name, api_key):
    headers = {"apikey": api_key, "Content-Type": "application/json"}

    # Step 1: 検索（物質名 → CSID）
    search_url = "https://api.rsc.org/compounds/v1/filter/name"
    try:
        r = requests.post(search_url, headers=headers, json={"name": name}, timeout=10)
        csids = r.json().get("csids", [])
        if not csids:
            return None, None, None
        csid = csids[0]
    except Exception:
        return None, None, None

    # Step 2: 詳細取得（CSID → MF, MW, CAS）
    detail_url = f"https://api.rsc.org/compounds/v1/records/{csid}/details"
    try:
        r = requests.get(detail_url, headers=headers, timeout=10)
        data = r.json()
        mf = data.get("molecularFormula")
        mw = data.get("averageMass")
        cas = data.get("externalIdentifiers", {}).get("cas")
        return mf, mw, cas
    except Exception:
        return None, None, None

def lookup_substance(cas, name):
    if cas in manual_data:
        return (*manual_data[cas], cas)
    if cas:
        mf, mw, _ = fetch_from_pubchem(cas)
        if mf and mw:
            return mf, mw, cas
    if name:
        mf, mw, cas_from_name = fetch_from_pubchem(name)
        if mf and mw:
            return mf, mw, cas_from_name
        # PubChemにヒットしない場合はChemSpider
        return fetch_from_chemspider(name, CHEMSPIDER_API_KEY)
    return None, None, None

def process_file(file):
    df = pd.read_excel(file)
    if df.empty:
        return df

    cas_list = df.iloc[:, 0].astype(str).fillna("")
    name_list = df.iloc[:, 1].astype(str).fillna("")

    formulas, weights, found_cas = [None]*len(df), [None]*len(df), [None]*len(df)

    with ThreadPoolExecutor(max_workers=4) as executor:
        future_to_index = {
            executor.submit(lookup_substance, cas_list[i], name_list[i]): i
            for i in range(len(df))
        }

        for future in as_completed(future_to_index):
            i = future_to_index[future]
            try:
                mf, mw, actual_cas = future.result()
            except Exception:
                mf = mw = actual_cas = None
            formulas[i], weights[i], found_cas[i] = mf, mw, actual_cas

    df["示性式"] = formulas
    df["分子量"] = weights
    df["検索CAS番号"] = found_cas
    return df

def main():
    import streamlit as st
    st.title("CAS番号および物質名から示性式・分子量検索アプリ")
    st.write("CAS番号がない場合は物質名で検索し、PubChem → ChemSpiderの順に探索します")

    file = st.file_uploader("Excelファイルをアップロード（CAS番号と物質名が必要）", type=["xlsx"])
    if file:
        with st.spinner("検索中...お待ちください"):
            result = process_file(file)
        st.success("処理完了")
        st.dataframe(result)

        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            result.to_excel(writer, index=False)
        st.download_button("結果をダウンロード", output.getvalue(), file_name="lookup_result.xlsx")

if __name__ == "__main__":
    main()

