import io
import pandas as pd
import requests
from bs4 import BeautifulSoup
from concurrent.futures import ThreadPoolExecutor, as_completed
import time

# ===== ChemicalBookスクレイピング =====
def fetch_from_chemicalbook(cas: str):
    url = f"https://www.chemicalbook.com/CASEN_{cas}.htm"
    try:
        r = requests.get(url, timeout=10)
        if r.status_code != 200:
            return None, None, url
        soup = BeautifulSoup(r.text, "html.parser")
        formula = None
        mw = None
        for tr in soup.select("table tr"):
            cells = [td.get_text(strip=True) for td in tr.select("td")]
            if len(cells) >= 2:
                if "Molecular Formula" in cells[0]:
                    formula = cells[1]
                if "Molecular Weight" in cells[0]:
                    mw = cells[1]
        try:
            mw = float(mw)
        except Exception:
            mw = None
        return formula, mw, url
    except Exception:
        return None, None, url

# ===== PubChem API =====
def fetch_from_pubchem(cas: str):
    url = (
        f"https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/{cas}/"
        "property/MolecularFormula,MolecularWeight/JSON"
    )
    try:
        r = requests.get(url, timeout=10)
        if r.status_code != 200:
            return None, None, url
        data = r.json()
        props = data.get("PropertyTable", {}).get("Properties", [])
        if props:
            formula = props[0].get("MolecularFormula")
            weight_raw = props[0].get("MolecularWeight")
            try:
                weight = float(weight_raw)
            except Exception:
                weight = None
            return formula, weight, url
    except Exception:
        return None, None, url
    return None, None, url

# ===== 統合関数 =====
def fetch_cas_info(cas: str, manual_data: dict):
    if cas in manual_data:
        f, w = manual_data[cas]
        return f, w, "-", "-"

    # ChemicalBook
    formula_cb, weight_cb, url_cb = fetch_from_chemicalbook(cas)
    # PubChem
    formula_pc, weight_pc, url_pc = fetch_from_pubchem(cas)

    # URLが取れなかった場合は "-"
    url_cb = url_cb if url_cb else "-"
    url_pc = url_pc if url_pc else "-"

    # 示性式の統合
    if formula_cb and formula_pc and formula_cb != formula_pc:
        formula = f"{formula_cb} / {formula_pc}"
    else:
        formula = formula_cb or formula_pc

    # 分子量の統合
    if weight_cb and weight_pc and abs(weight_cb - weight_pc) > 0.01:
        weight = f"{weight_cb} / {weight_pc}"
    else:
        weight = weight_cb or weight_pc

    # どちらも取れなければURLは"-"
    if not formula_cb and not formula_pc:
        formula = None
    if not weight_cb and not weight_pc:
        weight = None

    return formula, weight, url_cb, url_pc

# ===== Excel処理 =====
def process_file(file: io.BytesIO) -> pd.DataFrame:
    df = pd.read_excel(file)
    if df.empty:
        return df
    cas_series = df.iloc[:, 0].astype(str).fillna("")

    manual_data = {
        "1332-21-4": (None, None),  # Asbestos例
    }

    formulas, weights, url1_list, url2_list = [], [], [], []
    with ThreadPoolExecutor(max_workers=4) as executor:
        future_to_index = {
            executor.submit(fetch_cas_info, cas, manual_data): idx
            for idx, cas in enumerate(cas_series) if cas
        }
        results = [None] * len(cas_series)
        for future in as_completed(future_to_index):
            idx = future_to_index[future]
            try:
                formula, weight, url1, url2 = future.result()
            except Exception:
                formula, weight, url1, url2 = None, None, "-", "-"
            results[idx] = (formula, weight, url1, url2)
            time.sleep(1.0)  # ChemicalBookに優しい遅延

    for res in results:
        if res:
            f, w, u1, u2 = res
        else:
            f, w, u1, u2 = None, None, "-", "-"
        formulas.append(f)
        weights.append(w)
        url1_list.append(u1)
        url2_list.append(u2)

    df["示性式"] = formulas
    df["分子量"] = weights
    df["出典URL1（ChemicalBook）"] = url1_list
    df["出典URL2（PubChem）"] = url2_list
    return df

# ===== Streamlit UI =====
def main():
    import streamlit as st

    st.title("CAS番号の示性式・分子量取得アプリ（ChemicalBook＋PubChem）")
    st.write(
        "Excelファイル（.xlsx）をアップロードすると、1列目のCAS番号をChemicalBookで検索し、"
        "見つからない場合はPubChemで補完して示性式・分子量を取得します。\n"
        "値が異なる場合は両方の値を「ChemicalBook値 / PubChem値」の形式で表示し、"
        "URLも見つからない場合は「-」と表示します。"
    )

    uploaded_file = st.file_uploader("Excelファイルをアップロードしてください", type=["xlsx"])
    if uploaded_file is not None:
        with st.spinner("検索中..."):
            result_df = process_file(uploaded_file)
        st.success("処理が完了しました。")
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
