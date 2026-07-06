import streamlit as st
import openpyxl
import requests
import re
import concurrent.futures
import io
import datetime

# --------------------------------------------------------------------
# ■ バックエンド処理（ロジック）
# --------------------------------------------------------------------
def check_url_status(url):
    """個別のURLにアクセスし、ステータスを返す"""
    try:
        response = requests.head(url, timeout=5, allow_redirects=True)
        if response.status_code < 400:
            return "正常"
        else:
            return f"リンク切れ ({response.status_code})"
    except requests.exceptions.RequestException:
        return "アクセス不可"

# --------------------------------------------------------------------
# ■ ページ基本設定
# --------------------------------------------------------------------
st.set_page_config(
    page_title="Excel_リンク切れ一括チェックくん_ver1.0",
    layout="centered"
)

# 大タイトル（上下の余白を極限までカット）
st.markdown("""
    <div style="margin-top: 5px; margin-bottom: 0px;">
        <h1 style="font-size: 2.0rem; color: var(--text-color); font-weight: 700; border: none; padding: 0; margin: 0;">
            Excel_リンク切れ一括チェックくん_ver1.0
        </h1>
    </div>
""", unsafe_allow_html=True)
st.caption("Excelファイル内のURL（ハイパーリンクおよびテキスト）を一括抽出し、リンク切れがないか自動チェックします。")

# --------------------------------------------------------------------
# ■ 1. ファイル選択セクション
# --------------------------------------------------------------------
st.markdown("""
    <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 25px; margin-bottom: 10px;">
        <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
            1. 対象ファイルのアップロード
        </h2>
    </div>
""", unsafe_allow_html=True)

uploaded_file = st.file_uploader(
    "リンクチェックを行いたいExcelファイル（.xlsx）を選択、またはドロップしてください",
    type=["xlsx"]
)

# --------------------------------------------------------------------
# ■ 2. 処理実行 & ダウンロードセクション
# --------------------------------------------------------------------
st.markdown("<hr style='border:0;border-top:1px solid var(--text-color);opacity:0.15;margin:20px 0;'>", unsafe_allow_html=True)
st.markdown("""
    <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 0px; margin-bottom: 10px;">
        <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
            2. チェック実行と結果のダウンロード
        </h2>
    </div>
""", unsafe_allow_html=True)

st.markdown("<div style='margin-top: 25px;'></div>", unsafe_allow_html=True)

if st.button("チェック実行／保存", type="primary", use_container_width=True):
    if not uploaded_file:
        st.warning("ファイルがアップロードされていません。")
    else:
        try:
            with st.spinner("Excelを解析し、通信チェックを行っています...（URLの数によって時間がかかります）"):
                # Excelファイルの読み込み
                wb = openpyxl.load_workbook(uploaded_file)
                url_pattern = re.compile(r'https?://[\w/:%#\$&\?\(\)~\.=\+\-]+')
                extracted_data = []
                
                # 1. 全シートからURLをリストアップ
                for sheet in wb.worksheets:
                    for row in sheet.iter_rows():
                        for cell in row:
                            urls_in_cell = []
                            
                            # パターンA: ハイパーリンク
                            if cell.hyperlink and cell.hyperlink.target:
                                target = cell.hyperlink.target
                                if target.startswith("http"):
                                    urls_in_cell.append(target)
                                    
                            # パターンB: ベタ打ちテキスト
                            if cell.value and isinstance(cell.value, str):
                                found_urls = url_pattern.findall(cell.value)
                                for u in found_urls:
                                    if u not in urls_in_cell:
                                        urls_in_cell.append(u)
                            
                            # リストに格納
                            for u in urls_in_cell:
                                extracted_data.append({
                                    "sheet_name": sheet.title,
                                    "cell_name": cell.coordinate,
                                    "url": u
                                })

                if not extracted_data:
                    st.info("対象のURLが見つかりませんでした。")
                else:
                    # 2. URLのステータスチェック（並列処理）
                    results = []
                    with concurrent.futures.ThreadPoolExecutor(max_workers=10) as executor:
                        future_to_data = {executor.submit(check_url_status, d["url"]): d for d in extracted_data}
                        for future in concurrent.futures.as_completed(future_to_data):
                            d = future_to_data[future]
                            status = future.result()
                            results.append([d["sheet_name"], d["cell_name"], d["url"], status])

                    # 3. 新しいシートを作成して書き込む
                    result_sheet_title = "リンク判定結果"
                    if result_sheet_title in wb.sheetnames:
                        del wb[result_sheet_title]
                        
                    ws_result = wb.create_sheet(title=result_sheet_title, index=0)
                    ws_result.append(["シート名", "セル名", "URL", "リンク判定結果"])
                    
                    for row_data in results:
                        ws_result.append(row_data)

                    # 4. メモリ上への書き出し（ダウンロード用）
                    excel_buffer = io.BytesIO()
                    wb.save(excel_buffer)
                    download_data = excel_buffer.getvalue()
                    
                    now = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                    filename = f"チェック済_{now}.xlsx"

                    st.success(f"処理完了！ {len(extracted_data)}件のURLをチェックしました。")
                    
                    st.download_button(
                        label="結果付きExcelをダウンロードする",
                        data=download_data,
                        file_name=filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )

        except Exception as e:
            st.error(f"処理中にエラーが発生しました。ファイルが破損しているか、読み込めない形式です:\n{e}")
            st.info("【対応策】対象のExcelファイルを開き、再保存してから再度アップロードをお試しください。")

# --------------------------------------------------------------------
# ■ 説明インフォメーション
# --------------------------------------------------------------------
st.markdown("<div style='margin-top: 15px;'></div>", unsafe_allow_html=True)
with st.expander("詳細な仕様・前提条件を確認する"):
    st.markdown("""
    **【処理対象となるデータ】**
    * セルに設定された「ハイパーリンク」
    * セル内に直接入力された「http」または「https」から始まる文字列

    **【判定基準】**
    * **正常**: アクセス可能（ステータスコード400未満）
    * **リンク切れ**: ページが存在しない、またはエラー（ステータスコード400以上）
    * **アクセス不可**: サーバー応答なし、またはタイムアウト（5秒以上）
    """)