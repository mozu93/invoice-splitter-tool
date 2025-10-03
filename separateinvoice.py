import pandas as pd
import re

def split_invoice_by_date(original_invoice_path, template_path, output_filename_prefix):
    """
    請求書（実体がHTML）を読み込み、利用日ごとに分割して新しいExcelファイルを作成する関数

    Args:
        original_invoice_path (str): 元となる請求書ファイル（拡張子.xls、実体HTML）のパス
        template_path (str): テンプレートExcelファイルのパス (.xlsx)
        output_filename_prefix (str): 出力するファイル名の接頭辞
    """

    # 1. 元となる請求書の読み込み (HTMLとして読み込むように変更)
    # read_htmlはテーブルのリストを返すので、最初のテーブル[0]を選択
    df_original = None
    encodings = ['utf-8', 'shift_jis', 'cp932', 'euc-jp']

    for encoding in encodings:
        try:
            print(f"エンコーディング '{encoding}' で読み込み中...")
            dfs = pd.read_html(original_invoice_path, encoding=encoding)
            df_original = dfs[0]
            print(f"エンコーディング '{encoding}' で読み込み成功")
            break
        except Exception as e:
            print(f"エンコーディング '{encoding}' で失敗: {e}")
            continue

    if df_original is None:
        print("すべてのエンコーディングで読み込みに失敗しました")
        return

    # ★★★ これ以降の処理は、前のコードと全く同じです ★★★

    # 2. 明細部分の特定と抽出
    # 新しいデータ配置に基づく：B27が'使用料金明細'、明細データは29行目以降
    detail_header_row = 27  # B28が'利用日'ヘッダー（0ベースで27行目）
    detail_start_index = 28  # 29行目から明細データ開始（0ベースで28行目）

    # '小計'を探す（B列=列1で検索）
    detail_end_index = None
    for i in range(detail_start_index, df_original.shape[0]):
        value = df_original.iloc[i, 1]  # B列（列1）を確認
        if pd.notna(value) and isinstance(value, str) and '小計' in value:
            detail_end_index = i
            break

    if detail_end_index is None:
        print("'小計'が見つかりません")
        return

    print(f"明細部分: {detail_start_index+1}行目から{detail_end_index}行目まで")
    df_details = df_original.iloc[detail_start_index:detail_end_index]
    
    # 3. ユニークな利用日を取得
    # 新しい配置：B28以降（列1）に利用日がある
    date_column = 1  # B列
    date_series = df_details[date_column].dropna()

    # 日付データを正規化（年月日の文字を削除）
    clean_dates = []
    for date_str in date_series:
        if isinstance(date_str, str) and '年' in date_str and '月' in date_str and '日' in date_str:
            # "2025年9月19日" -> "2025-09-19" 形式に変換
            date_str = date_str.replace('年', '-').replace('月', '-').replace('日', '')
            try:
                clean_date = pd.to_datetime(date_str).date()
                clean_dates.append(clean_date)
            except:
                pass

    unique_dates = list(set(clean_dates))
    if not unique_dates:
        print("利用日が見つかりませんでした")
        return
    print("以下の利用日で請求書を分割できます：")
    for i, date in enumerate(unique_dates):
        print(f"{i+1}: {date.strftime('%Y-%m-%d')}")

    # 4. ユーザーに利用日を選択させる
    try:
        choice = int(input("分割したい利用日の番号を入力してください: ")) - 1
        if not 0 <= choice < len(unique_dates):
            print("無効な番号です。")
            return
        selected_date = unique_dates[choice]
    except ValueError:
        print("数値を入力してください。")
        return

    print(f"「{selected_date.strftime('%Y-%m-%d')}」の請求書を作成します。")

    # 5. 選択された利用日の明細をフィルタリング
    selected_details = []
    is_related_row = False
    for index, row in df_details.iterrows():
        # 日付は列1にある
        date_str = row[date_column] if pd.notna(row[date_column]) else None
        current_date = None

        if isinstance(date_str, str) and '年' in date_str and '月' in date_str and '日' in date_str:
            try:
                clean_date_str = date_str.replace('年', '-').replace('月', '-').replace('日', '')
                current_date = pd.to_datetime(clean_date_str).date()
            except:
                pass

        if current_date == selected_date:
            is_related_row = True
            selected_details.append(row)
        elif pd.isna(row[date_column]) and is_related_row:
            selected_details.append(row)
        elif current_date is not None and current_date != selected_date:
            is_related_row = False
            
    df_selected_details = pd.DataFrame(selected_details)

    # 6. 金額の再計算
    def extract_number(price_str):
        if isinstance(price_str, str):
            num_str = re.sub(r'[^\d]', '', price_str)
            return int(num_str) if num_str else 0
        elif isinstance(price_str, (int, float)):
            return int(price_str)
        return 0

    # 新しい配置：H28（列7）が金額列
    amount_column = 7  # H列
    subtotal = df_selected_details[amount_column].apply(extract_number).sum()
    tax = int(subtotal * 0.1)
    total = subtotal + tax
    
    # 7. テンプレートをベースに新しい請求書を作成 (テンプレートは通常のExcelとして読み込む)
    df_new_invoice = pd.read_excel(template_path, header=None)

    header_part = df_original.iloc[:detail_start_index]

    # 列数が異なる場合の対処：必要な列数分だけコピー
    template_cols = df_new_invoice.shape[1]
    original_cols = header_part.shape[1]

    # テンプレートの行数を元ファイルのヘッダー部分に合わせて調整
    if len(header_part) > len(df_new_invoice):
        # テンプレートの行数が足りない場合、行を追加
        for i in range(len(df_new_invoice), len(header_part)):
            df_new_invoice.loc[i] = [None] * template_cols

    # ヘッダー部分をコピー（列数を合わせて）
    for i in range(len(header_part)):
        for j in range(min(template_cols, original_cols)):
            df_new_invoice.iloc[i, j] = header_part.iloc[i, j]

    # 新しいテンプレート配置に基づく固定位置
    template_detail_start = 28  # 29行目から明細データ（0ベースで28）
    template_detail_end = 34   # 35行目に小計（0ベースで34）

    if template_detail_start is not None and template_detail_end is not None:
        # 明細部分をクリア
        for i in range(template_detail_start, template_detail_end):
            for j in range(df_new_invoice.shape[1]):
                df_new_invoice.iloc[i, j] = None

        # 選択された明細をコピー（列数を合わせて）
        for i, (idx, row) in enumerate(df_selected_details.iterrows()):
            if template_detail_start + i < template_detail_end:
                for j in range(min(template_cols, len(row))):
                    df_new_invoice.iloc[template_detail_start + i, j] = row.iloc[j]

    # 金額更新（新しいテンプレート配置に基づく固定位置）
    # G35: 小計 (列6, 行34)
    df_new_invoice.iloc[34, 7] = f"{subtotal:,}円"  # H35に金額

    # G36: 消費税(10%) (列6, 行35)
    df_new_invoice.iloc[35, 7] = f"{tax:,}円"       # H36に金額

    # G37: 合計 (列6, 行36)
    df_new_invoice.iloc[36, 7] = f"{total:,}円"     # H37に金額

    # E24: 金額（税込） (列4, 行23)
    df_new_invoice.iloc[23, 4] = f"{total:,}円"

    # フッター部分は元データをそのまま利用（元データから支払期限以降をコピー）
    # 元データで支払期限を探す
    footer_start_index = None
    for i in range(detail_end_index, df_original.shape[0]):
        value = df_original.iloc[i, 1]  # B列を確認
        if pd.notna(value) and isinstance(value, str) and '支払期限' in value:
            footer_start_index = i
            break

    if footer_start_index is not None:
        footer_part = df_original.iloc[footer_start_index:]
        template_footer_start_index = 40  # B41から支払い情報開始（0ベースで40）

        # テンプレートの行数を調整
        if template_footer_start_index + len(footer_part) > len(df_new_invoice):
            for i in range(len(df_new_invoice), template_footer_start_index + len(footer_part)):
                df_new_invoice.loc[i] = [None] * template_cols

        # フッター部分をコピー（列数を合わせて）
        for i in range(len(footer_part)):
            for j in range(min(template_cols, footer_part.shape[1])):
                df_new_invoice.iloc[template_footer_start_index + i, j] = footer_part.iloc[i, j]

    # 8. ファイルの保存 (出力は通常のExcelファイル)
    output_path = f"{output_filename_prefix}_{selected_date.strftime('%Y-%m-%d')}.xlsx"
    df_new_invoice.to_excel(output_path, index=False, header=False)
    print(f"新しい請求書を '{output_path}' として保存しました。")


def split_invoice_by_date_gui(original_invoice_path, template_path, output_filename_prefix, selected_date):
    """
    GUI用の請求書分割関数（特定の日付のみを処理）

    Args:
        original_invoice_path (str): 元となる請求書ファイルのパス
        template_path (str): テンプレートExcelファイルのパス
        output_filename_prefix (str): 出力するファイル名の接頭辞
        selected_date (date): 選択された日付

    Returns:
        str: 出力ファイルのパス
    """

    # 1. 元となる請求書の読み込み
    df_original = None
    encodings = ['utf-8', 'shift_jis', 'cp932', 'euc-jp']

    for encoding in encodings:
        try:
            dfs = pd.read_html(original_invoice_path, encoding=encoding)
            df_original = dfs[0]
            break
        except Exception as e:
            continue

    if df_original is None:
        raise Exception("すべてのエンコーディングで読み込みに失敗しました")

    # 2. 明細部分の特定と抽出
    detail_header_row = 27  # B28が'利用日'ヘッダー
    detail_start_index = 28  # 29行目から明細データ開始

    # '小計'を探す
    detail_end_index = None
    for i in range(detail_start_index, df_original.shape[0]):
        value = df_original.iloc[i, 1]  # B列を確認
        if pd.notna(value) and isinstance(value, str) and '小計' in value:
            detail_end_index = i
            break

    if detail_end_index is None:
        raise Exception("'小計'が見つかりません")

    df_details = df_original.iloc[detail_start_index:detail_end_index]

    # 3. 選択された利用日の明細をフィルタリング
    date_column = 1  # B列
    selected_details = []
    is_related_row = False

    for index, row in df_details.iterrows():
        date_str = row[date_column] if pd.notna(row[date_column]) else None
        current_date = None

        if isinstance(date_str, str) and '年' in date_str and '月' in date_str and '日' in date_str:
            try:
                clean_date_str = date_str.replace('年', '-').replace('月', '-').replace('日', '')
                current_date = pd.to_datetime(clean_date_str).date()
            except:
                pass

        if current_date == selected_date:
            is_related_row = True
            selected_details.append(row)
        elif pd.isna(row[date_column]) and is_related_row:
            selected_details.append(row)
        elif current_date is not None and current_date != selected_date:
            is_related_row = False

    if not selected_details:
        raise Exception(f"選択された日付 {selected_date} の明細が見つかりません")

    df_selected_details = pd.DataFrame(selected_details)

    # 4. 金額の再計算
    def extract_number(price_str):
        if isinstance(price_str, str):
            num_str = re.sub(r'[^\d]', '', price_str)
            return int(num_str) if num_str else 0
        elif isinstance(price_str, (int, float)):
            return int(price_str)
        return 0

    amount_column = 7  # H列
    subtotal = df_selected_details[amount_column].apply(extract_number).sum()
    tax = int(subtotal * 0.1)
    total = subtotal + tax

    # 5. テンプレートをベースに新しい請求書を作成
    df_new_invoice = pd.read_excel(template_path, header=None)

    header_part = df_original.iloc[:detail_start_index]

    # 列数の調整
    template_cols = df_new_invoice.shape[1]
    original_cols = header_part.shape[1]

    # テンプレートの行数調整
    if len(header_part) > len(df_new_invoice):
        for i in range(len(df_new_invoice), len(header_part)):
            df_new_invoice.loc[i] = [None] * template_cols

    # ヘッダー部分をコピー
    for i in range(len(header_part)):
        for j in range(min(template_cols, original_cols)):
            df_new_invoice.iloc[i, j] = header_part.iloc[i, j]

    # 明細部分の設定
    template_detail_start = 28  # 29行目から明細データ
    template_detail_end = 34   # 35行目に小計

    # 明細部分をクリア
    for i in range(template_detail_start, template_detail_end):
        for j in range(df_new_invoice.shape[1]):
            df_new_invoice.iloc[i, j] = None

    # 選択された明細をコピー
    for i, (idx, row) in enumerate(df_selected_details.iterrows()):
        if template_detail_start + i < template_detail_end:
            for j in range(min(template_cols, len(row))):
                df_new_invoice.iloc[template_detail_start + i, j] = row.iloc[j]

    # 金額更新
    df_new_invoice.iloc[34, 7] = f"{subtotal:,}円"  # H35に小計
    df_new_invoice.iloc[35, 7] = f"{tax:,}円"       # H36に消費税
    df_new_invoice.iloc[36, 7] = f"{total:,}円"     # H37に合計
    df_new_invoice.iloc[23, 3] = f"{total:,}円"     # D24に請求金額

    # フッター部分の処理
    footer_start_index = None
    for i in range(detail_end_index, df_original.shape[0]):
        value = df_original.iloc[i, 1]
        if pd.notna(value) and isinstance(value, str) and '支払期限' in value:
            footer_start_index = i
            break

    if footer_start_index is not None:
        footer_part = df_original.iloc[footer_start_index:]
        template_footer_start_index = 40  # B41から支払い情報開始

        # テンプレートの行数調整
        if template_footer_start_index + len(footer_part) > len(df_new_invoice):
            for i in range(len(df_new_invoice), template_footer_start_index + len(footer_part)):
                df_new_invoice.loc[i] = [None] * template_cols

        # フッター部分をコピー
        for i in range(len(footer_part)):
            for j in range(min(template_cols, footer_part.shape[1])):
                df_new_invoice.iloc[template_footer_start_index + i, j] = footer_part.iloc[i, j]

    # 6. ファイルの保存
    output_path = f"{output_filename_prefix}_{selected_date.strftime('%Y-%m-%d')}.xlsx"
    df_new_invoice.to_excel(output_path, index=False, header=False)

    return output_path


def split_invoice_by_date_gui_v2(original_invoice_path, template_path, output_filename_prefix, selected_date, output_format="excel"):
    """
    GUI v2用の請求書分割関数（Excel/PDF出力対応）

    Args:
        original_invoice_path (str): 元となる請求書ファイルのパス
        template_path (str): テンプレートExcelファイルのパス
        output_filename_prefix (str): 出力するファイル名の接頭辞
        selected_date (date): 選択された日付
        output_format (str): 出力形式 ("excel", "pdf", "both")

    Returns:
        str: 出力ファイルのパス
    """

    # 1. 元となる請求書の読み込み
    df_original = None
    encodings = ['utf-8', 'shift_jis', 'cp932', 'euc-jp']

    for encoding in encodings:
        try:
            dfs = pd.read_html(original_invoice_path, encoding=encoding)
            df_original = dfs[0]
            break
        except Exception as e:
            continue

    if df_original is None:
        raise Exception("すべてのエンコーディングで読み込みに失敗しました")

    # 2. 明細部分の特定と抽出
    detail_header_row = 27  # B28が'利用日'ヘッダー
    detail_start_index = 28  # 29行目から明細データ開始

    # '小計'を探す
    detail_end_index = None
    for i in range(detail_start_index, df_original.shape[0]):
        value = df_original.iloc[i, 1]  # B列を確認
        if pd.notna(value) and isinstance(value, str) and '小計' in value:
            detail_end_index = i
            break

    if detail_end_index is None:
        raise Exception("'小計'が見つかりません")

    df_details = df_original.iloc[detail_start_index:detail_end_index]

    # 3. 選択された利用日の明細をフィルタリング
    date_column = 1  # B列
    selected_details = []
    is_related_row = False

    for index, row in df_details.iterrows():
        date_str = row[date_column] if pd.notna(row[date_column]) else None
        current_date = None

        if isinstance(date_str, str) and '年' in date_str and '月' in date_str and '日' in date_str:
            try:
                clean_date_str = date_str.replace('年', '-').replace('月', '-').replace('日', '')
                current_date = pd.to_datetime(clean_date_str).date()
            except:
                pass

        if current_date == selected_date:
            is_related_row = True
            selected_details.append(row)
        elif pd.isna(row[date_column]) and is_related_row:
            selected_details.append(row)
        elif current_date is not None and current_date != selected_date:
            is_related_row = False

    if not selected_details:
        raise Exception(f"選択された日付 {selected_date} の明細が見つかりません")

    df_selected_details = pd.DataFrame(selected_details)

    # 4. 金額の再計算
    def extract_number(price_str):
        if isinstance(price_str, str):
            num_str = re.sub(r'[^\d]', '', price_str)
            return int(num_str) if num_str else 0
        elif isinstance(price_str, (int, float)):
            return int(price_str)
        return 0

    amount_column = 7  # H列
    subtotal = df_selected_details[amount_column].apply(extract_number).sum()
    tax = int(subtotal * 0.1)
    total = subtotal + tax

    # 5. テンプレートをベースに新しい請求書を作成
    df_new_invoice = pd.read_excel(template_path, header=None)

    header_part = df_original.iloc[:detail_start_index]

    # 列数の調整
    template_cols = df_new_invoice.shape[1]
    original_cols = header_part.shape[1]

    # テンプレートの行数調整
    if len(header_part) > len(df_new_invoice):
        for i in range(len(df_new_invoice), len(header_part)):
            df_new_invoice.loc[i] = [None] * template_cols

    # ヘッダー部分をコピー
    for i in range(len(header_part)):
        for j in range(min(template_cols, original_cols)):
            df_new_invoice.iloc[i, j] = header_part.iloc[i, j]

    # 明細部分の設定
    template_detail_start = 28  # 29行目から明細データ
    template_detail_end = 34   # 35行目に小計

    # 明細部分をクリア
    for i in range(template_detail_start, template_detail_end):
        for j in range(df_new_invoice.shape[1]):
            df_new_invoice.iloc[i, j] = None

    # 選択された明細をコピー
    for i, (idx, row) in enumerate(df_selected_details.iterrows()):
        if template_detail_start + i < template_detail_end:
            for j in range(min(template_cols, len(row))):
                df_new_invoice.iloc[template_detail_start + i, j] = row.iloc[j]

    # 金額更新
    df_new_invoice.iloc[34, 7] = f"{subtotal:,}円"  # H35に小計
    df_new_invoice.iloc[35, 7] = f"{tax:,}円"       # H36に消費税
    df_new_invoice.iloc[36, 7] = f"{total:,}円"     # H37に合計
    df_new_invoice.iloc[23, 3] = f"{total:,}円"     # D24に請求金額

    # フッター部分の処理
    footer_start_index = None
    for i in range(detail_end_index, df_original.shape[0]):
        value = df_original.iloc[i, 1]
        if pd.notna(value) and isinstance(value, str) and '支払期限' in value:
            footer_start_index = i
            break

    if footer_start_index is not None:
        footer_part = df_original.iloc[footer_start_index:]
        template_footer_start_index = 40  # B41から支払い情報開始

        # テンプレートの行数調整
        if template_footer_start_index + len(footer_part) > len(df_new_invoice):
            for i in range(len(df_new_invoice), template_footer_start_index + len(footer_part)):
                df_new_invoice.loc[i] = [None] * template_cols

        # フッター部分をコピー
        for i in range(len(footer_part)):
            for j in range(min(template_cols, footer_part.shape[1])):
                df_new_invoice.iloc[template_footer_start_index + i, j] = footer_part.iloc[i, j]

    # 6. ファイルの保存
    base_filename = f"{output_filename_prefix}_{selected_date.strftime('%Y-%m-%d')}"

    if output_format == "excel":
        output_path = f"{base_filename}.xlsx"
        df_new_invoice.to_excel(output_path, index=False, header=False)
        return output_path
    elif output_format == "pdf":
        # ExcelファイルをPDFに変換
        temp_excel = f"{base_filename}_temp.xlsx"
        output_path = f"{base_filename}.pdf"

        df_new_invoice.to_excel(temp_excel, index=False, header=False)
        excel_to_pdf(temp_excel, output_path)

        # 一時ファイルを削除
        try:
            os.remove(temp_excel)
        except:
            pass

        return output_path
    else:
        raise Exception(f"サポートされていない出力形式: {output_format}")


def excel_to_pdf(excel_path, pdf_path):
    """ExcelファイルをPDFに変換する"""
    try:
        import win32com.client

        # Excelアプリケーションを起動
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        # ワークブックを開く
        workbook = excel.Workbooks.Open(os.path.abspath(excel_path))

        # PDFとして保存
        workbook.ExportAsFixedFormat(0, os.path.abspath(pdf_path))

        # リソースを解放
        workbook.Close()
        excel.Quit()

    except ImportError:
        # win32comが利用できない場合はreportlabを使用
        excel_to_pdf_reportlab(excel_path, pdf_path)
    except Exception as e:
        # 何らかのエラーが発生した場合もreportlabを使用
        excel_to_pdf_reportlab(excel_path, pdf_path)


def excel_to_pdf_reportlab(excel_path, pdf_path):
    """reportlabを使用してExcelファイルをPDFに変換する"""
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont

    # 日本語フォントを登録
    try:
        pdfmetrics.registerFont(UnicodeCIDFont('HeiseiKakuGo-W5'))
        font_name = 'HeiseiKakuGo-W5'
    except:
        font_name = 'Helvetica'  # フォールバック

    # Excelファイルを読み込み
    df = pd.read_excel(excel_path, header=None)

    # PDFを作成
    c = canvas.Canvas(pdf_path, pagesize=A4)
    width, height = A4

    # タイトルを設定
    c.setTitle("請求書")

    # フォントとサイズを設定
    c.setFont(font_name, 10)

    # データを描画
    y_position = height - 50
    line_height = 15

    for index, row in df.iterrows():
        if y_position < 50:  # ページの下部に達した場合
            c.showPage()
            c.setFont(font_name, 10)
            y_position = height - 50

        x_position = 50
        for col_index, value in enumerate(row):
            if pd.notna(value) and str(value).strip():
                try:
                    c.drawString(x_position, y_position, str(value))
                except:
                    # 文字が描画できない場合はスキップ
                    pass
                x_position += 100
                if x_position > width - 50:
                    break

        y_position -= line_height

    # PDFを保存
    c.save()


# --- メイン実行部分 ---
if __name__ == "__main__":
    # GUIアプリケーションを起動
    try:
        import tkinter as tk
        from invoice_splitter_gui_v3 import InvoiceSplitterGUIV3

        print("請求書分割ツール GUI v3.0 を起動しています...")

        root = tk.Tk()
        app = InvoiceSplitterGUIV3(root)

        # アプリケーション終了時の処理
        def on_closing():
            root.quit()  # mainloopを終了
            root.destroy()  # ウィンドウを破棄

        root.protocol("WM_DELETE_WINDOW", on_closing)
        root.mainloop()

    except ImportError as e:
        print(f"GUIライブラリのインポートに失敗しました: {e}")
        print("コマンドライン版を実行します...")

        # フォールバック：コマンドライン版
        original_file = '請求書 (11).xls'
        template_file = '請求書テンプレート_新.xlsx'
        output_prefix = '分割後の請求書'

        split_invoice_by_date(original_file, template_file, output_prefix)

    except Exception as e:
        print(f"アプリケーションの起動に失敗しました: {e}")
        print("Enterキーを押して終了してください...")
        input()