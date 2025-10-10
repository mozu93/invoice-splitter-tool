import pandas as pd
import openpyxl
from openpyxl.utils.dataframe import dataframe_to_rows
import re
import os
import time
from datetime import datetime

def split_invoice_with_format_preservation(original_invoice_path, template_path, output_filename_prefix, selected_date, output_format="excel", output_folder=""):
    """
    書式を保持した請求書分割関数

    Args:
        original_invoice_path (str): 元となる請求書ファイルのパス
        template_path (str): テンプレートExcelファイルのパス
        output_filename_prefix (str): 出力するファイル名の接頭辞
        selected_date (date): 選択された日付
        output_format (str): 出力形式 ("excel", "pdf")
        output_folder (str): 出力フォルダのパス（空文字列の場合は現在のディレクトリ）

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

    # 5. openpyxlを使用してテンプレートを読み込み（書式保持）
    wb_template = openpyxl.load_workbook(template_path)
    ws_template = wb_template.active

    # 6. ヘッダー部分のデータを更新（書式は保持）
    header_part = df_original.iloc[:detail_start_index]

    # ヘッダー部分を慎重にコピー（書式を保持しながら）
    for i in range(len(header_part)):
        # 21行目（i=20）のC21、D21と24行目（i=23）のC24、D24、E24はスキップ（後で個別設定するため）
        for j in range(min(ws_template.max_column, header_part.shape[1])):
            if pd.notna(header_part.iloc[i, j]) and str(header_part.iloc[i, j]).strip():
                # 21行目のC21、D21をスキップ
                if i == 20 and j in [2, 3]:  # C21、D21をスキップ
                    continue
                # 24行目のC24、D24、E24をスキップ
                if i == 23 and j in [2, 3, 4]:  # C24、D24、E24をスキップ
                    continue

                # セルの値のみを更新（書式は保持、結合セルの問題を回避）
                try:
                    cell = ws_template.cell(row=i+1, column=j+1)
                    # MergedCellの場合はスキップ
                    if cell.__class__.__name__ != 'MergedCell':
                        # H2（i=1, j=7）の場合は最初の利用日のddを末尾に追加
                        if i == 1 and j == 7:  # H2の場合
                            original_value = str(header_part.iloc[i, j])
                            day_suffix = f"_{selected_date.strftime('%d')}"
                            cell.value = original_value + day_suffix
                        else:
                            cell.value = header_part.iloc[i, j]
                except Exception:
                    # 何らかのエラーが発生した場合はスキップ
                    pass

    # 7. 明細部分をクリアして新しいデータを挿入
    template_detail_start = 29  # 29行目から明細データ（1ベース）
    base_detail_end = 35   # 元の35行目に小計（1ベース）

    # 明細データの行数を計算
    detail_count = len(df_selected_details)
    base_detail_rows = 6  # 元のテンプレートの明細行数（29-34行目）

    # 5行を超える場合は行を挿入
    if detail_count > base_detail_rows:
        rows_to_insert = detail_count - base_detail_rows
        # 35行目の前に必要な行数を挿入
        for _ in range(rows_to_insert):
            ws_template.insert_rows(base_detail_end)

        # 追加された行に罫線とフォーマットをコピー
        import copy
        # 34行目（明細の最後の行）のフォーマットを参照
        reference_row = 34
        for insert_row in range(base_detail_end, base_detail_end + rows_to_insert):
            for col in range(2, 9):  # B列からH列まで (2-8)
                try:
                    ref_cell = ws_template.cell(row=reference_row, column=col)
                    new_cell = ws_template.cell(row=insert_row, column=col)

                    # 全ての書式を完全にコピー
                    new_cell.border = copy.copy(ref_cell.border)
                    new_cell.font = copy.copy(ref_cell.font)
                    new_cell.fill = copy.copy(ref_cell.fill)
                    new_cell.alignment = copy.copy(ref_cell.alignment)
                    new_cell.number_format = ref_cell.number_format
                    new_cell.protection = copy.copy(ref_cell.protection)

                except Exception as e:
                    print(f"フォーマットコピーエラー: {e}")
                    pass

    # 新しい小計行位置を計算
    new_detail_end = template_detail_start + detail_count

    # 明細部分をクリア（値のみ、書式は保持）
    for row in range(template_detail_start, new_detail_end):
        for col in range(1, ws_template.max_column + 1):
            try:
                cell = ws_template.cell(row=row, column=col)
                if cell.__class__.__name__ != 'MergedCell':
                    cell.value = None
            except Exception:
                pass

    # 選択された明細をコピー（値のみ、書式は保持）
    for i, (idx, row_data) in enumerate(df_selected_details.iterrows()):
        for j in range(min(ws_template.max_column, len(row_data))):
            if pd.notna(row_data.iloc[j]) and str(row_data.iloc[j]).strip():
                try:
                    cell = ws_template.cell(row=template_detail_start + i, column=j+1)
                    if cell.__class__.__name__ != 'MergedCell':
                        cell.value = row_data.iloc[j]
                except Exception:
                    pass

    # 8. 金額更新（動的な位置に）
    subtotal_row = new_detail_end
    tax_row = subtotal_row + 1
    total_row = tax_row + 1

    # 小計行の設定（B列にラベル、H列に金額、B-H列に罫線）
    try:
        # B列に「小計」ラベル
        cell_b = ws_template.cell(row=subtotal_row, column=2)
        if cell_b.__class__.__name__ != 'MergedCell':
            cell_b.value = "小計"

        # H列に小計金額
        cell_h = ws_template.cell(row=subtotal_row, column=8)
        if cell_h.__class__.__name__ != 'MergedCell':
            cell_h.value = f"{subtotal:,}円"

        # B-H列に罫線を適用（34行目の書式を参照）
        reference_row = 34
        for col in range(2, 9):  # B列からH列まで (2-8)
            ref_cell = ws_template.cell(row=reference_row, column=col)
            target_cell = ws_template.cell(row=subtotal_row, column=col)
            target_cell.border = copy.copy(ref_cell.border)
            if col not in [2, 8]:  # B列とH列以外は書式もコピー
                target_cell.font = copy.copy(ref_cell.font)
                target_cell.fill = copy.copy(ref_cell.fill)
                target_cell.alignment = copy.copy(ref_cell.alignment)
    except Exception as e:
        print(f"小計行設定エラー: {e}")
        pass

    # 消費税行の設定（B列にラベル、H列に金額、B-H列に罫線）
    try:
        # B列に「消費税（10%）」ラベル
        cell_b = ws_template.cell(row=tax_row, column=2)
        if cell_b.__class__.__name__ != 'MergedCell':
            cell_b.value = "消費税（10%）"

        # H列に消費税金額
        cell_h = ws_template.cell(row=tax_row, column=8)
        if cell_h.__class__.__name__ != 'MergedCell':
            cell_h.value = f"{tax:,}円"

        # B-H列に罫線を適用
        for col in range(2, 9):
            ref_cell = ws_template.cell(row=reference_row, column=col)
            target_cell = ws_template.cell(row=tax_row, column=col)
            target_cell.border = copy.copy(ref_cell.border)
            if col not in [2, 8]:
                target_cell.font = copy.copy(ref_cell.font)
                target_cell.fill = copy.copy(ref_cell.fill)
                target_cell.alignment = copy.copy(ref_cell.alignment)
    except Exception as e:
        print(f"消費税行設定エラー: {e}")
        pass

    # 合計行の設定（B列にラベル、H列に金額、B-H列に罫線）
    try:
        # B列に「合計」ラベル
        cell_b = ws_template.cell(row=total_row, column=2)
        if cell_b.__class__.__name__ != 'MergedCell':
            cell_b.value = "合計"

        # H列に合計金額
        cell_h = ws_template.cell(row=total_row, column=8)
        if cell_h.__class__.__name__ != 'MergedCell':
            cell_h.value = f"{total:,}円"

        # B-H列に罫線を適用
        for col in range(2, 9):
            ref_cell = ws_template.cell(row=reference_row, column=col)
            target_cell = ws_template.cell(row=total_row, column=col)
            target_cell.border = copy.copy(ref_cell.border)
            if col not in [2, 8]:
                target_cell.font = copy.copy(ref_cell.font)
                target_cell.fill = copy.copy(ref_cell.fill)
                target_cell.alignment = copy.copy(ref_cell.alignment)
    except Exception as e:
        print(f"合計行設定エラー: {e}")
        pass

    # C24に元請求書のD24データ（請求等文言）を設定
    try:
        # 元請求書のD24データを取得
        request_text = df_original.iloc[23, 3]  # D24（0ベースで23行目、3列目）
        if pd.notna(request_text) and str(request_text).strip():
            cell = ws_template.cell(row=24, column=3)  # C24に設定
            if cell.__class__.__name__ != 'MergedCell':
                cell.value = request_text
    except Exception:
        pass

    # E24に(税込)を設定
    try:
        cell = ws_template.cell(row=24, column=5)  # E24に(税込)
        if cell.__class__.__name__ != 'MergedCell':
            cell.value = "(税込)"
    except Exception:
        pass

    # 9. フッター部分の処理
    footer_start_index = None
    for i in range(detail_end_index, df_original.shape[0]):
        value = df_original.iloc[i, 1]
        if pd.notna(value) and isinstance(value, str) and '支払期限' in value:
            footer_start_index = i
            break

    if footer_start_index is not None:
        footer_part = df_original.iloc[footer_start_index:]
        # フッター開始位置を動的に計算（合計行の4行後）
        template_footer_start_row = total_row + 4

        # フッター部分をコピー（値のみ、書式は保持）
        for i in range(len(footer_part)):
            for j in range(min(ws_template.max_column, footer_part.shape[1])):
                if pd.notna(footer_part.iloc[i, j]) and str(footer_part.iloc[i, j]).strip():
                    try:
                        cell = ws_template.cell(row=template_footer_start_row + i, column=j+1)
                        if cell.__class__.__name__ != 'MergedCell':
                            # 支払期限は計算値を使用せず、元データをそのままコピー
                            cell.value = footer_part.iloc[i, j]
                    except Exception:
                        pass

    # C列の支払期限位置に計算された支払期限を直接設定
    try:
        from datetime import timedelta
        payment_deadline = selected_date - timedelta(days=1)
        # 曜日も含めた形式で表示
        weekdays = ['月', '火', '水', '木', '金', '土', '日']
        weekday = weekdays[payment_deadline.weekday()]
        # 動的な位置に設定（合計行の4行後のC列）
        payment_deadline_row = total_row + 4
        cell = ws_template.cell(row=payment_deadline_row, column=3)
        if cell.__class__.__name__ != 'MergedCell':
            cell.value = f"{payment_deadline.strftime('%Y年%m月%d日')}({weekday})"
    except Exception:
        pass

    # 10. ファイルの保存

    # ファイル名用のデータを抽出
    def clean_for_filename(text):
        """ファイル名に使用できない文字を除去"""
        if pd.isna(text):
            return ""
        text = str(text).strip()
        # ファイル名に使用できない文字を除去
        text = re.sub(r'[<>:"/\\|?*\s\u3000]', '', text)
        return text

    # タイトルの抽出 (C5-E5) - 重複を除去
    title_parts = []
    seen_titles = set()
    for col in [2, 3, 4]:  # C, D, E列 (0ベース)
        if col < df_original.shape[1]:
            value = df_original.iloc[4, col]  # 5行目 (0ベース)
            if pd.notna(value) and str(value).strip():
                clean_value = clean_for_filename(value)
                if clean_value and clean_value not in seen_titles:
                    title_parts.append(clean_value)
                    seen_titles.add(clean_value)
    title = ''.join(title_parts) if title_parts else "請求書"

    # 事業所名の抽出 (B7)
    business_name = ""
    if df_original.shape[0] > 6:  # 7行目が存在するか
        business_value = df_original.iloc[6, 1]  # B7 (0ベース)
        business_name = clean_for_filename(business_value)

    # 日付文字列の抽出 (作成日 - 今日の日付)
    today = datetime.now().date()
    date_str_from_invoice = today.strftime('%Y%m%d')

    # D24に請求金額を設定（先に実行）
    try:
        cell = ws_template.cell(row=24, column=4)  # D24に請求金額
        if cell.__class__.__name__ != 'MergedCell':
            cell.value = f"{total:,}円"
    except Exception:
        pass

    # 合計金額文字列の抽出 (テンプレートのD24から)
    total_str_from_invoice = ""
    try:
        cell = ws_template.cell(row=24, column=4)  # D24から取得
        if cell.value:
            total_str_from_invoice = clean_for_filename(str(cell.value))
    except Exception:
        pass

    # 合計金額が取得できない場合は計算値を使用
    if not total_str_from_invoice:
        total_str_from_invoice = f"{total}円"

    # ファイル名を生成: 日付_タイトル_事業所名_合計金額
    filename_parts = [date_str_from_invoice]
    if title:
        filename_parts.append(title)
    if business_name:
        filename_parts.append(business_name)
    filename_parts.append(total_str_from_invoice)

    base_filename = "_".join(filename_parts)

    # 出力フォルダが指定されている場合はパスを結合
    if output_folder:
        base_filepath = os.path.join(output_folder, base_filename)
    else:
        base_filepath = base_filename

    if output_format == "excel":
        output_path = f"{base_filepath}.xlsx"

        try:
            wb_template.save(output_path)
        except PermissionError:
            # タイムスタンプを追加してリトライ
            timestamp = int(time.time())
            output_path = f"{base_filepath}_{timestamp}.xlsx"
            wb_template.save(output_path)

        return output_path
    elif output_format == "pdf":
        # 一旦Excelで保存してからPDFに変換
        temp_excel = f"{base_filepath}_temp.xlsx"
        output_path = f"{base_filepath}.pdf"

        wb_template.save(temp_excel)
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
    """ExcelファイルをPDFに変換する（タイムアウト付き）"""
    try:
        import win32com.client
        import os
        import time
        import threading

        success = [False]  # スレッド間で結果を共有
        error_msg = [None]

        def convert_with_excel():
            try:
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

                success[0] = True

            except Exception as e:
                error_msg[0] = str(e)

        # 変換をスレッドで実行
        convert_thread = threading.Thread(target=convert_with_excel)
        convert_thread.daemon = True
        convert_thread.start()

        # 30秒でタイムアウト
        convert_thread.join(timeout=30)

        if convert_thread.is_alive():
            # タイムアウトした場合、reportlabにフォールバック
            print("Excel PDF変換がタイムアウトしました。reportlabを使用します。")
            excel_to_pdf_reportlab(excel_path, pdf_path)
        elif not success[0]:
            # エラーが発生した場合、reportlabにフォールバック
            print(f"Excel PDF変換でエラー: {error_msg[0]}。reportlabを使用します。")
            excel_to_pdf_reportlab(excel_path, pdf_path)

    except Exception as e:
        # 全体的なエラー時はreportlabでフォールバック
        print(f"PDF変換でエラー: {e}。reportlabを使用します。")
        excel_to_pdf_reportlab(excel_path, pdf_path)


def excel_to_pdf_reportlab(excel_path, pdf_path):
    """reportlabを使用したPDF変換（フォールバック）"""
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont

    try:
        pdfmetrics.registerFont(UnicodeCIDFont('HeiseiKakuGo-W5'))
        font_name = 'HeiseiKakuGo-W5'
    except:
        font_name = 'Helvetica'

    df = pd.read_excel(excel_path, header=None)

    c = canvas.Canvas(pdf_path, pagesize=A4)
    width, height = A4
    c.setTitle("請求書")
    c.setFont(font_name, 10)

    y_position = height - 50
    line_height = 15

    for index, row in df.iterrows():
        if y_position < 50:
            c.showPage()
            c.setFont(font_name, 10)
            y_position = height - 50

        x_position = 50
        for col_index, value in enumerate(row):
            if pd.notna(value) and str(value).strip():
                try:
                    c.drawString(x_position, y_position, str(value))
                except:
                    pass
                x_position += 100
                if x_position > width - 50:
                    break

        y_position -= line_height

    c.save()


# テスト用の関数
if __name__ == "__main__":
    # テスト実行
    from datetime import date
    try:
        result = split_invoice_with_format_preservation(
            "請求書 (11).xls",
            "請求書テンプレート_修正版.xlsx",
            "書式保持_修正版テスト",
            date(2025, 9, 19),
            "excel"
        )
        print(f"書式保持テスト完了: {result}")
    except Exception as e:
        print(f"テストエラー: {e}")