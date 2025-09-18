import pandas as pd
import openpyxl
from openpyxl.utils.dataframe import dataframe_to_rows
import re
from datetime import datetime

def split_invoice_with_format_preservation(original_invoice_path, template_path, output_filename_prefix, selected_date, output_format="excel"):
    """
    書式を保持した請求書分割関数

    Args:
        original_invoice_path (str): 元となる請求書ファイルのパス
        template_path (str): テンプレートExcelファイルのパス
        output_filename_prefix (str): 出力するファイル名の接頭辞
        selected_date (date): 選択された日付
        output_format (str): 出力形式 ("excel", "pdf")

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
        # 24行目（i=23）のC24、D24、E24はスキップ（後で個別設定するため）
        for j in range(min(ws_template.max_column, header_part.shape[1])):
            if pd.notna(header_part.iloc[i, j]) and str(header_part.iloc[i, j]).strip():
                # 24行目のC24、D24、E24をスキップ
                if i == 23 and j in [2, 3, 4]:  # C24、D24、E24をスキップ
                    continue

                # セルの値のみを更新（書式は保持、結合セルの問題を回避）
                try:
                    cell = ws_template.cell(row=i+1, column=j+1)
                    # MergedCellの場合はスキップ
                    if cell.__class__.__name__ != 'MergedCell':
                        cell.value = header_part.iloc[i, j]
                except Exception:
                    # 何らかのエラーが発生した場合はスキップ
                    pass

    # 7. 明細部分をクリアして新しいデータを挿入
    template_detail_start = 29  # 29行目から明細データ（1ベース）
    template_detail_end = 35   # 35行目に小計（1ベース）

    # 明細部分をクリア（値のみ、書式は保持）
    for row in range(template_detail_start, template_detail_end):
        for col in range(1, ws_template.max_column + 1):
            try:
                cell = ws_template.cell(row=row, column=col)
                if cell.__class__.__name__ != 'MergedCell':
                    cell.value = None
            except Exception:
                pass

    # 選択された明細をコピー（値のみ、書式は保持）
    for i, (idx, row_data) in enumerate(df_selected_details.iterrows()):
        if template_detail_start + i < template_detail_end:
            for j in range(min(ws_template.max_column, len(row_data))):
                if pd.notna(row_data.iloc[j]) and str(row_data.iloc[j]).strip():
                    try:
                        cell = ws_template.cell(row=template_detail_start + i, column=j+1)
                        if cell.__class__.__name__ != 'MergedCell':
                            cell.value = row_data.iloc[j]
                    except Exception:
                        pass

    # 8. 金額更新（値のみ、書式は保持）
    try:
        cell = ws_template.cell(row=35, column=8)  # H35に小計
        if cell.__class__.__name__ != 'MergedCell':
            cell.value = f"{subtotal:,}円"
    except Exception:
        pass

    try:
        cell = ws_template.cell(row=36, column=8)  # H36に消費税
        if cell.__class__.__name__ != 'MergedCell':
            cell.value = f"{tax:,}円"
    except Exception:
        pass

    try:
        cell = ws_template.cell(row=37, column=8)  # H37に合計
        if cell.__class__.__name__ != 'MergedCell':
            cell.value = f"{total:,}円"
    except Exception:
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

    # D24に請求金額を設定
    try:
        cell = ws_template.cell(row=24, column=4)  # D24に請求金額
        if cell.__class__.__name__ != 'MergedCell':
            cell.value = f"{total:,}円"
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
        template_footer_start_row = 41  # B41から支払い情報開始（1ベース）

        # フッター部分をコピー（値のみ、書式は保持）
        for i in range(len(footer_part)):
            for j in range(min(ws_template.max_column, footer_part.shape[1])):
                if pd.notna(footer_part.iloc[i, j]) and str(footer_part.iloc[i, j]).strip():
                    try:
                        cell = ws_template.cell(row=template_footer_start_row + i, column=j+1)
                        if cell.__class__.__name__ != 'MergedCell':
                            cell.value = footer_part.iloc[i, j]
                    except Exception:
                        pass

    # 10. ファイルの保存
    base_filename = f"{output_filename_prefix}_{selected_date.strftime('%Y-%m-%d')}"

    if output_format == "excel":
        output_path = f"{base_filename}.xlsx"
        wb_template.save(output_path)
        return output_path
    elif output_format == "pdf":
        # 一旦Excelで保存してからPDFに変換
        temp_excel = f"{base_filename}_temp.xlsx"
        output_path = f"{base_filename}.pdf"

        wb_template.save(temp_excel)
        excel_to_pdf(temp_excel, output_path)

        # 一時ファイルを削除
        try:
            import os
            os.remove(temp_excel)
        except:
            pass

        return output_path
    else:
        raise Exception(f"サポートされていない出力形式: {output_format}")


def excel_to_pdf(excel_path, pdf_path):
    """ExcelファイルをPDFに変換する（簡易版）"""
    try:
        import win32com.client
        import os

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

    except Exception as e:
        # エラー時はreportlabでフォールバック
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