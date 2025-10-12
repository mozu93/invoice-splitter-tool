import pandas as pd
import openpyxl
from openpyxl.utils.dataframe import dataframe_to_rows
import re
import os
import time
from datetime import datetime
import copy

# 共通モジュールのインポート
from invoice_config import (
    FILE_ENCODINGS,
    DETAIL_SECTION_HEADER,
    DATE_COLUMN_INDEX,
    AMOUNT_COLUMN_INDEX,
    DEFAULT_LAYOUT,
    TAX_RATE,
    PDF_CONVERSION_TIMEOUT,
    EXCEL_COM_RETRY_COUNT,
    EXCEL_COM_RETRY_DELAY,
    sanitize_filename,
    validate_template_file,
    validate_invoice_file,
    get_output_path
)
from invoice_logger import get_logger, log_exception

# ロガーの取得
logger = get_logger(__name__)

def split_invoice_with_format_preservation(original_invoice_path, template_path, output_filename_prefix,
selected_date, output_format="excel", output_folder=""):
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

    Raises:
        FileNotFoundError: ファイルが見つからない場合
        ValueError: データ形式が不正な場合
        Exception: その他のエラー
    """

    try:
        logger.info(f"請求書処理開始: {original_invoice_path}, 日付: {selected_date}")

        # ファイル存在チェック
        validate_invoice_file(original_invoice_path)
        validate_template_file(template_path)

        if output_folder and not os.path.exists(output_folder):
            raise FileNotFoundError(f"出力フォルダが見つかりません: {output_folder}")

        # 1. 元となる請求書の読み込み
        df_original = None
        last_error = None

        for encoding in FILE_ENCODINGS:
            try:
                logger.debug(f"エンコーディング試行: {encoding}")
                dfs = pd.read_html(original_invoice_path, encoding=encoding)
                if not dfs:
                    continue
                df_original = dfs[0]
                logger.info(f"ファイル読み込み成功: {encoding}")
                break
            except Exception as e:
                last_error = e
                logger.debug(f"{encoding}での読み込み失敗: {e}")
                continue

        if df_original is None:
            error_msg = f"請求書ファイルの読み込みに失敗しました。ファイル形式を確認してください。"
            logger.error(error_msg, exc_info=True)
            raise ValueError(f"{error_msg}\n最後のエラー: {last_error}")

        # 2. 明細部分の特定と抽出
        try:
            detail_header_row = df_original[df_original.apply(lambda row: row.astype(str).str.contains('使用料金明細').any(), axis=1)].index[0]
            detail_start_index = detail_header_row + 2
        except IndexError:
            raise ValueError("'使用料金明細'のヘッダーが見つかりませんでした。")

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
        logger.debug(f"明細行数: {len(df_details)}")

        # 3. 選択された利用日の明細をフィルタリング
        selected_details = []
        is_related_row = False

        for index, row in df_details.iterrows():
            date_str = row[DATE_COLUMN_INDEX] if pd.notna(row[DATE_COLUMN_INDEX]) else None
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
            elif pd.isna(row[DATE_COLUMN_INDEX]) and is_related_row:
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

        subtotal = df_selected_details[AMOUNT_COLUMN_INDEX].apply(extract_number).sum()
        tax = int(subtotal * TAX_RATE)
        total = subtotal + tax
        logger.info(f"金額計算: 小計={subtotal:,}円, 消費税={tax:,}円, 合計={total:,}円")

        # 5. openpyxlを使用してテンプレートを読み込み（書式保持）
        wb_template = openpyxl.load_workbook(template_path)
        ws_template = wb_template.active

        # 6. ヘッダー部分のデータを更新（書式は保持）
        header_part = df_original.iloc[:detail_start_index]

        # ヘッダー部分を慎重にコピー（書式を保持しながら）
        for i in range(len(header_part)):
            for j in range(min(ws_template.max_column, header_part.shape[1])):
                if pd.notna(header_part.iloc[i, j]) and str(header_part.iloc[i, j]).strip():
                    if i == 20 and j in [2, 3]:
                        continue
                    if i == 23 and j in [2, 3, 4]:
                        continue
                    try:
                        cell = ws_template.cell(row=i+1, column=j+1)
                        if cell.__class__.__name__ != 'MergedCell':
                            if i == 1 and j == 7:
                                original_value = str(header_part.iloc[i, j])
                                day_suffix = f"_{selected_date.strftime('%d')}"
                                cell.value = original_value + day_suffix
                            else:
                                cell.value = header_part.iloc[i, j]
                    except Exception:
                        pass

        # 7. 明細部分をクリアして新しいデータを挿入
        detail_count = len(df_selected_details)
        layout = DEFAULT_LAYOUT

        if detail_count > layout.base_detail_rows:
            rows_to_insert = detail_count - layout.base_detail_rows
            logger.debug(f"明細行を{rows_to_insert}行挿入します")
            for _ in range(rows_to_insert):
                ws_template.insert_rows(layout.subtotal_row)

            reference_row = layout.detail_end_row
            for insert_row in range(layout.subtotal_row, layout.subtotal_row + rows_to_insert):
                for col in range(2, 9):
                    try:
                        ref_cell = ws_template.cell(row=reference_row, column=col)
                        new_cell = ws_template.cell(row=insert_row, column=col)
                        new_cell.border = copy.copy(ref_cell.border)
                        new_cell.font = copy.copy(ref_cell.font)
                        new_cell.fill = copy.copy(ref_cell.fill)
                        new_cell.alignment = copy.copy(ref_cell.alignment)
                        new_cell.number_format = ref_cell.number_format
                        new_cell.protection = copy.copy(ref_cell.protection)
                    except Exception as e:
                        logger.warning(f"行{insert_row}列{col}のフォーマットコピーエラー: {e}")

        new_detail_end = layout.detail_start_row + detail_count

        # 明細エリアのクリア
        for row in range(layout.detail_start_row, new_detail_end):
            for col in range(1, ws_template.max_column + 1):
                try:
                    cell = ws_template.cell(row=row, column=col)
                    if cell.__class__.__name__ != 'MergedCell':
                        cell.value = None
                except Exception as e:
                    logger.warning(f"セルクリアエラー(行{row}列{col}): {e}")

        # 明細データの挿入
        logger.debug("明細データを挿入しています")
        for i, (idx, row_data) in enumerate(df_selected_details.iterrows()):
            for j in range(min(ws_template.max_column, len(row_data))):
                if pd.notna(row_data.iloc[j]) and str(row_data.iloc[j]).strip():
                    try:
                        cell = ws_template.cell(row=layout.detail_start_row + i, column=j+1)
                        if cell.__class__.__name__ != 'MergedCell':
                            cell.value = row_data.iloc[j]
                    except Exception as e:
                        logger.warning(f"データ挿入エラー(行{i}列{j}): {e}")

        # 8. 金額更新（動的な位置に）
        if detail_count <= layout.base_detail_rows:
            subtotal_row = layout.subtotal_row
        else:
            subtotal_row = new_detail_end

        tax_row = subtotal_row + 1
        total_row = tax_row + 1
        logger.debug(f"小計行={subtotal_row}, 消費税行={tax_row}, 合計行={total_row}")

        reference_row = layout.detail_end_row

        try:
            cell_b = ws_template.cell(row=subtotal_row, column=2)
            if cell_b.__class__.__name__ != 'MergedCell':
                cell_b.value = "小計"
            cell_h = ws_template.cell(row=subtotal_row, column=8)
            if cell_h.__class__.__name__ != 'MergedCell':
                cell_h.value = f"{subtotal:,}円"
            for col in range(2, 9):
                ref_cell = ws_template.cell(row=reference_row, column=col)
                target_cell = ws_template.cell(row=subtotal_row, column=col)
                target_cell.border = copy.copy(ref_cell.border)
                if col not in [2, 8]:
                    target_cell.font = copy.copy(ref_cell.font)
                    target_cell.fill = copy.copy(ref_cell.fill)
                    target_cell.alignment = copy.copy(ref_cell.alignment)
        except Exception as e:
            logger.error(f"小計行設定エラー: {e}", exc_info=True)
            raise

        try:
            cell_b = ws_template.cell(row=tax_row, column=2)
            if cell_b.__class__.__name__ != 'MergedCell':
                cell_b.value = f"消費税（{int(TAX_RATE * 100)}%）"
            cell_h = ws_template.cell(row=tax_row, column=8)
            if cell_h.__class__.__name__ != 'MergedCell':
                cell_h.value = f"{tax:,}円"
            for col in range(2, 9):
                ref_cell = ws_template.cell(row=reference_row, column=col)
                target_cell = ws_template.cell(row=tax_row, column=col)
                target_cell.border = copy.copy(ref_cell.border)
                if col not in [2, 8]:
                    target_cell.font = copy.copy(ref_cell.font)
                    target_cell.fill = copy.copy(ref_cell.fill)
                    target_cell.alignment = copy.copy(ref_cell.alignment)
        except Exception as e:
            logger.error(f"消費税行設定エラー: {e}", exc_info=True)
            raise

        try:
            cell_b = ws_template.cell(row=total_row, column=2)
            if cell_b.__class__.__name__ != 'MergedCell':
                cell_b.value = "合計"
            cell_h = ws_template.cell(row=total_row, column=8)
            if cell_h.__class__.__name__ != 'MergedCell':
                cell_h.value = f"{total:,}円"
            for col in range(2, 9):
                ref_cell = ws_template.cell(row=reference_row, column=col)
                target_cell = ws_template.cell(row=total_row, column=col)
                target_cell.border = copy.copy(ref_cell.border)
                if col not in [2, 8]:
                    target_cell.font = copy.copy(ref_cell.font)
                    target_cell.fill = copy.copy(ref_cell.fill)
                    target_cell.alignment = copy.copy(ref_cell.alignment)
        except Exception as e:
            logger.error(f"合計行設定エラー: {e}", exc_info=True)
            raise

        try:
            request_text = df_original.iloc[23, 3]
            if pd.notna(request_text) and str(request_text).strip():
                cell = ws_template.cell(row=24, column=3)
                if cell.__class__.__name__ != 'MergedCell':
                    cell.value = request_text
        except Exception as e:
            logger.warning(f"請求テキスト設定エラー: {e}")

        try:
            cell = ws_template.cell(row=24, column=5)
            if cell.__class__.__name__ != 'MergedCell':
                cell.value = "(税込)"
        except Exception as e:
            logger.warning(f"税込表示設定エラー: {e}")

        # 9. フッター部分の処理
        footer_start_index = None
        for i in range(detail_end_index, df_original.shape[0]):
            value = df_original.iloc[i, 1]
            if pd.notna(value) and isinstance(value, str) and '支払期限' in value:
                footer_start_index = i
                break

        if footer_start_index is not None:
            footer_part = df_original.iloc[footer_start_index:]
            template_footer_start_row = total_row + 4
            for i in range(len(footer_part)):
                for j in range(min(ws_template.max_column, footer_part.shape[1])):
                    if pd.notna(footer_part.iloc[i, j]) and str(footer_part.iloc[i, j]).strip():
                        try:
                            cell = ws_template.cell(row=template_footer_start_row + i, column=j+1)
                            if cell.__class__.__name__ != 'MergedCell':
                                cell.value = footer_part.iloc[i, j]
                        except Exception as e:
                            logger.warning(f"フッター挿入エラー(行{i}列{j}): {e}")

        try:
            from datetime import timedelta
            payment_deadline = selected_date - timedelta(days=1)
            weekdays = ['月', '火', '水', '木', '金', '土', '日']
            weekday = weekdays[payment_deadline.weekday()]
            payment_deadline_row = total_row + 4
            cell = ws_template.cell(row=payment_deadline_row, column=3)
            if cell.__class__.__name__ != 'MergedCell':
                cell.value = f"{payment_deadline.strftime('%Y年%m月%d日')}({weekday})"
            logger.debug(f"支払期限設定: {payment_deadline}")
        except Exception as e:
            logger.warning(f"支払期限設定エラー: {e}")

        # 10. ファイルの保存
        def clean_for_filename(text):
            if pd.isna(text):
                return ""
            text = str(text).strip()
            text = re.sub(r'[<>:"/\\|?*\s\u3000]', '', text)
            return text

        title_parts = []
        seen_titles = set()
        for col in [2, 3, 4]:
            if col < df_original.shape[1]:
                value = df_original.iloc[4, col]
                if pd.notna(value) and str(value).strip():
                    clean_value = clean_for_filename(value)
                    if clean_value and clean_value not in seen_titles:
                        title_parts.append(clean_value)
                        seen_titles.add(clean_value)
        title = ''.join(title_parts) if title_parts else "請求書"

        business_name = ""
        if df_original.shape[0] > 6:
            business_value = df_original.iloc[6, 1]
            business_name = clean_for_filename(business_value)

        today = datetime.now().date()
        date_str_from_invoice = today.strftime('%Y%m%d')

        try:
            cell = ws_template.cell(row=24, column=4)
            if cell.__class__.__name__ != 'MergedCell':
                cell.value = f"{total:,}円"
        except Exception as e:
            logger.warning(f"合計金額セル設定エラー: {e}")

        total_str_from_invoice = ""
        try:
            cell = ws_template.cell(row=24, column=4)
            if cell.value:
                total_str_from_invoice = clean_for_filename(str(cell.value))
        except Exception as e:
            logger.warning(f"合計金額取得エラー: {e}")

        if not total_str_from_invoice:
            total_str_from_invoice = f"{total}円"

        filename_parts = [date_str_from_invoice]
        if title:
            filename_parts.append(title)
        if business_name:
            filename_parts.append(business_name)
        filename_parts.append(total_str_from_invoice)

        base_filename = sanitize_filename("_".join(filename_parts))
        output_path = get_output_path(output_folder, base_filename)

        if output_format == "excel":
            output_path = f"{output_path}.xlsx"
            try:
                wb_template.save(output_path)
                logger.info(f"Excel作成完了: {output_path}")
            except PermissionError:
                timestamp = int(time.time())
                output_path = f"{output_path}_{timestamp}.xlsx"
                wb_template.save(output_path)
                logger.warning(f"ファイル上書きできないためタイムスタンプ追加: {output_path}")
            return output_path
        elif output_format == "pdf":
            temp_excel = f"{output_path}_temp.xlsx"
            output_path = f"{output_path}.pdf"
            wb_template.save(temp_excel)
            logger.debug(f"一時Excelファイル作成: {temp_excel}")
            excel_to_pdf(temp_excel, output_path)
            try:
                os.remove(temp_excel)
                logger.debug(f"一時ファイル削除: {temp_excel}")
            except Exception as e:
                logger.warning(f"一時ファイル削除失敗: {e}")
            return output_path
        else:
            raise ValueError(f"サポートされていない出力形式: {output_format}")
    except Exception as e:
        raise Exception(f"請求書の処理中にエラーが発生しました: {str(e)}") from e


def excel_to_pdf(excel_path, pdf_path):
    """
    ExcelファイルをそのままPDFに変換する

    Excelのネイティブ機能を使用して完全な書式保持でPDF化
    subprocess経由でPowerShellスクリプトを実行（Python 3.13互換）
    """
    logger.info(f"PDF変換開始: {excel_path} -> {pdf_path}")
    abs_excel_path = os.path.abspath(excel_path)
    abs_pdf_path = os.path.abspath(pdf_path)

    # PowerShellスクリプトを使用してExcel→PDF変換
    # これはCOMスレッド問題を回避する最も確実な方法
    powershell_script = f'''
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {{
    $workbook = $excel.Workbooks.Open("{abs_excel_path}")
    $workbook.ExportAsFixedFormat(
        [Microsoft.Office.Interop.Excel.XlFixedFormatType]::xlTypePDF,
        "{abs_pdf_path}",
        [Microsoft.Office.Interop.Excel.XlFixedFormatQuality]::xlQualityStandard,
        $true,
        $false,
        [Type]::Missing,
        [Type]::Missing,
        $false
    )
    $workbook.Close($false)
    Write-Output "SUCCESS"
}} catch {{
    Write-Error $_.Exception.Message
    exit 1
}} finally {{
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}}
'''

    # リトライロジック
    for attempt in range(1, EXCEL_COM_RETRY_COUNT + 1):
        try:
            logger.debug(f"PDF変換試行 {attempt}/{EXCEL_COM_RETRY_COUNT}")

            import subprocess

            # PowerShellでスクリプトを実行
            process = subprocess.Popen(
                ['powershell', '-NoProfile', '-NonInteractive', '-Command', powershell_script],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0
            )

            # タイムアウト付きで実行
            try:
                stdout, stderr = process.communicate(timeout=PDF_CONVERSION_TIMEOUT)

                if process.returncode == 0 and "SUCCESS" in stdout:
                    logger.info(f"PDF変換成功: {abs_pdf_path}")
                    return
                else:
                    error_msg = stderr.strip() if stderr else "Unknown error"
                    raise Exception(f"PowerShell実行エラー: {error_msg}")

            except subprocess.TimeoutExpired:
                process.kill()
                logger.warning(f"PDF変換がタイムアウトしました({PDF_CONVERSION_TIMEOUT}秒)")
                raise TimeoutError(f"PDF変換が{PDF_CONVERSION_TIMEOUT}秒でタイムアウトしました")

        except Exception as e:
            if attempt < EXCEL_COM_RETRY_COUNT:
                logger.warning(f"PDF変換失敗 (試行{attempt}/{EXCEL_COM_RETRY_COUNT}): {e}")
                logger.info(f"{EXCEL_COM_RETRY_DELAY}秒待機してリトライします")
                time.sleep(EXCEL_COM_RETRY_DELAY)
            else:
                logger.error(f"PDF変換が全て失敗しました: {e}", exc_info=True)
                raise Exception(
                    f"PDF変換に失敗しました ({EXCEL_COM_RETRY_COUNT}回試行)。\n"
                    f"Microsoft Excelがインストールされているか確認してください。\n"
                    f"詳細: {e}"
                ) from e

def excel_to_pdf_with_formatting_backup(excel_path, pdf_path):
    """
    openpyxlで読み込んだExcelファイルを書式を保持してPDFに変換
    罫線、フォント、セル結合などの書式情報を可能な限り保持
    Excelの実際の列幅と行高を使用してレイアウトを再現
    """
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    from reportlab.lib import colors
    from reportlab.lib.units import mm

    try:
        # 日本語フォントを登録
        pdfmetrics.registerFont(UnicodeCIDFont('HeiseiKakuGo-W5'))
        font_name = 'HeiseiKakuGo-W5'
    except:
        font_name = 'Helvetica'

    # openpyxlでExcelファイルを読み込み（書式情報付き）
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    # PDF作成
    c = canvas.Canvas(pdf_path, pagesize=A4)
    page_width, page_height = A4
    c.setTitle("請求書")

    # Excel列幅をポイントに変換（Excel列幅 * 7 ≈ ポイント）
    def get_col_width(col_idx):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        excel_width = ws.column_dimensions[col_letter].width
        if excel_width:
            return excel_width * 7  # Excel単位からポイントへの近似変換
        return 60  # デフォルト幅

    # Excel行高をポイントに変換
    def get_row_height(row_idx):
        excel_height = ws.row_dimensions[row_idx].height
        if excel_height:
            return excel_height * 1.33  # Excel単位からポイントへの近似変換
        return 15  # デフォルト高さ

    # 開始位置（上部マージンと左側マージン）
    start_x = 30
    start_y = page_height - 30

    # セル結合の情報を取得
    merged_cells = {}
    for merged_range in ws.merged_cells.ranges:
        min_row, min_col = merged_range.min_row, merged_range.min_col
        max_row, max_col = merged_range.max_row, merged_range.max_col
        for row in range(min_row, max_row + 1):
            for col in range(min_col, max_col + 1):
                merged_cells[(row, col)] = (min_row, min_col, max_row, max_col)

    # 処理済みのセルを追跡（結合セルの重複描画を防ぐ）
    processed_cells = set()

    # 各行の累積Y座標を計算
    row_y_positions = {}
    cumulative_y = start_y
    for r in range(1, ws.max_row + 1):
        row_y_positions[r] = cumulative_y
        cumulative_y -= get_row_height(r)

    # 各列の累積X座標を計算
    col_x_positions = {}
    cumulative_x = start_x
    for col in range(1, ws.max_column + 1):
        col_x_positions[col] = cumulative_x
        cumulative_x += get_col_width(col)

    # セルを描画
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row), start=1):
        # ページ境界チェック
        if row_y_positions[row_idx] < 50:
            c.showPage()
            c.setFont(font_name, 10)
            # 新しいページのY座標を再計算
            start_y = page_height - 30
            cumulative_y = start_y
            for r in range(1, ws.max_row + 1):
                row_y_positions[r] = cumulative_y
                cumulative_y -= get_row_height(r)

        for col_idx, cell in enumerate(row, start=1):
            if (row_idx, col_idx) in processed_cells:
                continue

            x = col_x_positions[col_idx]
            y = row_y_positions[row_idx] - get_row_height(row_idx)

            # セル結合の処理
            if (row_idx, col_idx) in merged_cells:
                min_row, min_col, max_row, max_col = merged_cells[(row_idx, col_idx)]

                # この結合セルの左上のセルのみ処理
                if (row_idx, col_idx) == (min_row, min_col):
                    # 結合セルの幅を計算
                    cell_width = sum(get_col_width(c) for c in range(min_col, max_col + 1))
                    # 結合セルの高さを計算
                    cell_height = sum(get_row_height(r) for r in range(min_row, max_row + 1))

                    # この結合範囲のすべてのセルを処理済みにする
                    for r in range(min_row, max_row + 1):
                        for col in range(min_col, max_col + 1):
                            processed_cells.add((r, col))
                else:
                    continue
            else:
                cell_width = get_col_width(col_idx)
                cell_height = get_row_height(row_idx)

            # 罫線を描画
            if cell.border and cell.border.left and cell.border.left.style:
                c.setStrokeColor(colors.black)
                c.setLineWidth(1)
                c.rect(x, y, cell_width, cell_height, stroke=1, fill=0)

            # セルの値を描画
            if cell.value is not None:
                value = str(cell.value)

                # フォントサイズを取得（デフォルトは10）
                font_size = 10
                if cell.font and cell.font.size:
                    font_size = cell.font.size

                c.setFont(font_name, font_size)

                # テキストの位置を調整（セルの中央寄せ）
                text_x = x + 5
                text_y = y + (cell_height - font_size) / 2

                try:
                    c.drawString(text_x, text_y, value)
                except:
                    # 描画できない文字の場合はスキップ
                    pass

    c.save()
    logger.info(f"openpyxlを使用してPDFを生成しました: {pdf_path}")

def excel_to_pdf_reportlab_backup(excel_path, pdf_path):
    """
    最低限のPDF変換（フォールバック用）
    書式情報は失われるが、テキスト内容は保持される
    """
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
    logger.warning(f"フォールバックPDF変換を使用しました: {pdf_path}")

if __name__ == "__main__":
    from datetime import date
    try:
        logger.info("=== format_preserving_excel.py テスト開始 ===")
        result = split_invoice_with_format_preservation(
            "請求書 (11).xls",
            "請求書テンプレート_修正版.xlsx",
            "書式保持_修正版テスト",
            date(2025, 9, 19),
            "excel"
        )
        logger.info(f"=== テスト完了: {result} ===")
    except Exception as e:
        logger.error(f"=== テストエラー ===", exc_info=True)