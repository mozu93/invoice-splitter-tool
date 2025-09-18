import pandas as pd
import openpyxl

def verify_output_file():
    """出力ファイルのデータ配置を確認する"""
    try:
        # openpyxlで生成されたファイルを読み込み
        wb = openpyxl.load_workbook('書式保持_修正版テスト_2025-09-19.xlsx')
        ws = wb.active

        print("=== 生成されたファイルの24行目周辺の検証 ===")

        # 23-25行目（B24-D24周辺）の詳細を確認
        for row_idx in range(23, 26):  # 24-26行目
            print(f"\n行{row_idx}:")
            for col_idx in range(1, 6):  # A-E列（1-5）
                cell = ws.cell(row=row_idx, column=col_idx)
                col_name = chr(64 + col_idx)  # A=1, B=2, ...
                if cell.value is not None and str(cell.value).strip():
                    print(f"  {col_name}{row_idx}: {repr(cell.value)}")

        # 元請求書のD24データも確認
        print("\n=== 元請求書のD24データ確認 ===")
        encodings = ['utf-8', 'shift_jis', 'cp932', 'euc-jp']

        for encoding in encodings:
            try:
                dfs = pd.read_html('請求書 (11).xls', encoding=encoding)
                df_original = dfs[0]

                # 24行目のD列データ（0ベースで23行目、3列目）
                d24_value = df_original.iloc[23, 3]
                b24_value = df_original.iloc[23, 1]

                print(f"元請求書 B24: {repr(b24_value)}")
                print(f"元請求書 D24: {repr(d24_value)}")
                break

            except Exception as e:
                continue

        # 期待される結果
        print("\n=== 期待される結果 ===")
        print("テンプレート C24: 元請求書のD24データが入っている")
        print("テンプレート D24: 計算された合計金額が入っている")
        print("テンプレート C24/D24: 元請求書のB24データは入っていない")

    except Exception as e:
        print(f"検証エラー: {e}")

if __name__ == "__main__":
    verify_output_file()