import pandas as pd

def check_invoice_structure():
    """元請求書の24行目周辺のデータ配置を確認する"""
    encodings = ['utf-8', 'shift_jis', 'cp932', 'euc-jp']

    for encoding in encodings:
        try:
            print(f"\n=== エンコーディング '{encoding}' で読み込み ===")
            dfs = pd.read_html('請求書 (11).xls', encoding=encoding)
            df_original = dfs[0]

            print(f"データフレームの形状: {df_original.shape}")

            # 23-25行目（B24-D24周辺）の詳細を確認
            print(f"\n23-25行目の詳細:")
            for row_idx in range(22, 26):  # 23-26行目（0ベースで22-25）
                if row_idx < df_original.shape[0]:
                    print(f"\n行{row_idx+1}:")
                    for col_idx in range(min(5, df_original.shape[1])):  # A-E列まで
                        value = df_original.iloc[row_idx, col_idx]
                        col_name = chr(65 + col_idx)  # A=0, B=1, ...
                        if pd.notna(value) and str(value).strip():
                            print(f"  {col_name}{row_idx+1}: {repr(value)}")

            break

        except Exception as e:
            print(f"エンコーディング '{encoding}' で失敗: {e}")
            continue

if __name__ == "__main__":
    check_invoice_structure()