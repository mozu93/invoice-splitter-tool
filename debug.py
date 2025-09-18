import pandas as pd

def debug_invoice():
    """請求書データの内容を確認する"""
    encodings = ['utf-8', 'shift_jis', 'cp932', 'euc-jp']

    for encoding in encodings:
        try:
            print(f"\n=== エンコーディング '{encoding}' で読み込み ===")
            dfs = pd.read_html('請求書 (11).xls', encoding=encoding)
            df_original = dfs[0]

            print(f"データフレームの形状: {df_original.shape}")
            print(f"最初の10行:")
            print(df_original.head(10))

            print(f"\nすべての列の最初の10行:")
            for col in df_original.columns:
                print(f"\n列{col}:")
                for i, value in enumerate(df_original[col].head(10)):
                    if pd.notna(value) and str(value).strip():
                        print(f"  {i}: {repr(value)}")

            # '使用'を含む行を全ての列で検索
            for col in df_original.columns:
                try:
                    usage_rows = df_original[df_original[col].str.contains('使用', na=False)]
                    if not usage_rows.empty:
                        print(f"\n列{col}で'使用'を含む行:")
                        print(usage_rows)
                except:
                    pass

            break

        except Exception as e:
            print(f"エンコーディング '{encoding}' で失敗: {e}")
            continue

if __name__ == "__main__":
    debug_invoice()