import pandas as pd

def debug_details():
    """明細データの構造を確認する"""
    encodings = ['utf-8', 'shift_jis', 'cp932', 'euc-jp']

    for encoding in encodings:
        try:
            print(f"\n=== エンコーディング '{encoding}' で読み込み ===")
            dfs = pd.read_html('請求書 (11).xls', encoding=encoding)
            df_original = dfs[0]

            # '使用料金明細'を探す
            detail_start_index = None
            for col in df_original.columns:
                try:
                    matches = df_original[df_original[col].str.contains('使用料金明細', na=False)]
                    if not matches.empty:
                        detail_start_index = matches.index[0] + 2
                        print(f"使用料金明細は列{col}の{matches.index[0]}行目に見つかりました")
                        break
                except:
                    continue

            # '小計'を探す
            detail_end_index = None
            for col in df_original.columns:
                try:
                    matches = df_original[df_original[col].str.contains('小計', na=False)]
                    if not matches.empty:
                        detail_end_index = matches.index[0]
                        print(f"小計は列{col}の{matches.index[0]}行目に見つかりました")
                        break
                except:
                    continue

            if detail_start_index and detail_end_index:
                print(f"\n明細部分: {detail_start_index}行目から{detail_end_index}行目まで")
                df_details = df_original.iloc[detail_start_index:detail_end_index]
                print(f"明細データの形状: {df_details.shape}")
                print("\n明細データ:")
                print(df_details)

                # 日付っぽいデータを検索
                print("\n各列の非NaN値をチェック:")
                for col in df_details.columns:
                    non_nan = df_details[col].dropna()
                    if not non_nan.empty:
                        print(f"列{col}: {list(non_nan.head(5))}")

            break

        except Exception as e:
            print(f"エンコーディング '{encoding}' で失敗: {e}")
            continue

if __name__ == "__main__":
    debug_details()