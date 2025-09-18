import pandas as pd

def check_new_structure():
    """新しいデータ配置に基づいて元請求書の構造を確認する"""
    encodings = ['utf-8', 'shift_jis', 'cp932', 'euc-jp']

    for encoding in encodings:
        try:
            print(f"\n=== エンコーディング '{encoding}' で読み込み ===")
            dfs = pd.read_html('請求書 (11).xls', encoding=encoding)
            df_original = dfs[0]

            print(f"データフレームの形状: {df_original.shape}")

            # 指定された位置のデータを確認
            positions = [
                ('H2', 7, 1, 'NO.'),
                ('H3', 7, 2, '日付'),
                ('C5', 2, 4, 'タイトル'),
                ('B7', 1, 6, '事業所名'),
                ('B8', 1, 7, '部署名'),
                ('B9', 1, 8, '担当者名'),
                ('B27', 1, 26, '使用料金明細'),
                ('B28', 1, 27, '利用日'),
                ('C28', 2, 27, '施設/備品'),
                ('D28', 3, 27, '時間／区分'),
                ('E28', 4, 27, '利用目的'),
                ('F28', 5, 27, '単価'),
                ('G28', 6, 27, '数量'),
                ('H28', 7, 27, '金額'),
            ]

            print("\n指定された位置のデータ確認:")
            for pos_name, col, row, expected in positions:
                try:
                    if row < df_original.shape[0] and col < df_original.shape[1]:
                        value = df_original.iloc[row, col]
                        print(f"{pos_name} (行{row+1},列{col+1}): {repr(value)} (期待値: {expected})")
                    else:
                        print(f"{pos_name}: 範囲外")
                except:
                    print(f"{pos_name}: エラー")

            # B28以降の利用日データを確認
            print(f"\nB28以降の利用日データ (列1, 行28以降):")
            for i in range(28, min(df_original.shape[0], 35)):
                value = df_original.iloc[i, 1]  # B列は列1
                if pd.notna(value) and str(value).strip():
                    print(f"行{i+1}: {repr(value)}")

            break

        except Exception as e:
            print(f"エンコーディング '{encoding}' で失敗: {e}")
            continue

if __name__ == "__main__":
    check_new_structure()