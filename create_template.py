import pandas as pd

def create_template():
    """請求書.xlsからテンプレート.xlsxを作成する"""
    try:
        # HTML形式の請求書を読み込み
        dfs = pd.read_html('請求書 (11).xls', encoding='utf-8')
        df_original = dfs[0]

        # テンプレートとして保存
        df_original.to_excel('テンプレート.xlsx', index=False, header=False)
        print("テンプレート.xlsxを作成しました")

    except Exception as e:
        print(f"テンプレート作成に失敗: {e}")
        # 文字コードを変えて再試行
        try:
            dfs = pd.read_html('請求書 (11).xls', encoding='shift_jis')
            df_original = dfs[0]
            df_original.to_excel('テンプレート.xlsx', index=False, header=False)
            print("テンプレート.xlsxを作成しました (shift_jis)")
        except Exception as e2:
            print(f"shift_jisでも失敗: {e2}")

if __name__ == "__main__":
    create_template()