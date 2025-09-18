import pandas as pd

def debug_template():
    """テンプレートファイルの構造を確認する"""

    # 元ファイル
    print("=== 元ファイル ===")
    dfs = pd.read_html('請求書 (11).xls', encoding='utf-8')
    df_original = dfs[0]
    print(f"形状: {df_original.shape}")
    print(f"列数: {df_original.shape[1]}")

    # テンプレートファイル
    print("\n=== テンプレートファイル ===")
    df_template = pd.read_excel('請求書テンプレート.xlsx', header=None)
    print(f"形状: {df_template.shape}")
    print(f"列数: {df_template.shape[1]}")

    print(f"\nテンプレートの最初の10行:")
    print(df_template.head(10))

if __name__ == "__main__":
    debug_template()