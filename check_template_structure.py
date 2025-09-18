import pandas as pd

def check_template_structure():
    """テンプレートファイルの現在の構造を確認する"""
    df_template = pd.read_excel('請求書テンプレート.xlsx', header=None)

    print(f"テンプレートファイルの形状: {df_template.shape}")
    print(f"行数: {df_template.shape[0]}, 列数: {df_template.shape[1]}")

    print("\n全体構造:")
    for i in range(min(50, df_template.shape[0])):
        row_data = []
        for j in range(df_template.shape[1]):
            value = df_template.iloc[i, j]
            if pd.notna(value) and str(value).strip():
                row_data.append(f"{chr(65+j)}{i+1}: {repr(value)}")
        if row_data:
            print(f"行{i+1}: {', '.join(row_data)}")

if __name__ == "__main__":
    check_template_structure()