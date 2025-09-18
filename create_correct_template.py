import pandas as pd
import numpy as np

def create_correct_template():
    """正しいデータ配置のテンプレートを作成する"""

    # 50行×9列のテンプレートを作成
    df_template = pd.DataFrame(index=range(50), columns=range(9))

    # 指定された位置にデータを設定
    # H2: NO. (列7, 行1)
    df_template.iloc[1, 7] = "NO."

    # H3: 日付 (列7, 行2)
    df_template.iloc[2, 7] = "日付"

    # C5: タイトル (列2, 行4)
    df_template.iloc[4, 2] = "タイトル"

    # B7: 事業所名 (列1, 行6)
    df_template.iloc[6, 1] = "事業所名"

    # B8: 部署名 (列1, 行7)
    df_template.iloc[7, 1] = "部署名"

    # B9: 担当者名 (列1, 行8)
    df_template.iloc[8, 1] = "担当者名"

    # J9: 様 (列9は範囲外のため、列8に設定)
    df_template.iloc[8, 8] = "様"

    # H12: 会議所名 (列7, 行11)
    df_template.iloc[11, 7] = "会議所名"

    # H13: 課名 (列7, 行12)
    df_template.iloc[12, 7] = "課名"

    # H14: 郵便番号 (列7, 行13)
    df_template.iloc[13, 7] = "郵便番号"

    # H15: 所在地 (列7, 行14)
    df_template.iloc[14, 7] = "所在地"

    # H16: TEL (列7, 行15)
    df_template.iloc[15, 7] = "TEL"

    # H17: FAX (列7, 行16)
    df_template.iloc[16, 7] = "FAX"

    # H18: 登録番号 (列7, 行17)
    df_template.iloc[17, 7] = "登録番号"

    # B21: 文章 (列1, 行20)
    df_template.iloc[20, 1] = "文章"

    # C24: 請求等文言欄（空欄、元請求書のD24データが入る）
    # df_template.iloc[23, 2] = ""  # 空欄

    # D24: 金額（税込）欄（空欄、計算結果が入る）
    # df_template.iloc[23, 3] = ""  # 空欄

    # B27: 使用料金明細 (列1, 行26)
    df_template.iloc[26, 1] = "使用料金明細"

    # ヘッダー行の設定 (行27)
    df_template.iloc[27, 1] = "利用日"     # B28
    df_template.iloc[27, 2] = "施設/備品"  # C28
    df_template.iloc[27, 3] = "時間／区分" # D28
    df_template.iloc[27, 4] = "利用目的"   # E28
    df_template.iloc[27, 5] = "単価"      # F28
    df_template.iloc[27, 6] = "数量"      # G28
    df_template.iloc[27, 7] = "金額"      # H28

    # 合計行の設定（行34-36あたり、可変部分の後）
    df_template.iloc[34, 6] = "小計"      # G35
    df_template.iloc[35, 6] = "消費税(10%)" # G36
    df_template.iloc[36, 6] = "合計"      # G37

    # 支払い情報（行40以降、可変部分）
    df_template.iloc[40, 1] = "支払期限"   # B41
    df_template.iloc[40, 2] = "振込期限"   # C41

    df_template.iloc[42, 1] = "振込銀行："  # B43
    df_template.iloc[42, 2] = "振込銀行"   # C43
    df_template.iloc[43, 1] = "支店名："   # B44
    df_template.iloc[43, 2] = "支店名"    # C44
    df_template.iloc[44, 1] = "口座番号："  # B45
    df_template.iloc[44, 2] = "口座番号"   # C45
    df_template.iloc[45, 1] = "口座種別："  # B46
    df_template.iloc[45, 2] = "口座種別"   # C46
    df_template.iloc[46, 1] = "口座名義："  # B47
    df_template.iloc[46, 2] = "口座名義"   # C47
    df_template.iloc[47, 1] = "口座名義カナ：" # B48
    df_template.iloc[47, 2] = "口座名義カナ" # C48

    # H50: 以上 (列7, 行49)
    df_template.iloc[49, 7] = "以上"

    # ファイルを保存
    df_template.to_excel('請求書テンプレート_修正版.xlsx', index=False, header=False)
    print("新しいテンプレートファイル '請求書テンプレート_修正版.xlsx' を作成しました")

    # 構造を確認
    print("\n作成されたテンプレートの構造:")
    for i in range(50):
        row_data = []
        for j in range(9):
            value = df_template.iloc[i, j]
            if pd.notna(value) and str(value).strip():
                col_name = chr(65 + j)  # A=0, B=1, ...
                row_data.append(f"{col_name}{i+1}: {value}")
        if row_data:
            print(f"行{i+1}: {', '.join(row_data)}")

if __name__ == "__main__":
    create_correct_template()