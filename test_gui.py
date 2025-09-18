import tkinter as tk
from tkinter import ttk, messagebox

def test_gui():
    """GUIの基本動作をテストする簡単なアプリケーション"""
    root = tk.Tk()
    root.title("GUI テスト")
    root.geometry("400x300")

    # メインフレーム
    main_frame = ttk.Frame(root, padding="10")
    main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

    # タイトル
    title_label = ttk.Label(main_frame, text="請求書分割ツール GUI テスト", font=("Arial", 14, "bold"))
    title_label.grid(row=0, column=0, columnspan=2, pady=(0, 20))

    # テストボタン
    def show_message():
        messagebox.showinfo("テスト", "GUIが正常に動作しています！")

    test_button = ttk.Button(main_frame, text="テスト実行", command=show_message)
    test_button.grid(row=1, column=0, columnspan=2, pady=10)

    # 説明
    info_text = """
    このGUIアプリケーションの機能：

    1. 請求書ファイル（.xls）を選択
    2. テンプレートファイル（.xlsx）を選択
    3. 利用日を読み込み
    4. 分割する日付を選択
    5. 分割請求書を作成・出力

    テストボタンを押してGUIの動作を確認してください。
    """

    info_label = ttk.Label(main_frame, text=info_text, justify=tk.LEFT)
    info_label.grid(row=2, column=0, columnspan=2, pady=10, sticky=(tk.W, tk.E))

    # 終了ボタン
    def close_app():
        root.destroy()

    close_button = ttk.Button(main_frame, text="閉じる", command=close_app)
    close_button.grid(row=3, column=0, columnspan=2, pady=10)

    # 実際のGUI起動ボタン
    def launch_real_gui():
        try:
            root.destroy()
            import invoice_splitter_gui
            real_root = tk.Tk()
            app = invoice_splitter_gui.InvoiceSplitterGUI(real_root)
            real_root.mainloop()
        except Exception as e:
            messagebox.showerror("エラー", f"GUIの起動に失敗しました: {str(e)}")

    launch_button = ttk.Button(main_frame, text="実際の請求書分割ツールを起動", command=launch_real_gui)
    launch_button.grid(row=4, column=0, columnspan=2, pady=10)

    # レイアウト設定
    main_frame.columnconfigure(0, weight=1)
    root.columnconfigure(0, weight=1)
    root.rowconfigure(0, weight=1)

    root.mainloop()

if __name__ == "__main__":
    test_gui()