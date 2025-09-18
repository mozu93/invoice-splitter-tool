import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import os
from datetime import datetime
import threading

class InvoiceSplitterGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("請求書分割ツール")
        self.root.geometry("600x500")

        # 変数の初期化
        self.selected_file = tk.StringVar()
        self.template_file = tk.StringVar(value="請求書テンプレート_新.xlsx")
        self.available_dates = []
        self.selected_date = tk.StringVar()

        self.create_widgets()

    def create_widgets(self):
        # メインフレーム
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # タイトル
        title_label = ttk.Label(main_frame, text="請求書分割ツール", font=("Arial", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 20))

        # ファイル選択セクション
        file_frame = ttk.LabelFrame(main_frame, text="1. 請求書ファイルを選択", padding="10")
        file_frame.grid(row=1, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        ttk.Label(file_frame, text="請求書ファイル:").grid(row=0, column=0, sticky=tk.W)
        file_entry = ttk.Entry(file_frame, textvariable=self.selected_file, width=50)
        file_entry.grid(row=0, column=1, padx=(10, 5), sticky=(tk.W, tk.E))
        file_button = ttk.Button(file_frame, text="参照", command=self.browse_file)
        file_button.grid(row=0, column=2, padx=(5, 0))

        file_frame.columnconfigure(1, weight=1)

        # テンプレートファイル選択
        ttk.Label(file_frame, text="テンプレート:").grid(row=1, column=0, sticky=tk.W, pady=(10, 0))
        template_entry = ttk.Entry(file_frame, textvariable=self.template_file, width=50)
        template_entry.grid(row=1, column=1, padx=(10, 5), sticky=(tk.W, tk.E), pady=(10, 0))
        template_button = ttk.Button(file_frame, text="参照", command=self.browse_template)
        template_button.grid(row=1, column=2, padx=(5, 0), pady=(10, 0))

        # 利用日選択セクション
        date_frame = ttk.LabelFrame(main_frame, text="2. 分割する利用日を選択", padding="10")
        date_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        self.load_dates_button = ttk.Button(date_frame, text="利用日を読み込み", command=self.load_dates)
        self.load_dates_button.grid(row=0, column=0, columnspan=2, pady=(0, 10))

        ttk.Label(date_frame, text="利用日:").grid(row=1, column=0, sticky=tk.W)
        self.date_combo = ttk.Combobox(date_frame, textvariable=self.selected_date, state="readonly", width=47)
        self.date_combo.grid(row=1, column=1, padx=(10, 0), sticky=(tk.W, tk.E))

        date_frame.columnconfigure(1, weight=1)

        # 出力セクション
        output_frame = ttk.LabelFrame(main_frame, text="3. 請求書を作成", padding="10")
        output_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        self.create_button = ttk.Button(output_frame, text="分割請求書を作成", command=self.create_invoice, state="disabled")
        self.create_button.grid(row=0, column=0, columnspan=2, pady=(0, 10))

        # プログレスバー
        self.progress = ttk.Progressbar(output_frame, mode='indeterminate')
        self.progress.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))

        output_frame.columnconfigure(1, weight=1)

        # メッセージ表示エリア
        message_frame = ttk.LabelFrame(main_frame, text="メッセージ", padding="10")
        message_frame.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))

        self.message_text = tk.Text(message_frame, height=8, width=70)
        scrollbar = ttk.Scrollbar(message_frame, orient="vertical", command=self.message_text.yview)
        self.message_text.configure(yscrollcommand=scrollbar.set)

        self.message_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))

        message_frame.columnconfigure(0, weight=1)
        message_frame.rowconfigure(0, weight=1)

        # メインフレームの設定
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(4, weight=1)
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        self.log_message("請求書分割ツールへようこそ！")

    def browse_file(self):
        """請求書ファイルを選択"""
        filename = filedialog.askopenfilename(
            title="請求書ファイルを選択",
            filetypes=[("Excel files", "*.xls"), ("All files", "*.*")]
        )
        if filename:
            self.selected_file.set(filename)
            self.log_message(f"請求書ファイルを選択: {os.path.basename(filename)}")
            # ファイル選択後、利用日リストをクリア
            self.date_combo['values'] = []
            self.selected_date.set("")
            self.create_button.config(state="disabled")

    def browse_template(self):
        """テンプレートファイルを選択"""
        filename = filedialog.askopenfilename(
            title="テンプレートファイルを選択",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if filename:
            self.template_file.set(filename)
            self.log_message(f"テンプレートファイルを選択: {os.path.basename(filename)}")

    def load_dates(self):
        """請求書から利用日を読み込み"""
        if not self.selected_file.get():
            messagebox.showerror("エラー", "請求書ファイルを選択してください。")
            return

        try:
            self.log_message("利用日を読み込み中...")
            self.progress.start()

            # バックグラウンドで実行
            thread = threading.Thread(target=self._load_dates_thread)
            thread.daemon = True
            thread.start()

        except Exception as e:
            self.progress.stop()
            self.log_message(f"エラー: {str(e)}")
            messagebox.showerror("エラー", f"利用日の読み込みに失敗しました: {str(e)}")

    def _load_dates_thread(self):
        """利用日読み込みのバックグラウンド処理"""
        try:
            # 請求書を読み込み
            encodings = ['utf-8', 'shift_jis', 'cp932', 'euc-jp']
            df_original = None

            for encoding in encodings:
                try:
                    dfs = pd.read_html(self.selected_file.get(), encoding=encoding)
                    df_original = dfs[0]
                    break
                except:
                    continue

            if df_original is None:
                raise Exception("ファイルの読み込みに失敗しました")

            # 明細部分を特定
            detail_start_index = 28  # 29行目から明細データ開始
            detail_end_index = None

            for i in range(detail_start_index, df_original.shape[0]):
                value = df_original.iloc[i, 1]  # B列を確認
                if pd.notna(value) and isinstance(value, str) and '小計' in value:
                    detail_end_index = i
                    break

            if detail_end_index is None:
                raise Exception("小計が見つかりません")

            df_details = df_original.iloc[detail_start_index:detail_end_index]

            # 利用日を抽出
            date_column = 1  # B列
            date_series = df_details[date_column].dropna()

            clean_dates = []
            for date_str in date_series:
                if isinstance(date_str, str) and '年' in date_str and '月' in date_str and '日' in date_str:
                    date_str = date_str.replace('年', '-').replace('月', '-').replace('日', '')
                    try:
                        clean_date = pd.to_datetime(date_str).date()
                        clean_dates.append(clean_date)
                    except:
                        pass

            self.available_dates = list(set(clean_dates))

            # UIを更新（メインスレッドで実行）
            self.root.after(0, self._update_dates_ui)

        except Exception as e:
            self.root.after(0, lambda: self._handle_load_error(str(e)))

    def _update_dates_ui(self):
        """利用日UI更新（メインスレッド）"""
        self.progress.stop()

        if self.available_dates:
            date_strings = [date.strftime('%Y-%m-%d') for date in sorted(self.available_dates)]
            self.date_combo['values'] = date_strings
            self.log_message(f"利用日を読み込みました: {', '.join(date_strings)}")

            if date_strings:
                self.selected_date.set(date_strings[0])
                self.create_button.config(state="normal")
        else:
            self.log_message("利用日が見つかりませんでした")

    def _handle_load_error(self, error_msg):
        """読み込みエラー処理（メインスレッド）"""
        self.progress.stop()
        self.log_message(f"エラー: {error_msg}")
        messagebox.showerror("エラー", f"利用日の読み込みに失敗しました: {error_msg}")

    def create_invoice(self):
        """請求書を作成"""
        if not self.selected_file.get():
            messagebox.showerror("エラー", "請求書ファイルを選択してください。")
            return

        if not self.selected_date.get():
            messagebox.showerror("エラー", "利用日を選択してください。")
            return

        try:
            self.log_message("請求書を作成中...")
            self.progress.start()
            self.create_button.config(state="disabled")

            # バックグラウンドで実行
            thread = threading.Thread(target=self._create_invoice_thread)
            thread.daemon = True
            thread.start()

        except Exception as e:
            self.progress.stop()
            self.create_button.config(state="normal")
            self.log_message(f"エラー: {str(e)}")
            messagebox.showerror("エラー", f"請求書の作成に失敗しました: {str(e)}")

    def _create_invoice_thread(self):
        """請求書作成のバックグラウンド処理"""
        try:
            from separateinvoice import split_invoice_by_date_gui

            # 選択された日付をdateオブジェクトに変換
            selected_date_str = self.selected_date.get()
            selected_date = datetime.strptime(selected_date_str, '%Y-%m-%d').date()

            # 請求書作成
            output_path = split_invoice_by_date_gui(
                self.selected_file.get(),
                self.template_file.get(),
                "分割後の請求書",
                selected_date
            )

            # 成功メッセージ（メインスレッドで実行）
            self.root.after(0, lambda: self._handle_create_success(output_path))

        except Exception as e:
            self.root.after(0, lambda: self._handle_create_error(str(e)))

    def _handle_create_success(self, output_path):
        """作成成功処理（メインスレッド）"""
        self.progress.stop()
        self.create_button.config(state="normal")
        self.log_message(f"請求書を作成しました: {output_path}")
        messagebox.showinfo("完了", f"請求書を作成しました\\n{output_path}")

    def _handle_create_error(self, error_msg):
        """作成エラー処理（メインスレッド）"""
        self.progress.stop()
        self.create_button.config(state="normal")
        self.log_message(f"エラー: {error_msg}")
        messagebox.showerror("エラー", f"請求書の作成に失敗しました: {error_msg}")

    def log_message(self, message):
        """メッセージをログに追加"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.message_text.insert(tk.END, f"[{timestamp}] {message}\\n")
        self.message_text.see(tk.END)
        self.root.update_idletasks()

def main():
    root = tk.Tk()
    app = InvoiceSplitterGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()