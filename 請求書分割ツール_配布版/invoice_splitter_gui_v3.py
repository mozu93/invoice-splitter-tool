import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import threading
from datetime import datetime

class InvoiceSplitterGUIV3:
    def __init__(self, root):
        self.root = root
        self.root.title("請求書分割ツール GUI v3.0")
        self.root.geometry("800x700")

        # 変数の初期化
        self.selected_file = tk.StringVar(value="")
        self.template_file = tk.StringVar(value="請求書テンプレート_修正版.xlsx")
        self.output_folder = tk.StringVar(value="")  # 出力フォルダ
        self.output_format = tk.StringVar(value="excel")
        self.available_dates = []
        self.date_vars = {}

        self.setup_ui()

    def setup_ui(self):
        """UIの設定"""
        # メインフレーム
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # ファイル選択セクション
        file_frame = ttk.LabelFrame(main_frame, text="1. ファイルを選択", padding="10")
        file_frame.grid(row=0, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        # 請求書ファイル選択
        ttk.Label(file_frame, text="請求書ファイル:").grid(row=0, column=0, sticky=tk.W, pady=(0, 5))
        invoice_frame = ttk.Frame(file_frame)
        invoice_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        self.file_entry = ttk.Entry(invoice_frame, textvariable=self.selected_file, width=60)
        self.file_entry.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 10))
        ttk.Button(invoice_frame, text="参照", command=self.browse_file).grid(row=0, column=1)
        invoice_frame.columnconfigure(0, weight=1)

        # テンプレートファイル選択
        ttk.Label(file_frame, text="テンプレートファイル:").grid(row=2, column=0, sticky=tk.W, pady=(0, 5))
        template_frame = ttk.Frame(file_frame)
        template_frame.grid(row=3, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        self.template_entry = ttk.Entry(template_frame, textvariable=self.template_file, width=60)
        self.template_entry.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 10))
        ttk.Button(template_frame, text="参照", command=self.browse_template).grid(row=0, column=1)
        template_frame.columnconfigure(0, weight=1)

        # 出力フォルダ選択
        ttk.Label(file_frame, text="出力フォルダ:").grid(row=4, column=0, sticky=tk.W, pady=(0, 5))
        output_frame = ttk.Frame(file_frame)
        output_frame.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        self.output_entry = ttk.Entry(output_frame, textvariable=self.output_folder, width=60)
        self.output_entry.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 10))
        ttk.Button(output_frame, text="参照", command=self.browse_output_folder).grid(row=0, column=1)
        output_frame.columnconfigure(0, weight=1)

        # 利用日読み込み
        self.load_dates_button = ttk.Button(file_frame, text="利用日を読み込み", command=self.load_dates)
        self.load_dates_button.grid(row=6, column=0, pady=(10, 0))

        file_frame.columnconfigure(0, weight=1)

        # 利用日選択セクション
        date_frame = ttk.LabelFrame(main_frame, text="2. 利用日を選択", padding="10")
        date_frame.grid(row=1, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        self.checkbox_frame = ttk.Frame(date_frame)
        self.checkbox_frame.grid(row=1, column=0, columnspan=3, sticky=(tk.W, tk.E))

        # 全選択/全解除ボタン
        button_frame = ttk.Frame(date_frame)
        button_frame.grid(row=2, column=0, columnspan=3, pady=(10, 0))

        self.select_all_button = ttk.Button(button_frame, text="全選択", command=self.select_all_dates, state="disabled")
        self.select_all_button.grid(row=0, column=0, padx=(0, 5))

        self.deselect_all_button = ttk.Button(button_frame, text="全解除", command=self.deselect_all_dates, state="disabled")
        self.deselect_all_button.grid(row=0, column=1, padx=(5, 0))

        date_frame.columnconfigure(0, weight=1)

        # 出力形式選択セクション
        format_frame = ttk.LabelFrame(main_frame, text="3. 出力形式を選択", padding="10")
        format_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        excel_radio = ttk.Radiobutton(format_frame, text="Excel形式 (.xlsx)", variable=self.output_format, value="excel")
        excel_radio.grid(row=0, column=0, sticky=tk.W, padx=(0, 20))

        pdf_radio = ttk.Radiobutton(format_frame, text="PDF形式 (.pdf)", variable=self.output_format, value="pdf")
        pdf_radio.grid(row=0, column=1, sticky=tk.W, padx=(20, 20))

        both_radio = ttk.Radiobutton(format_frame, text="両方出力", variable=self.output_format, value="both")
        both_radio.grid(row=0, column=2, sticky=tk.W, padx=(20, 0))

        # 自動判定説明セクション
        auto_frame = ttk.LabelFrame(main_frame, text="4. 自動判定", padding="10")
        auto_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        ttk.Label(auto_frame, text="• 1つの日付を選択 → 個別請求書を作成").grid(row=0, column=0, sticky=tk.W, pady=(0, 5))
        ttk.Label(auto_frame, text="• 複数の日付を選択 → 統合請求書を作成").grid(row=1, column=0, sticky=tk.W)

        # 出力セクション
        output_frame = ttk.LabelFrame(main_frame, text="5. 請求書を作成", padding="10")
        output_frame.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        self.create_button = ttk.Button(output_frame, text="選択した日付の請求書を作成", command=self.create_invoices, state="disabled")
        self.create_button.grid(row=0, column=0, columnspan=2, pady=(0, 10))

        self.progress = ttk.Progressbar(output_frame, mode='indeterminate')
        self.progress.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))

        output_frame.columnconfigure(1, weight=1)

        # メッセージ表示エリア
        message_frame = ttk.LabelFrame(main_frame, text="メッセージ", padding="10")
        message_frame.grid(row=5, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))

        self.message_text = tk.Text(message_frame, height=8, width=70)
        scrollbar = ttk.Scrollbar(message_frame, orient="vertical", command=self.message_text.yview)
        self.message_text.configure(yscrollcommand=scrollbar.set)
        self.message_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))

        message_frame.columnconfigure(0, weight=1)
        message_frame.rowconfigure(0, weight=1)

        # メインフレームの設定
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(5, weight=1)

        # ルートウィンドウの設定
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        self.log_message("請求書分割ツール GUI v3.0 を起動しました...")

    def browse_file(self):
        """請求書ファイルを選択"""
        filename = filedialog.askopenfilename(
            title="請求書ファイルを選択",
            filetypes=[("Excel files", "*.xls"), ("All files", "*.*")]
        )
        if filename:
            self.selected_file.set(filename)
            self.log_message(f"請求書ファイルを選択: {filename.split('/')[-1]}")
            # ファイル選択後、利用日リストをクリア
            self.clear_date_checkboxes()
            self.create_button.config(state="disabled")

    def browse_template(self):
        """テンプレートファイルを選択"""
        filename = filedialog.askopenfilename(
            title="テンプレートファイルを選択",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if filename:
            self.template_file.set(filename)
            self.log_message(f"テンプレートファイルを選択: {filename.split('/')[-1]}")

    def browse_output_folder(self):
        """出力フォルダを選択"""
        folder = filedialog.askdirectory(title="出力フォルダを選択")
        if folder:
            self.output_folder.set(folder)
            self.log_message(f"出力フォルダを選択: {folder.split('/')[-1]}")

    def clear_date_checkboxes(self):
        """日付チェックボックスをクリア"""
        for widget in self.checkbox_frame.winfo_children():
            widget.destroy()
        self.date_vars.clear()
        self.available_dates.clear()
        self.select_all_button.config(state="disabled")
        self.deselect_all_button.config(state="disabled")

    def load_dates(self):
        """請求書から利用日を読み込み"""
        if not self.selected_file.get():
            messagebox.showerror("エラー", "請求書ファイルを選択してください。")
            return

        try:
            self.log_message("利用日を読み込み中...")
            self.progress.start()
            self.load_dates_button.config(state="disabled")

            # バックグラウンドで実行
            thread = threading.Thread(target=self._load_dates_thread)
            thread.daemon = True
            thread.start()

        except Exception as e:
            self.progress.stop()
            self.load_dates_button.config(state="normal")
            self.log_message(f"エラー: {str(e)}")
            messagebox.showerror("エラー", f"利用日の読み込みに失敗しました: {str(e)}")

    def _load_dates_thread(self):
        """利用日読み込みのバックグラウンド処理"""
        try:
            encodings = ['utf-8', 'shift_jis', 'cp932', 'euc-jp']
            df_original = None

            for encoding in encodings:
                try:
                    dfs = pd.read_html(self.selected_file.get(), encoding=encoding)
                    df_original = dfs[0]
                    break
                except Exception as e:
                    continue

            if df_original is None:
                raise Exception("すべてのエンコーディングで読み込みに失敗しました")

            # 明細部分から利用日を抽出
            detail_start_index = 28
            clean_dates = []

            for i in range(detail_start_index, df_original.shape[0]):
                date_str = df_original.iloc[i, 1] if pd.notna(df_original.iloc[i, 1]) else None
                if isinstance(date_str, str) and '年' in date_str and '月' in date_str and '日' in date_str:
                    try:
                        # 日本語形式の日付を変換
                        clean_date_str = date_str.replace('年', '-').replace('月', '-').replace('日', '')
                        clean_date = pd.to_datetime(clean_date_str).date()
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
        self.load_dates_button.config(state="normal")

        if self.available_dates:
            sorted_dates = sorted(self.available_dates)
            date_strings = [date.strftime('%Y-%m-%d') for date in sorted_dates]

            self.log_message(f"利用日を読み込みました: {', '.join(date_strings)}")

            # チェックボックスを作成
            for i, date in enumerate(sorted_dates):
                date_str = date.strftime('%Y-%m-%d')
                var = tk.BooleanVar()
                self.date_vars[date_str] = var

                checkbox = ttk.Checkbutton(
                    self.checkbox_frame,
                    text=date_str,
                    variable=var,
                    command=self.check_selection
                )
                checkbox.grid(row=i//3, column=i%3, sticky=tk.W, padx=(0, 20), pady=2)

            self.select_all_button.config(state="normal")
            self.deselect_all_button.config(state="normal")
        else:
            self.log_message("利用日が見つかりませんでした")

    def _handle_load_error(self, error_msg):
        """読み込みエラー処理（メインスレッド）"""
        self.progress.stop()
        self.load_dates_button.config(state="normal")
        self.log_message(f"エラー: {error_msg}")
        messagebox.showerror("エラー", f"利用日の読み込みに失敗しました: {error_msg}")

    def select_all_dates(self):
        """全ての日付を選択"""
        for var in self.date_vars.values():
            var.set(True)
        self.check_selection()

    def deselect_all_dates(self):
        """全ての日付の選択を解除"""
        for var in self.date_vars.values():
            var.set(False)
        self.check_selection()

    def check_selection(self):
        """選択状態をチェックして作成ボタンの状態を更新"""
        selected_count = sum(var.get() for var in self.date_vars.values())
        if selected_count > 0:
            self.create_button.config(state="normal")
        else:
            self.create_button.config(state="disabled")

    def create_invoices(self):
        """選択された日付の請求書を作成"""
        if not self.selected_file.get():
            messagebox.showerror("エラー", "請求書ファイルを選択してください。")
            return
        selected_dates = [date_str for date_str, var in self.date_vars.items() if var.get()]
        if not selected_dates:
            messagebox.showerror("エラー", "最低1つの日付を選択してください。")
            return
        try:
            if len(selected_dates) > 1:
                self.log_message(f"選択された{len(selected_dates)}個の日付を統合して請求書を作成中...")
            else:
                self.log_message(f"選択された日付で個別の請求書を作成中...")

            self.progress.start()
            self.create_button.config(state="disabled")
            # バックグラウンドで実行
            thread = threading.Thread(target=self._create_invoices_thread, args=(selected_dates,))
            thread.daemon = True
            thread.start()
        except Exception as e:
            self.progress.stop()
            self.create_button.config(state="normal")
            self.log_message(f"エラー: {str(e)}")
            messagebox.showerror("エラー", f"請求書の作成に失敗しました: {str(e)}")

    def _create_invoices_thread(self, selected_dates):
        """請求書作成のバックグラウンド処理"""
        try:
            created_files = []
            output_format = self.output_format.get()

            # 選択日付数に応じて自動切り替え
            if len(selected_dates) > 1:
                # 複数日付選択 → 統合請求書を作成
                from multi_month_invoice import create_multi_month_invoice

                selected_date_objects = [datetime.strptime(date_str, '%Y-%m-%d').date() for date_str in selected_dates]

                if output_format in ['excel', 'both']:
                    excel_path = create_multi_month_invoice(
                        self.selected_file.get(),
                        self.template_file.get(),
                        "統合請求書",
                        selected_date_objects,
                        "excel",
                        self.output_folder.get()
                    )
                    created_files.append(excel_path)
                if output_format in ['pdf', 'both']:
                    pdf_path = create_multi_month_invoice(
                        self.selected_file.get(),
                        self.template_file.get(),
                        "統合請求書",
                        selected_date_objects,
                        "pdf",
                        self.output_folder.get()
                    )
                    created_files.append(pdf_path)
            else:
                # 単発日付選択 → 個別請求書を作成
                from format_preserving_excel import split_invoice_with_format_preservation

                for date_str in selected_dates:
                    selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
                    # 各日付で請求書作成（書式保持版を使用）
                    if output_format in ['excel', 'both']:
                        excel_path = split_invoice_with_format_preservation(
                            self.selected_file.get(),
                            self.template_file.get(),
                            "個別請求書",
                            selected_date,
                            "excel",
                            self.output_folder.get()
                        )
                        created_files.append(excel_path)
                    if output_format in ['pdf', 'both']:
                        pdf_path = split_invoice_with_format_preservation(
                            self.selected_file.get(),
                            self.template_file.get(),
                            "個別請求書",
                            selected_date,
                            "pdf",
                            self.output_folder.get()
                        )
                        created_files.append(pdf_path)

            # 成功メッセージ（メインスレッドで実行）
            self.root.after(0, lambda: self._handle_create_success(created_files))

        except Exception as e:
            self.root.after(0, lambda: self._handle_create_error(str(e)))

    def _handle_create_success(self, created_files):
        """作成成功処理（メインスレッド）"""
        self.progress.stop()
        self.create_button.config(state="normal")
        self.log_message(f"請求書の作成が完了しました。{len(created_files)}個のファイルを出力しました。")
        for file_path in created_files:
            self.log_message(f"作成: {file_path}")
        messagebox.showinfo("完了", f"請求書の作成が完了しました。\\n{len(created_files)}個のファイルを出力しました。")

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
    app = InvoiceSplitterGUIV3(root)
    # アプリケーション終了時の処理
    def on_closing():
        root.quit()  # mainloopを終了
        root.destroy()  # ウィンドウを破棄
    root.protocol("WM_DELETE_WINDOW", on_closing)
    root.mainloop()

if __name__ == "__main__":
    main()