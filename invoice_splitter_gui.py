# Force cache invalidation
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import threading
from datetime import datetime
import json
import os
from tkinterdnd2 import DND_FILES, TkinterDnD
from invoice_logger import get_logger

# ロガーの取得
logger = get_logger(__name__)

CONFIG_FILE = 'config.json'

class InvoiceSplitterGUIV3:
    def __init__(self, root):
        self.root = root
        self.root.title("請求書分割ツール GUI v4.0")
        self.root.geometry("800x900")  # 横幅800、縦幅900でメッセージエリアを表示

        # スタイルの設定
        style = ttk.Style(self.root)
        style.theme_use('clam') # よりモダンなテーマを使用

        # 変数の初期化
        self.config = self.load_config()
        self.selected_file = tk.StringVar(value=self.config.get('last_invoice_file', ''))
        self.template_file = tk.StringVar(value=self.config.get('last_template_file', '請求書テンプレート_修正版.xlsx'))
        self.output_folder = tk.StringVar(value=self.config.get('last_output_folder', ''))
        self.output_format = tk.StringVar(value="excel")
        self.available_dates = []
        self.date_vars = {}

        self.setup_ui()
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    def load_config(self):
        """設定ファイルを読み込む"""
        try:
            if os.path.exists(CONFIG_FILE):
                with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    logger.info(f"設定ファイルを読み込みました: {CONFIG_FILE}")
                    return config
        except Exception as e:
            logger.warning(f"設定ファイルの読み込みエラー（デフォルト値を使用）: {e}")
            messagebox.showwarning(
                "設定ファイル",
                f"設定ファイルの読み込みに失敗しました。\nデフォルト設定を使用します。\n\n詳細: {e}"
            )
        return {}

    def save_config(self):
        """設定ファイルを保存する"""
        try:
            self.config['last_invoice_file'] = self.selected_file.get()
            self.config['last_template_file'] = self.template_file.get()
            self.config['last_output_folder'] = self.output_folder.get()
            with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
                json.dump(self.config, f, indent=4, ensure_ascii=False)
            logger.debug(f"設定ファイルを保存しました: {CONFIG_FILE}")
        except Exception as e:
            logger.error(f"設定ファイルの保存エラー: {e}", exc_info=True)

    def on_closing(self):
        """ウィンドウを閉じる際に設定を保存"""
        self.save_config()
        self.root.quit()
        self.root.destroy()

    def setup_ui(self):
        """UIの設定"""
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        # --- Drag and Drop Setup ---
        self.file_entry_dnd = self.setup_dnd(self.selected_file, "請求書ファイル")
        self.template_entry_dnd = self.setup_dnd(self.template_file, "テンプレートファイル")
        self.output_folder_dnd = self.setup_dnd(self.output_folder, "出力フォルダ")

        # ファイル選択セクション
        file_frame = ttk.LabelFrame(main_frame, text="1. ファイル・フォルダを選択 (ドラッグ＆ドロップ対応)", padding="10")
        file_frame.grid(row=0, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        ttk.Label(file_frame, text="請求書ファイル:").grid(row=0, column=0, sticky=tk.W, pady=(5, 2))
        invoice_frame = self.create_file_input_frame(file_frame, self.selected_file, self.browse_file, self.file_entry_dnd)
        invoice_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))

        ttk.Label(file_frame, text="テンプレートファイル:").grid(row=2, column=0, sticky=tk.W, pady=(5, 2))
        template_frame = self.create_file_input_frame(file_frame, self.template_file, self.browse_template, self.template_entry_dnd)
        template_frame.grid(row=3, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))

        ttk.Label(file_frame, text="出力フォルダ:").grid(row=4, column=0, sticky=tk.W, pady=(5, 2))
        output_dir_frame = self.create_file_input_frame(file_frame, self.output_folder, self.browse_output_folder, self.output_folder_dnd)
        output_dir_frame.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))

        self.load_dates_button = ttk.Button(file_frame, text="利用日を読み込み", command=self.load_dates)
        self.load_dates_button.grid(row=6, column=0, pady=(10, 5))
        file_frame.columnconfigure(0, weight=1)

        # --- The rest of the UI setup ---
        # 利用日選択セクション
        date_frame = ttk.LabelFrame(main_frame, text="2. 利用日を選択", padding="10")
        date_frame.grid(row=1, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        self.checkbox_frame = ttk.Frame(date_frame)
        self.checkbox_frame.grid(row=0, column=0, columnspan=3, sticky='nsew')
        date_frame.columnconfigure(0, weight=1)

        button_frame = ttk.Frame(date_frame)
        button_frame.grid(row=1, column=0, columnspan=3, pady=(10, 0), sticky='w')
        self.select_all_button = ttk.Button(button_frame, text="全選択", command=self.select_all_dates, state="disabled")
        self.select_all_button.pack(side=tk.LEFT, padx=(0, 5))
        self.deselect_all_button = ttk.Button(button_frame, text="全解除", command=self.deselect_all_dates, state="disabled")
        self.deselect_all_button.pack(side=tk.LEFT)

        # 出力形式選択セクション
        format_frame = ttk.LabelFrame(main_frame, text="3. 出力形式を選択", padding="10")
        format_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        ttk.Radiobutton(format_frame, text="Excel形式 (.xlsx)", variable=self.output_format, value="excel").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(format_frame, text="PDF形式 (.pdf)", variable=self.output_format, value="pdf").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(format_frame, text="両方出力", variable=self.output_format, value="both").pack(side=tk.LEFT, padx=5)

        # 自動判定説明セクション
        auto_frame = ttk.LabelFrame(main_frame, text="4. 自動判定", padding="10")
        auto_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        ttk.Label(auto_frame, text="• 1つの日付を選択 → 個別請求書を作成").pack(anchor='w')
        ttk.Label(auto_frame, text="• 複数の日付を選択 → 統合請求書を作成").pack(anchor='w')

        # 出力セクション
        output_control_frame = ttk.LabelFrame(main_frame, text="5. 請求書を作成", padding="10")
        output_control_frame.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        self.create_button = ttk.Button(output_control_frame, text="選択した日付の請求書を作成", command=self.create_invoices, state="disabled")
        self.create_button.pack(pady=(0, 10))
        self.progress = ttk.Progressbar(output_control_frame, mode='indeterminate')
        self.progress.pack(fill=tk.X, expand=True)

        # メッセージ表示エリア
        message_frame = ttk.LabelFrame(main_frame, text="メッセージ", padding="10")
        message_frame.grid(row=5, column=0, columnspan=3, sticky="nsew", pady=(0, 10))
        main_frame.rowconfigure(5, weight=1) # Make message area expandable
        message_frame.columnconfigure(0, weight=1)
        message_frame.rowconfigure(0, weight=1)

        self.message_text = tk.Text(message_frame, height=10, width=80, wrap=tk.WORD)
        scrollbar = ttk.Scrollbar(message_frame, orient="vertical", command=self.message_text.yview)
        self.message_text.configure(yscrollcommand=scrollbar.set)
        self.message_text.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        self.log_message("請求書分割ツール GUI v4.0 を起動しました...")

    def create_file_input_frame(self, parent, string_var, browse_command, dnd_widget):
        frame = ttk.Frame(parent)
        entry = ttk.Entry(frame, textvariable=string_var, width=60)
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        button = ttk.Button(frame, text="参照", command=browse_command)
        button.pack(side=tk.RIGHT)
        
        # Bind DND events to the entry widget
        entry.drop_target_register(DND_FILES)
        entry.dnd_bind('<<Drop>>', lambda e, sv=string_var: self.handle_drop(e, sv))
        return frame

    def setup_dnd(self, string_var, name):
        # This is a bit of a hack to make DND work with the refactored UI
        # In a real app, you might structure this differently.
        # We'll just return the string_var for now and handle it in create_file_input_frame
        return string_var

    def handle_drop(self, event, string_var):
        """
        ドラッグ&ドロップイベントを処理

        複数ファイルドロップ時は最初のファイルのみを使用
        """
        # イベントデータは波括弧で囲まれ、スペース区切りの可能性
        raw_data = event.data.strip()

        # 波括弧を削除
        if raw_data.startswith('{') and raw_data.endswith('}'):
            raw_data = raw_data[1:-1]

        # 複数ファイルの場合は分割（Windowsは波括弧で囲まれたパスをスペース区切り）
        files = []
        current_file = ""
        in_braces = False

        for char in raw_data:
            if char == '{':
                in_braces = True
                current_file = ""
            elif char == '}':
                in_braces = False
                if current_file:
                    files.append(current_file.strip())
                current_file = ""
            elif char == ' ' and not in_braces:
                if current_file:
                    files.append(current_file.strip())
                current_file = ""
            else:
                current_file += char

        # 最後のファイルを追加
        if current_file:
            files.append(current_file.strip())

        # ファイルがない場合は単一パスとして処理
        if not files:
            files = [raw_data]

        # 最初のファイルのみを使用
        filepath = files[0].strip('"\'')

        if os.path.exists(filepath):
            string_var.set(filepath)
            if len(files) > 1:
                self.log_message(f"複数ファイルがドロップされました。最初のファイルを使用: {os.path.basename(filepath)}")
            else:
                self.log_message(f"ファイルをドロップしました: {os.path.basename(filepath)}")

            if string_var == self.selected_file:
                self.load_dates()  # 自動的に利用日を読み込み
        else:
            self.log_message(f"エラー: 無効なファイルパス: {filepath}")

    def browse_file(self):
        """請求書ファイルを選択"""
        try:
            filename = filedialog.askopenfilename(
                title="請求書ファイルを選択",
                filetypes=[("Excel files", "*.xls"), ("All files", "*.*")]
            )
            if filename:
                if not os.path.exists(filename):
                    messagebox.showerror("エラー", f"ファイルが見つかりません: {filename}")
                    return
                self.selected_file.set(filename)
                self.log_message(f"請求書ファイルを選択: {os.path.basename(filename)}")
                self.clear_date_checkboxes()
                self.create_button.config(state="disabled")
                self.load_dates() # Automatically load dates after selecting a file
        except Exception as e:
            messagebox.showerror("エラー", f"ファイル選択エラー: {str(e)}")
            self.log_message(f"エラー: {str(e)}")

    def browse_template(self):
        """テンプレートファイルを選択"""
        try:
            filename = filedialog.askopenfilename(
                title="テンプレートファイルを選択",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
            )
            if filename:
                if not os.path.exists(filename):
                    messagebox.showerror("エラー", f"ファイルが見つかりません: {filename}")
                    return
                self.template_file.set(filename)
                self.log_message(f"テンプレートファイルを選択: {os.path.basename(filename)}")
        except Exception as e:
            messagebox.showerror("エラー", f"ファイル選択エラー: {str(e)}")
            self.log_message(f"エラー: {str(e)}")

    def browse_output_folder(self):
        """出力フォルダを選択"""
        try:
            folder = filedialog.askdirectory(title="出力フォルダを選択")
            if folder:
                if not os.path.exists(folder):
                    messagebox.showerror("エラー", f"フォルダが見つかりません: {folder}")
                    return
                self.output_folder.set(folder)
                self.log_message(f"出力フォルダを選択: {folder}")
        except Exception as e:
            messagebox.showerror("エラー", f"フォルダ選択エラー: {str(e)}")
            self.log_message(f"エラー: {str(e)}")

    def clear_date_checkboxes(self):
        """日付チェックボックスをクリア"""
        for widget in self.checkbox_frame.winfo_children():
            widget.destroy()
        self.date_vars.clear()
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
            self.log_message("--- Start Date Loading ---")
            encodings = ['utf-8', 'shift_jis', 'cp932', 'euc-jp']
            df_original = None
            for encoding in encodings:
                try:
                    self.log_message(f"Trying encoding: {encoding}")
                    dfs = pd.read_html(self.selected_file.get(), encoding=encoding)
                    df_original = dfs[0]
                    self.log_message(f"Successfully read file with {encoding}")
                    # Log the first 5 rows of the dataframe to see the structure
                    self.log_message("DataFrame head:\n" + df_original.head().to_string())
                    break
                except Exception as e:
                    self.log_message(f"Failed to read with {encoding}: {e}")
                    continue
            
            if df_original is None:
                raise Exception("すべてのエンコーディングで読み込みに失敗しました")

            # 「使用料金明細」という文字列で明細の開始位置を動的に探す
            try:
                detail_header_row = df_original[df_original.apply(lambda row: row.astype(str).str.contains('使用料金明細').any(), axis=1)].index[0]
                detail_start_index = detail_header_row + 2
                self.log_message(f"Found '使用料金明細' at row: {detail_header_row}. Starting search for dates from row: {detail_start_index}")
            except IndexError:
                self.log_message("Could not find '使用料金明細' header. Full dataframe content:\n" + df_original.to_string())
                raise Exception("'使用料金明細'のヘッダーが見つかりませんでした。")

            # '小計'を探す
            detail_end_index = df_original.shape[0]
            for i in range(detail_start_index, df_original.shape[0]):
                value = df_original.iloc[i, 1]
                if pd.notna(value) and isinstance(value, str) and '小計' in value:
                    detail_end_index = i
                    self.log_message(f"Found '小計' at row: {i}. Stopping date scan.")
                    break

            clean_dates = set()
            self.log_message(f"Scanning for dates from row {detail_start_index} to {detail_end_index}...")
            for i in range(detail_start_index, detail_end_index):
                date_str = df_original.iloc[i, 1] if pd.notna(df_original.iloc[i, 1]) else None
                self.log_message(f"Row {i}, Col 1: '{date_str}'") # Log the value being checked
                if isinstance(date_str, str) and '年' in date_str and '月' in date_str and '日' in date_str:
                    try:
                        clean_date_str = date_str.replace('年', '-').replace('月', '-').replace('日', '')
                        clean_date = pd.to_datetime(clean_date_str).date()
                        clean_dates.add(clean_date)
                        self.log_message(f"  -> Found and parsed date: {clean_date}")
                    except Exception as e:
                        self.log_message(f"  -> Could not parse date string: '{date_str}'. Error: {e}")
                        pass
            
            self.log_message("--- End Date Loading ---")
            self.available_dates = sorted(list(clean_dates))
            self.root.after(0, self._update_dates_ui)

        except Exception as e:
            self.root.after(0, lambda: self._handle_load_error(str(e)))

    def _update_dates_ui(self):
        """利用日UI更新（メインスレッド）"""
        self.progress.stop()
        self.load_dates_button.config(state="normal")
        self.clear_date_checkboxes()

        if self.available_dates:
            date_strings = [date.strftime('%Y-%m-%d') for date in self.available_dates]
            self.log_message(f"利用日を読み込みました: {', '.join(date_strings)}")
            for i, date in enumerate(self.available_dates):
                date_str = date.strftime('%Y-%m-%d')
                var = tk.BooleanVar()
                self.date_vars[date_str] = var
                checkbox = ttk.Checkbutton(self.checkbox_frame, text=date_str, variable=var, command=self.check_selection)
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
        self.create_button.config(state="normal" if selected_count > 0 else "disabled")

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
            self.log_message(f"選択された{len(selected_dates)}個の日付で請求書を作成中...")
            self.progress.start()
            self.create_button.config(state="disabled")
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
                from multi_month_invoice import create_multi_month_invoice
                selected_date_objects = [datetime.strptime(date_str, '%Y-%m-%d').date() for date_str in selected_dates]
                if output_format in ['excel', 'both']:
                    excel_path = create_multi_month_invoice(self.selected_file.get(), self.template_file.get(), "統合請求書", selected_date_objects, "excel", self.output_folder.get())
                    created_files.append(excel_path)
                if output_format in ['pdf', 'both']:
                    pdf_path = create_multi_month_invoice(self.selected_file.get(), self.template_file.get(), "統合請求書", selected_date_objects, "pdf", self.output_folder.get())
                    created_files.append(pdf_path)
            else:
                from format_preserving_excel import split_invoice_with_format_preservation
                for date_str in selected_dates:
                    selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
                    if output_format in ['excel', 'both']:
                        excel_path = split_invoice_with_format_preservation(self.selected_file.get(), self.template_file.get(), "個別請求書", selected_date, "excel", self.output_folder.get())
                        created_files.append(excel_path)
                    if output_format in ['pdf', 'both']:
                        pdf_path = split_invoice_with_format_preservation(self.selected_file.get(), self.template_file.get(), "個別請求書", selected_date, "pdf", self.output_folder.get())
                        created_files.append(pdf_path)

            self.root.after(0, lambda: self._handle_create_success(created_files))
        except Exception as e:
            self.root.after(0, lambda e=e: self._handle_create_error(str(e)))

    def _handle_create_success(self, created_files):
        """作成成功処理（メインスレッド）"""
        self.progress.stop()
        self.create_button.config(state="normal")
        self.log_message(f"請求書の作成が完了しました。{len(created_files)}個のファイルを出力しました。")
        for file_path in created_files:
            self.log_message(f"作成: {file_path}")
        messagebox.showinfo("完了", f"請求書の作成が完了しました。\n{len(created_files)}個のファイルを出力しました。")

    def _handle_create_error(self, error_msg):
        """作成エラー処理（メインスレッド）"""
        self.progress.stop()
        self.create_button.config(state="normal")
        self.log_message(f"エラー: {error_msg}")
        messagebox.showerror("エラー", f"請求書の作成に失敗しました: {error_msg}")

    def log_message(self, message):
        """メッセージをログに追加"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.message_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.message_text.see(tk.END)
        self.root.update_idletasks()

def main():
    # TkinterDNDモジュールを使用してTkinterのメインウィンドウを作成
    root = TkinterDnD.Tk()
    app = InvoiceSplitterGUIV3(root)
    root.mainloop()

if __name__ == "__main__":
    main()