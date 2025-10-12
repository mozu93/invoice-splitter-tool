"""
請求書分割ツール - 共通設定モジュール
共通の定数、設定値、ヘルパー関数を提供
"""

import os
from dataclasses import dataclass
from typing import List


# ===== ファイル設定 =====
DEFAULT_TEMPLATE_FILE = '請求書テンプレート_修正版.xlsx'
CONFIG_FILE = 'config.json'

# ===== エンコーディング設定 =====
# HTML形式xlsファイル読み込み時の試行エンコーディング順序
# 日本の請求書はShift_JISまたはCP932が最も多いため優先
FILE_ENCODINGS = ['shift_jis', 'cp932', 'utf-8', 'euc-jp']

# ===== 請求書レイアウト定数 (0-indexed) =====
# HTMLから読み込んだDataFrameでの行/列インデックス

# 明細セクションヘッダー検索用キーワード
DETAIL_SECTION_HEADER = '使用料金明細'

# 明細データ開始行（ヘッダー行の2行後）
# ※動的に検出されるため、ここでは参考値として記載
DETAIL_START_ROW_OFFSET = 2  # ヘッダーから何行後に明細が始まるか

# 列インデックス（0-indexed）
DATE_COLUMN_INDEX = 1    # B列: 利用日
AMOUNT_COLUMN_INDEX = 7  # H列: 金額


# ===== テンプレートExcelレイアウト定数 (1-indexed) =====
# openpyxlで扱うExcelファイルの行番号（Excelの表示と同じ1ベース）

@dataclass
class TemplateLayout:
    """テンプレートExcelのレイアウト設定"""

    # 明細データ開始行（Excelの行番号）
    detail_start_row: int = 29

    # テンプレート上の明細行終了位置（小計行の直前）
    detail_end_row: int = 34

    # 小計行の初期位置
    subtotal_row: int = 35

    # 基本明細行数（テンプレートに最初から用意されている行数）
    base_detail_rows: int = 6

    @property
    def detail_row_count(self) -> int:
        """テンプレート上の基本明細行数を計算"""
        return self.detail_end_row - self.detail_start_row + 1


# デフォルトテンプレートレイアウト
DEFAULT_LAYOUT = TemplateLayout()


# ===== 金額計算設定 =====
TAX_RATE = 0.10  # 消費税率 10%


# ===== ファイル名生成設定 =====
# ファイル名に使用できない文字
INVALID_FILENAME_CHARS = r'<>:"/\|?*'

# ファイル名の最大長（Windowsの制限）
MAX_FILENAME_LENGTH = 200


# ===== PDF変換設定 =====
# Excel→PDF変換時のタイムアウト（秒）
# PowerShell経由でExcel起動に時間がかかるため60秒に設定
PDF_CONVERSION_TIMEOUT = 60

# Excel COM操作のリトライ設定
EXCEL_COM_RETRY_COUNT = 3
EXCEL_COM_RETRY_DELAY = 1.0  # 秒


# ===== ヘルパー関数 =====

def sanitize_filename(filename: str) -> str:
    """
    ファイル名から無効な文字を削除

    Args:
        filename: 元のファイル名

    Returns:
        サニタイズされたファイル名
    """
    for char in INVALID_FILENAME_CHARS:
        filename = filename.replace(char, '')
    filename = filename.strip()

    # 最大長を超える場合は切り詰め
    if len(filename) > MAX_FILENAME_LENGTH:
        # 拡張子を保持しながら切り詰め
        name, ext = os.path.splitext(filename)
        max_name_length = MAX_FILENAME_LENGTH - len(ext)
        filename = name[:max_name_length] + ext

    return filename


def validate_template_file(template_path: str) -> bool:
    """
    テンプレートファイルの存在とセキュリティを確認

    Args:
        template_path: テンプレートファイルのパス

    Returns:
        存在すればTrue

    Raises:
        FileNotFoundError: テンプレートファイルが見つからない場合
        ValueError: 不正なパスの場合
    """
    validated_path = validate_path_security(template_path, ['.xlsx'])
    return True


def validate_path_security(file_path: str, allowed_extensions: List[str] = None) -> str:
    """
    パストラバーサル攻撃を防ぐための安全なパス検証

    Args:
        file_path: 検証するファイルパス
        allowed_extensions: 許可する拡張子のリスト（例: ['.xls', '.xlsx']）

    Returns:
        正規化された安全なパス

    Raises:
        ValueError: 不正なパスの場合
        FileNotFoundError: ファイルが存在しない場合
    """
    try:
        # パスの正規化
        normalized_path = os.path.normpath(os.path.abspath(file_path))

        # ヌルバイト攻撃の検出
        if '\x00' in file_path:
            raise ValueError("ファイルパスに不正な文字が含まれています")

        # 相対パス記号の検出（正規化後もチェック）
        if '..' in normalized_path.split(os.sep):
            raise ValueError("相対パス記号は使用できません")

        # ファイルの存在確認
        if not os.path.exists(normalized_path):
            raise FileNotFoundError(f"ファイルが見つかりません: {normalized_path}")

        # 拡張子チェック
        if allowed_extensions:
            _, ext = os.path.splitext(normalized_path)
            if ext.lower() not in [e.lower() for e in allowed_extensions]:
                raise ValueError(
                    f"許可されていないファイル形式です: {ext}\n"
                    f"許可されている形式: {', '.join(allowed_extensions)}"
                )

        # シンボリックリンク/ジャンクションの検出（オプション）
        if os.path.islink(normalized_path):
            raise ValueError("シンボリックリンクは使用できません")

        return normalized_path

    except Exception as e:
        raise ValueError(f"パスの検証に失敗しました: {e}") from e


def validate_invoice_file(invoice_path: str) -> bool:
    """
    請求書ファイルの存在とセキュリティを確認

    Args:
        invoice_path: 請求書ファイルのパス

    Returns:
        存在すればTrue

    Raises:
        FileNotFoundError: 請求書ファイルが見つからない場合
        ValueError: 不正なパスの場合
    """
    validated_path = validate_path_security(invoice_path, ['.xls', '.xlsx'])
    return True


def get_output_path(output_folder: str, filename: str) -> str:
    """
    出力ファイルの完全パスを生成

    Args:
        output_folder: 出力フォルダ（空文字列の場合はカレントディレクトリ）
        filename: ファイル名

    Returns:
        完全パス
    """
    if output_folder:
        os.makedirs(output_folder, exist_ok=True)
        return os.path.join(output_folder, filename)
    return filename


# ===== バージョン管理 =====
__version__ = '1.0.0'
