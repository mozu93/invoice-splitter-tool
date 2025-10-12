"""
請求書分割ツール - ロギングモジュール
統一されたログ出力とエラー追跡を提供
"""

import logging
import sys
from pathlib import Path
from datetime import datetime
from typing import Optional


# ===== ログ設定 =====
LOG_DIRECTORY = 'logs'
LOG_FILENAME_FORMAT = 'invoice_splitter_{date}.log'
LOG_FORMAT = '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
LOG_DATE_FORMAT = '%Y-%m-%d %H:%M:%S'

# デフォルトログレベル
DEFAULT_LOG_LEVEL = logging.INFO

# センシティブ情報マスキングパターン
SENSITIVE_PATTERNS = [
    # パスワード、トークン、キーなどのパターンをここに追加
    # 現時点ではファイルパスのみなので特に必要なし
]


class InvoiceLogger:
    """請求書分割ツール専用のロガークラス"""

    _instance: Optional['InvoiceLogger'] = None
    _initialized: bool = False

    def __new__(cls):
        """シングルトンパターンで実装"""
        if cls._instance is None:
            cls._instance = super().__new__(cls)
        return cls._instance

    def __init__(self):
        """ロガーの初期化（初回のみ実行）"""
        if self._initialized:
            return

        # ログディレクトリの作成
        self.log_dir = Path(LOG_DIRECTORY)
        self.log_dir.mkdir(exist_ok=True)

        # ログファイル名の生成
        today = datetime.now().strftime('%Y%m%d')
        log_filename = LOG_FILENAME_FORMAT.format(date=today)
        self.log_file = self.log_dir / log_filename

        # ルートロガーの設定
        self.logger = logging.getLogger('InvoiceSplitter')
        self.logger.setLevel(DEFAULT_LOG_LEVEL)

        # ハンドラーが既に追加されている場合は重複を避ける
        if not self.logger.handlers:
            # ファイルハンドラー
            file_handler = logging.FileHandler(
                self.log_file,
                encoding='utf-8',
                mode='a'
            )
            file_handler.setLevel(logging.DEBUG)
            file_formatter = logging.Formatter(LOG_FORMAT, LOG_DATE_FORMAT)
            file_handler.setFormatter(file_formatter)
            self.logger.addHandler(file_handler)

            # コンソールハンドラー
            console_handler = logging.StreamHandler(sys.stdout)
            console_handler.setLevel(logging.INFO)
            console_formatter = logging.Formatter(
                '%(levelname)s: %(message)s'
            )
            console_handler.setFormatter(console_formatter)
            self.logger.addHandler(console_handler)

        self._initialized = True

    def get_logger(self, name: Optional[str] = None) -> logging.Logger:
        """
        指定された名前のロガーを取得

        Args:
            name: ロガー名（Noneの場合はルートロガー）

        Returns:
            Loggerインスタンス
        """
        if name:
            return logging.getLogger(f'InvoiceSplitter.{name}')
        return self.logger

    def debug(self, message: str, **kwargs):
        """デバッグレベルのログ出力"""
        self.logger.debug(message, **kwargs)

    def info(self, message: str, **kwargs):
        """情報レベルのログ出力"""
        self.logger.info(message, **kwargs)

    def warning(self, message: str, **kwargs):
        """警告レベルのログ出力"""
        self.logger.warning(message, **kwargs)

    def error(self, message: str, exc_info: bool = False, **kwargs):
        """
        エラーレベルのログ出力

        Args:
            message: エラーメッセージ
            exc_info: 例外情報を含めるか（デフォルト: False）
        """
        self.logger.error(message, exc_info=exc_info, **kwargs)

    def critical(self, message: str, exc_info: bool = True, **kwargs):
        """
        重大エラーレベルのログ出力

        Args:
            message: エラーメッセージ
            exc_info: 例外情報を含めるか（デフォルト: True）
        """
        self.logger.critical(message, exc_info=exc_info, **kwargs)

    def exception(self, message: str, **kwargs):
        """
        例外情報付きエラーログ出力

        現在の例外情報を自動的に含めます
        """
        self.logger.exception(message, **kwargs)

    @staticmethod
    def mask_sensitive_data(data: str) -> str:
        """
        センシティブ情報をマスキング

        Args:
            data: マスキング対象の文字列

        Returns:
            マスキング済み文字列
        """
        # 現時点では特にマスキング不要だが、将来の拡張のため実装
        masked = data

        # ファイルパスの一部をマスキング（ユーザー名など）
        # 例: C:\Users\username\... → C:\Users\***\...
        if '\\Users\\' in masked or '/Users/' in masked:
            import re
            masked = re.sub(
                r'([\\/]Users[\\/])[^\\/]+',
                r'\1***',
                masked
            )

        return masked


# ===== グローバルロガーインスタンス =====
_logger_instance = InvoiceLogger()


def get_logger(name: Optional[str] = None) -> logging.Logger:
    """
    ロガーインスタンスを取得する便利関数

    Args:
        name: ロガー名（モジュール名を推奨）

    Returns:
        Loggerインスタンス

    使用例:
        from invoice_logger import get_logger
        logger = get_logger(__name__)
        logger.info("処理を開始しました")
    """
    return _logger_instance.get_logger(name)


def log_exception(message: str, exception: Exception):
    """
    例外情報をログに記録する便利関数

    Args:
        message: エラーメッセージ
        exception: 例外オブジェクト

    使用例:
        try:
            risky_operation()
        except Exception as e:
            log_exception("処理中にエラーが発生しました", e)
            raise
    """
    _logger_instance.exception(f"{message}: {str(exception)}")


# ===== バージョン管理 =====
__version__ = '1.0.0'
