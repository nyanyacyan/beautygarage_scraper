# ==========-==========-========== 標準ライブラリ ==========-==========-==========
# バックアップ元・バックアップ先のパスを表すために使う
from pathlib import Path
# バックアップファイル名に現在日時を組み込むために使う
from datetime import datetime
# 実際にファイルをコピーしてバックアップを作るために使う
import shutil
# 致命的なエラー時にアプリケーションを終了させるために使う
import sys

# ==========-==========-========== 外部ライブラリ ==========-==========-==========
# なし（このファイルでは外部ライブラリは直接使わない）

# ==========-==========-========== 自作ライブラリ ==========-==========-==========
# このモジュール専用のログ出力を行う道具を読み込む
from config.logger import get_logger
# エラー内容をポップアップでユーザーに知らせる道具を読み込む
from popup.popup_message import ErrorPopup
# 設定ファイルから Excel とバックアップフォルダのパスを読み込む
from config.config import EXCEL_PATH, BACKUP_PATH
# バックアップファイル名に使う日時の書式を読み込む
from const.const import BACKUP_TIMESTAMP_FORMAT

# ==========-==========-========== このファイル内の定義 ==========-==========-==========
# このモジュール名を使ってロガーを用意する
log = get_logger(__name__)



# ==========-==========-========== クラス定義 ==========-==========-==========
class ExcelBackupCreator:
    """指定された Excel ファイルのバックアップを作成するクラス。"""


    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(
        self, excel_file_path: str = EXCEL_PATH, backup_dir_path: str = BACKUP_PATH
    ) -> None:
        """
        バックアップ元ファイルとバックアップ先フォルダの場所を覚えておく。

        :param excel_file_path: バックアップしたい元の Excel ファイルのパス
        :param backup_dir_path: バックアップファイルを保存するフォルダのパス
        """
        # 元の Excel ファイルのパス文字列をそのまま保持する
        self.excel_file_path = excel_file_path
        # バックアップフォルダのパス文字列をそのまま保持する
        self.backup_dir_path = backup_dir_path


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def excel_backup_create(self) -> None:
        """現在の Excel ファイルを別名でコピーしてバックアップを作成する。"""

        # 元ファイルのパス文字列を Path 型に変換し、~ や相対パスを解決する
        excel_source_file_path = Path(self.excel_file_path).expanduser().resolve()

        # バックアップ元の Excel ファイルが実在するかどうかを確認する
        if not excel_source_file_path.exists():

            # 元ファイルが見つからなかったことをログに残す
            log.error(
                f"バックアップ元のExcelファイルがありません。\n{excel_source_file_path.name}"
            )

            # 元ファイルが見つからなかったことをユーザーにポップアップで伝える
            ErrorPopup(
                f"バックアップ元のExcelファイルがありません。\n{excel_source_file_path.name}"
            )

            # これ以上処理できないため、アプリをエラー終了させる
            sys.exit(1)

        # バックアップを保存するフォルダの Path を作成・正規化する
        backup_folder_path = Path(self.backup_dir_path).expanduser().resolve()
        # バックアップ先フォルダが存在しない場合は、親フォルダごと作成する
        backup_folder_path.mkdir(parents=True, exist_ok=True)

        # バックアップ用ファイル名に使う現在日時文字列を指定フォーマットで作る
        backup_timestamp = datetime.now().strftime(BACKUP_TIMESTAMP_FORMAT)
        # 日時文字列と元ファイル名をつなげて、バックアップファイル名を作成する
        excel_backup_filename = f"{backup_timestamp}_{excel_source_file_path.name}"

        # バックアップ先フォルダとファイル名を組み合わせて保存パスを作る
        excel_backup_file_path = backup_folder_path / excel_backup_filename

        # 実際にバックアップファイルを作成する処理をまとめて行う
        try:
            # 元の Excel ファイルをバックアップ先パスにコピーする
            shutil.copy2(excel_source_file_path, excel_backup_file_path)
        except Exception:
            # コピー処理そのものが失敗した場合はエラーとしてログに記録する
            log.error("バックアップの作成に失敗しました。")

            # 同じ内容をユーザーにもポップアップで知らせる
            ErrorPopup("バックアップの作成に失敗しました。")

            # 失敗した場合はここで処理を終える
            return

        # バックアップ作成に成功したこととファイル名を情報ログとして残す
        log.info(
            f"Excelファイルをバックアップしました: {excel_backup_file_path.name}",
        )
