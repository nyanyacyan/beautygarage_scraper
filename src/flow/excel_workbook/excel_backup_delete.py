# ==========-==========-========== 標準ライブラリ ==========-==========-==========
# バックアップフォルダやファイルの場所をあつかう
from pathlib import Path
# 現在時刻の取得や日時計算をあつかう
from datetime import datetime, timedelta
# 関数の引数や戻り値の型ヒントに使う
from typing import Iterable

# ==========-==========-========== 外部ライブラリ ==========-==========-==========
# なし（このファイルでは外部ライブラリは直接使わない）

# ==========-==========-========== 自作ライブラリ ==========-==========-==========
# このモジュール専用のロガーを用意する道具
from config.logger import get_logger
# 設定ファイルからバックアップフォルダと保存日数を読み込む
from config.config import BACKUP_PATH, BACKUP_DELETE_DAYS
# バックアップファイル名に使う日時フォーマットを読み込む
from const.const import BACKUP_TIMESTAMP_FORMAT

# ==========-==========-========== このファイル内の定義 ==========-==========-==========
# このモジュール名を使ってロガーを用意する
log = get_logger(__name__)



# ==========-==========-========== クラス定義 ==========-==========-==========
class ExcelBackupDeleter:
    """Excelファイルのバックアップを整理して、古いものを削除するクラス。"""


    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(
        self,
        extensions: Iterable[str] = (".xlsx", ".xlsm"),
    ) -> None:
        """
        バックアップ削除に使う情報を準備する。

        :param extensions: 対象にする拡張子の一覧
        """
        # 設定値からバックアップフォルダの場所を Path に変換して保持する
        self.backup_dir = Path(BACKUP_PATH).expanduser().resolve()
        # 対象とする拡張子をすべて小文字にそろえて保持する
        self.extensions = {ext.lower() for ext in extensions}
        # 処理開始時点の現在日時を保持する
        self.current_time = datetime.now()
        # 何日前より前のファイルを削除対象とするか、その境目の日時を計算しておく
        self.cutoff_time = self.current_time - timedelta(days=BACKUP_DELETE_DAYS)


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _list_backup_files(self) -> list[Path]:
        """バックアップフォルダ内の対象ファイル一覧を返す。"""

        # バックアップフォルダの有無を確認する
        if not self.backup_dir.exists():
            # フォルダがない場合は、その旨をログに残す
            log.info(f"バックアップフォルダが見つからないため、空のリストを返します: {self.backup_dir}")
            # フォルダがなければ削除対象もないので空リストを返す
            return []

        # 条件に合うバックアップファイルを入れておくリストを用意する
        excel_backup_files: list[Path] = []

        # バックアップフォルダ直下の項目をひとつずつ確認する
        for backup_file_path in self.backup_dir.iterdir():
            # ファイルでないもの（フォルダなど）は対象外とする
            if not backup_file_path.is_file():
                continue
            # 拡張子が対象リストに含まれていない場合はスキップする
            if backup_file_path.suffix.lower() not in self.extensions:
                continue
            # 条件に合うファイルを一覧に追加する
            excel_backup_files.append(backup_file_path)

        # ファイル名順にソートしておく（ログやデバッグ時に見やすくするため）
        excel_backup_files = sorted(excel_backup_files)
        # 見つけたバックアップファイルの件数を情報としてログに出す
        log.info(f"バックアップファイルの件数: {len(excel_backup_files)} 件")
        # 集めたバックアップファイル一覧を返す
        return excel_backup_files


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _extract_datetime(self, excel_backup_file_path: Path) -> datetime | None:
        """ファイル名の先頭から日時部分を取り出して datetime に変える。"""

        # 拡張子を除いたファイル名（例: 2025.11.20_10.00.00_test.xlsx → 2025.11.20_10.00.00_test）
        stem = excel_backup_file_path.stem
        # 先頭から日時フォーマットぶんの文字列だけを切り出す
        backup_timestamp_str = stem[:19]

        try:
            # 文字列の日時を、事前に決めたフォーマットで datetime 型に変換する
            return datetime.strptime(backup_timestamp_str, BACKUP_TIMESTAMP_FORMAT)
        except ValueError:
            # フォーマットに合わない名前の場合は、警告ログを出して無視する
            log.warning(f"バックアップファイル名から日時を取得できません: {excel_backup_file_path}")
            # 日時がわからないものは削除判定できないので None を返す
            return None


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _is_delete_target(self, excel_backup_file_path: Path) -> bool:
        """指定されたファイルが削除対象かどうかを調べる。"""

        # ファイル名から作成日時（バックアップ作成日時）を取り出す
        backup_created_time = self._extract_datetime(excel_backup_file_path)

        # 日時が取得できなかったファイルは安全のため削除対象から外す
        if backup_created_time is None:
            return False

        # 設定された「残しておく境目の日時」以前に作られたかどうかで削除判定する
        is_delete_target = backup_created_time <= self.cutoff_time

        # 判定結果（削除するなら True、残すなら False）を返す
        return is_delete_target


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _filter_delete_targets(
        self,
        excel_backup_file_paths: Iterable[Path] | None = None,
    ) -> list[Path]:
        """渡された一覧から削除対象だけを抜き出して返す。"""

        # ファイル一覧が渡されていない場合は、自分でバックアップ一覧を取得する
        if excel_backup_file_paths is None:
            excel_backup_file_paths = self._list_backup_files()

        # 削除対象と判定されたものだけを新しいリストにまとめる
        excel_delete_files = [
            p for p in excel_backup_file_paths
            if self._is_delete_target(p)
        ]

        # 削除対象だけが入ったリストを返す
        return excel_delete_files


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def excel_backup_delete(
        self,
        excel_backup_files: Iterable[Path] | None = None,
    ) -> list[Path]:
        """古いバックアップファイルを削除し、対象ファイル一覧を返す。"""

        # 渡された一覧、または自動取得した一覧から削除対象だけを取り出す
        excel_delete_files = self._filter_delete_targets(excel_backup_files)

        # 実際に削除できた件数を数えるためのカウンタ
        deleted_count = 0

        # 削除対象となった各バックアップファイルを順に処理する
        for excel_delete_file_path in excel_delete_files:
            try:
                # ファイルシステムから実際に削除する
                excel_delete_file_path.unlink()
                # 削除に成功したので件数を 1 増やす
                deleted_count += 1
                # 削除したファイル名をデバッグログに残す
                log.debug(f"バックアップファイルを削除しました: {excel_delete_file_path.name}")
            except OSError:
                # 削除に失敗した場合は、例外情報つきでログに記録する
                log.exception(f"バックアップファイルの削除に失敗しました: {excel_delete_file_path.name}")

        # 削除できた件数をまとめて情報ログとして残す
        log.info(f"バックアップファイルの削除件数: {deleted_count} 件")

        # 削除対象だったファイルの一覧（削除試行したもの）を返す
        return excel_delete_files
