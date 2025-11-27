# ==========-==========-========== 標準ライブラリ ==========-==========-==========
# ファイルやフォルダのパスを扱う
from pathlib import Path
# プログラムの終了や実行環境を扱う
import sys

# ==========-==========-========== 外部ライブラリ ==========-==========-==========
# Excelファイル（.xlsx / .xlsm）を読み書きする
from openpyxl import load_workbook
# 「A」「AB」といった列の記号を列番号（1, 2, ...）に変える
from openpyxl.utils import column_index_from_string

# ==========-==========-========== 自作ライブラリ ==========-==========-==========
# ログを記録する共通の仕組みを読み込む
from config.logger import get_logger
# エラーをポップアップ表示するためのクラスを読み込む
from popup.popup_message import ErrorPopup
# エラーをポップアップ表示するためのクラスを読み込む
from popup.popup_message import ErrorPopup
# キーとなる列名やシート名・データ開始行などの設定値を読み込む
from const.const import KEY_COLUMNS, WORKSHEET_NAME_TEMPLATE, DATA_START_ROW

# ==========-==========-========== このファイル内の定義 ==========-==========-==========
# このモジュール名を使ってロガーを用意する
log = get_logger(__name__)



# ==========-==========-========== クラス定義 ==========-==========-==========
class ExcelWriter:
    """
    Excel に行データを書き込む処理をまとめたクラス。

    ・指定されたファイル／シートを開く
    ・既存行の「キー列」の組み合わせを一覧化する
    ・キーが重複していない行だけを末尾に追加する
    """


    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(self, excel_file_path: str) -> None:
        """
        :param excel_file_path: 対象とする Excel ファイルのパス（相対パスも可）
        """
        # Excelファイルのパス文字列を保持する
        self.excel_file_path = excel_file_path
        # ワークブック・ワークシート・絶対パスをまとめて取得して保持する
        self.workbook, self.worksheet, self.excel_path = self._load_workbook_and_worksheet()
        # KEY_COLUMNS の列記号（"A" など）を列番号に変換して使い回す
        self._key_column_indices = [
            column_index_from_string(column) for column in KEY_COLUMNS
        ]


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _load_workbook_and_worksheet(self) -> tuple:
        """
        Excelファイルと、書き込み対象となるシートを準備する。

        戻り値:
            (workbook, worksheet, excel_source_file_path)
            workbook               : openpyxl のワークブックオブジェクト
            worksheet              : 書き込み対象シートのオブジェクト
            excel_source_file_path : 対象ファイルの絶対パス（Path）
        """

        # 渡されたファイルパスを絶対パス（フルパス）に変換する
        excel_source_file_path = Path(self.excel_file_path).expanduser().resolve()

        # ファイルが存在するかどうか確認する
        if not excel_source_file_path.exists():
            # ファイルがないことをログに記録する
            log.error(f"Excelファイルがありません。\n{excel_source_file_path}")
            # 画面にもファイルがないことを知らせる
            ErrorPopup(f"Excelファイルがありません。\n{excel_source_file_path}")
            # 処理続行できないのでエラー終了する
            sys.exit(1)

        # 拡張子を小文字で取得する（.xlsx / .xlsm など）
        suffix = excel_source_file_path.suffix.lower()

        try:
            # ファイル形式ごとにブックを読み込む
            if suffix == ".xlsm":
                # マクロ付き拡張子だが、マクロが無くてもそのまま正常とみなす
                # keep_vba=True により、マクロがあれば残し、無ければ何も起こらない
                workbook = load_workbook(excel_source_file_path, keep_vba=True)
            elif suffix == ".xlsx":
                # 通常の Excel ブックとして読み込む
                workbook = load_workbook(excel_source_file_path)
            else:
                # 想定していない拡張子の場合はエラーとして扱う
                log.error(
                    "サポートされていないファイル形式です。\n"
                    f"パス: {excel_source_file_path}\n"
                    f"拡張子: {suffix}"
                )
                ErrorPopup(
                    "サポートされていないファイル形式です。\n"
                    "Excel 形式（.xlsx / .xlsm）のファイルを指定してください。\n"
                    f"パス: {excel_source_file_path}"
                )
                sys.exit(1)

        except PermissionError:
            # 別のプロセス（Excelなど）がファイルをつかんでいる可能性が高い場合
            log.error(
                "Excelファイルを読み込めませんでした。"
                "別のアプリで開かれていないか確認してください。\n"
                f"パス: {excel_source_file_path}",
                exc_info=True,
            )
            ErrorPopup(
                "Excelファイルを開けませんでした。\n"
                "Excelでファイルが開きっぱなしになっていないか確認し、\n"
                "閉じてからもう一度実行してください。\n"
                f"パス: {excel_source_file_path}"
            )
            sys.exit(1)

        except Exception:
            # それ以外の予期しないエラー
            log.error(
                "Excelファイルの読み込み中に予期しないエラーが発生しました。\n"
                f"パス: {excel_source_file_path}",
                exc_info=True,
            )
            ErrorPopup(
                "Excelファイルの読み込み中にエラーが発生しました。\n"
                "Excelを一度終了してから、もう一度実行してみてください。\n"
                f"パス: {excel_source_file_path}"
            )
            sys.exit(1)

        # シート名一覧に、テンプレート用シートが含まれているか確認する
        if WORKSHEET_NAME_TEMPLATE not in workbook.sheetnames:
            # シートが見つからないことをログに記録する
            log.error(
                f"シート 「{WORKSHEET_NAME_TEMPLATE}」 が見つかりません。"
            )
            # 画面にもシートがないことを知らせる
            ErrorPopup(
                f"シート 「{WORKSHEET_NAME_TEMPLATE}」 が見つかりません。"
            )
            # 想定どおりのシートがないのでエラー終了する
            sys.exit(1)

        # 名前を指定してテンプレート用のシートを取り出す
        worksheet = workbook[WORKSHEET_NAME_TEMPLATE]

        # ワークブック・ワークシート・絶対パスを呼び出し元に返す
        return workbook, worksheet, excel_source_file_path


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _normalize_key_value(self, value) -> str:
        """
        キー比較用に値をそろえるヘルパー。

        ・None → 空文字
        ・文字列 → 前後の空白を削除
        ・それ以外 → 文字列化して前後の空白を削除
        """
        # None は空文字として扱う
        if value is None:
            return ""
        # 文字列は前後の空白を削除する
        if isinstance(value, str):
            return value.strip()
        # それ以外は文字列に変換してから前後の空白を削除する
        return str(value).strip()


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _get_existing_row_keys(self) -> tuple[set[tuple], int]:
        """
        すでに Excel に存在する行の「キー列の組み合わせ」を集める。

        戻り値:
            (既存キーのセット, KEY_COLUMNS のどれかに値が入っている最後の行番号)

            既存キー:
                {("A列の値", "D列の値", ...), ...} のようなタプルのセット
            最後の行番号:
                KEY_COLUMNS のどれかに値が入っている行のうち、もっとも下の行番号
        """

        # 既存のキー（行の識別用の組み合わせ）を入れておく入れ物
        existing_keys: set[tuple] = set()

        # 「まだデータがない」ことを表す初期値
        last_row = DATA_START_ROW - 1

        # シートのデータ行を先頭から最後まで順に読み込む
        for row_index, row_values in enumerate(
            self.worksheet.iter_rows(
                # どの行から見るか（設定値 DATA_START_ROW から）
                min_row=DATA_START_ROW,
                # どの行まで見るか（シートの最終行まで）
                max_row=self.worksheet.max_row,
                # Cellオブジェクトではなく、セルの「値」だけを受け取る
                values_only=True,
            ),
            start=DATA_START_ROW,  # 実際の行番号として数える
        ):
            # 行そのものが None（何もない）の場合はスキップする
            if row_values is None:
                continue

            # キー列の値を順番に入れていくためのリスト
            key_values = []

            # それぞれのキー列番号について処理する
            for idx in self._key_column_indices:
                # 行の中にその列番号が含まれているか確認する
                if idx <= len(row_values):
                    # 列番号に対応する値を取り出してリストに追加する
                    key_values.append(row_values[idx - 1])
                else:
                    # 行のセル数が足りない場合は「空（None）」として扱う
                    key_values.append(None)

            # キー比較用に値を正規化する（None→""、文字列はstrip など）
            normalized_key_values = [
                self._normalize_key_value(value) for value in key_values
            ]

            # すべてのキー列が空の場合はキーとして採用しない
            if all(value == "" for value in normalized_key_values):
                # 実質的にデータがない行なのでスキップする
                continue

            # キー列の組み合わせをタプルにして、既存キー一覧に追加する
            existing_keys.add(tuple(normalized_key_values))
            # この行は KEY_COLUMNS のどれかに値があるので「最後の行候補」として記録する
            last_row = row_index

        # 集めた既存のキーのセットと、最後の行番号を返す
        return existing_keys, last_row


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _append_non_duplicate_rows(
        self,
        row_dicts,
        existing_keys: set[tuple],
        last_row: int,
    ) -> int:
        """
        重複していない行だけを Excel に追加する。

        :param row_dicts: 追加したい行の一覧
                        例) [{"A": 値, "D": 値, ...}, ...]
        :param existing_keys: すでに存在しているキーのセット
        :param last_row: 既存データの「一番下の行番号」
        :return: 実際に追加できた行数
        """

        # 実際に追加した行数をカウントする
        added_count = 0

        # 追加候補の行を1件ずつ処理する
        for row_dict in row_dicts:
            # キーとして使う列の値だけを取り出し、比較用に正規化する
            key_values = [
                self._normalize_key_value(row_dict.get(column))
                for column in KEY_COLUMNS
            ]
            # キー列の組み合わせをタプルにまとめる
            key = tuple(key_values)

            # すでに同じキーが登録されているか確認する
            if key in existing_keys:
                # 重複している行はスキップし、その内容をログに残す
                log.info(f"重複のためスキップ: {key}")
                continue

            # 追記する行番号を1行分進める
            last_row += 1

            # 書き込み対象の各列に値をセットしていく
            for column_letter, column_index in zip(KEY_COLUMNS, self._key_column_indices):
                # 行データの中から、対象列に対応する値を取り出す
                column_value = row_dict.get(column_letter)
                # 指定した行・列のセルに値を書き込む
                self.worksheet.cell(
                    row=last_row,
                    column=column_index,
                    value=column_value,
                )

            # 新しく追加した行のキーを「既存キー」に追加する
            existing_keys.add(key)
            # 追加した行数を1増やす
            added_count += 1

        # 最終的に追加できた行数を返す
        return added_count


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def excel_write(self, row_dicts) -> None:
        """
        渡された行データを Excel に書き込む。

        ・既存行のキー一覧を作成
        ・重複していない行のみを追加
        ・ブックを保存
        """

        # 既存の行のキー一覧と、データが入っている最終行番号を取得する
        existing_keys, last_row = self._get_existing_row_keys()

        # 重複を避けながら行を追加し、追加できた件数を受け取る
        added_count = self._append_non_duplicate_rows(
            row_dicts=row_dicts,
            existing_keys=existing_keys,
            last_row=last_row,
        )

        # 変更した内容を Excel ファイルに保存する
        try:
            self.workbook.save(self.excel_path)
        except PermissionError:
            # Excel や他のアプリがファイルをつかんでいる可能性が高い
            log.error(
                "Excelファイルを保存できませんでした。"
                "別のアプリで開かれていないか確認してください。\n"
                f"パス: {self.excel_path}",
                exc_info=True,
            )
            ErrorPopup(
                "Excelファイルを保存できませんでした。\n"
                "Excelでファイルが開きっぱなしになっていないか確認し、\n"
                "閉じてからもう一度実行してください。\n"
                f"パス: {self.excel_path}"
            )
            sys.exit(1)
        except Exception:
            # その他の予期しないエラー
            log.error(
                "Excelファイルの保存中に予期しないエラーが発生しました。\n"
                f"パス: {self.excel_path}",
                exc_info=True,
            )
            ErrorPopup(
                "Excelファイルの保存中にエラーが発生しました。\n"
                "Excelを一度終了してから、もう一度実行してみてください。\n"
                f"パス: {self.excel_path}"
            )
            sys.exit(1)

        # 何行追加できたかを情報ログとして残す
        log.info(f"Excelファイルに {added_count} 行追加し保存しました。")
