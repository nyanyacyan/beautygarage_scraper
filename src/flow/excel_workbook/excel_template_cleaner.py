# ==========-==========-========== 標準ライブラリ ==========-==========-==========
# Excelファイルの場所（パス）を扱う
from pathlib import Path
# エラー時にアプリを終了させるために使う
import sys

# ==========-==========-========== 外部ライブラリ ==========-==========-==========
# Excelファイル（.xlsx / .xlsm）を読み書きする
from openpyxl import load_workbook
# 列記号（"A" など）を列番号に変換する
from openpyxl.utils import column_index_from_string

# ==========-==========-========== 自作ライブラリ ==========-==========-==========
# 共通のロガー取得処理
from config.logger import get_logger
# エラー内容をポップアップ表示するクラス
from popup.popup_message import ErrorPopup
# 対象列やシート名などの設定値
from const.const import KEY_COLUMNS, WORKSHEET_NAME_TEMPLATE, DATA_START_ROW

# ==========-==========-========== このファイル内の定義 ==========-==========-==========
# このモジュール名を使ってロガーを用意する
log = get_logger(__name__)



# ==========-==========-========== クラス定義 ==========-==========-==========
class ExcelTemplateCleaner:
    """
    Excelファイルの「テンプレート」シートで、
    KEY_COLUMNS（例: A・D・AC・DB）にあたる列の
    DATA_START_ROW 行目以降のセル内容を削除するクラス。
    """


    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(self, excel_file_path: str) -> None:
        """
        :param excel_file_path: 対象とする Excel ファイルのパス（相対パスでも可）
        """
        # Excelファイルのパス文字列をそのまま保持しておく
        self.excel_file_path = excel_file_path
        # ワークブック・ワークシート・絶対パスを取得してインスタンスに保持する
        self.workbook, self.worksheet, self.excel_path = (
            self._load_workbook_and_worksheet()
        )
        # 対象列（KEY_COLUMNS）の列記号を列番号に変換して、あとで再利用できるようにしておく
        self._target_column_indices = [
            column_index_from_string(column) for column in KEY_COLUMNS
        ]


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _load_workbook_and_worksheet(self) -> tuple:
        """
        Excelファイルと、対象となる「テンプレート」シートを準備する。

        戻り値:
            (workbook, worksheet, excel_source_file_path)
        """

        # 渡されたファイルパスを絶対パス（フルパス）に統一する
        excel_source_file_path = Path(self.excel_file_path).expanduser().resolve()

        # ファイルが実際に存在するかどうかを確認する
        if not excel_source_file_path.exists():
            # ファイルがないことをログとポップアップで知らせて、アプリを終了する
            log.error(f"Excelファイルがありません。\n{excel_source_file_path}")
            ErrorPopup(f"Excelファイルがありません。\n{excel_source_file_path}")
            sys.exit(1)

        # 拡張子を小文字で取得する（例: ".xlsx", ".xlsm"）
        suffix = excel_source_file_path.suffix.lower()

        # 拡張子ごとに読み込み方法を切り替える
        if suffix == ".xlsm":
            # マクロ付きのブックとして読み込む（マクロが無くてもそのまま問題なく動作する）
            workbook = load_workbook(excel_source_file_path, keep_vba=True)
        elif suffix == ".xlsx":
            # 通常の Excel ブックとして読み込む
            workbook = load_workbook(excel_source_file_path)
        else:
            # 想定外の拡張子であればエラーとして扱い、ユーザーに通知して終了する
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

        # 設定値で指定されたテンプレートシートが存在するかを確認する
        if WORKSHEET_NAME_TEMPLATE not in workbook.sheetnames:
            # シートが見つからない場合は、ログとポップアップで知らせて終了する
            log.error(f"シート 「{WORKSHEET_NAME_TEMPLATE}」 が見つかりません。")
            ErrorPopup(f"シート 「{WORKSHEET_NAME_TEMPLATE}」 が見つかりません。")
            sys.exit(1)

        # テンプレートシートのワークシートオブジェクトを取得する
        worksheet = workbook[WORKSHEET_NAME_TEMPLATE]

        # ワークブック・ワークシート・絶対パスを呼び出し元に返す
        return workbook, worksheet, excel_source_file_path


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def clear_template_columns(self) -> int:
        """
        「テンプレート」シートの対象列（KEY_COLUMNS）について、
        DATA_START_ROW 行目以降のセル内容を削除する。

        :return: 実際に内容を削除したセル数
        """

        # 実際に値を消したセルの数を数えるカウンタ
        cleared_count = 0

        # DATA_START_ROW 行目から最終行まで順番に処理する
        for row_index in range(DATA_START_ROW, self.worksheet.max_row + 1):
            # 対象列（例: A・D・AC・DB）それぞれを処理する
            for column_index in self._target_column_indices:
                # 対象のセルオブジェクトを取得する
                cell = self.worksheet.cell(row=row_index, column=column_index)

                # 何か値が入っているセルだけを削除対象とする
                if cell.value not in (None, ""):
                    cell.value = None  # セルの中身をクリアする
                    cleared_count += 1  # 削除したセル数を 1 件カウントする




        # 変更内容を Excel ファイルに保存する
        try:
            self.workbook.save(self.excel_path)
        except PermissionError:
            # Excel や他アプリがファイルをつかんでいる可能性が高い
            log.error(
                "テンプレートシートのクリア結果を保存できませんでした。"
                "別のアプリ（Excelなど）でファイルが開かれていないか確認してください。\n"
                f"パス: {self.excel_path}",
                exc_info=True,
            )
            ErrorPopup(
                "テンプレートシートの変更を保存できませんでした。\n"
                "Excelでファイルが開きっぱなしになっていないか確認し、\n"
                "閉じてからもう一度実行してください。\n"
                f"パス: {self.excel_path}"
            )
            sys.exit(1)
        except Exception:
            # それ以外の予期しないエラー
            log.error(
                "テンプレートシートの変更を保存中に予期しないエラーが発生しました。\n"
                f"パス: {self.excel_path}",
                exc_info=True,
            )
            ErrorPopup(
                "テンプレートシートの変更を保存中にエラーが発生しました。\n"
                "一度 Excel を終了してから、もう一度実行してみてください。\n"
                f"パス: {self.excel_path}"
            )
            sys.exit(1)

        # ここまで来たら保存成功
        log.info(
            f"テンプレートシートの A・D・AC・DB 列から {cleared_count} 件のセル内容を削除し保存しました。"
        )

        # 最終的に削除したセルの件数を返す
        return cleared_count

















        # # 変更内容を Excel ファイルに保存する
        # self.workbook.save(self.excel_path)
        # log.info(
        #     f"テンプレートシートの A・D・AC・DB 列から {cleared_count} 件のセル内容を削除し保存しました。"
        # )

        # # 最終的に削除したセルの件数を返す
        # return cleared_count
