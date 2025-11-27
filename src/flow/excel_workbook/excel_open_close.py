# ==========-==========-========== 標準ライブラリ ==========-==========-==========
# OSやPythonの動作環境・終了コードなどをあつかう
import sys
# ファイルやフォルダの場所（パス）をあつかう
from pathlib import Path

# ==========-==========-========== 外部ライブラリ ==========-==========-==========
# 実行環境が Windows かどうかで処理を切り替える
if sys.platform == "win32":
    # Windows の Excel を操作するためのライブラリを読み込む
    import win32com.client as win32
else:
    # Windows 以外では Excel 自動操作は使わないので空の値を入れておく
    win32 = None

# ==========-==========-========== 自作ライブラリ ==========-==========-==========
# ログを出力するための共通の仕組みを読み込む
from config.logger import get_logger
# エラーをポップアップ表示するためのクラスを読み込む
from popup.popup_message import ErrorPopup

# ==========-==========-========== このファイル内の定義 ==========-==========-==========
# このモジュール名を使ってロガーを用意する
log = get_logger(__name__)



# ==========-==========-========== クラス定義 ==========-==========-==========
class ExcelOpenCloser:
    """Excelファイルを開く処理と閉じる処理をまとめたクラス。"""


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    # パスの形をそろえる処理をまとめたメソッド
    def _excel_resolve_file_path(self, excel_file_path: str) -> Path:
        """渡されたパスを絶対パスにそろえる（Windows風の \ も / にそろえる）。"""

        # Windows でよく使う「\」を「/」に置き換えて表記をそろえる
        normalized_path = excel_file_path.replace("\\", "/")

        # ~（ホーム）や相対パスをふくめて絶対パス（フルパス）に変換する
        resolved_path = Path(normalized_path).expanduser().resolve()

        # 整えた絶対パス（Path 型）を呼び出し元に返す
        return resolved_path


    def excel_open(self, excel_file_path: str) -> None:
        """OS にあわせて Excel ファイルを開く。"""

        # 自動で表示したいシートの名前を決めておく
        excel_open_sheet_name = "テンプレート"

        # Windows のときの処理（win32 で Excel を操作する）
        if sys.platform == "win32":
            # Excel アプリ本体を操作するためのオブジェクトを取得する
            excel_app = win32.Dispatch("Excel.Application")

            # Workbooks が無い場合は Excel/Office 側の異常とみなす
            if not hasattr(excel_app, "Workbooks"):
                log.error(
                    "Excel.Application に Workbooks 属性が見つかりません。"
                    "Excel / Office のインストール状態を確認してください。"
                )
                ErrorPopup(
                    "Excel を制御できませんでした。\n"
                    "Office のインストール状態や、Excel が正しく起動できるかを\n"
                    "確認してください。"
                )
                sys.exit(1)

            # 渡されたパスを絶対パスにそろえる
            excel_file_resolved_path = self._excel_resolve_file_path(excel_file_path)

            try:
                # 絶対パスを使ってブック（Excelファイル）を開く
                workbook = excel_app.Workbooks.Open(str(excel_file_resolved_path))
            except Exception:
                # ここでのエラーは「Excel側で開きっぱなし」「Excelの内部エラー」などが想定される
                log.error(
                    "Excelファイルを Excel.Application から開く際にエラーが発生しました。\n"
                    "Excel 側でファイルが開いたままになっていないか、\n"
                    "または Excel 自体に問題がないか確認してください。\n"
                    f"パス: {excel_file_resolved_path}",
                    exc_info=True,
                )
                ErrorPopup(
                    "Excelファイルを開けませんでした。\n"
                    "別の Excel ウィンドウで開きっぱなしになっていないか確認し、\n"
                    "一度 Excel を終了してからもう一度実行してください。\n"
                    f"パス: {excel_file_resolved_path}"
                )
                sys.exit(1)

            # ここから下は「正常に workbook が開けた場合」の処理（従来どおり）
            # 開いたブックの「ファイル名だけ」を取り出してログに残す
            excel_file_name = excel_file_resolved_path.name

            # Excel を画面に表示（非表示で起動していた場合に備える）
            excel_app.Visible = True

            # 可能であれば指定シートをアクティブにする（従来の try/except そのまま）
            try:
                workbook.Worksheets(excel_open_sheet_name).Activate()
            except Exception:
                log.warning(f"worksheet '{excel_open_sheet_name}' がありません。")

            # 開いたブックの「ファイル名だけ」を取り出してログに残す
            excel_file_name = Path(excel_file_resolved_path).name
            log.info(f"Excelファイルを開きます: {excel_file_name}")

            # Excel の画面をユーザーに見えるようにする
            excel_app.Visible = True
            try:
                # 決めておいたシート名のシートをアクティブ（前面）にする
                workbook.Worksheets(excel_open_sheet_name).Activate()
            except Exception:
                # シート名が見つからない場合は警告ログを出す
                log.warning(f"worksheet '{excel_open_sheet_name}' がありません。")

        # Mac のときの処理（Excel 自動操作は行わず、メッセージだけ出す）
        elif sys.platform == "darwin":
            # 渡されたパスを絶対パスにそろえる
            # path = self._resolve_path(file_path)
            path = self._excel_resolve_file_path(excel_file_path)
            # Mac では Excel を自動で開かないことをログに出して知らせる
            log.info(
                "Mac環境のため、Excelを自動で開く処理はスキップします。"
                f"\n必要であれば手動で開いてください: {path}"
            )

        # 上記以外の OS のときの処理（サポート外として扱う）
        else:
            # このクラスでは対応していない OS であることを警告ログに出す
            log.warning("このOSには対応していません。")


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    # Excelファイルを閉じる処理をまとめたメソッド
    def excel_close(self, excel_file_path: str) -> None:
        """OS にあわせて Excel ファイルを閉じる。

        想定：
        - 対象のブックが開かれていればそのブックを閉じる
        - その結果、他のブックが 1 つも開かれていなければ
          Excel アプリケーション自体も終了する
        """

        # Windows のときの処理（win32 で起動済みの Excel を探す）
        if sys.platform == "win32":
            try:
                # すでに起動している Excel アプリを取得する
                excel_app = win32.GetActiveObject("Excel.Application")
            except Exception:
                # Excel 自体が起動していない場合は、何もせずログだけ残す
                log.info("Excelが起動していないため、閉じる処理はスキップします。")
                return

            # 渡された Excel ファイルのパスを絶対パスにそろえ、小文字に変える
            excel_path = str(self._excel_resolve_file_path(excel_file_path)).lower()

            # 「対象ブックを閉じられたかどうか」のフラグ
            target_closed = False

            # 起動中の Excel で開かれているすべてのブックを順番に確認する
            for wb in excel_app.Workbooks:
                # それぞれのブックのフルパスを絶対パスにそろえ、小文字に変える
                excel_target_path = str(
                    self._excel_resolve_file_path(wb.FullName)
                ).lower()

                # 渡されたパスと同じファイルかどうかを比較する
                if excel_target_path == excel_path:
                    # 一致したブックのファイル名だけを取り出す
                    excel_file_name = Path(wb.FullName).name
                    # 対象のブックを閉じることをログに出す
                    log.info(f"Excelファイルを閉じます: {excel_file_name}")
                    # 変更を保存せずにブックを閉じる
                    wb.Close(SaveChanges=False)
                    target_closed = True
                    # 対象のブックが見つかったのでループを抜ける
                    break

            # 対象ファイルが Excel で開かれていなかった場合
            if not target_closed:
                log.info(
                    "指定されたExcelファイルは開かれていなかったため、"
                    "ブックのクローズ処理はスキップしました。"
                )
                return

            # ここまでで対象ブックは閉じられている想定
            # 他にブックが 1 つも残っていなければ Excel アプリも終了する
            if excel_app.Workbooks.Count == 0:
                log.info(
                    "対象ブックのみが開かれていたため、"
                    "Excelアプリケーションを終了します。"
                )
                excel_app.Quit()

        # Mac のときの処理（Excel 自動操作は行わず、メッセージだけ出す）
        elif sys.platform == "darwin":
            # 渡されたパスを絶対パスにそろえる
            path = self._excel_resolve_file_path(excel_file_path)

            # Mac では Excel を自動で閉じないことをログに出して知らせる
            log.info(
                "Mac環境のため、Excelを自動で閉じる処理はスキップします。"
                f"\n必要であれば手動で閉じてください: {path}"
            )

        # 上記以外の OS のときの処理（サポート外として扱う）
        else:
            # このクラスでは対応していない OS であることを警告ログに出す
            log.warning(
                "このOSには対応していないため、Excelを閉じる処理は行いません。"
            )

