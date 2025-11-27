# ==========-==========-========== 標準ライブラリ ==========-==========-==========
# アプリの起動引数を受け取るために使う
import sys

# ==========-==========-========== 外部ライブラリ ==========-==========-==========
# ウィンドウやメッセージダイアログを表示する部品を使う
from PySide6.QtWidgets import QApplication, QMessageBox

# ==========-==========-========== 自作ライブラリ ==========-==========-==========
# なし（このファイルでは自作ライブラリは直接使わない）



# ==========-==========-========== クラス定義 ==========-==========-==========
class ErrorPopup:
    """エラーメッセージを小さなダイアログで表示するクラス。"""


    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(self, error_message: str, title: str = "エラー") -> None:
        """
        インスタンスを作ったタイミングですぐにエラーダイアログを表示する。

        :param error_message: ダイアログに表示するエラーメッセージ
        :param title: ダイアログのタイトル（ウィンドウ上部に表示される文字）
        """
        # インスタンス生成と同時にエラーダイアログを表示する
        self.show_error_popup(error_message, title)


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def show_error_popup(self, error_message: str, title: str = "エラー") -> None:
        """
        エラーメッセージをモーダルダイアログで表示する。

        :param error_message: ダイアログに表示するエラーメッセージ
        :param title: ダイアログのタイトル
        """
        # すでに QApplication が立ち上がっているかどうかを確認する
        app = QApplication.instance()

        # このメソッドの中で QApplication を新しく作ったかどうかを記録する
        created_app = False

        # まだ QApplication が存在しない場合の処理
        if app is None:
            # 新しく QApplication を生成する
            app = QApplication(sys.argv)
            # 「このメソッド内で生成した」という印をつけておく
            created_app = True

        # エラーメッセージをクリティカルダイアログとして表示する
        QMessageBox.critical(
            # 親にするウィンドウは指定しない（単体のダイアログとして表示）
            None,
            # ダイアログのタイトル文字列
            title,
            # ダイアログの本文として表示するエラーメッセージ
            error_message,
        )

        # このメソッド内で QApplication を作成した場合のみ後始末を行う
        if created_app:
            # アプリケーションを終了させてリソースを解放する
            app.quit()
