# ==========-==========-========== 標準ライブラリ ==========-==========-==========
# ログインに使う設定ファイル（config_login.json）を読み込む
import json
# 画面表示の完了を待つための「少し待つ」処理に使う
import time
# ファイルやフォルダの場所を安全に扱う
from pathlib import Path
# エラー時にアプリを終了するために使う
import sys

# ==========-==========-========== 外部ライブラリ ==========-==========-==========
# Chrome などのブラウザを自動操作する
from selenium import webdriver
# Chrome の起動オプションを設定する
from selenium.webdriver.chrome.options import Options
# 要素の検索方法（XPATH など）を指定する
from selenium.webdriver.common.by import By
# 要素が見つからなかったときの例外
from selenium.common.exceptions import NoSuchElementException

# ==========-==========-========== 自作ライブラリ ==========-==========-==========
# プロジェクト共通のログ出力機能を使う
from config.logger import get_logger
# エラー内容をポップアップで表示する
from popup.popup_message import ErrorPopup

# ==========-==========-========== このファイル内の定義 ==========-==========-==========
# このモジュール名を使ってロガーを用意する
log = get_logger(__name__)

# このファイルの場所を基準に、プロジェクトルートと設定ファイルのパスを求める
# 例: .../project/src/flow/login/open_login.py → .../project/credentials/config_login.json
CURRENT_FILE = Path(__file__).resolve()                 # 現在のファイルの絶対パスを取得する
PROJECT_ROOT = CURRENT_FILE.parents[3]                  # プロジェクトのルートフォルダを推測する
CONFIG_PATH = PROJECT_ROOT / "credentials" / "config_login.json"  # ログイン設定ファイルのフルパス



# ==========-==========-========== クラス定義 ==========-==========-==========
class BeautyGarageLogin:
    """ビューティガレージにログインするためのクラス。"""


    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(self, config_path: Path = CONFIG_PATH) -> None:
        # ログイン設定ファイルの場所を保持する
        self.config_path = config_path
        # 設定ファイルからログイン情報（メールアドレスなど）を読み込む
        self.config = self._load_login_config()
        # ブラウザ（Chrome WebDriver）を起動して準備しておく
        self.driver = self._create_driver()


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _load_login_config(self) -> dict:
        """config_login.json を読み込み、辞書型で返す。"""
        try:
            # JSON ファイルを開き、中身を辞書として読み込む
            with self.config_path.open(encoding="utf-8") as f:
                data = json.load(f)
            # 読み込んだ設定情報（メールアドレス・パスワードなど）を返す
            return data
        except FileNotFoundError:
            # ファイルが見つからない場合：ログ + ユーザー向けポップアップを表示してから終了する
            message = f"ログイン設定ファイルが見つかりません。\n{self.config_path}"
            log.error(message)
            ErrorPopup(message)
            sys.exit(1)
        except json.JSONDecodeError:
            # JSON が壊れている／形式が不正な場合：ログ + ユーザー向けポップアップを表示してから終了する
            message = f"ログイン設定ファイルのJSON形式が不正です。\n{self.config_path}"
            log.error(message)
            ErrorPopup(message)
            sys.exit(1)


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _create_driver(self) -> webdriver.Chrome:
        """WebDriver を初期化して返す（常に最大化で起動する）。"""
        # ブラウザ起動オプションを準備する
        options = Options()

        # 起動時にウィンドウを最大化するオプションを付ける
        options.add_argument("--start-maximized")

        # Chrome の WebDriver インスタンスを作成する
        driver = webdriver.Chrome(options=options)

        # 念のため、起動後にも最大化を試みる（環境依存の揺らぎ対策）
        try:
            driver.maximize_window()
        except Exception:
            # 最大化に失敗しても致命的ではないのでデバッグログだけ残す
            log.debug("driver.maximize_window() に失敗しましたが、処理は継続します。")

        log.debug("Chrome WebDriver を作成しました。（ウィンドウ最大化で起動）")
        # 作成した driver を呼び出し元に返す
        return driver


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _is_login_success(self) -> bool:
        """
        ログイン結果を判定する。
        - 「ログアウト」という文字があれば成功とみなす
        - URLに /login が残っていてエラーメッセージっぽい文言があれば失敗
        - それ以外で /login から別URLに遷移していれば成功とみなす
        """
        log.info("ログイン結果を判定します。")
        time.sleep(3)  # ログインボタン押下後の画面反映を待つ

        # 現在開いているページの URL を取得する
        current_url = self.driver.current_url
        log.debug(f"現在のURL: {current_url}")

        # 1. 画面上に「ログアウト」が表示されていれば成功と判断する
        try:
            logout_elems = self.driver.find_elements(
                By.XPATH, "//*[contains(text(),'ログアウト')]"
            )
            if logout_elems:
                log.debug("画面上に『ログアウト』が見つかりました。")
                return True
        except Exception as e:
            # 要素検索そのものに失敗した場合は、デバッグ用にログを出しておく
            log.debug(f"ログアウト要素の検索で例外が発生しました: {e}")

        # 2. まだログインページ（/login）にいて、エラー文言があれば失敗とみなす
        if "/login" in current_url:
            log.debug("まだ /login ページ上にいます。エラーメッセージを確認します。")
            try:
                # 代表的なエラーメッセージ文言をまとめて探す
                error_elems = self.driver.find_elements(
                    By.XPATH,
                    "//*[contains(text(),'メールアドレス') and contains(text(),'パスワード')]"
                    " | //*[contains(text(),'もう一度ご確認')]"
                    " | //*[contains(text(),'ログインできませんでした')]",
                )
                if error_elems:
                    log.debug("ログインエラーメッセージらしき要素を検出しました。")
                    return False
            except Exception as e:
                # エラー要素の検索に失敗した場合は、ログを残して失敗扱いにする
                log.debug(f"エラー要素の検索で例外が発生しました: {e}")
                return False

        # 3. /login 以外の URL に遷移していれば成功とみなす
        success = "/login" not in current_url
        log.debug(f"URLに /login が含まれているか判定: success = {success}")
        return success


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def run(self) -> None:
        """ログイン処理の一連の流れを実行する。"""
        log.info("ログイン処理を開始します。")

        # 設定ファイルからログイン情報を取得する
        email = self.config.get("email")
        password = self.config.get("password")
        login_url = self.config.get("login_url")

        # 必須情報（メールアドレス・パスワード）が揃っているか簡易チェックする
        if not email or not password:
            self._abort_with_error(
                "メールアドレスまたはパスワードが設定ファイルに正しく設定されていません。"
            )

        # ログインページを開く
        log.info(f"ログインページを開きます。 url = {login_url}")
        try:
            self.driver.get(login_url)
        except Exception as e:
            # ネットワークエラーやブラウザ起動失敗などをまとめて扱う
            message = (
                "ログインページの表示に失敗しました。\n"
                f"URL: {login_url}\n"
                f"詳細: {e}"
            )
            log.error(message)
            ErrorPopup(message)
            sys.exit(1)

        # ページの読み込み完了を少し待つ
        time.sleep(2)

        # ラベルのテキストから直後の input 要素を取得する（メールアドレスとパスワード）
        log.info("メールアドレス入力欄とパスワード入力欄を探します。")
        try:
            email_input = self.driver.find_element(
                By.XPATH, "//*[contains(text(),'メールアドレス')]/following::input[1]"
            )
            password_input = self.driver.find_element(
                By.XPATH, "//*[contains(text(),'パスワード')]/following::input[1]"
            )
        except NoSuchElementException:
            # URL が変わった / ページ構造が変わった / 全然別ページに飛ばされた など
            message = (
                "ログインページの構成が変更されたか、ログインURLが誤っている可能性があります。\n"
                "メールアドレス／パスワード入力欄が見つかりません。"
            )
            log.error(message)
            ErrorPopup(message)
            sys.exit(1)

        log.debug("入力欄の要素取得が完了しました。")

        # ログイン情報を実際の入力欄に流し込む
        log.info("メールアドレスとパスワードを入力します。")
        email_input.clear()          # 既に値が入っていた場合に備えて一度クリアする
        email_input.send_keys(email)  # メールアドレスを入力する

        password_input.clear()       # パスワード欄も同様にクリアする
        password_input.send_keys(password)  # パスワードを入力する

        # ログインボタンを押す
        log.info("ログインボタンをクリックします。")
        login_button = self.driver.find_element(
            By.XPATH,
            "//button[contains(.,'ログイン')]"
            " | //input[@type='submit' and contains(@value,'ログイン')]",
        )
        login_button.click()

        # 成功 / 失敗を判定する
        if self._is_login_success():
            log.info("ログインに成功しました。")
            # 成功時は画面を開いたまま（driver.quit は呼ばない）
        else:
            # 失敗時はユーザーに知らせてアプリを終了する
            message = (
                "ログインに失敗しました。メールアドレスまたはパスワードを確認してください。"
            )
            log.error(message)
            ErrorPopup(message)
            sys.exit(1)
