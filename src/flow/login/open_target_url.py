# ==========-==========-========== 標準ライブラリ ==========-==========-==========
# config_login.json（設定ファイル）の中身を読み込むために使う
import json
# ファイルやフォルダのパスを安全に扱う
from pathlib import Path

# ==========-==========-========== 外部ライブラリ ==========-==========-==========
# 既にログイン済みの WebDriver を受け取るための型ヒント
from selenium.webdriver.remote.webdriver import WebDriver

# ==========-==========-========== このファイル内の共通定義 ==========-==========-==========
# このファイル（open_target_url.py）の絶対パスを取得する
CURRENT_FILE = Path(__file__).resolve()
# プロジェクトのルートフォルダを推測する（.../src/flow/login/ から 3 つ上の階層）
PROJECT_ROOT = CURRENT_FILE.parents[3]
# プロジェクトルート配下の credentials/config_login.json へのパスを組み立てる
CONFIG_PATH = PROJECT_ROOT / "credentials" / "config_login.json"



# ==========-==========-========== クラス定義 ==========-==========-==========
class TargetPageMover:
    """config_login.json から URL を読み取り、そのページへ移動させるクラス。"""


    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(self, config_path: Path = CONFIG_PATH) -> None:
        """設定ファイルのパスを受け取り、インスタンスに保持する。"""
        # どの設定ファイルを読むか（通常はデフォルトの config_login.json）を覚えておく
        self.config_path = config_path


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def move_to_target_page(self, driver: WebDriver) -> None:
        """設定ファイルの URL に、渡された driver のタブで移動する。"""
        # 設定ファイル（JSON）を開き、辞書型として読み込む
        with self.config_path.open(encoding="utf-8") as f:
            config = json.load(f)

        # JSON の中身から URL を取得（例: "target_url" キー）
        # ※ キー名が変わるとここも修正が必要になる
        target_url = config["target_url"]

        # 新しい driver は作らず、ログイン済みなど状態を引き継いだ
        # 「渡された driver」をそのまま使って目的のページに移動する
        driver.get(target_url)
