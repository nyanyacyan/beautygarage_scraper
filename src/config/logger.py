# ==========-==========-========== 標準ライブラリ ==========-==========-==========
# 標準の logging 機能を使ってログを記録する
import logging
# アプリの終了コードや実行環境をあつかう
import sys
# 日付と時間をあつかう（ログファイル名や区切りに使う）
from datetime import datetime
# ファイルやフォルダの場所をあつかう（ログ保存先のパス操作に使う）
from pathlib import Path
# 型ヒント用の道具（Optional, Set など）
from typing import Optional, Set

# ==========-==========-========== 外部ライブラリ ==========-==========-==========
# なし（このファイルでは外部ライブラリは直接使わない）

# ==========-==========-========== 自作ライブラリ ==========-==========-==========
# なし（このファイルでは自作ライブラリは直接使わない）

# ==========-==========-========== 設定値 ==========-==========-==========
# ログ全体の基本レベル（DEBUG/INFO/...）を決める
LOG_LEVEL: int = logging.DEBUG

# 端末の文字色を元に戻すための ANSI コード
_RESET = "\x1b[0m"

# ログレベルごとに使う色（#RRGGBB 形式）を定義しておく
_LEVEL_COLORS = {
    logging.DEBUG: "#0050DB",
    logging.INFO: "#10CC10",
    logging.WARNING: "#CCCC00",
    logging.ERROR: "#FF0000",
    logging.CRITICAL: "#AA00FF",
}

# 「【DEBUG】」などのレベル表示部分の幅をそろえるために最大幅を計算しておく
_LEVEL_TAG_WIDTH = max(
    len(f"【{name}】") for name in ("DEBUG", "INFO", "WARNING", "ERROR", "CRITICAL")
)

# その日のログファイルに「セッション開始」の区切りを書いたかどうかを覚えておく
_SESSION_INITED: Set[Path] = set()



# ==========-==========-========== クラス定義 ==========-==========-==========
class _ColorUtil:
    """色指定用の ANSI 文字列を作るための小さなユーティリティクラス。"""


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def hex_to_ansi_fg(self, hex_color: Optional[str]) -> str:
        """#RRGGBB を 端末の色指定(ANSI) に変える。失敗したら空文字。"""

        # 色コードが None や空文字のときは、そのまま色なしを返す
        if not hex_color:
            return ""

        # 前後の空白を取りのぞいてから処理する
        s = hex_color.strip()

        # 先頭に # が付いているときは取り除く（"#RRGGBB" → "RRGGBB"）
        if s.startswith("#"):
            s = s[1:]

        # 長さが 6 文字でなければ正しい 16進カラーコードではないので色なしを返す
        if len(s) != 6:
            return ""

        try:
            # 先頭2文字を 16進数として赤の値(0〜255)に変える
            r = int(s[0:2], 16)
            # 次の2文字を 16進数として緑の値(0〜255)に変える
            g = int(s[2:4], 16)
            # 最後の2文字を 16進数として青の値(0〜255)に変える
            b = int(s[4:6], 16)
        except ValueError:
            # 数値に変換できない場合は不正なカラーコードなので色なしを返す
            return ""

        # 前景色を指定する ANSI エスケープシーケンスを組み立てて返す
        return f"\x1b[38;2;{r};{g};{b}m"



# ==========-==========-========== クラス定義 ==========-==========-==========
class _ColorFormatter(logging.Formatter):
    """コンソール出力用：ログレベルごとに色をつけて整形するフォーマッタ。"""


    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(self) -> None:
        """色付きコンソールログの見た目を設定する。"""

        # メッセージの見た目（フォーマット）と日付の形式を指定して元クラスを初期化する
        super().__init__(
            fmt="%(leveltag)s  %(asctime)s  %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        )
        # 色変換ユーティリティを用意しておく
        self._color_util = _ColorUtil()


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def format(self, record: logging.LogRecord) -> str:
        """ログ1件ぶんの表示文字列を作る。"""

        # ログレベル名を【DEBUG】のような形式にしてタグを作る
        tag = f"【{record.levelname}】"
        # タグの幅をそろえるために、右側にスペースを追加して整形する
        record.leveltag = tag.ljust(_LEVEL_TAG_WIDTH)
        # まずは元クラスの実装で基本的な文字列を作る
        base = super().format(record)
        # レベルに応じた 16進カラーコードを取り出して ANSI コードに変換する
        ansi = self._color_util.hex_to_ansi_fg(_LEVEL_COLORS.get(record.levelno))
        # 色が設定できたときは色をつけて返し、色指定がなければそのまま返す
        return f"{ansi}{base}{_RESET}" if ansi else base



# ==========-==========-========== クラス定義 ==========-==========-==========
class _PlainFormatter(logging.Formatter):
    """ファイル出力用：色なしでログを整形するフォーマッタ。"""


    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(self) -> None:
        """色なしログの見た目を設定する。"""

        # メッセージの見た目（フォーマット）と日付の形式を指定して元クラスを初期化する
        super().__init__(
            fmt="%(leveltag)s  %(asctime)s  %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        )


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def format(self, record: logging.LogRecord) -> str:
        """ログ1件ぶんの表示文字列を作る。"""

        # ログレベル名を【DEBUG】のような形式にしてタグを作る
        tag = f"【{record.levelname}】"
        # タグの幅をそろえるために、右側にスペースを追加して整形する
        record.leveltag = tag.ljust(_LEVEL_TAG_WIDTH)
        # 色付けは行わず、親クラスの実装どおりの文字列を返す
        return super().format(record)



# ==========-==========-========== クラス定義 ==========-==========-==========
class _LogFileManager:
    """ログフォルダとログファイルの場所、およびセッション区切りを管理するクラス。"""


    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(self) -> None:
        """ログファイル管理用の準備を行う。"""

        # 現時点では特別な初期化処理は不要
        pass


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def log_dir(self) -> Path:
        """ログ保存用フォルダのパスを返す。"""

        # このファイル(__file__)の1階層上のディレクトリを取得する
        parent_one_up = Path(__file__).resolve().parents[1]
        # その中に log フォルダを作ることにする
        d = parent_one_up / "log"
        # フォルダが存在しなければ再帰的に作成する
        d.mkdir(parents=True, exist_ok=True)
        # 用意したログフォルダのパスを返す
        return d


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def today_log_path(self) -> Path:
        """今日のログファイルのパスを返す。"""

        # 今日の日付を "YYYY-MM-DD" 形式の文字列に変える
        date_str = datetime.now().strftime("%Y-%m-%d")
        # 日付を含んだファイル名（log-YYYY-MM-DD）を作ってパスを返す
        return self.log_dir() / f"log-{date_str}"


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def ensure_session_separator(self, p: Path) -> None:
        """同じログファイルに区切りの印がなければ追加する。"""

        # すでに区切りを入れたログファイルかどうかを確認する
        if p in _SESSION_INITED:
            # すでに区切り済みなら何もせず終わる
            return

        # まだ区切りを入れていないので、このファイルに印を付けておく
        _SESSION_INITED.add(p)

        # 区切りに使う現在日時の文字列を作る
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        # セッション開始を表す区切り行を作る
        sep = f"\n===== session start: {ts} =====\n"

        # ログファイルがすでに存在するかどうかを確認する
        if p.exists():
            # 既存ファイルがある場合は末尾に区切りを追記する
            with p.open("a", encoding="utf-8") as f:
                f.write(sep)
        else:
            # ファイルがない場合は、ヘッダーと区切りを含めた新規ファイルを作る
            header = f"===== log for {p.name} =====\n{sep}"
            with p.open("w", encoding="utf-8") as f:
                f.write(header)



# ==========-==========-========== クラス定義 ==========-==========-==========
class _HandlerBuilder:
    """コンソール用・ファイル用のログハンドラを作るクラス。"""

    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(self, level: int = LOG_LEVEL) -> None:
        """ハンドラ作成に使うログレベルを覚える。"""

        # このインスタンスが使うログレベルを保持する
        self.level = level
        # ログファイルの場所などを管理するためのクラスを用意する
        self._file_manager = _LogFileManager()


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def build_console_handler(self) -> logging.Handler:
        """コンソール出力用のハンドラを作って返す。"""

        # 標準出力（sys.stdout）にログを出すためのハンドラを作る
        handler = logging.StreamHandler(stream=sys.stdout)
        # このハンドラで扱うログレベルを設定する
        handler.setLevel(self.level)
        # 色付きフォーマッタを使うように設定する
        handler.setFormatter(_ColorFormatter())
        # 設定済みのハンドラを呼び出し元に返す
        return handler


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def build_file_handler(self) -> logging.Handler:
        """ファイル出力用のハンドラを作って返す。"""

        # 今日のログファイルのパスを取得する
        p = self._file_manager.today_log_path()
        # 必要であれば、そのファイルにセッション区切りを追加する
        self._file_manager.ensure_session_separator(p)
        # 指定したファイルにログを書き出すためのハンドラを作る（遅延オープン）
        handler = logging.FileHandler(p, encoding="utf-8", delay=True)
        # このハンドラで扱うログレベルを設定する
        handler.setLevel(self.level)
        # ファイル用には色なしのフォーマッタを設定する
        handler.setFormatter(_PlainFormatter())
        # 設定済みのハンドラを呼び出し元に返す
        return handler



# ==========-==========-========== クラス定義 ==========-==========-==========
class _LoggerFactory:
    """ロガー本体を生成し、ハンドラを取り付けるためのクラス。"""


    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(self, level: int = LOG_LEVEL) -> None:
        """ロガーを作るときのログレベルを覚える。"""

        # このインスタンスが使うログレベルを保持する
        self.level = level
        # コンソール／ファイル用ハンドラを作るためのビルダーを用意する
        self._handler_builder = _HandlerBuilder(level=level)


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def get_logger(self, name: Optional[str] = None) -> logging.Logger:
        """指定された名前でロガーを用意して返す。"""

        # logging から指定名のロガーを取得（なければ新規作成）する
        logger = logging.getLogger(name)
        # ロガー全体のレベルを設定する
        logger.setLevel(self.level)

        # まだコンソール用ハンドラが付いていなければ作って追加する
        if not any(isinstance(h, logging.StreamHandler) for h in logger.handlers):
            logger.addHandler(self._handler_builder.build_console_handler())

        # まだファイル用ハンドラが付いていなければ作って追加する
        if not any(isinstance(h, logging.FileHandler) for h in logger.handlers):
            logger.addHandler(self._handler_builder.build_file_handler())

        # すでに付いているハンドラも含めて、すべて同じレベルにそろえる
        for h in logger.handlers:
            h.setLevel(self.level)

        # ルートロガーなど親ロガーへログが重複して流れないようにする
        logger.propagate = False

        # 設定済みのロガーを呼び出し元に返す
        return logger



# ==========-==========-========== 関数定義 ==========-==========-==========
def get_logger(name: Optional[str] = None) -> logging.Logger:
    """
    外部から利用するためのロガー取得関数。

    ・呼び出し側はこの関数だけを使えばよい
    ・内部では _LoggerFactory に処理を任せてロガーを用意する
    """

    # ロガーを作成するためのファクトリを用意する
    factory = _LoggerFactory(level=LOG_LEVEL)
    # ファクトリにロガーの生成を任せ、その結果を返す
    return factory.get_logger(name)
