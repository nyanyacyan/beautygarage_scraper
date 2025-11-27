# ==========-==========-========== 標準ライブラリ ==========-==========-==========
# 正規表現を使ってテキストから数値などを抜き出す
import re
# 型ヒント用（リスト・辞書・オプショナル）
from typing import List, Dict

# ==========-==========-========== 外部ライブラリ ==========-==========-==========
# 既存の WebDriver を受け取るための型ヒント
from selenium.webdriver.remote.webdriver import WebDriver
# 要素検索の方法（XPATH など）を指定するために使う
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    ElementNotInteractableException,
    ElementClickInterceptedException,
    TimeoutException,
)


# ==========-==========-========== 自作ライブラリ ==========-==========-==========
# プロジェクト共通のロガーを取得する
from config.logger import get_logger

# ==========-==========-========== このファイル内の定義 ==========-==========-==========
# このモジュール名を使ってロガーを用意する
log = get_logger(__name__)



# ==========-==========-========== クラス定義 ==========-==========-==========
class ProductListScraper:
    """BeautyGarage の商品一覧ページから商品情報を取得するクラス。"""

    # 一覧ページ内の商品詳細ページへのリンク
    #   - /p/ を含む URL だけを対象にする
    #   - 本文に「メーカー価格」または「サロン価」が含まれるリンクのみを拾う（商品カードだけを狙う想定）
    LISTING_LINK_XPATH = (
        "//a[contains(@href, '/p/') and "
        "(contains(., 'メーカー価格') or contains(., 'サロン価'))]"
    )
    # 除外条件：「ブランド契約後表示」を含む商品はスキップする
    EXCLUDE_KEYWORD = "ブランド契約後表示"


    # ==========-==========-========== 初期化メソッド ==========-==========-==========
    def __init__(self, driver: WebDriver) -> None:
        # ログイン済みのブラウザ（WebDriver）をインスタンス内に保持する
        self.driver = driver


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def scrape(self) -> List[Dict[str, str]]:
        """
        現在開いている商品一覧ページ（1カテゴリ）を起点に、
        ページ送りしながら全ページ分の商品情報を取得して
        「Excel に書き込める行データのリスト」で返す。
        """

        # いま開いているカテゴリの URL を出しておき、どのカテゴリを処理したかログに残す
        log.info(f"現在開いているカテゴリの一覧をスクレイピングします。 current_url = {self.driver.current_url}")

        # 中間形式（商品コードごとにまとめた辞書）を入れていく入れ物
        products_dict: Dict[str, Dict[str, str]] = {}

        # いま開いているカテゴリ（＋そのページ送り分）の商品情報をまとめて取得する
        category_products = self._scrape_current_category()

        # 取得した商品ごとに、まとめ買い用の商品名・商品コードを作成する
        for p in category_products:
            code = p.get("product_code")
            name = p.get("product_name", "")
            maker_price = p.get("maker_price", "")

            # コードまたは商品名がないものは Excel に書いても使えないのでスキップする
            if not code or not name:
                continue

            # まとめ買い＋レジ袋用の商品名・商品コードを組み立てる
            bulk_name = f"【まとめ買い＋レジ袋】{name} × 2個"
            processed_code = f"{code}2"

            # 同じ商品コードごとに情報をまとめておく
            products_dict[code] = {
                "product_code": code,
                "bulk_product_name": bulk_name,
                "maker_price": maker_price,
                "product_code_processed": processed_code,
            }

        # このカテゴリ全体で何件の商品が抽出できたかをログに残す
        log.info(f"=== カテゴリ集計 === 抽出商品数: {len(products_dict)} 件")

        # ExcelWriter に渡す「列記号をキーにした辞書」のリストを作る
        scraped_rows: List[Dict[str, str]] = []
        for code, data in products_dict.items():
            scraped_rows.append(
                {
                    "A": data["product_code"],           # A列: 元の商品コード（加工なし）
                    "D": data["bulk_product_name"],      # D列: まとめ買い用の商品名
                    "AC": data["maker_price"],           # AC列: メーカー価格（数値だけ）
                    "DB": data["product_code_processed"],  # DB列: 加工済み商品コード（末尾に 2 を付与）
                }
            )

        # Excel に書き込みやすい形（列記号ごとの辞書リスト）を返す
        return scraped_rows


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _scrape_current_category(self) -> List[Dict[str, str]]:
        """
        現在表示中のカテゴリ（1ページ目）から、
        ページ番号ボタン（2, 3, ...）を順に押しながら最後のページまで商品情報を取得する。

        ここでは「元の商品名 / メーカー価格 / 商品コード」を返す。
        """
        # 全ページ分の「元の商品情報」を入れておくリスト
        all_products: List[Dict[str, str]] = []
        # 全ページ合計の「ブランド契約後表示」で除外した件数
        total_brand_excluded = 0
        # 全ページ合計の「その他の理由」で除外した件数
        total_other_skipped = 0

        # 1ページ目はすでに開いている前提で 1 からスタート
        current_page = 1  # 1ページ目はすでに開いている前提

        # 次のページがなくなるまでページ送りしながら処理する
        while True:
            log.info(f"=== {current_page} ページ目を処理します ===")

            # 「64件中 1～30件」の 30 を取る（取れなければ 0）
            page_display_count = self._get_page_display_count()

            # このページで抽出した商品を入れるリスト
            page_products: List[Dict[str, str]] = []
            # このページで「ブランド契約後表示」により除外した件数
            brand_excluded_count = 0

            # 一覧ページ内の「商品カードへのリンク」候補を全部取得する
            elements = self.driver.find_elements(By.XPATH, self.LISTING_LINK_XPATH)

            # 取得したリンクごとに商品情報を抽出していく
            for el in elements:
                # 要素のテキストを取得し、前後の空白を削除する
                text = (el.text or "").strip()
                if not text:
                    # テキストがない場合はスキップ
                    continue

                # 「ブランド契約後表示」を含む商品はカウントだけ増やしてスキップ
                if self.EXCLUDE_KEYWORD in text:
                    brand_excluded_count += 1
                    continue

                # テキストを行単位に分割し、空行を除いた上で 1 行目を商品名とみなす
                lines = [line.strip() for line in text.splitlines() if line.strip()]
                if not lines:
                    # 行が何も取れなければスキップ
                    continue

                product_name = lines[0]

                # メーカー価格は「メーカー価格 ¥1,800」のようなパターンから取り出す
                # 見つからなければ maker_price は ""（空文字）のまま
                maker_price = ""
                price_match = re.search(r"メーカー価格\s*¥?\s*([\d,]+)", text)
                if price_match:
                    # マッチした部分から数字だけを取り出す（カンマを除去）
                    price_raw = price_match.group(1)
                    digits = "".join(ch for ch in price_raw if ch.isdigit())
                    maker_price = digits  # 例: "1800"

                # 商品詳細ページへのリンク（href）を取得する
                href = self._get_href(el)
                if not href:
                    # href がない場合はスキップ
                    continue

                # URL の末尾部分を商品コードとして取り出す
                product_code = href.rstrip("/").split("/")[-1]
                if not product_code:
                    # コードが取れない場合もスキップ
                    continue

                # 1件分の商品情報をこのページ用リストに追加する
                page_products.append(
                    {
                        "product_name": product_name,  # 元の商品名
                        "maker_price": maker_price,    # 数値だけのメーカー価格 or ""
                        "product_code": product_code,  # 商品コード
                    }
                )

            # このページで抽出できた件数
            extracted_count = len(page_products)

            # 件数の内訳（このページ分）を求める
            if page_display_count > 0:
                # 表示件数が取得できた場合は、その件数を使う
                display_count = page_display_count
                # 表示件数から「抽出できた件数」と「ブランド契約後表示で除外した件数」を引いた残りを
                # 「その他の理由でスキップした件数」とみなす
                other_skipped_count = (
                    page_display_count - extracted_count - brand_excluded_count
                )
                # 計算の都合でマイナスになった場合は 0 にそろえる
                if other_skipped_count < 0:
                    other_skipped_count = 0
            else:
                # 表示件数が取れなかった場合は、抽出件数＋ブランド除外件数を合計として扱う
                display_count = extracted_count + brand_excluded_count
                # その他スキップは 0 として扱う
                other_skipped_count = 0

            # このページ分の結果をログ出力する
            self._log_products(
                products=page_products,
                display_count=display_count,
                brand_excluded_count=brand_excluded_count,
                other_skipped_count=other_skipped_count,
            )

            # 集計用のリスト・カウンタにこのページ分を加算する
            all_products.extend(page_products)
            total_brand_excluded += brand_excluded_count
            total_other_skipped += other_skipped_count

            # 次のページ番号ボタンをクリックできなければループ終了
            next_page = current_page + 1
            if not self._click_page_button(next_page):
                break

            # 次のページが開けたので、カレントページ番号を更新する
            current_page = next_page

        # 「64件中 1～30件」の「64」を取得（どのページでも同じなので最後のページでOK）
        total_item_count = self._get_total_item_count()

        # 商品コード数で集計（同一商品への複数リンクがあっても 1 件として数える）
        unique_codes = set()
        for p in all_products:
            code = p.get("product_code")
            if code:
                unique_codes.add(code)

        # 全ページ分の集計結果をログに出す
        log.info(
            f"=== 全体の集計 === 商品件数: {total_item_count} 件 / "
            f"抽出商品数: {len(unique_codes)} 件 / "
            f"除外対象（ブランド契約後表示）: {total_brand_excluded} 件 / "
            f"除外対象（その他の理由）: {total_other_skipped} 件"
        )

        # 全ページ分の「元の商品情報」の一覧を返す
        return all_products


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _get_page_display_count(self) -> int:
        """「64件中 1～30件」のような表示から、このページの表示件数（ここでは 30）を取得する。"""
        # 件数表示をしている要素を一通り探す
        elems = self.driver.find_elements(
            By.XPATH,
            "//*[contains(., '件中') and contains(., '～') and contains(., '件')]",
        )

        # 「数字件中 数字～数字件」の形式にマッチさせる正規表現
        pattern = re.compile(r"\d+件中\s*(\d+)～(\d+)件")

        for el in elems:
            # 候補となるテキストを取り出し、空行はスキップする
            text = (el.text or "").strip()
            if not text:
                continue

            # 正規表現で件数表示パターンを探す
            match = pattern.search(text)
            if not match:
                continue

            # 「1～30」のような部分を start と end に分けて受け取る
            start_str, end_str = match.groups()
            try:
                start = int(start_str)
                end = int(end_str)
            except ValueError:
                # 数値変換できなければこの候補はスキップ
                continue

            # end が start 以上であれば件数として採用する
            if end >= start:
                count = end - start + 1
                log.debug(f"一覧表示件数を検出しました。商品 = {match.group(0)} 表示商品 = {count} 件")
                return count

        # 対応するテキストが見つからなければ 0 件として扱う
        log.debug("一覧表示件数のテキストが見つからなかったため、0 件として扱います。")
        return 0


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _get_total_item_count(self) -> int:
        """「64件中 1～30件」の「64」の部分（一覧全体の件数）を取得する。"""
        # 「○件中」というテキストを含む要素を探す
        elems = self.driver.find_elements(
            By.XPATH,
            "//*[contains(., '件中') and contains(., '件')]",
        )

        # 先頭の「数字件中」の数字部分だけを抜き出す正規表現
        pattern = re.compile(r"(\d+)件中")

        for el in elems:
            # テキストを取り出し、空ならスキップ
            text = (el.text or "").strip()
            if not text:
                continue

            # 正規表現で total 件数を探す
            match = pattern.search(text)
            if not match:
                continue

            try:
                total = int(match.group(1))
            except ValueError:
                # 数値変換できなければ別の候補を探す
                continue

            log.debug(f"一覧全体の件数を検出しました。商品 = {match.group(0)} total = {total} 件")
            return total

        # 見つからない場合は 0 件として扱う
        log.debug("一覧全体の件数テキストが見つからなかったため、0 件として扱います。")
        return 0


    def _click_page_button(self, page_number: int) -> bool:
        """
        ページ番号ボタン（2, 3, ...）をクリックする。
        見つからなければ False を返す。
        """
        # 「クリックできる a タグ」に絞って XPATH を組み立て
        xpath = f"//a[normalize-space(text())='{page_number}']"

        try:
            # 最大 5 秒間、「クリック可能になるまで」待つ
            wait = WebDriverWait(self.driver, 5)
            elem = wait.until(
                EC.element_to_be_clickable((By.XPATH, xpath))
            )
        except TimeoutException:
            # そもそも見つからない or クリック可能な状態にならない
            log.debug(
                "ページ番号 %d のリンクが見つからないか、クリック可能にならないため、"
                "ページ送りを終了します。",
                page_number,
            )
            return False

        # 念のため、画面内にスクロール
        try:
            self.driver.execute_script(
                "arguments[0].scrollIntoView({block: 'center'});", elem
            )
        except Exception:
            # スクロールに失敗しても致命的ではないので握りつぶす
            pass

        # 実際のクリック
        try:
            elem.click()
        except (ElementNotInteractableException, ElementClickInterceptedException) as e:
            log.warning(
                "ページ番号 %d のリンクをクリックできませんでした: %s",
                page_number,
                e,
            )
            # これ以上は無理に進めず、「これ以上ページがない」とみなす
            return False

        log.debug("ページ番号 %d のリンクをクリックしました。", page_number)
        return True












    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _get_href(self, element) -> str:
        """
        要素から href 属性を安全に取得して返す。

        - href が None または空文字の場合は、空文字 "" を返す
        - それ以外の場合は、取得した href の文字列をそのまま返す
        """
        # 要素から href 属性を取得する（無い場合は None が返る）
        href = element.get_attribute("href")

        # href が None または空文字なら、扱いやすいように空文字にそろえて返す
        if not href:
            return ""

        # 正常に取得できた href をそのまま返す
        return href


    # ==========-==========-========== 通常メソッド ==========-==========-==========
    def _log_products(
        self,
        products: List[Dict[str, str]],
        display_count: int,
        brand_excluded_count: int,
        other_skipped_count: int,
    ) -> None:
        """抽出した商品一覧をログに出力する（1ページ分）。"""
        # このページで実際に抽出できた商品数
        extracted_count = len(products)

        # 件数の内訳をログに出す
        log.info(
            f"一覧表示件数: {display_count} 件 / "
            f"抽出対象: {extracted_count} 件 / "
            f"除外対象（ブランド契約後表示）: {brand_excluded_count} 件 / "
            f"除外対象（その他の理由）: {other_skipped_count} 件"
        )

        # 商品が 1 件もなければ、詳細ログは出さずに終了する
        if extracted_count == 0:
            log.info("抽出された商品はありません。")
            return

        # 1件ずつ商品の内容をデバッグログに出す
        for idx, p in enumerate(products, start=1):
            log.debug(
                f"[{idx}] 商品名: {p.get('product_name', '')} / "
                f"メーカー価格: {p.get('maker_price', '')} 円 / "
                f"商品コード: {p.get('product_code', '')}"
            )
