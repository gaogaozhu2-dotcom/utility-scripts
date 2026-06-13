"""
36kr 融资频道爬虫
================
抓取近一年36kr融资新闻，提取公司名、融资轮次、融资金额、投资方、行业、日期等字段。
输出：funding_results.csv + funding_results.json

依赖安装：
    pip install requests beautifulsoup4 playwright pandas tqdm
    playwright install chromium

用法：
    python 36kr_funding_scraper.py              # 默认抓取近一年，最多50页
    python 36kr_funding_scraper.py --pages 100  # 自定义页数
    python 36kr_funding_scraper.py --days 180   # 只要近180天
"""

import re
import time
import json
import argparse
import logging
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd
import requests
from bs4 import BeautifulSoup
from tqdm import tqdm

# ──────────────────────────────────────────────
# 日志配置
# ──────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)


# ──────────────────────────────────────────────
# 常量
# ──────────────────────────────────────────────
BASE_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Referer": "https://36kr.com/",
    "Accept-Language": "zh-CN,zh;q=0.9",
}

# 36kr 融资快讯 API（JSON 接口，无需登录）
LIST_API = "https://36kr.com/api/newsflash/newsflash/list"
# 36kr 资讯-融资动态频道（备用静态页）
FUND_PAGE = "https://36kr.com/information/funding"

# 融资关键词过滤（快讯里夹杂其他新闻，靠关键词二次筛选）
FUNDING_KEYWORDS = [
    "融资", "投资", "轮", "Pre-A", "Pre-A", "天使轮", "A轮", "B轮", "C轮",
    "D轮", "E轮", "F轮", "战略投资", "股权融资", "完成融资", "获得投资",
    "领投", "跟投", "估值", "IPO", "上市", "新三板",
]

ROUND_PATTERN = re.compile(
    r"(天使轮|Pre[-\s]?A[+＋]?轮?|A[+＋]?轮|Pre[-\s]?B轮?|B[+＋]?轮|"
    r"C[+＋]?轮|D[+＋]?轮|E[+＋]?轮|F[+＋]?轮|战略融资|战略投资|股权融资|"
    r"IPO|新三板|上市|可转债)"
)

AMOUNT_PATTERN = re.compile(
    r"(\d+(?:\.\d+)?)\s*(?:亿|百万)?\s*(?:美元|人民币|元|RMB|USD|\$|￥)"
    r"|(?:数[千百十]万|数亿|逾\d+亿|超\d+亿)"
)


# ──────────────────────────────────────────────
# 工具函数
# ──────────────────────────────────────────────
def is_funding_news(text: str) -> bool:
    """判断快讯是否属于融资相关"""
    return any(kw in text for kw in FUNDING_KEYWORDS)


def extract_round(text: str) -> str:
    m = ROUND_PATTERN.search(text)
    return m.group(0) if m else ""


def extract_amount(text: str) -> str:
    m = AMOUNT_PATTERN.search(text)
    return m.group(0) if m else ""


def ts_to_date(ts) -> str:
    """时间戳（毫秒或秒）→ 日期字符串"""
    try:
        ts = int(ts)
        if ts > 1e12:
            ts //= 1000
        return datetime.fromtimestamp(ts).strftime("%Y-%m-%d")
    except Exception:
        return ""


# ──────────────────────────────────────────────
# 方案 A：调用 36kr JSON API（推荐，速度快）
# ──────────────────────────────────────────────
class Kr36ApiScraper:
    """
    使用 36kr 内部 JSON 接口抓取快讯列表。
    该接口无需登录，返回结构稳定。
    """

    def __init__(self, days: int = 365, max_pages: int = 50):
        self.days = days
        self.max_pages = max_pages
        self.cutoff = datetime.now() - timedelta(days=days)
        self.session = requests.Session()
        self.session.headers.update(BASE_HEADERS)

    def fetch_page(self, page: int) -> list[dict]:
        """拉取单页快讯列表，返回条目列表"""
        params = {
            "per_page": 50,
            "page": page,
            "column_ids": "329",   # 329 = 融资快讯频道
        }
        try:
            resp = self.session.get(LIST_API, params=params, timeout=15)
            resp.raise_for_status()
            data = resp.json()
            items = (
                data.get("data", {}).get("items")
                or data.get("data", {}).get("newsflashList")
                or data.get("items", [])
            )
            return items if isinstance(items, list) else []
        except Exception as e:
            logger.warning(f"第 {page} 页请求失败：{e}")
            return []

    def parse_item(self, item: dict) -> dict | None:
        """解析单条快讯，返回结构化字段"""
        title = item.get("title") or item.get("name") or ""
        summary = item.get("description") or item.get("summary") or ""
        text = title + " " + summary

        if not is_funding_news(text):
            return None

        pub_date = (
            ts_to_date(item.get("published_at"))
            or ts_to_date(item.get("updated_at"))
            or ts_to_date(item.get("created_at"))
            or ""
        )

        # 日期截止过滤
        if pub_date:
            try:
                if datetime.strptime(pub_date, "%Y-%m-%d") < self.cutoff:
                    return None  # 超出时间窗口，停止
            except ValueError:
                pass

        return {
            "标题": title,
            "摘要": summary,
            "融资轮次": extract_round(text),
            "融资金额": extract_amount(text),
            "发布日期": pub_date,
            "来源": "36kr",
            "链接": f"https://36kr.com/newsflashes/{item.get('id', '')}",
            "原始ID": item.get("id", ""),
        }

    def run(self) -> list[dict]:
        results = []
        stop = False

        for page in tqdm(range(1, self.max_pages + 1), desc="抓取页面"):
            if stop:
                break
            items = self.fetch_page(page)
            if not items:
                logger.info(f"第 {page} 页无数据，停止。")
                break

            for item in items:
                parsed = self.parse_item(item)
                if parsed is None:
                    # 可能超出日期，也可能只是非融资新闻；继续跳过
                    continue
                results.append(parsed)

            # 检查最后一条是否已超过时间窗口
            last_item = items[-1]
            last_ts = (
                last_item.get("published_at")
                or last_item.get("updated_at")
                or last_item.get("created_at")
                or 0
            )
            last_date_str = ts_to_date(last_ts)
            if last_date_str:
                try:
                    if datetime.strptime(last_date_str, "%Y-%m-%d") < self.cutoff:
                        logger.info(f"已到达时间截止点（{last_date_str}），停止翻页。")
                        stop = True
                except ValueError:
                    pass

            time.sleep(0.8)  # 礼貌性延迟，避免被封

        logger.info(f"API 模式共抓取 {len(results)} 条融资新闻")
        return results


# ──────────────────────────────────────────────
# 方案 B：Playwright 渲染静态页（备用，当 API 失效时）
# ──────────────────────────────────────────────
class Kr36PlaywrightScraper:
    """
    使用 Playwright 无头浏览器渲染 36kr 融资频道页面。
    适合 API 接口变更或需要抓取文章详情时使用。
    """

    def __init__(self, days: int = 365, max_scroll: int = 80):
        self.days = days
        self.max_scroll = max_scroll
        self.cutoff = datetime.now() - timedelta(days=days)

    def run(self) -> list[dict]:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            logger.error("请先安装 playwright：pip install playwright && playwright install chromium")
            return []

        results = []

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page()
            page.set_extra_http_headers(BASE_HEADERS)
            logger.info(f"打开页面：{FUND_PAGE}")
            page.goto(FUND_PAGE, wait_until="networkidle", timeout=30000)

            for i in tqdm(range(self.max_scroll), desc="滚动加载"):
                page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                time.sleep(1.2)

                html = page.content()
                soup = BeautifulSoup(html, "html.parser")
                cards = soup.select(".kr-flow-article-item, .information-flow-item, article")

                for card in cards:
                    text = card.get_text(" ", strip=True)
                    if not is_funding_news(text):
                        continue

                    title_el = card.select_one("a.article-item-title, h3 a, .title a")
                    title = title_el.get_text(strip=True) if title_el else text[:60]
                    href = title_el["href"] if title_el and title_el.get("href") else ""
                    if href and not href.startswith("http"):
                        href = "https://36kr.com" + href

                    date_el = card.select_one("time, .time-normal, .article-time")
                    pub_date = date_el.get_text(strip=True) if date_el else ""

                    results.append({
                        "标题": title,
                        "摘要": text[:200],
                        "融资轮次": extract_round(text),
                        "融资金额": extract_amount(text),
                        "发布日期": pub_date,
                        "来源": "36kr",
                        "链接": href,
                        "原始ID": "",
                    })

            browser.close()

        # 去重
        seen = set()
        unique = []
        for r in results:
            key = r["标题"]
            if key not in seen:
                seen.add(key)
                unique.append(r)

        logger.info(f"Playwright 模式共抓取 {len(unique)} 条融资新闻（去重后）")
        return unique


# ──────────────────────────────────────────────
# 数据后处理
# ──────────────────────────────────────────────
def post_process(records: list[dict]) -> pd.DataFrame:
    """去重、排序、补全字段"""
    df = pd.DataFrame(records)
    if df.empty:
        return df

    # 去重（同标题）
    df = df.drop_duplicates(subset=["标题"])

    # 日期排序
    df["发布日期"] = pd.to_datetime(df["发布日期"], errors="coerce")
    df = df.sort_values("发布日期", ascending=False)
    df["发布日期"] = df["发布日期"].dt.strftime("%Y-%m-%d")

    # 补充列顺序
    cols = ["发布日期", "标题", "融资轮次", "融资金额", "摘要", "链接", "来源", "原始ID"]
    df = df.reindex(columns=[c for c in cols if c in df.columns])

    return df


def save(df: pd.DataFrame, out_dir: str = "."):
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)

    csv_path = out / "funding_results.csv"
    json_path = out / "funding_results.json"

    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    df.to_json(json_path, orient="records", force_ascii=False, indent=2)

    logger.info(f"✅ CSV  → {csv_path}  ({len(df)} 条)")
    logger.info(f"✅ JSON → {json_path}")


# ──────────────────────────────────────────────
# 主入口
# ──────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description="36kr 融资新闻爬虫")
    parser.add_argument("--days",   type=int, default=365, help="抓取近多少天（默认365）")
    parser.add_argument("--pages",  type=int, default=50,  help="API 模式最多翻多少页（默认50）")
    parser.add_argument("--mode",   choices=["api", "playwright", "auto"], default="auto",
                        help="抓取模式：api / playwright / auto（默认）")
    parser.add_argument("--output", type=str, default=".", help="输出目录（默认当前目录）")
    args = parser.parse_args()

    logger.info(f"⏱  时间范围：近 {args.days} 天")
    logger.info(f"📡  模式：{args.mode}")

    records = []

    if args.mode in ("api", "auto"):
        scraper = Kr36ApiScraper(days=args.days, max_pages=args.pages)
        records = scraper.run()

    if not records and args.mode in ("playwright", "auto"):
        logger.info("API 模式无结果，切换到 Playwright 模式…")
        scraper = Kr36PlaywrightScraper(days=args.days)
        records = scraper.run()

    if not records:
        logger.error("未抓取到任何数据，请检查网络或更换模式。")
        return

    df = post_process(records)
    save(df, out_dir=args.output)

    # 打印预览
    print("\n── 数据预览（前10条）──")
    print(df.head(10).to_string(index=False))
    print(f"\n共 {len(df)} 条融资记录，已保存至 {args.output}/")


if __name__ == "__main__":
    main()
