# hkipo_weekly_lifecycle_tracker.py

import argparse
import hashlib
import re
import signal
from io import BytesIO
from datetime import datetime, timedelta
from pathlib import Path
from urllib.parse import quote, urlencode, urljoin
from urllib.request import Request, urlopen

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Font, PatternFill
from playwright.sync_api import sync_playwright


HKEX_URL = "https://www1.hkexnews.hk/app/appindex.html?lang=zh"
HKEXNEWS_BASE_URL = "https://www2.hkexnews.hk"
HKEXNEWS_LISTEDCO_BASE_URL = "https://www1.hkexnews.hk"
NEW_LISTING_INFO_URLS = {
    "Main Board": "https://www2.hkexnews.hk/New-Listings/New-Listing-Information/Main-Board?sc_lang=zh-cn",
    "GEM": "https://www2.hkexnews.hk/New-Listings/New-Listing-Information/GEM?sc_lang=zh-cn",
}
NEWLY_LISTED_SECURITIES_URL = (
    "https://sc.hkex.com.hk/TuniS/www.hkex.com.hk/Services/Trading/Securities/"
    "Trading-News/Newly-Listed-Securities?sc_lang=zh-cn"
)
HKEX_LISTED_COMPANY_JSON_BASE = "https://www.hkexnews.hk/ncms/json/eds"
HKEX_MARKET_QUOTE_URL = "https://www.hkex.com.hk/Market-Data/Securities-Prices/Equities/Equities-Quote"
HKEX_WIDGET_DATA_URL = "https://www1.hkex.com.hk/hkexwidget/data"
HKEX_TITLE_SEARCH_URL = "https://www1.hkexnews.hk/search/titleSearchServlet.do"
HKEX_ACTIVE_STOCK_URLS = [
    "https://www1.hkexnews.hk/ncms/script/eds/activestock_sehk_c.json",
    "https://www1.hkexnews.hk/ncms/script/eds/activestock_gem_c.json",
]
HKEX_LCI_REQUEST_TIMEOUT = (5, 15)
HKEX_LCI_REQUEST_DEADLINE_SECONDS = 12
PROJECT_ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = PROJECT_ROOT / "outputs"
FRONTEND_DATA_DIR = PROJECT_ROOT / "hkipo-tracker-frontend" / "public" / "data"

STAGE_EXPORTS = {
    "Initial Filing": "hkipo_initial_filings",
    "Updated Filing": "hkipo_updated_filings",
    "PHIP": "hkipo_phip",
    "OC Announcement": "hkipo_oc_announcement",
    "Listed": "hkipo_listed",
}

STAGE_SHEETS = {
    "Initial Filing": "Initial Filings",
    "Updated Filing": "Updated Filings",
    "PHIP": "PHIP",
    "OC Announcement": "OC Announcements",
    "Listed": "Listed",
}

WORKBOOK_SHEET_ORDER = ["All Events", *STAGE_SHEETS.values()]

PROSPECTUS_ENRICHMENT_STAGES = {"Initial Filing", "Updated Filing", "PHIP", "Listed"}
HKEX_LCI_ANNOUNCEMENT_CACHE = {}
HKEX_TITLE_SEARCH_STOCK_ID_CACHE = {}

EXPORT_COLUMNS = [
    "event_id",
    "period_key",
    "period_start",
    "period_end",
    "posting_date",
    "company",
    "stage",
    "stock_code",
    "listing_board",
    "listing_rule",
    "industry",
    "prospectus_date",
    "is_new_deal",
    "research_priority",
    "document_titles",
    "source_urls",
    "sponsor",
    "funds_raised_hkd",
    "ipo_subscription_price_hkd",
    "final_offer_price_hkd",
    "cornerstone_investors",
    "cornerstone_investment_proportion",
    "public_offer_subscription_multiple",
    "international_offer_subscription_multiple",
    "first_day_change_pct",
    "first_day_close_hkd",
    "market_cap_hkd",
    "listing_market_cap_hkd",
    "raw_text",
    "prospectus_pdf_url",
    "prospectus_summary_status",
    "core_business_summary_cn",
    "key_risks_summary_cn",
    "industry_overview_summary_cn",
    "company_overview_summary_cn",
    "industry_overview_excerpt",
    "company_overview_excerpt",
]

COMPANY_NAME_ZH_MAP = {
    "Alebund Pharmaceuticals (Jiangsu) Limited - B - H Shares": "禮邦醫藥(江蘇)股份有限公司 - B - H 股",
    "Allystar Technology (Shenzhen) Co., Ltd.": "深圳華大北斗科技股份有限公司",
    "Anhui Huachuang New Materials Co., Ltd.": "安徽華創新材料股份有限公司",
    "BANU INTERNATIONAL HOLDING LTD": "巴奴国际控股有限公司",
    "BASiC Semiconductor Co., Ltd.": "深圳基本半導體股份有限公司",
    "Baige Online Digital Technology Co., Ltd.": "白鴿在線 (廈門 )數字科技股份有限公司",
    "Baige Online Digital Technology Co., Ltd. - H Shares": "白鴿在線 (廈門 )數字科技股份有限公司 - H股",
    "Befar Group Co., Ltd.": "濱化集團股份有限公司",
    "Beijing RC Tech Co., Ltd.": "北京雲中融信網絡科技股份有限公司",
    "Beijing Rongxin Datainfo Science and Technology Co., Ltd.": "北京融信數聯科技股份有限公司",
    "Beijing Shengjing Wanglian Science and Technology Service Co., Ltd.": "北京盛景網聯科技服務股份有限公司",
    "Beijing Sifang Automation Co., Ltd.": "北京四方繼保自動化股份有限公司",
    "COREE Company Limited": "科酈有限公司",
    "CSPC Innovation Pharmaceutical Co., Ltd.": "石藥創新製藥股份有限公司",
    "CSW Inc. (formerly known as Consumer Solutions Worldwide (CSW), (Cayman) Limited)": "環球園藝有限公司",
    "Chaozhou Three-Circle (Group) Co., Ltd.": "潮州三環(集團)股份有限公司",
    "Consumer Solutions Worldwide (CSW), (Cayman) Limited": "環球園藝有限公司",
    "Crealights Technology Co., Ltd. - H Shares": "北京海光芯正科技股份有限公司 - H股",
    "DDPai Technology Co., Ltd.": "盯盯拍（深圳）技術股份有限公司",
    "DKE Holding Company Limited": "浙江東方科脈電子股份有限公司",
    "DataStory Artificial Intelligence Technology Co., Ltd.": "數說故事人工智能科技股份有限公司",
    "Direct Drive Tech Limited": "本末動力（北京）科技股份有限公司",
    "Dyness Digital Energy Technology Co., Ltd.": "大秦數字能源技術股份有限公司",
    "EACON Group Co., Ltd": "易控智駕有限公司",
    "EKH Limited": "永康控股有限公司",
    "EpimAb Biotherapeutics Inc. - B": "岸邁生物科技有限公司 - B",
    "Fosun Adgenvax (Chengdu) Biopharmaceutical Co., Ltd.": "復星安特金（成都）生物製藥股份有限公司",
    "Glorysoft (Shanghai) Co., Ltd.": "上海哥瑞利軟件股份有限公司",
    "Guangdong Dtech Technology Co., Ltd.": "廣東鼎泰高科技術股份有限公司",
    "Guangdong TOYA Technology Co., Ltd.": "廣東同亞科技股份有限公司",
    "Guangzhou Zhiyi Biotechnology Co., Ltd. - B": "廣州知易生物科技股份有限公司 - B",
    "Hangzhou Lygo Technology Co., Ltd.": "杭州靈卡科技股份有限公司",
    "JIIOV Technology (Tianjin) Co., Ltd.": "极豪科技（天津）股份有限公司",
    "Jiangsu Boqian New Materials Stock Co., Ltd.": "江蘇博遷新材料股份有限公司",
    "Jiangxi Qiyunshan Food Co., Ltd.": "江西齊雲山食品股份有限公司",
    "Juhui Food Technology Co., Ltd": "聚慧食品科技有限公司",
    "Kaifeng Millennium City Park Inc.": "開封清明上河園股份有限公司",
    "Kidswant Children Products Co., Ltd.": "孩子王儿童用品股份有限公司",
    "Linktel Technologies Co., Ltd.": "武汉联特科技股份有限公司",
    "Liuliumei Co., Ltd. - H Shares": "溜溜梅股份有限公司 - H股",
    "Luxshare Precision Industry Co., Ltd.": "立訊精密工業股份有限公司",
    "Lynk Pharmaceuticals Co., Ltd. - B": "凌科藥業（浙江）股份有限公司 - B",
    "NeuroGen Pharma Limited": "神基製藥有限公司",
    "Ningbo Sanxing Medical Electric Co., Ltd.": "寧波三星醫療電氣股份有限公司",
    "Ningbo Yunsheng Co., Ltd.": "寧波韻昇股份有限公司",
    "RIGOL Technologies Co., Ltd.": "普源精電科技股份有限公司",
    "Reconova Technologies Co., Ltd.": "廈門瑞為信息技術股份有限公司",
    "Rokae (Shandong) Robotics Group Inc.": "珞石（山東）機器人集團股份有限公司",
    "SENASIC Electronics Technology Co., Ltd. - H Shares": "琻捷電子科技(江蘇)股份有限公司 - H股",
    "Shanghai Juncell Therapeutics Co., Ltd. - B": "上海君賽生物股份有限公司 - B",
    "Shanghai Union Technology Corporation": "上海聯泰科技股份有限公司",
    "Shanghai Yuepu Digital Intelligence Technology Co., Ltd.": "上海悅普數智科技股份有限公司",
    "Shengwei Times Technology Co., Ltd.": "盛威時代科技股份有限公司",
    "Shenzhen Cubenergy Co., Ltd.": "深圳庫博能源股份有限公司",
    "Shenzhen Fengyi Technology Group Co., Ltd.": "深圳市豐宜科技集團股份有限公司",
    "Shenzhen Megmeet Electrical Co., Ltd.": "深圳麥格米特電氣股份有限公司",
    "Shenzhen Transsion Holdings Co., Ltd.": "深圳傳音控股股份有限公司",
    "Taihe Music Group": "太合音樂集團",
    "TriApex Laboratories Co., Ltd.": "江蘇鼎泰藥物研究(集團)股份有限公司",
    "VISUAL CHINA GROUP CO., LTD.": "視覺（中國）文化發展股份有限公司",
    "Weichai Lovol Intelligent Agricultural Technology Co., Ltd.": "濰柴雷沃智慧農業科技股份有限公司",
    "WinHealth International Holding Group Company Limited": "維健國際控股集團有限公司",
    "Wuxi Dongheng New Energy Technology Co., Ltd.": "無錫東恒新能源科技股份有限公司",
    "Yangtuo Technology Inc.": "揚拓科技股份有限公司",
    "Zhejiang New SORL Auto Parts Co., Ltd.": "浙江新瑞立汽配股份有限公司",
    "Zhejiang Taotao Vehicles Co., Ltd.": "浙江濤濤車業股份有限公司",
    "Zixun Technology (Fujian) Co., Ltd.": "紫訊技術（福建）股份有限公司",
}

TRADITIONAL_TO_SIMPLIFIED = str.maketrans(
    {
        "禮": "礼",
        "醫": "医",
        "藥": "药",
        "蘇": "苏",
        "華": "华",
        "雲": "云",
        "網": "网",
        "絡": "络",
        "數": "数",
        "聯": "联",
        "繼": "继",
        "動": "动",
        "酈": "鹂",
        "創": "创",
        "製": "制",
        "環": "环",
        "藝": "艺",
        "團": "团",
        "鴿": "鸽",
        "廈": "厦",
        "門": "门",
        "脈": "脉",
        "說": "说",
        "極": "极",
        "齊": "齐",
        "遷": "迁",
        "開": "开",
        "靈": "灵",
        "訊": "讯",
        "寧": "宁",
        "韻": "韵",
        "昇": "升",
        "為": "为",
        "濱": "滨",
        "廣": "广",
        "東": "东",
        "術": "术",
        "複": "复",
        "邁": "迈",
        "軟": "软",
        "驅": "驱",
        "駕": "驾",
        "聖": "圣",
        "賽": "赛",
        "悅": "悦",
        "時": "时",
        "庫": "库",
        "豐": "丰",
        "麥": "麦",
        "傳": "传",
        "樂": "乐",
        "視": "视",
        "覺": "觉",
        "發": "发",
        "濰": "潍",
        "維": "维",
        "無": "无",
        "錫": "锡",
        "濤": "涛",
        "車": "车",
        "訊": "讯",
        "電": "电",
        "琻": "琻",
        "聞": "闻",
        "裝": "装",
        "備": "备",
        "領": "领",
        "國": "国",
        "際": "际",
        "陝": "陕",
        "奧": "奥",
        "質": "质",
        "賽": "赛",
        "陽": "阳",
        "營": "营",
    }
)


# =========================
# 基础工具函数
# =========================

def clean_text(x):
    if x is None:
        return ""
    try:
        if pd.isna(x):
            return ""
    except (TypeError, ValueError):
        pass
    return re.sub(r"\s+", " ", str(x)).strip()


def simplify_chinese_text(text):
    return clean_text(text).translate(TRADITIONAL_TO_SIMPLIFIED)


def strip_company_display_suffixes(company):
    text = clean_text(company)
    if not text:
        return ""

    text = re.sub(r"\s*-\s*(?:B\s*-\s*)?H\s*Shares\s*$", "", text, flags=re.I)
    text = re.sub(r"\s*-\s*(?:B\s*-\s*)?H\s*股\s*$", "", text, flags=re.I)
    text = re.sub(r"\s*-\s*[BWPZS]\s*$", "", text, flags=re.I)
    text = re.sub(r"\s+", " ", text).strip()

    for suffix in ("控股集团有限公司", "控股有限公司", "集团股份有限公司", "股份有限公司", "有限公司"):
        if text.endswith(suffix) and len(text) > len(suffix):
            text = text[: -len(suffix)]
            break

    return text.strip(" -")


def normalize_company_display_name(company):
    text = clean_text(company)
    if not text:
        return ""
    localized = COMPANY_NAME_ZH_MAP.get(text) or text
    return strip_company_display_suffixes(simplify_chinese_text(localized))


def parse_date(text):
    """
    HKEX 日期一般是 dd/mm/yyyy，例如 24/06/2026
    """
    text = clean_text(text)
    match = re.search(r"\d{4}-\d{1,2}-\d{1,2}|\d{1,2}[/-]\d{1,2}[/-]\d{2,4}", text)
    if match:
        text = match.group(0)

    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y", "%d-%m-%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass

    return None


def get_period_range(period_key="last-trading-week", today=None):
    """
    返回要抓取/展示的期间。

    period_key:
    - today: 今天
    - this-trading-week: 本交易周，按周一至今天；周末按周一至周五
    - last-trading-week: 上一个交易周，按周一至周五处理
    """
    if today is None:
        today = datetime.today().date()

    if isinstance(today, datetime):
        today = today.date()

    normalized_key = clean_text(period_key).lower()

    if normalized_key == "today":
        return today, today, "today"

    if normalized_key in {"this-trading-week", "this_trading_week", "this-week"}:
        this_monday = today - timedelta(days=today.weekday())
        this_friday = this_monday + timedelta(days=4)
        end_date = min(today, this_friday)
        return this_monday, end_date, "this-trading-week"

    if normalized_key in {"last-trading-week", "last_trading_week", "last-week"}:
        # Python: Monday=0, Sunday=6
        this_monday = today - timedelta(days=today.weekday())
        last_monday = this_monday - timedelta(days=7)
        last_friday = this_monday - timedelta(days=3)
        return last_monday, last_friday, "last-trading-week"

    raise ValueError(f"Unknown period_key: {period_key}")


def parse_required_cli_date(value, flag_name):
    parsed = parse_date(value)
    if not parsed:
        raise ValueError(f"Invalid {flag_name}: {value}. Use YYYY-MM-DD.")
    return parsed


def resolve_period_range(period_key="last-trading-week", today=None, start_date=None, end_date=None):
    if start_date is not None or end_date is not None:
        if start_date is None or end_date is None:
            raise ValueError("Both --start-date and --end-date are required for a custom date range.")

        parsed_start = parse_required_cli_date(start_date, "--start-date")
        parsed_end = parse_required_cli_date(end_date, "--end-date")
        if parsed_end < parsed_start:
            raise ValueError("--end-date must be on or after --start-date.")
        return parsed_start, parsed_end, "custom-range"

    return get_period_range(period_key, today=today)


def get_last_natural_week():
    """
    Backward-compatible alias for older imports.
    New code should use get_period_range("last-trading-week").
    """
    start_date, end_date, _ = get_period_range("last-trading-week")
    return start_date, end_date


def in_date_range(date_value, start_date, end_date):
    if not date_value:
        return False
    return start_date <= date_value <= end_date


def in_last_week(date_value, start_date, end_date):
    return in_date_range(date_value, start_date, end_date)


# =========================
# HKEX 页面处理
# =========================

def accept_hkex_disclaimer(page):
    """
    处理 HKEX Warning Statement。
    如果没有弹窗，直接跳过。
    """
    candidates = [
        lambda: page.get_by_text("ACCEPT", exact=True),
        lambda: page.get_by_role("button", name=re.compile(r"^ACCEPT$", re.I)),
        lambda: page.locator("text=ACCEPT").last,
    ]

    for get_locator in candidates:
        try:
            locator = get_locator()
            locator.click(timeout=5000)
            page.wait_for_timeout(3000)
            print("已点击 HKEX ACCEPT")
            return
        except Exception:
            pass

    print("没有发现 ACCEPT 按钮，或此前已经接受过 disclaimer")


def switch_to_hkex_simplified_chinese(page):
    """
    HKEX appindex exposes the Chinese applicant names through its Chinese route.
    If the page already loaded Chinese content, keep it; otherwise click the
    Simplified Chinese control and let the frontend rehydrate.
    """
    try:
        html_lang = clean_text(page.locator("html").get_attribute("lang") or "").lower()
        if html_lang.startswith("zh"):
            print("HKEX 已处于中文页面")
            return
    except Exception:
        pass

    try:
        page.locator('a[title="Simplified Chinese"]').first.click(timeout=5000)
        page.wait_for_timeout(8000)
        print("已切换 HKEX 简体中文入口")
    except Exception as exc:
        print(f"切换 HKEX 简体中文入口失败，继续使用当前页面：{exc}")


def fetch_hkex_html(headless=False, debug=True):
    """
    用 Playwright 打开 HKEX 页面，处理 disclaimer，然后返回 HTML。
    """
    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=headless,
            args=[
                "--disable-blink-features=AutomationControlled",
                "--no-sandbox",
            ],
        )

        page = browser.new_page(
            user_agent=(
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1440, "height": 1000},
        )

        page.goto(HKEX_URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(3000)

        accept_hkex_disclaimer(page)
        switch_to_hkex_simplified_chinese(page)

        # 等待前端 JS 渲染列表
        page.wait_for_timeout(8000)

        body_text = page.locator("body").inner_text(timeout=15000)

        print("\n页面正文预览：")
        print(body_text[:1500])

        html_views = [page.content()]

        try:
            page.locator('label[for="activeWho-ApPhip"]').click(timeout=5000)
            page.wait_for_timeout(8000)
            html_views.append(page.content())
            print("已抓取 Application Proofs, OC Announcements & PHIPs 视图")
        except Exception as exc:
            print(f"切换 PHIP 视图失败，继续使用默认视图：{exc}")

        html = "\n".join(
            f"<!-- HKEX appindex view {index} -->\n{html_view}"
            for index, html_view in enumerate(html_views, start=1)
        )

        if debug:
            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
            debug_png = OUTPUT_DIR / "debug_hkex.png"
            debug_html = OUTPUT_DIR / "debug_hkex.html"
            page.screenshot(path=str(debug_png), full_page=True)
            debug_html.write_text(html, encoding="utf-8")
            print(f"\n已保存 {debug_png} 和 {debug_html}")

        browser.close()

    return html


# =========================
# IPO 生命周期分类
# =========================

def classify_lifecycle_stage(text):
    """
    按 IPO 生命周期分类。

    注意：
    HKEX appindex 主要覆盖：
    - Application Proof
    - OC Announcement
    - PHIP
    - Related Materials

    招股、定价、上市通常需要接其他 HKEX 公告源，
    不完全在这个页面里。
    """
    t = clean_text(text).lower()

    if "phip" in t or "post hearing information pack" in t or "聆訊後資料集" in text or "聆讯后资料集" in text:
        return "PHIP"

    if "oc announcement" in t or "overall coordinator" in t or "整體協調人公告" in text or "整体协调人公告" in text:
        return "OC Announcement"

    if "application proof" in t or "申請版本" in text or "申请版本" in text:
        if re.search(r"1st\s+submission", t, re.I) or "第一次呈交" in text:
            return "Initial Filing"
        return "Updated Filing"

    if "related materials" in t:
        return "Related Materials"

    return None


def is_focus_stage(stage):
    """
    是否放入 Weekly IPO Tracker。
    这里保留递表/PHIP/OC，以及正式上市。
    """
    return stage in {
        "Initial Filing",
        "Updated Filing",
        "PHIP",
        "OC Announcement",
        "Listed",
    }


def get_research_priority(stage):
    """
    对应你说的“是否需要重点研究”。
    """
    mapping = {
        "Initial Filing": 5,
        "Updated Filing": 2,
        "PHIP": 4,
        "OC Announcement": 1,
        "Listed": 3,
    }
    return mapping.get(stage, 0)


def is_new_deal(stage):
    return stage == "Initial Filing"


# =========================
# 正式上市数据源
# =========================

def fetch_url_bytes(url):
    request = Request(
        url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            )
        },
    )
    with urlopen(request, timeout=60) as response:
        return response.read()


def fetch_url_text(url):
    return fetch_url_bytes(url).decode("utf-8", errors="replace")


def parse_jsonp(text):
    match = re.search(r"^[^(]*\((.*)\)\s*;?\s*$", text.strip(), re.S)
    if not match:
        return {}
    import json

    try:
        return json.loads(match.group(1))
    except Exception:
        return {}


def extract_hkex_widget_token(stock_code):
    url = f"{HKEX_MARKET_QUOTE_URL}?sym={int(stock_code)}&sc_lang=zh-cn"
    html = fetch_url_text(url)
    match = re.search(r"LabCI\.getToken\s*=\s*function\s*\(\)\s*\{(?P<body>.*?)\};", html, re.S)
    if not match:
        return ""
    body = re.sub(r"//.*", "", match.group("body"))
    returns = re.findall(r"return\s+[\"']([^\"']+)[\"']", body)
    for token in reversed(returns):
        if token and "Base64-AES" not in token:
            return token
    return ""


def fetch_hkex_widget_json(api, params, stock_code):
    token = params.get("token") or extract_hkex_widget_token(stock_code)
    if not token:
        return {}

    encoded_params = []
    for key, value in {**params, "token": token, "callback": "jQuery111", "qid": "12345"}.items():
        encoded_params.append(f"{key}={quote(str(value), safe='.%')}")

    url = f"{HKEX_WIDGET_DATA_URL}/{api}?" + "&".join(encoded_params)
    request = Request(
        url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            "Referer": f"{HKEX_MARKET_QUOTE_URL}?sym={int(stock_code)}&sc_lang=zh-cn",
            "Accept": "*/*",
        },
    )
    try:
        text = urlopen(request, timeout=60).read().decode("utf-8", errors="replace")
    except Exception:
        return {}

    return parse_jsonp(text)


def fetch_hkex_equity_quote(stock_code):
    result = fetch_hkex_widget_json(
        "getequityquote",
        {"sym": int(stock_code), "lang": "chn"},
        stock_code,
    )
    return result.get("data", {}).get("quote", {}) if result else {}


def fetch_hkex_first_day_close(stock_code, listing_date):
    result = fetch_hkex_widget_json(
        "getchartdata2",
        {"hchart": 1, "span": 6, "int": 5, "ric": f"{int(stock_code)}.HK"},
        stock_code,
    )
    target = pd.to_datetime(listing_date).date()
    for item in result.get("data", {}).get("datalist", []):
        if len(item) < 5:
            continue
        row_date = pd.to_datetime(item[0], unit="ms", utc=True).tz_convert("Asia/Hong_Kong").date()
        close_price = item[4]
        if row_date == target and close_price not in (None, ""):
            try:
                return float(close_price)
            except Exception:
                return None
    return None


def find_new_listing_report_link(html, board, year):
    soup = BeautifulSoup(html, "html.parser")
    board_path = "/Main/" if board == "Main Board" else "/GEM/"
    year_text = str(year)

    for a in soup.find_all("a", href=True):
        href = a["href"]
        if board_path not in href:
            continue
        if year_text not in href:
            continue
        if not re.search(r"\.xls[x]?$", href, re.I):
            continue
        return urljoin(HKEXNEWS_BASE_URL, href)

    return None


def clean_excel_value(value):
    if pd.isna(value):
        return ""
    text = clean_text(str(value))
    if text in {'"', "nan", "NaT"}:
        return ""
    return text


def normalize_stock_code(value):
    text = clean_excel_value(value)
    if not text:
        return ""

    if re.fullmatch(r"\d+\.0", text):
        text = text.split(".", 1)[0]

    if text.isdigit() and len(text) < 5:
        return text.zfill(5)

    return text


def find_column(columns, *patterns):
    for column in columns:
        text = clean_text(str(column)).lower()
        if all(pattern.lower() in text for pattern in patterns):
            return column
    return None


def find_column_any(columns, *candidates):
    for candidate in candidates:
        column = find_column(columns, *candidate)
        if column:
            return column
    return None


def numeric_value(value):
    text = clean_excel_value(value).replace(",", "")
    if not text:
        return None
    try:
        return float(text)
    except Exception:
        return None


def normalize_amount_text(value):
    number = numeric_value(value)
    if number is None:
        return clean_excel_value(value)
    if number.is_integer():
        return str(int(number))
    return str(number)


def quote_market_cap_hkd(quote_data):
    market_cap = numeric_value(quote_data.get("mkt_cap"))
    if market_cap is None:
        return ""

    unit = clean_text(quote_data.get("mkt_cap_u")).upper()
    multiplier = 1
    if unit == "B":
        multiplier = 1_000_000_000
    elif unit == "M":
        multiplier = 1_000_000
    elif unit == "K":
        multiplier = 1_000

    value = market_cap * multiplier
    return str(int(value)) if value.is_integer() else str(value)


def listing_market_cap_hkd(quote_data, ipo_price):
    shares = numeric_value(quote_data.get("amt_os"))
    price = numeric_value(ipo_price)
    if shares is None or price is None:
        return ""
    return shares * price


def fetch_optional_market_data(description, fetcher, default):
    try:
        return fetcher()
    except Exception as exc:
        print(f"读取 {description} 失败：{exc}")
        return default


def new_listing_report_to_events(report_df, source_url, board, start_date, end_date):
    """
    HKEXnews New Listing Report -> 统一 lifecycle event rows。
    只取实际公司行；报表里的 (b) 集资额重复行会被过滤掉。
    """
    columns = list(report_df.columns)
    stock_code_col = find_column_any(columns, ("stock code",), ("股份代號",), ("股份代号",))
    company_col = find_column_any(columns, ("company name",), ("上市時公司名稱",), ("上市时公司名称",))
    prospectus_date_col = find_column_any(columns, ("date of prospectus",), ("招股書日期",), ("招股书日期",))
    listing_date_col = find_column_any(columns, ("date of listing",), ("上市日期",))
    sponsor_col = find_column_any(columns, ("sponsor",), ("保薦人",), ("保荐人",))
    funds_col = find_column_any(columns, ("funds raised",), ("集資額",), ("集资额",))
    price_col = find_column_any(columns, ("subscription price",), ("上市發售價",), ("上市发售价",))

    if not stock_code_col or not company_col or not listing_date_col:
        return pd.DataFrame()

    records = []

    for _, row in report_df.iterrows():
        listing_date = parse_date(clean_excel_value(row.get(listing_date_col)))
        if not listing_date:
            try:
                listing_date = pd.to_datetime(row.get(listing_date_col)).date()
            except Exception:
                listing_date = None

        if pd.isna(listing_date):
            listing_date = None

        if not in_date_range(listing_date, start_date, end_date):
            continue

        company = clean_excel_value(row.get(company_col))
        stock_code = normalize_stock_code(row.get(stock_code_col))

        if not company or not stock_code:
            continue

        prospectus_date = ""
        if prospectus_date_col:
            raw_prospectus_date = row.get(prospectus_date_col)
            try:
                prospectus_date = pd.to_datetime(raw_prospectus_date).date().isoformat()
            except Exception:
                prospectus_date = clean_excel_value(raw_prospectus_date)

        sponsor = clean_excel_value(row.get(sponsor_col)) if sponsor_col else ""
        funds_raised = normalize_amount_text(row.get(funds_col)) if funds_col else ""
        ipo_price = normalize_amount_text(row.get(price_col)) if price_col else ""
        first_day_close = fetch_optional_market_data(
            f"{stock_code} 首日收盘价",
            lambda: fetch_hkex_first_day_close(stock_code, listing_date),
            None,
        )
        first_day_change = ""
        ipo_price_number = numeric_value(ipo_price)
        if first_day_close is not None and ipo_price_number:
            first_day_change = (first_day_close / ipo_price_number - 1) * 100

        quote_data = fetch_optional_market_data(
            f"{stock_code} 行情摘要",
            lambda: fetch_hkex_equity_quote(stock_code),
            {},
        )
        market_cap = quote_market_cap_hkd(quote_data)
        listing_market_cap = listing_market_cap_hkd(quote_data, ipo_price)
        document_title = f"新上市公司報告 - {'主板' if board == 'Main Board' else board}"

        raw_text = clean_text(
            " | ".join(
                [
                    f"Board: {board}",
                    f"Stock Code: {stock_code}",
                    f"Company: {company}",
                    f"上市日期 / Date of Listing: {listing_date.isoformat()}",
                    f"招股書日期 / Date of Prospectus: {prospectus_date}",
                    f"保薦人 / Sponsor(s): {sponsor}",
                    f"集資額 / Funds Raised (HK$): {funds_raised}",
                    f"上市發售價 / IPO Subscription Price (HK$): {ipo_price}",
                    f"First Day Close (HK$): {first_day_close or ''}",
                    f"First Day Change (%): {first_day_change}",
                    f"Market Cap (HK$): {market_cap}",
                    f"Listing Market Cap (HK$): {listing_market_cap}",
                ]
            )
        )

        records.append(
            {
                "posting_date": listing_date,
                "company": company,
                "stage": "Listed",
                "stock_code": stock_code,
                "listing_board": board,
                "prospectus_date": prospectus_date,
                "is_new_deal": False,
                "research_priority": get_research_priority("Listed"),
                "document_titles": document_title,
                "source_urls": source_url,
                "sponsor": sponsor,
                "funds_raised_hkd": funds_raised,
                "ipo_subscription_price_hkd": ipo_price,
                "final_offer_price_hkd": ipo_price,
                "cornerstone_investors": "",
                "cornerstone_investment_proportion": "",
                "public_offer_subscription_multiple": "",
                "international_offer_subscription_multiple": "",
                "first_day_change_pct": first_day_change,
                "first_day_close_hkd": first_day_close or "",
                "market_cap_hkd": market_cap,
                "listing_market_cap_hkd": listing_market_cap,
                "raw_text": raw_text,
            }
        )

    return pd.DataFrame(records)


def find_header_index(headers, *patterns):
    for index, header in enumerate(headers):
        normalized = clean_text(header).lower()
        if all(pattern.lower() in normalized for pattern in patterns):
            return index
    return None


def first_found_index(*indexes):
    for index in indexes:
        if index is not None:
            return index
    return None


def get_cell_text(cells, index):
    if index is None or index >= len(cells):
        return ""
    return clean_text(cells[index].get_text(" "))


def get_cell_first_href(cells, index):
    if index is None or index >= len(cells):
        return ""
    link = cells[index].find("a", href=True)
    return link.get("href", "") if link else ""


def is_newly_listed_equity_row(company, stock_code, event_text, row_text, hrefs):
    event = clean_text(event_text)
    if event and event not in {"新上市", "New Listing"}:
        return False

    if not stock_code or not re.fullmatch(r"\d{5}", stock_code):
        return False

    if stock_code.startswith("4") or stock_code.startswith("85"):
        return False

    combined = clean_text(" ".join([company, event, row_text, " ".join(hrefs)])).lower()
    excluded_terms = [
        "exchange-traded-products",
        "debt-securities",
        "derivative-warrants",
        "callable-bull-bear",
        "inline-warrants",
        "etf",
        "债务证券",
        "債務證券",
        "交易所买卖基金",
        "交易所買賣基金",
        "认股权证",
        "認股權證",
        "牛熊证",
        "牛熊證",
        "界内证",
        "界內證",
        "供股权",
        "供股權",
        "股份合并",
        "股份合併",
        "买卖未缴款",
        "買賣未繳款",
        "更改买卖单位",
        "更改買賣單位",
    ]
    if any(term.lower() in combined for term in excluded_terms):
        return False

    if "equities-quote" in combined or "/listedco/listconews/" in combined:
        return True

    return not hrefs


def newly_listed_securities_to_events(html, source_url, start_date, end_date):
    """
    HKEX Trading News Newly Listed Securities page -> Listed lifecycle rows.
    This page is more current than the periodic New Listing Report, but carries
    fewer IPO economics fields, so it is merged as a completeness backstop.
    """
    soup = BeautifulSoup(html, "html.parser")
    records = []

    for table in soup.find_all("table"):
        headers = [clean_text(th.get_text(" ")) for th in table.find_all("th")]
        if not headers:
            continue

        date_index = first_found_index(find_header_index(headers, "上市"), find_header_index(headers, "listing"))
        company_index = first_found_index(
            find_header_index(headers, "股份简称"),
            find_header_index(headers, "股份簡稱"),
            find_header_index(headers, "股份名称"),
            find_header_index(headers, "股份名稱"),
            find_header_index(headers, "stock short name"),
        )
        stock_code_index = first_found_index(
            find_header_index(headers, "股份代号"),
            find_header_index(headers, "股份代號"),
            find_header_index(headers, "stock code"),
        )
        event_index = first_found_index(
            find_header_index(headers, "相关企业活动"),
            find_header_index(headers, "相關企業活動"),
            find_header_index(headers, "corporate action"),
        )

        if date_index is None or company_index is None or stock_code_index is None:
            continue

        for row in table.find_all("tr"):
            cells = row.find_all("td")
            if len(cells) <= max(date_index, company_index, stock_code_index):
                continue

            listing_date = parse_date(get_cell_text(cells, date_index))
            if not in_date_range(listing_date, start_date, end_date):
                continue

            company = get_cell_text(cells, company_index)
            stock_code = normalize_stock_code(get_cell_text(cells, stock_code_index))
            event_text = get_cell_text(cells, event_index)
            row_text = clean_text(row.get_text(" | "))
            hrefs = [urljoin(source_url, link.get("href", "")) for link in row.find_all("a", href=True)]
            company_url = urljoin(source_url, get_cell_first_href(cells, company_index))

            if not company or not is_newly_listed_equity_row(company, stock_code, event_text, row_text, hrefs):
                continue

            quote_data = fetch_optional_market_data(
                f"{stock_code} 行情摘要",
                lambda: fetch_hkex_equity_quote(stock_code),
                {},
            )
            market_cap = quote_market_cap_hkd(quote_data)
            document_title = clean_text(f"新上市证券 - {event_text or '新上市'}")

            raw_text = clean_text(
                " | ".join(
                    [
                        "Source: HKEX Newly Listed Securities",
                        f"Stock Code: {stock_code}",
                        f"Company: {company}",
                        f"上市日期 / Date of Listing: {listing_date.isoformat()}",
                        f"相关企业活动 / Corporate Action: {event_text}",
                        f"Market Cap (HK$): {market_cap}",
                        row_text,
                    ]
                )
            )

            records.append(
                {
                    "posting_date": listing_date,
                    "company": company,
                    "stage": "Listed",
                    "stock_code": stock_code,
                    "listing_board": "",
                    "prospectus_date": "",
                    "is_new_deal": False,
                    "research_priority": get_research_priority("Listed"),
                    "document_titles": document_title,
                    "source_urls": "\n".join(sorted(set([source_url, company_url, *hrefs]) - {""})),
                    "sponsor": "",
                    "funds_raised_hkd": "",
                    "ipo_subscription_price_hkd": "",
                    "final_offer_price_hkd": "",
                    "cornerstone_investors": "",
                    "cornerstone_investment_proportion": "",
                    "public_offer_subscription_multiple": "",
                    "international_offer_subscription_multiple": "",
                    "first_day_change_pct": "",
                    "first_day_close_hkd": "",
                    "market_cap_hkd": market_cap,
                    "listing_market_cap_hkd": "",
                    "raw_text": raw_text,
                }
            )

    if not records:
        return pd.DataFrame()

    events = pd.DataFrame(records)
    return events.drop_duplicates(subset=["posting_date", "stage", "stock_code"])


def hkex_lci_json_url(board="sehk", range_days=7, page_number=1, lang="c"):
    board_code = "gem" if clean_text(board).lower() == "gem" else "sehk"
    range_code = "1" if int(range_days) == 1 else "7"
    lang_code = "e" if clean_text(lang).lower().startswith("e") else "c"
    filename = f"lci{board_code}{range_code}relsd{lang_code}_{int(page_number)}.json"
    return f"{HKEX_LISTED_COMPANY_JSON_BASE}/{filename}"


def run_with_deadline(callback, seconds, label="operation"):
    if not seconds or seconds <= 0:
        return callback()

    try:
        previous_handler = signal.getsignal(signal.SIGALRM)
        previous_timer = signal.getitimer(signal.ITIMER_REAL)

        def handle_timeout(_signum, _frame):
            raise TimeoutError(f"{label} exceeded {seconds} seconds")

        signal.signal(signal.SIGALRM, handle_timeout)
        signal.setitimer(signal.ITIMER_REAL, seconds)
    except ValueError:
        return callback()

    try:
        return callback()
    finally:
        signal.setitimer(signal.ITIMER_REAL, 0)
        signal.signal(signal.SIGALRM, previous_handler)
        if previous_timer[0] > 0:
            signal.setitimer(signal.ITIMER_REAL, previous_timer[0], previous_timer[1])


def fetch_hkex_lci_json(board="sehk", range_days=7, page_number=1, lang="c"):
    url = hkex_lci_json_url(board, range_days, page_number, lang)
    try:
        def request_lci_json():
            response = requests.get(
                url,
                headers={
                    "User-Agent": (
                        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                        "AppleWebKit/537.36 (KHTML, like Gecko) "
                        "Chrome/124.0.0.0 Safari/537.36"
                    ),
                    "Accept": "application/json,*/*",
                },
                timeout=HKEX_LCI_REQUEST_TIMEOUT,
            )
            response.raise_for_status()
            return parse_json_text(response.text)

        return run_with_deadline(
            request_lci_json,
            HKEX_LCI_REQUEST_DEADLINE_SECONDS,
            label=f"LCI JSON {url}",
        )
    except Exception as exc:
        print(f"LCI JSON fetch skipped: {url} ({exc})")
        return {}


def parse_json_text(text):
    import json

    try:
        return json.loads(text)
    except Exception:
        return {}


def title_search_date(value, fallback=None):
    compact = clean_text(value)
    if re.fullmatch(r"\d{8}", compact):
        return compact
    parsed = parse_date(str(value)) if value else None
    if not parsed and fallback is not None:
        parsed = fallback
    return parsed.strftime("%Y%m%d") if parsed else ""


def title_search_date_window(anchor_date, days_before=14, days_after=1):
    parsed = parse_date(str(anchor_date)) if anchor_date else None
    if not parsed:
        today = datetime.today().date()
        return (today - timedelta(days=days_before)).strftime("%Y%m%d"), today.strftime("%Y%m%d")
    return (
        (parsed - timedelta(days=days_before)).strftime("%Y%m%d"),
        (parsed + timedelta(days=days_after)).strftime("%Y%m%d"),
    )


def hkex_title_search_stock_id(stock_code):
    normalized_code = normalize_stock_code(stock_code)
    if not normalized_code:
        return ""
    if normalized_code in HKEX_TITLE_SEARCH_STOCK_ID_CACHE:
        return HKEX_TITLE_SEARCH_STOCK_ID_CACHE[normalized_code]

    for url in HKEX_ACTIVE_STOCK_URLS:
        records = parse_json_text(fetch_url_text(url))
        if not isinstance(records, list):
            continue
        for record in records:
            if normalize_stock_code(record.get("c")) == normalized_code:
                stock_id = clean_text(record.get("i"))
                HKEX_TITLE_SEARCH_STOCK_ID_CACHE[normalized_code] = stock_id
                return stock_id

    HKEX_TITLE_SEARCH_STOCK_ID_CACHE[normalized_code] = ""
    return ""


def parse_hkex_title_search_response(text):
    payload = parse_json_text(text)
    raw_result = payload.get("result") if isinstance(payload, dict) else ""
    result = parse_json_text(raw_result) if isinstance(raw_result, str) else raw_result
    return result if isinstance(result, list) else []


def file_info_size_bytes(value):
    text = clean_text(value).upper().replace(",", "")
    match = re.search(r"([\d.]+)\s*([KMG]?B)", text)
    if not match:
        return 0
    number = numeric_value(match.group(1)) or 0
    unit = match.group(2)
    multiplier = 1
    if unit == "KB":
        multiplier = 1_000
    elif unit == "MB":
        multiplier = 1_000_000
    elif unit == "GB":
        multiplier = 1_000_000_000
    return number * multiplier


def title_search_record_to_announcement(record):
    url = urljoin(HKEXNEWS_LISTEDCO_BASE_URL, clean_text(record.get("FILE_LINK")))
    if not url:
        return {}
    return {
        "title": clean_text(record.get("TITLE")),
        "category": clean_text(record.get("LONG_TEXT") or record.get("SHORT_TEXT")),
        "url": url,
        "release_date": parse_date(clean_text(record.get("DATE_TIME"))),
        "file_info": clean_text(record.get("FILE_INFO")),
        "raw": record,
    }


def find_hkex_title_search_announcement(
    *,
    stock_code,
    from_date=None,
    to_date=None,
    title_patterns=None,
    sort_by_size=False,
    prefer_allotment_result=False,
    listing_date=None,
):
    stock_id = hkex_title_search_stock_id(stock_code)
    if not stock_id:
        return {}

    from_text = title_search_date(from_date)
    to_text = title_search_date(to_date)
    params = {
        "sortDir": "0",
        "sortByOptions": "DateTime",
        "category": "0",
        "market": "SEHK",
        "stockId": stock_id,
        "documentType": "",
        "fromDate": from_text,
        "toDate": to_text,
        "title": "",
        "searchType": "1",
        "t1code": "",
        "t2Gcode": "",
        "t2code": "",
        "rowRange": "100",
        "lang": "zh",
    }
    response_text = fetch_url_text(f"{HKEX_TITLE_SEARCH_URL}?{urlencode(params)}")
    records = parse_hkex_title_search_response(response_text)
    patterns = title_patterns or []
    candidates = []

    for record in records:
        title = clean_text(record.get("TITLE"))
        long_text = clean_text(record.get("LONG_TEXT") or record.get("SHORT_TEXT"))
        combined = f"{title} {long_text}"
        if patterns and not any(re.search(pattern, combined, re.I) for pattern in patterns):
            continue
        if clean_text(record.get("FILE_TYPE")).upper() != "PDF":
            continue
        announcement = title_search_record_to_announcement(record)
        if announcement:
            candidates.append(announcement)

    if not candidates:
        return {}

    if prefer_allotment_result:
        return sorted(candidates, key=lambda item: allotment_result_announcement_sort_key(item, listing_date))[0]

    return sorted(
        candidates,
        key=lambda item: (
            file_info_size_bytes(item.get("file_info")) if sort_by_size else 0,
            item.get("release_date") or datetime.min.date(),
        ),
        reverse=True,
    )[0]


def find_hkex_prospectus_announcement(stock_code, prospectus_date=None, listing_date=None):
    anchor = prospectus_date or listing_date
    parsed_anchor = parse_date(str(anchor)) if anchor else None
    if parsed_anchor:
        from_date = (parsed_anchor - timedelta(days=2)).strftime("%Y%m%d")
        to_date = (parsed_anchor + timedelta(days=2)).strftime("%Y%m%d")
    else:
        from_date, to_date = title_search_date_window(listing_date, days_before=21, days_after=1)
    return find_hkex_title_search_announcement(
        stock_code=stock_code,
        from_date=from_date,
        to_date=to_date,
        title_patterns=[r"全球發售", r"全球发售", r"Global Offering", r"Prospectus", r"招股章程"],
        sort_by_size=True,
    )


def iter_hkex_lci_announcements(board="sehk", range_days=7, lang="c"):
    cache_key = (clean_text(board).lower(), int(range_days), clean_text(lang).lower() or "c")
    if cache_key in HKEX_LCI_ANNOUNCEMENT_CACHE:
        yield from HKEX_LCI_ANNOUNCEMENT_CACHE[cache_key]
        return

    announcements = []
    try:
        first_page = fetch_hkex_lci_json(board=board, range_days=range_days, page_number=1, lang=lang)
    except Exception as exc:
        print(f"LCI JSON first page skipped: {board} {range_days}d {lang} ({exc})")
        first_page = {}
    max_pages = int(numeric_value(first_page.get("maxNumOfFile")) or 1)

    for item in first_page.get("newsInfoLst", []) or []:
        announcements.append(item)

    for page_number in range(2, max_pages + 1):
        try:
            page = fetch_hkex_lci_json(board=board, range_days=range_days, page_number=page_number, lang=lang)
        except Exception as exc:
            print(f"LCI JSON page skipped: {board} {range_days}d {lang} page {page_number} ({exc})")
            break
        if not page:
            print(f"LCI JSON pagination stopped: {board} {range_days}d {lang} page {page_number} returned no payload")
            break
        for item in page.get("newsInfoLst", []) or []:
            announcements.append(item)

    HKEX_LCI_ANNOUNCEMENT_CACHE[cache_key] = announcements
    yield from announcements


def announcement_matches_stock_code(announcement, stock_code):
    normalized_code = normalize_stock_code(stock_code)
    for stock in announcement.get("stock", []) or []:
        if normalize_stock_code(stock.get("sc", "")) == normalized_code:
            return True
    return False


def is_allotment_result_announcement(announcement):
    text = clean_text(
        " ".join(
            clean_text(announcement.get(field, ""))
            for field in ["title", "sTxt", "lTxt", "t1Code", "t2Code"]
        )
    )
    return bool(
        re.search(
            r"配發結果|分配結果|allotment results?|allocation results?",
            text,
            re.I,
        )
    )


def allotment_result_announcement_sort_key(announcement, listing_date=None):
    title = clean_text(announcement.get("title", ""))
    combined = clean_text(
        " ".join(
            clean_text(announcement.get(field, ""))
            for field in ["title", "category", "sTxt", "lTxt", "t1Code", "t2Code"]
        )
    )
    is_clarification = bool(re.search(r"澄清|clarification|補充|补充|supplemental", title, re.I))
    title_has_result = bool(re.search(r"配發結果|配发结果|分配結果|分配结果|allotment results?|allocation results?", title, re.I))
    combined_has_offer_price = bool(re.search(r"最終發售價|最终发售价|final offer price", combined, re.I))
    release_date = announcement.get("release_date")
    parsed_listing_date = parse_date(str(listing_date)) if listing_date else None
    date_distance = 0
    if parsed_listing_date:
        date_distance = abs(((release_date or parsed_listing_date) - parsed_listing_date).days)

    return (
        1 if is_clarification else 0,
        0 if title_has_result else 1,
        0 if combined_has_offer_price else 1,
        release_date is None,
        date_distance,
        -(release_date.toordinal() if release_date else 0),
    )


def find_hkex_allotment_result_announcement(stock_code, listing_date=None):
    """
    Find the HKEX listed-company announcement for offer price/allotment results.
    The HKEX LCI JSON feed covers the latest/7-day publication windows, which is
    enough for newly listed names because allotment results are normally posted
    shortly before the listing date.
    """
    normalized_code = normalize_stock_code(stock_code)
    if not normalized_code:
        return {}

    candidates = []
    for board in ["sehk", "gem"]:
        for announcement in iter_hkex_lci_announcements(board=board, range_days=7, lang="c"):
            if not announcement_matches_stock_code(announcement, normalized_code):
                continue
            if not is_allotment_result_announcement(announcement):
                continue
            url = urljoin(HKEXNEWS_LISTEDCO_BASE_URL, clean_text(announcement.get("webPath", "")))
            if not url:
                continue
            release_date = parse_date(clean_text(announcement.get("relTime", "")))
            title = clean_text(announcement.get("title", ""))
            category = clean_text(announcement.get("sTxt", announcement.get("lTxt", "")))
            candidates.append(
                {
                    "title": title,
                    "category": category,
                    "url": url,
                    "release_date": release_date,
                    "raw": announcement,
                }
            )

    if not candidates:
        from_date, to_date = title_search_date_window(listing_date, days_before=14, days_after=1)
        return find_hkex_title_search_announcement(
            stock_code=normalized_code,
            from_date=from_date,
            to_date=to_date,
            title_patterns=[r"配發結果", r"配发结果", r"分配結果", r"分配结果", r"Allotment Results?", r"Allocation Results?"],
            prefer_allotment_result=True,
            listing_date=listing_date,
        )

    if listing_date:
        candidates = sorted(candidates, key=lambda item: allotment_result_announcement_sort_key(item, listing_date))
        return candidates[0]

    candidates = sorted(candidates, key=lambda item: allotment_result_announcement_sort_key(item))
    return candidates[0]


def scrape_newly_listed_securities(period_key="last-trading-week", today=None, start_date=None, end_date=None):
    start_date, end_date, normalized_period_key = resolve_period_range(
        period_key,
        today=today,
        start_date=start_date,
        end_date=end_date,
    )
    print(f"抓取 HKEX 新上市证券：{normalized_period_key} {start_date} 至 {end_date}")

    try:
        html = fetch_url_text(NEWLY_LISTED_SECURITIES_URL)
    except Exception as exc:
        print(f"读取 HKEX 新上市证券页面失败：{exc}")
        return pd.DataFrame()

    return newly_listed_securities_to_events(
        html,
        source_url=NEWLY_LISTED_SECURITIES_URL,
        start_date=start_date,
        end_date=end_date,
    )


def scrape_new_listing_report_companies(period_key="last-trading-week", today=None, start_date=None, end_date=None):
    start_date, end_date, normalized_period_key = resolve_period_range(
        period_key,
        today=today,
        start_date=start_date,
        end_date=end_date,
    )
    years = range(start_date.year, end_date.year + 1)
    listed_frames = []

    print(f"抓取 New Listing Report：{normalized_period_key} {start_date} 至 {end_date}")

    for board, page_url in NEW_LISTING_INFO_URLS.items():
        try:
            html = fetch_url_text(page_url)
        except Exception as exc:
            print(f"读取 {board} New Listing Information 失败：{exc}")
            continue

        for year in years:
            report_url = find_new_listing_report_link(html, board, year)
            if not report_url:
                print(f"没有找到 {board} {year} New Listing Report")
                continue

            try:
                report_bytes = fetch_url_bytes(report_url)
                report_df = pd.read_excel(BytesIO(report_bytes), header=1)
            except Exception as exc:
                print(f"读取 {board} {year} New Listing Report 失败：{exc}")
                continue

            events = new_listing_report_to_events(
                report_df,
                source_url=report_url,
                board=board,
                start_date=start_date,
                end_date=end_date,
            )
            if not events.empty:
                listed_frames.append(events)

    if not listed_frames:
        return pd.DataFrame()

    listed_df = pd.concat(listed_frames, ignore_index=True)
    listed_df = listed_df.drop_duplicates(subset=["posting_date", "company", "stage", "stock_code"])
    listed_df = listed_df.sort_values(by=["posting_date", "company"], ascending=[False, True])
    return listed_df


def count_filled_fields(row):
    return sum(0 if clean_text(row.get(column, "")) == "" else 1 for column in EXPORT_COLUMNS)


def scrape_hkex_listed_companies(period_key="last-trading-week", today=None, start_date=None, end_date=None):
    report_df = scrape_new_listing_report_companies(
        period_key=period_key,
        today=today,
        start_date=start_date,
        end_date=end_date,
    )
    securities_df = scrape_newly_listed_securities(
        period_key=period_key,
        today=today,
        start_date=start_date,
        end_date=end_date,
    )
    listed_frames = [frame for frame in [report_df, securities_df] if not frame.empty]

    if not listed_frames:
        return pd.DataFrame()

    listed_df = pd.concat(listed_frames, ignore_index=True, sort=False)
    listed_df["_filled_fields"] = listed_df.apply(count_filled_fields, axis=1)
    listed_df = listed_df.sort_values(
        by=["posting_date", "stock_code", "_filled_fields"],
        ascending=[False, True, False],
    )
    listed_df = listed_df.drop_duplicates(subset=["posting_date", "stage", "stock_code"], keep="first")
    listed_df = listed_df.drop(columns=["_filled_fields"])
    listed_df = listed_df.sort_values(by=["posting_date", "company"], ascending=[False, True])
    return listed_df


# =========================
# 文本提取
# =========================

def extract_applicant_from_block(block):
    """
    尽量从父级区块里提取 Applicant。
    """
    raw = block.get_text("\n")
    lines = [clean_text(x) for x in raw.splitlines()]
    lines = [x for x in lines if x]

    # 情况1：Applicant: XXX
    for line in lines:
        m = re.search(r"Applicant[:：]\s*(.+)", line, re.I)
        if m:
            value = clean_text(m.group(1))
            if value:
                return value

    # 情况2：一行是 Applicant，下一行是公司名
    for i, line in enumerate(lines):
        if re.fullmatch(r"Applicant", line, re.I):
            for j in range(i + 1, min(i + 6, len(lines))):
                candidate = lines[j]
                if candidate and not re.search(
                    r"Application Proof|OC Announcement|PHIP|Related Materials|Full Version|Multi-Files|Date of Posting|Latest Posting Date|\d{1,2}/\d{1,2}/\d{4}",
                    candidate,
                    re.I,
                ):
                    return candidate

    # 情况3：在压缩文本里提取
    text = clean_text(raw)
    m = re.search(
        r"Applicant[:：]?\s*(.*?)(?:Application Proof|OC Announcement|PHIP|Related Materials|Full Version|Multi-Files|Date of Posting|$)",
        text,
        re.I,
    )
    if m:
        value = clean_text(m.group(1))
        value = re.sub(r"^\W+", "", value)
        if value:
            return value

    return ""


def extract_applicant_from_structured_row(row):
    applicant_node = row.select_one(".applicant-name")
    if applicant_node:
        applicant = clean_text(applicant_node.get_text(" "))
        if applicant:
            return applicant
    return ""


def clean_sponsor_text(text):
    lines = [clean_text(line) for line in text.splitlines()]
    sponsors = []

    for line in lines:
        if not line:
            continue
        line = re.sub(r"^(?:Sponsors?|Sponsor\(s\)|保薦人|保荐人)\s*[:：]?\s*", "", line, flags=re.I)
        line = clean_text(line)
        if line and line not in sponsors:
            sponsors.append(line)

    return " / ".join(sponsors)


def extract_sponsor_from_structured_row(row):
    sponsor_node = row.select_one(".col-sponsors")
    if sponsor_node:
        sponsor = clean_sponsor_text(sponsor_node.get_text("\n"))
        if sponsor:
            return sponsor

    for cell in row.find_all("td"):
        heading = cell.select_one(".mobile-list-heading")
        heading_text = clean_text(heading.get_text(" ")) if heading else ""
        if re.search(r"sponsors?|sponsor\(s\)|保薦人|保荐人", heading_text, re.I):
            sponsor = clean_sponsor_text(cell.get_text("\n"))
            if sponsor:
                return sponsor

    return ""


def extract_date_from_text(text):
    """
    从区块文本中提取第一个日期。
    """
    m = re.search(r"(\d{1,2}/\d{1,2}/\d{4})", text)
    if not m:
        return None
    return parse_date(m.group(1))


def extract_record_date(record):
    date_node = record.select_one(".application-record-date")
    if date_node:
        date_value = extract_date_from_text(date_node.get_text(" "))
        if date_value:
            return date_value
    return extract_date_from_text(record.get_text(" "))


def parse_structured_appindex_records(soup, start_date, end_date):
    """
    HKEX appindex exposes each applicant as a row and each document as an
    application-record. Parse at that level so OC/PHIP/Application Proof links
    from the same applicant do not overwrite each other's lifecycle stage.
    """
    records = []
    rows = soup.select("tr.record-ap-phip")

    for row in rows:
        applicant = extract_applicant_from_structured_row(row)
        if not applicant:
            continue

        sponsor = extract_sponsor_from_structured_row(row)
        row_text = clean_text(row.get_text("\n"))

        for record in row.select(".application-record"):
            record_text = clean_text(record.get_text(" "))
            posting_date = extract_record_date(record)

            if not in_date_range(posting_date, start_date, end_date):
                continue

            links = record.find_all("a", href=True)
            if not links:
                continue

            for link in links:
                href = link.get("href", "")
                if not href:
                    continue

                link_text = clean_text(link.get_text(" "))
                combined_text = clean_text(f"{link_text} {record_text}")
                stage = classify_lifecycle_stage(combined_text)

                if not stage or not is_focus_stage(stage):
                    continue

                records.append(
                    {
                        "posting_date": posting_date,
                        "company": applicant,
                        "stage": stage,
                        "is_new_deal": is_new_deal(stage),
                        "research_priority": get_research_priority(stage),
                        "document_title": link_text,
                        "source_url": urljoin(HKEX_URL, href),
                        "sponsor": sponsor,
                        "raw_text": row_text,
                    }
                )

    return records


def normalize_prospectus_text(text):
    text = re.sub(
        r"THIS DOCUMENT IS IN DRAFT FORM.*?WARNING[”\"]? ON THE COVER OF THIS DOCUMENT",
        " ",
        text,
        flags=re.I | re.S,
    )
    text = re.sub(r"\[REDACTED\]", " ", text, flags=re.I)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def normalize_heading(text):
    text = clean_text(text).upper()
    text = re.sub(r"[^A-Z0-9\u4e00-\u9fff &/,'’()-]+", " ", text)
    return clean_text(text)


def line_matches_heading(line, headings):
    normalized = normalize_heading(line)
    return any(normalized == normalize_heading(heading) for heading in headings)


def extract_section_by_headings(text, start_headings, end_headings, min_chars=500, max_chars=20000, prefer_first=False):
    lines = normalize_prospectus_text(text).splitlines()
    candidates = []

    for start_index, line in enumerate(lines):
        if not line_matches_heading(line, start_headings):
            continue

        end_index = len(lines)
        for candidate_end in range(start_index + 1, len(lines)):
            if line_matches_heading(lines[candidate_end], end_headings):
                end_index = candidate_end
                break

        section = "\n".join(lines[start_index + 1 : end_index]).strip()
        if len(clean_text(section)) >= min_chars:
            candidates.append(section[:max_chars])

    if candidates:
        if prefer_first:
            return candidates[0]
        return max(candidates, key=len)

    return ""


def extract_company_overview_section(text):
    overview = extract_section_by_headings(
        text,
        start_headings=["概要", "概覽", "概览"],
        end_headings=["我們的競爭優勢", "我们的竞争优势", "行業概覽", "行业概览", "釋義", "释义"],
        min_chars=50,
        max_chars=12000,
        prefer_first=True,
    )
    if overview:
        return overview

    overview = extract_section_by_headings(
        text,
        start_headings=["OVERVIEW"],
        end_headings=["OUR COMPETITIVE STRENGTHS", "OUR STRATEGIES", "OUR BUSINESS SEGMENTS AND PRODUCTS", "DEFINITIONS"],
        min_chars=100,
        max_chars=12000,
        prefer_first=True,
    )
    if overview:
        return overview

    summary_section = extract_section_by_headings(
        text,
        start_headings=["SUMMARY"],
        end_headings=["DEFINITIONS", "GLOSSARY OF TECHNICAL TERMS", "RISK FACTORS"],
        min_chars=120,
        max_chars=30000,
    )

    if summary_section:
        overview = extract_section_by_headings(
            summary_section,
            start_headings=["OVERVIEW"],
            end_headings=["OUR COMPETITIVE STRENGTHS", "OUR STRATEGIES", "OUR BUSINESS SEGMENTS AND PRODUCTS"],
            min_chars=100,
            max_chars=12000,
        )
        if overview:
            return overview

    business_section = extract_section_by_headings(
        text,
        start_headings=["BUSINESS"],
        end_headings=[
            "DIRECTORS AND SENIOR MANAGEMENT",
            "RELATIONSHIP WITH OUR CONTROLLING SHAREHOLDER",
            "FINANCIAL INFORMATION",
        ],
        min_chars=200,
        max_chars=20000,
    )

    if not business_section:
        return ""

    overview = extract_section_by_headings(
        business_section,
        start_headings=["OVERVIEW"],
        end_headings=["OUR COMPETITIVE STRENGTHS", "OUR STRATEGIES", "OUR PRODUCTS", "OUR BUSINESS MODEL"],
        min_chars=100,
        max_chars=12000,
    )

    return overview or business_section[:12000]


def split_sentences(text):
    compact = clean_text(text)
    if not compact:
        return []
    if re.search(r"[\u4e00-\u9fff]", compact):
        sentences = re.split(r"(?<=[。！？.!?])\s*", compact)
        return [sentence.strip() for sentence in sentences if len(sentence.strip()) >= 12]
    sentences = re.split(r"(?<=[.!?])\s+(?=[A-Z(])", compact)
    return [sentence.strip() for sentence in sentences if len(sentence.strip()) >= 40]


def pick_sentence(sentences, patterns, used):
    for pattern in patterns:
        for sentence in sentences:
            if sentence in used:
                continue
            if re.search(pattern, sentence, re.I):
                used.add(sentence)
                return sentence
    return ""


def build_labelled_summary(title, section_text, rules):
    sentences = split_sentences(section_text)
    if not sentences:
        return ""

    used = set()
    bullets = [f"{title}（规则摘要）"]

    for label, patterns in rules:
        sentence = pick_sentence(sentences, patterns, used)
        if sentence:
            if len(sentence) > 520:
                sentence = sentence[:520].rsplit(" ", 1)[0] + "..."
            bullets.append(f"- {label}：{sentence}")

    if len(bullets) == 1:
        for sentence in sentences[:3]:
            if len(sentence) > 520:
                sentence = sentence[:520].rsplit(" ", 1)[0] + "..."
            bullets.append(f"- 摘要：{sentence}")

    return "\n".join(bullets)


def is_sponsor_heading(line):
    return bool(
        re.search(
            r"^(?:sole\s+)?sponsor(?:\(s\))?s?$|^joint\s+sponsors?$|^co-sponsors?$|"
            r"保薦人$|保荐人$|獨家保薦人$|独家保荐人$|聯席保薦人$|联席保荐人$",
            clean_text(line),
            re.I,
        )
    )


def is_disclaimer_sponsor_context(line):
    text = clean_text(line)
    return bool(
        re.search(
            r"顧問|顾问|包銷|包销|承銷|承销|表示同意|不構成|不构成|刊發|刊发|發售|发售|"
            r"adviser|advisor|underwriter|agree|offering|publication|disclaimer",
            text,
            re.I,
        )
    )


def split_inline_sponsors(text):
    cleaned = clean_text(text)
    if not cleaned:
        return []
    parts = re.split(r"\s*/\s*|\s*;\s*|\s*,\s*(?=[A-Z\u4e00-\u9fff])| and (?=[A-Z])", cleaned)
    return [clean_text(part) for part in parts if clean_text(part)]


def is_sponsor_stop_line(line):
    text = clean_text(line)
    if not text:
        return False
    return bool(
        re.search(
            r"global coordinators?|bookrunners?|lead managers?|underwriters?|capital market intermediaries|"
            r"contents|summary|definitions|important notice|expected timetable|directors|company information|"
            r"聯席全球協調人|联席全球协调人|賬簿管理人|账簿管理人|牽頭經辦人|牵头经办人|承銷商|承销商|"
            r"目錄|目录|概要|釋義|释义|重要提示|預期時間表|预期时间表|董事|公司資料|公司资料",
            text,
            re.I,
        )
    )


def is_sponsor_candidate(line):
    text = clean_text(line)
    if not text:
        return False
    if len(text) > 140:
        return False
    if is_sponsor_heading(text) or is_sponsor_stop_line(text):
        return False
    if is_disclaimer_sponsor_context(text):
        return False
    if re.search(r"stock code|股份代號|股份代号|global offering|全球發售|全球发售|prospectus|招股章程", text, re.I):
        return False
    if re.fullmatch(r"[-–—|/\\()\[\].,;:\s]+", text):
        return False
    if not re.search(r"[A-Za-z\u4e00-\u9fff]", text):
        return False
    known_short_name = re.fullmatch(r"ABCI|BOCI|CICC|CMBI|CMS|HSBC|UBS|Citi|SPDBI|SDICSI|ZTSC", text, re.I)
    if not known_short_name and not re.search(
        r"有限公司|有限責任|有限责任|公司|證券|证券|資本|资本|銀行|银行|"
        r"Limited|Ltd\\.?|Securities|Capital|Bank|International|Corporation|Corp\\.?",
        text,
        re.I,
    ):
        return False
    return True


def is_invalid_sponsor_value(text):
    value = clean_text(text)
    if not value:
        return True
    if value.startswith(("、", ",", "，", "及", "或")):
        return True
    if value.startswith(("「", "」", "“", "\"")) or " 指 " in value:
        return True
    if re.search(r"上市規則|上市规则|聯交所|联交所|香港交易及結算|香港交易及结算|概不負責|概不负责", value):
        return True
    return is_disclaimer_sponsor_context(value)


def prospectus_parties_section(text):
    normalized = normalize_prospectus_text(text)
    start_pattern = r"^\\s*(董\\s*事\\s*及\\s*參\\s*與.*?\\s*的\\s*各\\s*方|董事及參與.*?的各方|DIRECTORS AND PARTIES.*?INVOLVED)\\s*$"
    end_pattern = r"^\\s*(公\\s*司\\s*資\\s*料|公司資料|COMPANY INFORMATION|歷\\s*史|历史|HISTORY)\\s*$"
    sections = []

    for start_match in re.finditer(start_pattern, normalized, re.I | re.M):
        end_match = re.search(end_pattern, normalized[start_match.end() :], re.I | re.M)
        if not end_match:
            continue
        section = normalized[start_match.end() : start_match.end() + end_match.start()]
        sections.append(section)

    sections_with_sponsor = [
        section
        for section in sections
        if len(clean_text(section)) > 200 and re.search(r"保薦人|保荐人|Sponsor", section, re.I)
    ]
    if sections_with_sponsor:
        return max(sections_with_sponsor, key=len)
    return max(sections, key=len) if sections else ""


def extract_sponsors_from_prospectus_text(text):
    sponsor_scope = prospectus_parties_section(text) or normalize_prospectus_text(text)
    lines = [clean_text(line) for line in sponsor_scope.splitlines()]
    lines = [line for line in lines if line]
    sponsors = []
    collecting = False

    for line in lines:
        if is_disclaimer_sponsor_context(line):
            continue
        if line.startswith(("「", "」", "“", "\"")) or " 指 " in line:
            continue

        role_match = re.search(
            r"^(?:獨家|独家|聯席|联席)?保薦人(?:兼整體協調人|兼整体协调人)?(?:及\\s*\\[編纂\\])?\\s+(.+)|"
            r"^(?:Sole|Joint)\\s+Sponsors?\\s+(.+)",
            line,
            re.I,
        )
        if role_match:
            inline_text = clean_text(next((group for group in role_match.groups() if group), ""))
            for sponsor in split_inline_sponsors(inline_text):
                if is_sponsor_candidate(sponsor) and sponsor not in sponsors:
                    sponsors.append(sponsor)
            if sponsors:
                return " / ".join(sponsors)

        inline_match = re.search(
            r"(?:sole\s+)?sponsor(?:\(s\))?s?|joint\s+sponsors?|保薦人|保荐人|獨家保薦人|独家保荐人|聯席保薦人|联席保荐人",
            line,
            re.I,
        )
        if inline_match and not is_sponsor_heading(line):
            inline_text = clean_text(line[inline_match.end() :]).lstrip(":：- ")
            for sponsor in split_inline_sponsors(inline_text):
                if is_sponsor_candidate(sponsor) and sponsor not in sponsors:
                    sponsors.append(sponsor)
            if sponsors:
                break

        if is_sponsor_heading(line):
            collecting = True
            continue

        if not collecting:
            continue

        if is_sponsor_stop_line(line):
            if sponsors:
                break
            continue

        if is_sponsor_candidate(line) and line not in sponsors:
            sponsors.append(line)
            continue

        if sponsors:
            break

    return " / ".join(sponsors)


def extract_listing_rule(text):
    compact = clean_text(text)
    if not compact:
        return ""

    chapter_match = re.search(r"上市規則第\s*(18[ABC]|8A|19C)\s*章|上市规则第\s*(18[ABC]|8A|19C)\s*章", compact, re.I)
    if chapter_match:
        chapter = next(group for group in chapter_match.groups() if group)
        return f"Chapter {chapter.upper()}"

    chapter_match = re.search(r"Chapter\s+(18[ABC]|8A|19C)\b", compact, re.I)
    if chapter_match:
        return f"Chapter {chapter_match.group(1).upper()}"

    rule_match = re.search(
        r"Main Board.{0,80}?Rule\s+(\d+(?:\.\d+)*(?:\([^)]+\))?)\s+of\s+the\s+Listing\s+Rules",
        compact,
        re.I,
    )
    if rule_match:
        return f"Main Board Rule {rule_match.group(1)}"

    rule_match = re.search(r"Rule\s+(\d+(?:\.\d+)*(?:\([^)]+\))?)\s+of\s+the\s+Listing\s+Rules", compact, re.I)
    if rule_match:
        return f"Rule {rule_match.group(1)}"

    rule_match = re.search(r"上市規則第\s*(\d+(?:\.\d+)*(?:\([^)]+\))?)\s*條|上市规则第\s*(\d+(?:\.\d+)*(?:\([^)]+\))?)\s*条", compact)
    if rule_match:
        rule = next(group for group in rule_match.groups() if group)
        return f"Rule {rule}"

    return ""


def infer_industry_from_summary(text):
    compact = clean_text(text).lower()
    if not compact:
        return ""
    if re.search(r"energy|battery|solar|\bess\b|新能源|能源|儲能|储能|導電碳|导电碳|碳納米管|碳纳米管|電池|电池", compact):
        return "新能源"
    if re.search(r"container yard|container shipping|logistics|port|集裝箱|集装箱|堆場|堆场|航運|航运|物流|港口", compact):
        return "物流 / 基础设施"
    if re.search(r"agricultur|農業|农业|農機|农机|農戶|农户|種植|种植", compact):
        return "农业装备"
    if re.search(r"3d打印|智能終端|智能终端|感知交互|robot|automation|semiconductor|electronics|ai|digital|software|機器人|机器人|半導體|半导体|軟件|软件|視覺|视觉|3d print|電子|电子", compact):
        return "科技 / 先进制造"
    if re.search(r"pharma|biotech|drug|vaccine|clinical|therapeutic|antibody|製藥|制药|医药|醫藥|医疗|醫療|生物科技|候選藥物|候选药物|疫苗|抗體|抗体|神經|神经|腫瘤|肿瘤|藥物|药物", compact):
        return "医疗健康"
    if re.search(r"consumer|food|retail|catering|beverage|hotel|restaurant|music|entertainment|消费|食品|零售|餐飲|餐饮|茶飲|茶饮|酒店|音樂|音乐|文娛|文娱", compact):
        return "消费 / 文娱"
    if re.search(r"technology|platform|智能|科技|平台", compact):
        return "科技 / 先进制造"
    return ""


def build_rule_based_prospectus_summary(text):
    industry_section = extract_section_by_headings(
        text,
        start_headings=["INDUSTRY OVERVIEW", "行業概覽", "行业概览"],
        end_headings=[
            "REGULATORY OVERVIEW",
            "監管概覽",
            "监管概览",
            "HISTORY, REORGANIZATION AND CORPORATE STRUCTURE",
            "BUSINESS",
            "業務",
            "业务",
        ],
        min_chars=120,
        max_chars=20000,
    )
    company_section = extract_company_overview_section(text)
    risk_section = extract_section_by_headings(
        text,
        start_headings=["RISK FACTORS", "風險因素", "风险因素"],
        end_headings=["INDUSTRY OVERVIEW", "行業概覽", "行业概览", "BUSINESS", "業務", "业务", "FINANCIAL INFORMATION", "財務資料", "财务资料"],
        min_chars=50,
        max_chars=16000,
        prefer_first=True,
    )
    has_chinese_text = bool(re.search(r"[\u4e00-\u9fff]", text))

    industry_summary = build_labelled_summary(
        "行业概览",
        industry_section,
        [
            (
                "行業規模/增長" if has_chinese_text else "行业规模/增长",
                [r"market .*?(amounted|reached|was|were|size)", r"CAGR", r"projected|expected to grow", r"市場規模|市场规模|複合年增長率|复合年增长率"],
            ),
            ("細分賽道/結構" if has_chinese_text else "细分赛道/结构", [r"segment|category|sub-segment|accounted for|market share", r"細分|细分|佔比|占比"]),
            ("驅動因素/趨勢" if has_chinese_text else "驱动因素/趋势", [r"driver|growth drivers|supported by|trend|tailwind|demand", r"驅動因素|驱动因素|趨勢|趋势|需求"]),
            ("下游/競爭格局" if has_chinese_text else "下游/竞争格局", [r"customer|downstream|retailer|manufacturer|supplier|competitive", r"客戶|客户|下游|競爭|竞争"]),
        ],
    )
    company_summary = build_labelled_summary(
        "公司概览",
        company_section,
        [
            ("主營業務/定位" if has_chinese_text else "主营业务/定位", [r"we are|we primarily|our principal|leading", r"我們是|我们是|領先|领先|平台|提供"]),
            ("客戶/區域" if has_chinese_text else "客户/区域", [r"customer|retailer|United States|North America|PRC|Hong Kong|overseas", r"客戶|客户|餐廳|餐厅|零售|酒店|中國|中国"]),
            ("財務表現" if has_chinese_text else "财务表现", [r"revenue amounted|gross profit|net profit|HK\$", r"收入|毛利|淨利|净利|人民幣|人民币"]),
            ("產能/產品/策略" if has_chinese_text else "产能/产品/策略", [r"production|facility|product|SKU|strategy|intend to|expand", r"平台|AI|產品|产品|策略|擴張|扩张"]),
        ],
    )
    core_business_summary = build_labelled_summary(
        "核心業務" if has_chinese_text else "核心业务",
        company_section,
        [
            ("業務模式/定位" if has_chinese_text else "业务模式/定位", [r"we are|we primarily|our principal|leading", r"我們是|我们是|領先|领先|平台|提供"]),
            ("產品/服務" if has_chinese_text else "产品/服务", [r"product|solution|service|platform|SKU", r"產品|产品|服務|服务|解決方案|解决方案|平台"]),
            ("客戶/場景" if has_chinese_text else "客户/场景", [r"customer|retailer|automotive|electronics|restaurant|hotel", r"客戶|客户|餐廳|餐厅|零售|酒店|下游"]),
        ],
    )
    risk_summary = build_labelled_summary(
        "關鍵風險" if has_chinese_text else "关键风险",
        risk_section,
        [
            ("客戶集中/需求波動" if has_chinese_text else "客户集中/需求波动", [r"major customer|limited number of.*customers|customer concentration|demand", r"主要客戶|主要客户|依賴|依赖|需求下降"]),
            ("競爭" if has_chinese_text else "竞争", [r"competition|competitive", r"競爭|竞争|市場份額|市场份额"]),
            ("供應鏈/產能" if has_chinese_text else "供应链/产能", [r"supply chain|supplier|component|shortage|production", r"供應鏈|供应链|供應商|供应商|產能|产能"]),
            ("監管/合規" if has_chinese_text else "监管/合规", [r"regulation|regulatory|compliance|approval", r"監管|监管|合規|合规|批准|許可|许可"]),
        ],
    )
    if not risk_summary:
        risk_summary = (
            "關鍵風險（规则摘要）\n- 待核對：詳見招股書「風險因素」章節。"
            if has_chinese_text
            else "关键风险（规则摘要）\n- 待核对：See the Risk Factors section of the prospectus."
        )
    listing_rule = extract_listing_rule(text) or "待核对"
    industry = infer_industry_from_summary(f"{industry_section}\n{company_section}\n{industry_summary}\n{core_business_summary}")
    sponsor = extract_sponsors_from_prospectus_text(text)

    status_parts = []
    if industry_summary:
        status_parts.append("industry")
    if company_summary:
        status_parts.append("company")

    return {
        "prospectus_summary_status": "ok" if status_parts else "section_not_found",
        "industry_overview_summary_cn": industry_summary,
        "company_overview_summary_cn": company_summary,
        "listing_rule": listing_rule,
        "industry": industry,
        "sponsor": sponsor,
        "core_business_summary_cn": core_business_summary,
        "key_risks_summary_cn": risk_summary,
        "industry_overview_excerpt": industry_section[:3000],
        "company_overview_excerpt": company_section[:3000],
    }


def apply_prospectus_monitor_fallbacks(df):
    if df.empty or "stage" not in df.columns:
        return df

    fallback_df = df.copy()
    for column in ["listing_rule", "industry", "core_business_summary_cn", "key_risks_summary_cn"]:
        if column not in fallback_df.columns:
            fallback_df[column] = ""
        fallback_df[column] = fallback_df[column].fillna("").astype(object)

    stage_mask = fallback_df["stage"].isin(PROSPECTUS_ENRICHMENT_STAGES)
    for index, row in fallback_df[stage_mask].iterrows():
        combined_text = "\n".join(
            clean_text(row.get(column, ""))
            for column in [
                "company",
                "industry_overview_summary_cn",
                "company_overview_summary_cn",
                "core_business_summary_cn",
                "raw_text",
            ]
        )

        inferred_industry = infer_industry_from_summary(combined_text)
        if inferred_industry:
            fallback_df.at[index, "industry"] = inferred_industry

        if not clean_text(row.get("listing_rule", "")):
            fallback_df.at[index, "listing_rule"] = "待核对"

        if not clean_text(row.get("core_business_summary_cn", "")):
            fallback_df.at[index, "core_business_summary_cn"] = "核心业务（规则摘要）\n- 待核对：详见招股书「概要」或「业务」章节。"

        if not clean_text(row.get("key_risks_summary_cn", "")):
            fallback_df.at[index, "key_risks_summary_cn"] = "关键风险（规则摘要）\n- 待核对：详见招股书「风险因素」章节。"

    return fallback_df


def split_source_urls(value):
    if value is None:
        return []
    try:
        if pd.isna(value):
            return []
    except (TypeError, ValueError):
        pass
    text = str(value).strip()
    url_matches = re.findall(r"https?://[^\s|]+", text)
    if url_matches:
        return list(dict.fromkeys(url_matches))
    return [
        item.strip()
        for item in re.split(r"[\r\n]+|\|", text)
        if item.strip()
    ]


def find_prospectus_pdf_url(row):
    for url in split_source_urls(row.get("source_urls", row.get("source_url", ""))):
        if re.search(r"\.pdf(?:$|\?)", url, re.I):
            return url
    return ""


def extract_pdf_text_from_bytes(pdf_bytes, max_pages=140):
    try:
        import pdfplumber

        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages[:max_pages])
    except ImportError:
        pass

    try:
        from pypdf import PdfReader
    except ImportError:
        try:
            from PyPDF2 import PdfReader
        except ImportError as exc:
            raise RuntimeError("pypdf or PyPDF2 is required for prospectus enrichment") from exc

    reader = PdfReader(BytesIO(pdf_bytes))
    page_texts = []
    for page in reader.pages[:max_pages]:
        page_texts.append(page.extract_text() or "")
    return "\n".join(page_texts)


def clean_numeric_string(value):
    text = clean_text(value).replace(",", "")
    if not text:
        return ""
    number = numeric_value(text)
    if number is None:
        return text
    return f"{number:.10f}".rstrip("0").rstrip(".")


def clean_price_string(value):
    text = clean_text(value).replace(",", "")
    if not text:
        return ""
    return text


def extract_first_regex_group(text, patterns):
    for pattern in patterns:
        match = re.search(pattern, text, re.I | re.S)
        if match:
            value = next((group for group in match.groups() if group), "")
            return clean_text(value)
    return ""


def extract_offer_price_from_allotment_text(text):
    return clean_price_string(
        extract_first_regex_group(
            text,
            [
                r"最終發售價\s*(?:每股[^\d]{0,30})?([\d,.]+)\s*港元",
                r"最终发售价\s*(?:每股[^\d]{0,30})?([\d,.]+)\s*港元",
                r"final offer price\s*(?:of)?\s*(?:HK\$)?\s*([\d,.]+)",
                r"offer price\s*(?:of)?\s*(?:HK\$)?\s*([\d,.]+)",
            ],
        )
    )


def extract_section_after_heading(text, heading_patterns, end_patterns, max_chars=12000):
    matches = []
    for pattern in heading_patterns:
        match = re.search(pattern, text, re.I)
        if match:
            matches.append(match)
    if not matches:
        return ""

    start = min(matches, key=lambda item: item.start()).end()
    end = len(text)
    for pattern in end_patterns:
        match = re.search(pattern, text[start:], re.I)
        if match:
            end = min(end, start + match.start())
    return text[start:end][:max_chars]


def extract_subscription_multiple(section_text):
    value = extract_first_regex_group(
        section_text,
        [
            r"(?:認購水平|認購倍數|認購額)\s*(?:（[^）]*）|\([^)]*\))?\s*([\d,.]+)\s*(?:倍)?",
            r"(?:认购水平|认购倍数|认购额)\s*(?:（[^）]*）|\([^)]*\))?\s*([\d,.]+)\s*(?:倍)?",
            r"(?:oversubscribed|subscription level|subscription rate).{0,80}?([\d,.]+)\s*(?:times|x)",
            r"([\d,.]+)\s*(?:times|x).{0,80}?(?:oversubscribed|subscribed)",
        ],
    )
    return clean_numeric_string(value)


def extract_ordered_subscription_multiples(text):
    matches = re.findall(
        r"(?:認購水平|認購倍數|認購額|认购水平|认购倍数|认购额)\s*(?:（[^）]*）|\([^)]*\))?\s*([\d,.]+)\s*(?:倍)?",
        text,
        re.I,
    )
    values = [clean_numeric_string(match) for match in matches]
    values = [value for value in values if value]
    return values


def extract_public_offer_subscription_multiple(text):
    section = extract_section_after_heading(
        text,
        [
            r"(?m)^\s*香港公開發售\s*$",
            r"(?m)^\s*香港公开发售\s*$",
            r"(?m)^\s*Hong Kong Public Offering\s*$",
        ],
        [r"\n\s*國際發售\s*\n", r"\n\s*国际发售\s*\n", r"\n\s*International Offering\s*\n", r"\n\s*基石投資者\s*\n"],
    )
    return extract_subscription_multiple(section or text)


def extract_international_offer_subscription_multiple(text):
    section = extract_section_after_heading(
        text,
        [
            r"(?m)^\s*國際發售\s*$",
            r"(?m)^\s*国际发售\s*$",
            r"(?m)^\s*International Offering\s*$",
        ],
        [r"\n\s*董事確認", r"\n\s*董事确认", r"\n\s*基石投資者\s*\n", r"\n\s*Cornerstone Investors?\s*\n", r"\n\s*獲豁免", r"\n\s*豁免"],
    )
    return extract_subscription_multiple(section or text)


def is_cornerstone_table_noise(line):
    text = clean_text(line)
    if not text:
        return True
    if re.fullmatch(r"[-–—\d\s]+", text):
        return True
    if re.search(r"基石投資者|基石投资者|Cornerstone Investors?", text, re.I):
        return True
    if re.search(r"股份數目|股份数目|百分比|Notes?", text, re.I):
        return True
    if re.search(r"股票期權|股票期权|期權激勵|期权激励|額外A股|额外A股|根據\d{4}年股|根据\d{4}年股|將予發行|将予发行", text):
        return True
    if re.search(r"^(?:投資者|投资者)(?:附註|附注|\s|$)", text):
        return True
    if not re.search(r"\d", text) and re.search(
        r"發售股份|发售股份|股份|股本|百分|配股權|配股权|緊密|紧密|聯繫人|联系人|總額|总额|名稱|名称|數目|数目|獲分配|获分配|H股",
        text,
    ):
        return True
    if re.search(r"^佔|^占|佔全球|占全球|佔發售|占发售|發售後|发售后|獲分配|获分配|已購買發售|已购买发售|已發行|已发行|H股總數|H股总数|股本總數|股本总数|股本總額|股本总额|現有股東|现有股东|是否為現有|是否为现有", text):
        return True
    if re.search(r"控制下的實體|控制下的实体", text):
        return True
    return False


def clean_cornerstone_investor_name(name):
    text = clean_text(name)
    text = re.sub(r"附註\s*\d+(?:及\d+)?|附注\s*\d+(?:及\d+)?", "", text)
    text = re.sub(r"\bNote\s*\d+\b", "", text, flags=re.I)
    text = re.sub(r"^[\s/]+|[\s/]+$", "", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip(" ：:-")


def candidate_cornerstone_sections(text, max_chars=8000):
    heading_pattern = r"(?m)^\s*(?:基石投資者|基石投资者|Cornerstone Investors?)(?:[（(][^）)\n]+[）)])?\s*$"
    end_patterns = [
        r"\n\s*附註[:：]",
        r"\n\s*附注[:：]",
        r"\n\s*Notes?[:：]",
        r"\n\s*獲豁免",
        r"\n\s*獲得",
        r"\n\s*取得",
        r"\n\s*豁免",
        r"\n\s*其他╱額外資料",
    ]
    sections = []
    for match in re.finditer(heading_pattern, text, re.I):
        start = match.end()
        end = len(text)
        for pattern in end_patterns:
            end_match = re.search(pattern, text[start:], re.I)
            if end_match:
                end = min(end, start + end_match.start())
        sections.append(text[start:end][:max_chars])
    return sections


def extract_cornerstone_total_ratio(line):
    match = re.search(
        r"(?:小計|小计|總計|总计|Total|Subtotal)\s*[:：]?\s+[\d,]+(?:\.\d+)?\s+([\d.]+%)",
        clean_text(line),
        re.I,
    )
    return match.group(1) if match else ""


def extract_cornerstone_row_name(line):
    text = clean_text(line)
    match = re.match(r"(.+?)\s+[\d,]+(?:\.\d+)?\s+[\d.]+%", text)
    if match:
        return clean_cornerstone_investor_name(match.group(1))
    return ""


def line_starts_with_cornerstone_number(line):
    return bool(re.match(r"^[\d,]+(?:\.\d+)?\s+[\d.]+%", clean_text(line)))


def is_cornerstone_name_continuation(line):
    text = clean_text(line)
    if not text or re.search(r"\d", text):
        return False
    if len(text) > 120:
        return False
    if re.search(r"^[（(「\"]|^(?:公司|有限公司|Limited\b|Company\b|Opportunities\b)", text, re.I):
        return True
    if re.fullmatch(r"[A-Za-z .,&()'’/\\-—]+", text) and len(text.split()) <= 2:
        return True
    return False


def extract_cornerstone_fields(text, max_names=8):
    sections = candidate_cornerstone_sections(text)
    section = ""
    for candidate in sections:
        has_subtotal = any(extract_cornerstone_total_ratio(line) for line in candidate.splitlines())
        has_rows = bool(re.search(r".+?\s+[\d,]+(?:\.\d+)?\s+[\d.]+%", candidate))
        if has_subtotal and has_rows:
            section = candidate
            break
    if not section:
        section = max(sections, key=len, default="")
    if not section:
        return "", ""

    investors = []
    pending_name = ""
    subtotal_ratio = ""
    section_lines = [clean_text(line) for line in section.splitlines()]

    for line_index, line in enumerate(section_lines):
        if not line:
            continue
        total_ratio = extract_cornerstone_total_ratio(line)
        if total_ratio:
            subtotal_ratio = total_ratio
            pending_name = ""
            continue
        if is_cornerstone_table_noise(line):
            continue

        name = extract_cornerstone_row_name(line)
        if name:
            if pending_name:
                name = clean_cornerstone_investor_name(f"{pending_name} {name}")
                pending_name = ""
            if name and name not in investors:
                investors.append(name)
            continue

        if pending_name and line_starts_with_cornerstone_number(line):
            name = clean_cornerstone_investor_name(pending_name)
            pending_name = ""
            if name and name not in investors:
                investors.append(name)
            continue

        if len(line) <= 120:
            english_suffix = bool(re.fullmatch(r"[A-Za-z .,&()'’/\\-—]{1,80}", line)) and len(line.split()) <= 2
            split_suffix = bool(
                re.match(r"^(?:公司|有限公司|（香港）有限公司|理（香港）有限公司|Opportunities\b|Company\b|Limited\b)", line)
                or (line.endswith("行事") and re.search(r"[A-Za-z]", line))
            )
            next_content_line = ""
            for later_line in section_lines[line_index + 1 :]:
                if clean_text(later_line):
                    next_content_line = clean_text(later_line)
                    break
            next_line_is_numeric_row = bool(
                next_content_line
                and not is_cornerstone_table_noise(next_content_line)
                and (extract_cornerstone_row_name(next_content_line) or line_starts_with_cornerstone_number(next_content_line))
            )
            should_append_to_previous = (
                investors
                and not pending_name
                and (english_suffix or split_suffix or is_cornerstone_name_continuation(line))
            )
            if should_append_to_previous:
                investors[-1] = clean_cornerstone_investor_name(f"{investors[-1]} {line}")
            else:
                pending_name = clean_text(f"{pending_name} {line}")

    if len(investors) > max_names:
        displayed = investors[:max_names]
        displayed.append(f"等{len(investors)}名")
        investors = displayed

    return " / ".join(investors), subtotal_ratio


def extract_allotment_result_fields(text):
    normalized = normalize_prospectus_text(text)
    final_offer_price = extract_offer_price_from_allotment_text(normalized)
    cornerstone_investors, cornerstone_ratio = extract_cornerstone_fields(normalized)
    public_multiple = extract_public_offer_subscription_multiple(normalized)
    international_multiple = extract_international_offer_subscription_multiple(normalized)
    ordered_multiples = extract_ordered_subscription_multiples(normalized)
    if len(ordered_multiples) >= 2 and (not international_multiple or international_multiple == public_multiple):
        public_multiple = public_multiple or ordered_multiples[0]
        international_multiple = ordered_multiples[1]

    return {
        "final_offer_price_hkd": final_offer_price,
        "cornerstone_investors": cornerstone_investors,
        "cornerstone_investment_proportion": cornerstone_ratio,
        "public_offer_subscription_multiple": public_multiple,
        "international_offer_subscription_multiple": international_multiple,
    }


def append_text_value(existing, value, separator=" | "):
    existing_text = clean_text(existing)
    value_text = clean_text(value)
    if not value_text:
        return existing_text
    if not existing_text:
        return value_text
    parts = [clean_text(part) for part in re.split(r"\s*\|\s*|\n", existing_text) if clean_text(part)]
    if value_text in parts:
        return existing_text
    return f"{existing_text}{separator}{value_text}"


def append_url_value(existing, url):
    existing_text = "" if existing is None else str(existing).strip()
    url_text = clean_text(url)
    if not url_text:
        return existing_text
    parts = split_source_urls(existing_text)
    if url_text in parts:
        return "\n".join(parts)
    return "\n".join([*parts, url_text]) if parts else url_text


def enrich_listed_events_with_allotment_results(df, limit=None):
    if df.empty or "stage" not in df.columns:
        return df

    enriched_df = df.copy()
    for column in [
        "final_offer_price_hkd",
        "cornerstone_investors",
        "cornerstone_investment_proportion",
        "public_offer_subscription_multiple",
        "international_offer_subscription_multiple",
        "ipo_subscription_price_hkd",
        "document_titles",
        "source_urls",
        "raw_text",
    ]:
        if column not in enriched_df.columns:
            enriched_df[column] = ""
        enriched_df[column] = enriched_df[column].fillna("").astype(object)

    enriched_count = 0
    listed_mask = enriched_df["stage"].eq("Listed")
    for index, row in enriched_df[listed_mask].iterrows():
        if limit is not None and enriched_count >= limit:
            break
        stock_code = normalize_stock_code(row.get("stock_code", ""))
        if not stock_code:
            continue

        current_values = [
            clean_text(row.get("final_offer_price_hkd", "")),
            clean_text(row.get("cornerstone_investors", "")),
            clean_text(row.get("cornerstone_investment_proportion", "")),
            clean_text(row.get("public_offer_subscription_multiple", "")),
            clean_text(row.get("international_offer_subscription_multiple", "")),
        ]
        if all(current_values):
            continue

        announcement = find_hkex_allotment_result_announcement(stock_code, row.get("posting_date"))
        announcement_url = clean_text(announcement.get("url", ""))
        if not announcement_url:
            continue

        try:
            pdf_text = extract_pdf_text_from_bytes(fetch_url_bytes(announcement_url))
            fields = extract_allotment_result_fields(pdf_text)
        except Exception as exc:
            enriched_df.at[index, "raw_text"] = append_text_value(
                row.get("raw_text", ""),
                f"Allotment result enrichment error: {exc}",
            )
            continue

        for key, value in fields.items():
            if clean_text(value):
                enriched_df.at[index, key] = value

        final_offer_price = clean_text(fields.get("final_offer_price_hkd", ""))
        if final_offer_price and not clean_text(row.get("ipo_subscription_price_hkd", "")):
            enriched_df.at[index, "ipo_subscription_price_hkd"] = final_offer_price

        title = clean_text(announcement.get("title", "")) or "配发结果公告"
        enriched_df.at[index, "document_titles"] = append_text_value(row.get("document_titles", ""), title)
        enriched_df.at[index, "source_urls"] = append_url_value(row.get("source_urls", ""), announcement_url)
        enriched_df.at[index, "raw_text"] = append_text_value(
            row.get("raw_text", ""),
            clean_text(
                " | ".join(
                    [
                        f"Allotment Result: {title}",
                        f"Final Offer Price (HK$): {fields.get('final_offer_price_hkd', '')}",
                        f"Cornerstone Investors: {fields.get('cornerstone_investors', '')}",
                        f"Cornerstone Investment Proportion: {fields.get('cornerstone_investment_proportion', '')}",
                        f"Hong Kong Public Offer Subscription: {fields.get('public_offer_subscription_multiple', '')}",
                        f"International Offer Subscription: {fields.get('international_offer_subscription_multiple', '')}",
                    ]
                )
            ),
        )
        enriched_count += 1

    if enriched_count:
        print(f"配发结果公告 enrichment 完成：{enriched_count} 份 PDF")
    return enriched_df


def enrich_prospectus_summaries(df, limit=None):
    if df.empty:
        return df

    enriched_df = df.copy()
    for column in [
        "prospectus_pdf_url",
        "prospectus_summary_status",
        "sponsor",
        "listing_rule",
        "industry",
        "core_business_summary_cn",
        "key_risks_summary_cn",
        "industry_overview_summary_cn",
        "company_overview_summary_cn",
        "industry_overview_excerpt",
        "company_overview_excerpt",
        "document_titles",
        "source_urls",
    ]:
        if column not in enriched_df.columns:
            enriched_df[column] = ""
        enriched_df[column] = enriched_df[column].fillna("").astype(object)

    enriched_count = 0

    for index, row in enriched_df.iterrows():
        if row.get("stage") not in PROSPECTUS_ENRICHMENT_STAGES:
            continue
        if limit is not None and enriched_count >= limit:
            break

        prospectus_announcement = {}
        if row.get("stage") == "Listed":
            prospectus_announcement = find_hkex_prospectus_announcement(
                stock_code=row.get("stock_code"),
                prospectus_date=row.get("prospectus_date"),
                listing_date=row.get("posting_date"),
            )
            pdf_url = clean_text(prospectus_announcement.get("url"))
        else:
            pdf_url = find_prospectus_pdf_url(row)

        if not pdf_url:
            pdf_url = find_prospectus_pdf_url(row)
        if not pdf_url:
            enriched_df.at[index, "prospectus_summary_status"] = "pdf_not_found"
            continue

        enriched_df.at[index, "prospectus_pdf_url"] = pdf_url
        if prospectus_announcement:
            enriched_df.at[index, "document_titles"] = append_text_value(
                row.get("document_titles", ""),
                clean_text(prospectus_announcement.get("title")) or "Prospectus",
            )
            enriched_df.at[index, "source_urls"] = append_url_value(row.get("source_urls", ""), pdf_url)

        try:
            pdf_bytes = fetch_url_bytes(pdf_url)
            pdf_text = extract_pdf_text_from_bytes(pdf_bytes)
            summary = build_rule_based_prospectus_summary(pdf_text)
        except Exception as exc:
            enriched_df.at[index, "prospectus_summary_status"] = f"error: {exc}"
            continue

        for key, value in summary.items():
            if key == "sponsor":
                if clean_text(value) and is_invalid_sponsor_value(row.get("sponsor", "")):
                    enriched_df.at[index, key] = value
                continue
            enriched_df.at[index, key] = value
        enriched_count += 1

    enriched_df = apply_prospectus_monitor_fallbacks(enriched_df)
    print(f"招股书规则摘要 enrichment 完成：{enriched_count} 份 PDF")
    return enriched_df


def stage_csv_paths(data_dir, period_label=None):
    data_dir = Path(data_dir)
    paths = []

    for prefix in STAGE_EXPORTS.values():
        if period_label:
            path = data_dir / f"{prefix}_{period_label}.csv"
            if path.exists():
                paths.append(path)
        else:
            paths.extend(sorted(data_dir.glob(f"{prefix}_*.csv")))

    return paths


def count_newly_enriched_rows(before_df, after_df):
    if after_df.empty or "prospectus_summary_status" not in after_df.columns:
        return 0

    before_status = (
        before_df["prospectus_summary_status"].fillna("").astype(str)
        if "prospectus_summary_status" in before_df.columns
        else pd.Series([""] * len(after_df), index=after_df.index)
    )
    after_status = after_df["prospectus_summary_status"].fillna("").astype(str)
    stage_mask = after_df["stage"].isin(PROSPECTUS_ENRICHMENT_STAGES) if "stage" in after_df.columns else False
    return int((stage_mask & before_status.eq("") & after_status.ne("")).sum())


def enrich_existing_stage_files(data_dir=FRONTEND_DATA_DIR, period_label=None, limit=None):
    saved_paths = []
    remaining = limit

    for path in stage_csv_paths(data_dir, period_label=period_label):
        df = pd.read_csv(path)
        if df.empty or "stage" not in df.columns:
            continue
        if not df["stage"].isin(PROSPECTUS_ENRICHMENT_STAGES).any():
            continue
        if remaining is not None and remaining <= 0:
            break

        before_df = df.copy()
        enriched_df = enrich_prospectus_summaries(df, limit=remaining)

        for column in EXPORT_COLUMNS:
            if column not in enriched_df.columns:
                enriched_df[column] = ""

        enriched_df = enriched_df[EXPORT_COLUMNS]
        enriched_df.to_csv(path, index=False, encoding="utf-8-sig")
        saved_paths.append(path)

        if remaining is not None:
            remaining -= count_newly_enriched_rows(before_df, enriched_df)

    return saved_paths


def weekly_workbook_paths(data_dir, period_label=None):
    data_dir = Path(data_dir)
    if period_label:
        path = weekly_workbook_path(data_dir, period_label)
        return [path] if path.exists() else []
    return sorted(data_dir.glob("hkipo_weekly_*.xlsx"))


def enrich_existing_workbooks(data_dir=FRONTEND_DATA_DIR, period_label=None, limit=None):
    saved_paths = []
    remaining = limit

    for path in weekly_workbook_paths(data_dir, period_label=period_label):
        try:
            df = pd.read_excel(
                path,
                sheet_name="All Events",
                dtype={"stock_code": str},
            )
        except ValueError as exc:
            raise ValueError(f"Existing workbook is missing required 'All Events' sheet: {path}") from exc

        if df.empty or "stage" not in df.columns:
            continue
        if not df["stage"].isin(PROSPECTUS_ENRICHMENT_STAGES).any():
            continue
        if remaining is not None and remaining <= 0:
            break

        before_df = df.copy()
        enriched_df = enrich_prospectus_summaries(df, limit=remaining)
        merged_df = merge_event_frames(
            pd.DataFrame(columns=EXPORT_COLUMNS),
            enriched_df,
        )
        write_weekly_workbook(merged_df, path)
        saved_paths.append(path)

        if remaining is not None:
            remaining -= count_newly_enriched_rows(before_df, enriched_df)

    return saved_paths


def find_best_parent_block(anchor):
    """
    HKEX 页面结构可能变化，因此不强依赖 class。
    从 a 标签向上找一个信息量足够的父级区块。
    """
    parent = anchor

    best = anchor
    best_score = -1

    for _ in range(10):
        if not parent.parent:
            break

        parent = parent.parent
        text = clean_text(parent.get_text(" "))

        score = 0

        if re.search(r"\d{1,2}/\d{1,2}/\d{4}", text):
            score += 3

        if re.search(r"Applicant", text, re.I):
            score += 3

        if re.search(r"Application Proof|OC Announcement|PHIP|Related Materials", text, re.I):
            score += 3

        # 太长的父级通常已经到整页了，降低分数
        if len(text) > 5000:
            score -= 5

        if score > best_score:
            best_score = score
            best = parent

    return best


# =========================
# 主抓取逻辑
# =========================

def scrape_hkex_lifecycle(period_key="last-trading-week", headless=False, debug=True, today=None, start_date=None, end_date=None):
    start_date, end_date, normalized_period_key = resolve_period_range(
        period_key,
        today=today,
        start_date=start_date,
        end_date=end_date,
    )

    print(f"\n抓取范围：{normalized_period_key} {start_date} 至 {end_date}")
    print("抓取类型：Initial Filing / Updated Filing / PHIP / OC Announcement / Listed\n")

    html = fetch_hkex_html(headless=headless, debug=debug)

    soup = BeautifulSoup(html, "html.parser")

    structured_rows = soup.select("tr.record-ap-phip")
    all_links = soup.find_all("a", href=True)
    print(f"\n页面内 a 标签数量：{len(all_links)}")
    print(f"结构化 applicant rows：{len(structured_rows)}")

    if structured_rows:
        records = parse_structured_appindex_records(soup, start_date, end_date)
    else:
        records = []

        for a in all_links:
            href = a.get("href", "")
            link_text = clean_text(a.get_text(" "))
            full_url = urljoin(HKEX_URL, href)

            # 只处理可能是文件/详情的链接
            if not href:
                continue

            block = find_best_parent_block(a)
            block_raw_text = block.get_text("\n")
            block_text = clean_text(block_raw_text)

            combined_text = clean_text(link_text + " " + block_text)

            stage = classify_lifecycle_stage(combined_text)

            if not stage:
                continue

            if not is_focus_stage(stage):
                continue

            posting_date = extract_date_from_text(combined_text)

            if not in_date_range(posting_date, start_date, end_date):
                continue

            applicant = extract_applicant_from_block(block)

            if not applicant:
                # 兜底，避免空公司名
                applicant = "UNKNOWN_APPLICANT"

            records.append(
                {
                    "posting_date": posting_date,
                    "company": applicant,
                    "stage": stage,
                    "is_new_deal": is_new_deal(stage),
                    "research_priority": get_research_priority(stage),
                    "document_title": link_text,
                    "source_url": full_url,
                    "sponsor": "",
                    "raw_text": block_text,
                }
            )

    df = pd.DataFrame(records)

    if df.empty:
        print("\n没有抓到 appindex 相关数据。")
        print(f"请检查 {OUTPUT_DIR / 'debug_hkex.png'}，确认页面是否正常加载。")
        grouped = pd.DataFrame()
    else:
        # 去重：先去掉完全重复链接
        df = df.drop_duplicates(
            subset=["posting_date", "company", "stage", "source_url"]
        )

        # 合并同一公司、同一天、同一阶段的多个链接
        grouped = (
            df.groupby(["posting_date", "company", "stage"], as_index=False)
            .agg(
                is_new_deal=("is_new_deal", "max"),
                research_priority=("research_priority", "max"),
                document_titles=("document_title", lambda x: " | ".join(sorted(set(map(str, x))))),
                source_urls=("source_url", lambda x: "\n".join(sorted(set(map(str, x))))),
                sponsor=("sponsor", lambda x: " / ".join(sorted({clean_text(item) for item in x if clean_text(item)}))),
                raw_text=("raw_text", "first"),
            )
        )

    listed_df = scrape_hkex_listed_companies(
        period_key=normalized_period_key,
        today=today,
        start_date=start_date,
        end_date=end_date,
    )
    if not listed_df.empty:
        listed_df = enrich_listed_events_with_allotment_results(listed_df)

    combined_frames = [frame for frame in [grouped, listed_df] if not frame.empty]

    if not combined_frames:
        return pd.DataFrame()

    combined = pd.concat(combined_frames, ignore_index=True, sort=False)
    combined = combined.sort_values(
        by=["posting_date", "research_priority", "company"],
        ascending=[False, False, True],
    )

    return combined


def scrape_hkex_weekly_lifecycle(headless=False, debug=True):
    """
    Backward-compatible wrapper for older usage.
    """
    return scrape_hkex_lifecycle(
        period_key="last-trading-week",
        headless=headless,
        debug=debug,
    )


# =========================
# 输出
# =========================

def build_summary(df):
    """
    生成 Weekly Summary。
    """
    if df.empty:
        return pd.DataFrame()

    summary = (
        df.groupby("stage")
        .agg(
            count=("company", "nunique"),
            companies=("company", lambda x: " | ".join(sorted(set(map(str, x))))),
        )
        .reset_index()
    )

    stage_order = {
        "Initial Filing": 1,
        "Updated Filing": 2,
        "PHIP": 3,
        "OC Announcement": 4,
        "Listed": 5,
    }

    summary["stage_order"] = summary["stage"].map(stage_order)
    summary = summary.sort_values("stage_order").drop(columns=["stage_order"])

    return summary


def normalize_event_date(value):
    if pd.isna(value):
        return ""
    try:
        return pd.to_datetime(value).date().isoformat()
    except Exception:
        return clean_text(str(value))


def build_event_id(row):
    stock_code = normalize_stock_code(row.get("stock_code", ""))
    parts = [
        normalize_event_date(row.get("posting_date", "")),
        clean_text(row.get("company", "")).lower(),
        clean_text(row.get("stage", "")).lower(),
        clean_text(row.get("source_urls", row.get("source_url", ""))).lower(),
        clean_text(row.get("document_titles", row.get("document_title", ""))).lower(),
    ]
    if stock_code:
        parts.insert(3, stock_code.lower())
    raw_key = "||".join(parts)
    return hashlib.sha1(raw_key.encode("utf-8")).hexdigest()


def prepare_events_for_export(df, period_key, start_date, end_date):
    export_df = df.copy()

    if export_df.empty:
        return pd.DataFrame(columns=EXPORT_COLUMNS)

    if "document_titles" not in export_df.columns and "document_title" in export_df.columns:
        export_df["document_titles"] = export_df["document_title"]

    if "source_urls" not in export_df.columns and "source_url" in export_df.columns:
        export_df["source_urls"] = export_df["source_url"]

    for column in ["document_titles", "source_urls", "raw_text"]:
        if column not in export_df.columns:
            export_df[column] = ""

    export_df["posting_date"] = export_df["posting_date"].map(normalize_event_date)
    export_df["period_key"] = period_key
    export_df["period_start"] = start_date.isoformat()
    export_df["period_end"] = end_date.isoformat()
    export_df["company"] = export_df["company"].map(normalize_company_display_name)
    export_df["event_id"] = export_df.apply(build_event_id, axis=1)

    for column in EXPORT_COLUMNS:
        if column not in export_df.columns:
            export_df[column] = ""

    export_df["stock_code"] = export_df["stock_code"].map(normalize_stock_code)
    export_df = filter_valid_export_rows(export_df)
    return export_df[EXPORT_COLUMNS]


def build_period_label(start_date, end_date):
    return f"{start_date}_to_{end_date}"


def is_valid_company_name(company):
    company_text = clean_text(company)
    if not company_text:
        return False
    if company_text.startswith("*"):
        return False
    if re.search(r"date of return of application|application proof, oc announcements|who have issued", company_text, re.I):
        return False
    if re.search(r"\s+\d{1,2}/\d{1,2}/\d{4}$", company_text):
        return False
    return True


def filter_valid_export_rows(df):
    if df.empty or "company" not in df.columns:
        return df
    return df[df["company"].map(is_valid_company_name)].copy()


def merge_with_existing_stage_file(incoming_df, stage_csv):
    if stage_csv.exists():
        existing_df = pd.read_csv(stage_csv)
        combined_df = pd.concat([existing_df, incoming_df], ignore_index=True)
    else:
        combined_df = incoming_df.copy()

    if combined_df.empty:
        return pd.DataFrame(columns=EXPORT_COLUMNS)

    for column in EXPORT_COLUMNS:
        if column not in combined_df.columns:
            combined_df[column] = ""

    combined_df["posting_date"] = combined_df["posting_date"].map(normalize_event_date)
    combined_df["company"] = combined_df["company"].map(normalize_company_display_name)
    combined_df["stock_code"] = combined_df["stock_code"].map(normalize_stock_code)
    combined_df = filter_valid_export_rows(combined_df)
    combined_df["event_id"] = combined_df.apply(build_event_id, axis=1)

    combined_df = combined_df.drop_duplicates(subset=["event_id"], keep="last")
    listed_mask = (combined_df["stage"] == "Listed") & combined_df["stock_code"].fillna("").astype(str).str.strip().ne("")
    if listed_mask.any():
        listed_df = combined_df[listed_mask].drop_duplicates(
            subset=["posting_date", "stage", "stock_code"],
            keep="last",
        )
        combined_df = pd.concat([combined_df[~listed_mask], listed_df], ignore_index=True)
    combined_df["_priority_sort"] = pd.to_numeric(combined_df["research_priority"], errors="coerce").fillna(0)
    combined_df = combined_df.sort_values(
        by=["posting_date", "_priority_sort", "company"],
        ascending=[False, False, True],
    ).drop(columns=["_priority_sort"])

    return combined_df[EXPORT_COLUMNS]


def merge_event_frames(existing_df, incoming_df):
    combined_df = pd.concat([existing_df, incoming_df], ignore_index=True)

    if combined_df.empty:
        return pd.DataFrame(columns=EXPORT_COLUMNS)

    for column in EXPORT_COLUMNS:
        if column not in combined_df.columns:
            combined_df[column] = ""

    combined_df["posting_date"] = combined_df["posting_date"].map(normalize_event_date)
    combined_df["company"] = combined_df["company"].map(normalize_company_display_name)
    combined_df["stock_code"] = combined_df["stock_code"].map(normalize_stock_code)
    combined_df = filter_valid_export_rows(combined_df)
    combined_df["event_id"] = combined_df.apply(build_event_id, axis=1)
    combined_df = combined_df.drop_duplicates(subset=["event_id"], keep="last")

    listed_mask = (combined_df["stage"] == "Listed") & combined_df["stock_code"].fillna("").astype(str).str.strip().ne("")
    if listed_mask.any():
        listed_df = combined_df[listed_mask].drop_duplicates(
            subset=["posting_date", "stage", "stock_code"],
            keep="last",
        )
        combined_df = pd.concat([combined_df[~listed_mask], listed_df], ignore_index=True)

    combined_df["_priority_sort"] = pd.to_numeric(
        combined_df["research_priority"],
        errors="coerce",
    ).fillna(0)
    combined_df = combined_df.sort_values(
        by=["posting_date", "_priority_sort", "company"],
        ascending=[False, False, True],
    ).drop(columns=["_priority_sort"])

    return combined_df[EXPORT_COLUMNS]


def weekly_workbook_path(data_dir, period_label):
    return Path(data_dir) / f"hkipo_weekly_{period_label}.xlsx"


def merge_with_existing_workbook(incoming_df, workbook_path):
    workbook_path = Path(workbook_path)
    if workbook_path.exists():
        try:
            existing_df = pd.read_excel(
                workbook_path,
                sheet_name="All Events",
                dtype={"stock_code": str},
            )
        except ValueError as exc:
            raise ValueError(f"Existing workbook is missing required 'All Events' sheet: {workbook_path}") from exc
    else:
        existing_df = pd.DataFrame(columns=EXPORT_COLUMNS)

    return merge_event_frames(existing_df, incoming_df)


def workbook_ready_frame(df):
    ready_df = df.copy()
    date_columns = ["period_start", "period_end", "posting_date", "prospectus_date"]
    for column in date_columns:
        ready_df[column] = pd.to_datetime(ready_df[column], errors="coerce")
    ready_df["stock_code"] = ready_df["stock_code"].fillna("").astype(str)
    return ready_df


def format_weekly_workbook(workbook):
    header_fill = PatternFill("solid", fgColor="17324D")
    header_font = Font(color="FFFFFF", bold=True)
    wrapped_columns = {
        "document_titles",
        "source_urls",
        "raw_text",
        "core_business_summary_cn",
        "key_risks_summary_cn",
        "industry_overview_summary_cn",
        "company_overview_summary_cn",
        "industry_overview_excerpt",
        "company_overview_excerpt",
        "cornerstone_investors",
        "company",
    }
    date_columns = {"period_start", "period_end", "posting_date", "prospectus_date"}
    currency_columns = {
        "funds_raised_hkd",
        "ipo_subscription_price_hkd",
        "final_offer_price_hkd",
        "first_day_close_hkd",
        "market_cap_hkd",
        "listing_market_cap_hkd",
    }
    percentage_columns = {
        "cornerstone_investment_proportion",
        "first_day_change_pct",
    }

    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        worksheet.sheet_view.showGridLines = False
        worksheet.row_dimensions[1].height = 28
        for row_index in range(2, worksheet.max_row + 1):
            worksheet.row_dimensions[row_index].height = 36

        headers = [cell.value for cell in worksheet[1]]
        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for index, header in enumerate(headers, start=1):
            if header in wrapped_columns:
                if header == "raw_text":
                    width = 60
                elif header == "company":
                    width = 34
                else:
                    width = 48
            elif header in {"event_id"}:
                width = 42
            elif header in {"stage", "listing_board", "listing_rule", "industry", "sponsor"}:
                width = 22
            elif header in date_columns:
                width = 13
            else:
                width = min(max(len(str(header)) + 3, 12), 20)
            worksheet.column_dimensions[worksheet.cell(row=1, column=index).column_letter].width = width

            for cell in worksheet.iter_cols(min_col=index, max_col=index, min_row=2):
                for value_cell in cell:
                    value_cell.alignment = Alignment(
                        vertical="top",
                        wrap_text=header in wrapped_columns,
                    )
                    if header in date_columns and value_cell.value is not None:
                        value_cell.number_format = "yyyy-mm-dd"
                    elif header == "stock_code":
                        value_cell.number_format = "@"
                    elif header in currency_columns and value_cell.value not in (None, ""):
                        value_cell.number_format = '#,##0.00'
                    elif header in percentage_columns and value_cell.value not in (None, ""):
                        value_cell.number_format = "0.00%"


def write_weekly_workbook(events_df, workbook_path):
    workbook_path = Path(workbook_path)
    workbook_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = workbook_path.with_suffix(".tmp.xlsx")
    ready_df = workbook_ready_frame(events_df)

    try:
        with pd.ExcelWriter(temporary_path, engine="openpyxl") as writer:
            ready_df.to_excel(writer, sheet_name="All Events", index=False)
            for stage, sheet_name in STAGE_SHEETS.items():
                stage_df = ready_df[ready_df["stage"] == stage].copy()
                stage_df.to_excel(writer, sheet_name=sheet_name, index=False)
            format_weekly_workbook(writer.book)
        temporary_path.replace(workbook_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()

    return workbook_path


def export_outputs(df, period_key="last-trading-week", start_date=None, end_date=None):
    """
    输出一个统一的 IPO 周度 Excel 工作簿。

    重复运行同一批记录时，以 All Events 工作表为数据源，按 event_id 去重，
    再重建各生命周期阶段工作表。
    """
    if start_date is None or end_date is None:
        start_date, end_date, period_key = get_period_range(period_key)

    period_label = build_period_label(start_date, end_date)
    incoming_df = prepare_events_for_export(df, period_key, start_date, end_date)
    export_dirs = [OUTPUT_DIR]

    saved_paths = []

    for export_dir in export_dirs:
        export_dir.mkdir(parents=True, exist_ok=True)
        workbook_path = weekly_workbook_path(export_dir, period_label)
        merged_df = merge_with_existing_workbook(incoming_df, workbook_path)
        write_weekly_workbook(merged_df, workbook_path)
        saved_paths.append(workbook_path)

    print("\nSaved:")
    for path in saved_paths:
        print(path)
    print(f"本次抓取：{len(incoming_df)} 行；统一工作簿去重写入完成")

    return saved_paths


def parse_args():
    parser = argparse.ArgumentParser(description="HKEX IPO lifecycle tracker")
    parser.add_argument(
        "--period",
        choices=["today", "this-trading-week", "last-trading-week", "all"],
        default="all",
        help="抓取今天、本交易周、上一个交易周，或 all 一次抓取三者。默认 all。",
    )
    parser.add_argument(
        "--start-date",
        default=None,
        help="自定义抓取开始日期，格式 YYYY-MM-DD。需要同时传 --end-date。",
    )
    parser.add_argument(
        "--end-date",
        default=None,
        help="自定义抓取结束日期，格式 YYYY-MM-DD。需要同时传 --start-date。",
    )
    parser.add_argument(
        "--headless",
        action="store_true",
        help="使用无头浏览器运行 Playwright。",
    )
    parser.add_argument(
        "--no-debug",
        action="store_true",
        help="不保存 debug_hkex.png/html。",
    )
    parser.add_argument(
        "--enrich-prospectus",
        action="store_true",
        help="下载 Full Version PDF，并用规则抽取行业概览/公司概览摘要。",
    )
    parser.add_argument(
        "--enrich-limit",
        type=int,
        default=None,
        help="限制本次最多处理多少份 PDF，便于试跑。",
    )
    return parser.parse_args()


def resolve_period_keys(period_arg):
    if period_arg == "all":
        return ["today", "this-trading-week", "last-trading-week"]
    return [period_arg]


def resolve_period_specs(period_arg, start_date=None, end_date=None):
    if start_date is not None or end_date is not None:
        start, end, period_key = resolve_period_range(
            period_arg,
            start_date=start_date,
            end_date=end_date,
        )
        return [(start, end, period_key)]

    return [get_period_range(selected_period) for selected_period in resolve_period_keys(period_arg)]


if __name__ == "__main__":
    args = parse_args()

    for start_date, end_date, period_key in resolve_period_specs(
        args.period,
        start_date=args.start_date,
        end_date=args.end_date,
    ):
        df = scrape_hkex_lifecycle(
            period_key=period_key,
            headless=args.headless,
            debug=not args.no_debug,
            start_date=start_date,
            end_date=end_date,
        )

        print("\n抓取结果：")
        print(df)

        if args.enrich_prospectus:
            df = enrich_prospectus_summaries(df, limit=args.enrich_limit)

        export_outputs(
            df,
            period_key=period_key,
            start_date=start_date,
            end_date=end_date,
        )
