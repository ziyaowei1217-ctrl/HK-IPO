import importlib.util
import json
import sys
import tempfile
import time
import unittest
from datetime import date
from types import SimpleNamespace
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scraper" / "hkipo_weekly_lifecycle_tracker.py"


def load_tracker_module():
    if not SCRIPT.exists():
        raise AssertionError(f"Expected scraper script at {SCRIPT}")

    spec = importlib.util.spec_from_file_location("hkipo_weekly_lifecycle_tracker", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


class ScraperOutputTests(unittest.TestCase):
    def test_period_range_supports_today_this_week_and_last_trading_week(self):
        tracker = load_tracker_module()

        today = date(2026, 6, 26)

        self.assertEqual(
            tracker.get_period_range("today", today=today),
            (date(2026, 6, 26), date(2026, 6, 26), "today"),
        )
        self.assertEqual(
            tracker.get_period_range("last-trading-week", today=today),
            (date(2026, 6, 15), date(2026, 6, 19), "last-trading-week"),
        )
        self.assertEqual(
            tracker.get_period_range("this-trading-week", today=today),
            (date(2026, 6, 22), date(2026, 6, 26), "this-trading-week"),
        )
        self.assertEqual(
            tracker.get_period_range("this-week", today=date(2026, 6, 24)),
            (date(2026, 6, 22), date(2026, 6, 24), "this-trading-week"),
        )
        self.assertEqual(
            tracker.get_period_range("this-trading-week", today=date(2026, 6, 28)),
            (date(2026, 6, 22), date(2026, 6, 26), "this-trading-week"),
        )

    def test_cli_custom_date_range_resolves_single_period_spec(self):
        tracker = load_tracker_module()

        self.assertEqual(
            tracker.resolve_period_specs("all", start_date="2026-06-01", end_date="2026-06-30"),
            [(date(2026, 6, 1), date(2026, 6, 30), "custom-range")],
        )

    def test_title_search_date_accepts_compact_yyyymmdd(self):
        tracker = load_tracker_module()

        self.assertEqual("20260617", tracker.title_search_date("20260617"))
        self.assertEqual("20260617", tracker.title_search_date("2026-06-17"))

    def test_source_url_helpers_keep_one_url_per_line(self):
        tracker = load_tracker_module()

        existing = "https://example.com/report.xlsx\nhttps://example.com/allotment.pdf"
        appended = tracker.append_url_value(existing, "https://example.com/prospectus.pdf")

        self.assertEqual(
            [
                "https://example.com/report.xlsx",
                "https://example.com/allotment.pdf",
                "https://example.com/prospectus.pdf",
            ],
            tracker.split_source_urls(appended),
        )
        self.assertNotIn("report.xlsx https://example.com", appended)

    def test_new_listing_report_rows_become_listed_events(self):
        tracker = load_tracker_module()

        report_df = pd.DataFrame(
            [
                {
                    "Unnamed: 0": 1,
                    "Stock Code": "06658",
                    "Company Name at time of listing\n(exclude Chapter 20 cases)": "Liuliumei Co., Ltd. - H Shares",
                    "Date of Prospectus (dd/mm/yy)": pd.Timestamp("2026-06-05"),
                    "Date of Listing (dd/mm/yy)": pd.Timestamp("2026-06-15"),
                    "Sponsor(s)": "CITIC Securities (Hong Kong) Limited",
                    "Funds Raised (HK$)": 49964470,
                    "IPO Subscription Price (HK$)": 43.58,
                    "Unnamed: 10": "(a)",
                },
                {
                    "Unnamed: 0": None,
                    "Stock Code": '"',
                    "Company Name at time of listing\n(exclude Chapter 20 cases)": '"',
                    "Date of Prospectus (dd/mm/yy)": '"',
                    "Date of Listing (dd/mm/yy)": '"',
                    "Sponsor(s)": '"',
                    "Funds Raised (HK$)": 449641008,
                    "IPO Subscription Price (HK$)": 43.58,
                    "Unnamed: 10": "(b)",
                },
                {
                    "Unnamed: 0": 2,
                    "Stock Code": "02335",
                    "Company Name at time of listing\n(exclude Chapter 20 cases)": "Shaanxi Micot Pharmaceutical Technology Co., Ltd. - B - H Shares",
                    "Date of Prospectus (dd/mm/yy)": pd.Timestamp("2026-06-15"),
                    "Date of Listing (dd/mm/yy)": pd.Timestamp("2026-06-24"),
                    "Sponsor(s)": "CCB International Capital Limited",
                    "Funds Raised (HK$)": 105661920,
                    "IPO Subscription Price (HK$)": 18.2,
                    "Unnamed: 10": "(a)",
                },
                {
                    "Unnamed: 0": None,
                    "Stock Code": None,
                    "Company Name at time of listing\n(exclude Chapter 20 cases)": None,
                    "Date of Prospectus (dd/mm/yy)": pd.NaT,
                    "Date of Listing (dd/mm/yy)": pd.NaT,
                    "Sponsor(s)": None,
                    "Funds Raised (HK$)": None,
                    "IPO Subscription Price (HK$)": None,
                    "Unnamed: 10": None,
                },
            ]
        )

        events = tracker.new_listing_report_to_events(
            report_df,
            source_url="https://example.com/NLR2026_Eng.xlsx",
            board="Main Board",
            start_date=date(2026, 6, 15),
            end_date=date(2026, 6, 19),
        )

        self.assertEqual(1, len(events))
        row = events.iloc[0]
        self.assertEqual(date(2026, 6, 15), row["posting_date"])
        self.assertEqual("Liuliumei Co., Ltd. - H Shares", row["company"])
        self.assertEqual("Listed", row["stage"])
        self.assertEqual("06658", row["stock_code"])
        self.assertIn("CITIC Securities", row["raw_text"])
        self.assertIn("NLR2026_Eng.xlsx", row["source_urls"])

    def test_chinese_new_listing_report_rows_become_listed_events(self):
        tracker = load_tracker_module()

        report_df = pd.DataFrame(
            [
                {
                    "Unnamed: 0": 1,
                    "股份代號": "06658",
                    "上市時公司名稱\n(不包括第二十章下的投資工具個案)": "六六美股份有限公司 - H股",
                    "招股書日期\n(日日/月月/年年)": pd.Timestamp("2026-06-05"),
                    "上市日期\n(日日/月月/年年)": pd.Timestamp("2026-06-15"),
                    "保薦人": "中信証券（香港）有限公司",
                    "集資額\n(HK$)": 49964470,
                    " 上市發售價\n(HK$)": 43.58,
                    "Unnamed: 10": "(a)",
                },
                {
                    "Unnamed: 0": None,
                    "股份代號": '"',
                    "上市時公司名稱\n(不包括第二十章下的投資工具個案)": '"',
                    "招股書日期\n(日日/月月/年年)": '"',
                    "上市日期\n(日日/月月/年年)": '"',
                    "保薦人": '"',
                    "集資額\n(HK$)": 449641008,
                    " 上市發售價\n(HK$)": 43.58,
                    "Unnamed: 10": "(b)",
                },
            ]
        )

        events = tracker.new_listing_report_to_events(
            report_df,
            source_url="https://example.com/NLR2026_Chi.xlsx",
            board="Main Board",
            start_date=date(2026, 6, 15),
            end_date=date(2026, 6, 19),
        )

        self.assertEqual(1, len(events))
        row = events.iloc[0]
        self.assertEqual(date(2026, 6, 15), row["posting_date"])
        self.assertEqual("六六美股份有限公司 - H股", row["company"])
        self.assertEqual("06658", row["stock_code"])
        self.assertEqual("新上市公司報告 - 主板", row["document_titles"])
        self.assertIn("上市日期", row["raw_text"])
        self.assertIn("招股書日期", row["raw_text"])
        self.assertIn("NLR2026_Chi.xlsx", row["source_urls"])

    def test_chinese_new_listing_report_enriches_first_day_return_and_market_cap(self):
        tracker = load_tracker_module()

        report_df = pd.DataFrame(
            [
                {
                    "Unnamed: 0": 1,
                    "股份代號": "01956",
                    "上市時公司名稱\n(不包括第二十章下的投資工具個案)": "北京中科聞歌科技股份有限公司 - H股",
                    "招股書日期\n(日日/月月/年年)": pd.Timestamp("2026-06-17"),
                    "上市日期\n(日日/月月/年年)": pd.Timestamp("2026-06-26"),
                    "保薦人": "中國國際金融香港證券有限公司",
                    "集資額\n(HK$)": 180096900,
                    " 上市發售價\n(HK$)": 60.7,
                    "Unnamed: 10": "(a)",
                }
            ]
        )

        original_quote = tracker.fetch_hkex_equity_quote
        original_first_close = tracker.fetch_hkex_first_day_close
        tracker.fetch_hkex_equity_quote = lambda stock_code: {"amt_os": "173,101,207", "mkt_cap": "15.90", "mkt_cap_u": "B"}
        tracker.fetch_hkex_first_day_close = lambda stock_code, listing_date: 111.7
        try:
            events = tracker.new_listing_report_to_events(
                report_df,
                source_url="https://example.com/NLR2026_Chi.xlsx",
                board="Main Board",
                start_date=date(2026, 6, 26),
                end_date=date(2026, 6, 26),
            )
        finally:
            tracker.fetch_hkex_equity_quote = original_quote
            tracker.fetch_hkex_first_day_close = original_first_close

        row = events.iloc[0]
        self.assertEqual("中國國際金融香港證券有限公司", row["sponsor"])
        self.assertAlmostEqual(84.02, row["first_day_change_pct"], places=2)
        self.assertAlmostEqual(10507243264.9, row["listing_market_cap_hkd"], places=1)
        self.assertEqual("15900000000", row["market_cap_hkd"])
        self.assertIn("First Day Close", row["raw_text"])

    def test_new_listing_report_keeps_rows_when_optional_quote_fetch_times_out(self):
        tracker = load_tracker_module()

        report_df = pd.DataFrame(
            [
                {
                    "Unnamed: 0": 1,
                    "股份代號": "01956",
                    "上市時公司名稱\n(不包括第二十章下的投資工具個案)": "北京中科聞歌科技股份有限公司 - H股",
                    "招股書日期\n(日日/月月/年年)": pd.Timestamp("2026-06-17"),
                    "上市日期\n(日日/月月/年年)": pd.Timestamp("2026-06-26"),
                    "保薦人": "中國國際金融香港證券有限公司",
                    "集資額\n(HK$)": 180096900,
                    " 上市發售價\n(HK$)": 60.7,
                    "Unnamed: 10": "(a)",
                }
            ]
        )

        def raise_timeout(*_):
            raise TimeoutError("quote source timed out")

        original_quote = tracker.fetch_hkex_equity_quote
        original_first_close = tracker.fetch_hkex_first_day_close
        tracker.fetch_hkex_equity_quote = raise_timeout
        tracker.fetch_hkex_first_day_close = raise_timeout
        try:
            events = tracker.new_listing_report_to_events(
                report_df,
                source_url="https://example.com/NLR2026_Chi.xlsx",
                board="Main Board",
                start_date=date(2026, 6, 26),
                end_date=date(2026, 6, 26),
            )
        finally:
            tracker.fetch_hkex_equity_quote = original_quote
            tracker.fetch_hkex_first_day_close = original_first_close

        self.assertEqual(1, len(events))
        row = events.iloc[0]
        self.assertEqual("01956", row["stock_code"])
        self.assertEqual("", row["first_day_change_pct"])
        self.assertEqual("", row["first_day_close_hkd"])
        self.assertEqual("", row["market_cap_hkd"])
        self.assertEqual("", row["listing_market_cap_hkd"])

    def test_newly_listed_securities_page_rows_become_listed_events(self):
        tracker = load_tracker_module()

        html = """
        <html>
          <body>
            <table>
              <thead>
                <tr>
                  <th>股份代号</th>
                  <th>股份名称</th>
                  <th>上市日期</th>
                  <th>市场</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td>02689</td>
                  <td>玖龙纸业</td>
                  <td>30/06/2026*</td>
                  <td>主板</td>
                </tr>
                <tr>
                  <td>02505</td>
                  <td>讯飞医疗科技</td>
                  <td>29/06/2026</td>
                  <td>主板</td>
                </tr>
                <tr>
                  <td>81011</td>
                  <td>恒生科技ETF-R</td>
                  <td>30/06/2026</td>
                  <td>ETF</td>
                </tr>
                <tr>
                  <td>40536</td>
                  <td>SX CD B2906</td>
                  <td>30/06/2026</td>
                  <td>新上市</td>
                </tr>
                <tr>
                  <td>85138</td>
                  <td>HKGB1.78 3306-R</td>
                  <td>30/06/2026</td>
                  <td>新上市</td>
                </tr>
                <tr>
                  <td>06658</td>
                  <td>六六美股份有限公司 - H股</td>
                  <td>15/06/2026</td>
                  <td>主板</td>
                </tr>
              </tbody>
            </table>
          </body>
        </html>
        """

        original_quote = tracker.fetch_hkex_equity_quote
        original_first_close = tracker.fetch_hkex_first_day_close
        tracker.fetch_hkex_equity_quote = lambda stock_code: {}
        tracker.fetch_hkex_first_day_close = lambda stock_code, listing_date: None
        try:
            events = tracker.newly_listed_securities_to_events(
                html,
                source_url=tracker.NEWLY_LISTED_SECURITIES_URL,
                start_date=date(2026, 6, 29),
                end_date=date(2026, 6, 30),
            )
        finally:
            tracker.fetch_hkex_equity_quote = original_quote
            tracker.fetch_hkex_first_day_close = original_first_close

        self.assertEqual(2, len(events))
        self.assertEqual({"02689", "02505"}, set(events["stock_code"]))
        self.assertEqual({"玖龙纸业", "讯飞医疗科技"}, set(events["company"]))
        self.assertEqual({"Listed"}, set(events["stage"]))
        self.assertEqual({date(2026, 6, 29), date(2026, 6, 30)}, set(events["posting_date"]))
        self.assertTrue(events["document_titles"].str.contains("新上市证券").all())
        self.assertTrue(events["source_urls"].str.contains("Newly-Listed-Securities").all())

    def test_scraper_merges_newly_listed_securities_with_new_listing_report(self):
        tracker = load_tracker_module()

        report_df = pd.DataFrame(
            [
                {
                    "posting_date": date(2026, 6, 30),
                    "company": "玖龙纸业",
                    "stage": "Listed",
                    "stock_code": "02689",
                    "listing_board": "Main Board",
                    "is_new_deal": False,
                    "research_priority": 3,
                    "document_titles": "新上市公司報告 - 主板",
                    "source_urls": "https://example.com/NLR2026_Chi.xlsx",
                    "raw_text": "Report row",
                }
            ]
        )
        securities_df = pd.DataFrame(
            [
                {
                    "posting_date": date(2026, 6, 30),
                    "company": "玖龙纸业",
                    "stage": "Listed",
                    "stock_code": "02689",
                    "listing_board": "主板",
                    "is_new_deal": False,
                    "research_priority": 3,
                    "document_titles": "新上市证券",
                    "source_urls": tracker.NEWLY_LISTED_SECURITIES_URL,
                    "raw_text": "Trading page duplicate",
                },
                {
                    "posting_date": date(2026, 6, 29),
                    "company": "讯飞医疗科技",
                    "stage": "Listed",
                    "stock_code": "02505",
                    "listing_board": "主板",
                    "is_new_deal": False,
                    "research_priority": 3,
                    "document_titles": "新上市证券",
                    "source_urls": tracker.NEWLY_LISTED_SECURITIES_URL,
                    "raw_text": "Trading page only",
                },
            ]
        )

        original_report = tracker.scrape_new_listing_report_companies
        original_securities = tracker.scrape_newly_listed_securities
        tracker.scrape_new_listing_report_companies = lambda **_: report_df
        tracker.scrape_newly_listed_securities = lambda **_: securities_df
        try:
            events = tracker.scrape_hkex_listed_companies(
                period_key="this-trading-week",
                today=date(2026, 6, 30),
            )
        finally:
            tracker.scrape_new_listing_report_companies = original_report
            tracker.scrape_newly_listed_securities = original_securities

        self.assertEqual(2, len(events))
        self.assertEqual({"02689", "02505"}, set(events["stock_code"]))
        self.assertEqual(1, len(events[events["stock_code"] == "02689"]))

    def test_company_names_export_as_simplified_chinese_without_template_suffixes(self):
        tracker = load_tracker_module()

        df = pd.DataFrame(
            [
                {
                    "posting_date": date(2026, 6, 26),
                    "company": "北京中科聞歌科技股份有限公司 - H股",
                    "stage": "Listed",
                    "stock_code": "01956",
                    "is_new_deal": False,
                    "research_priority": 3,
                    "document_titles": "新上市公司報告 - 主板",
                    "source_urls": "https://example.com/NLR2026_Chi.xlsx",
                    "raw_text": "Company: 北京中科聞歌科技股份有限公司 - H股",
                },
                {
                    "posting_date": date(2026, 6, 29),
                    "company": "Direct Drive Tech Limited",
                    "stage": "PHIP",
                    "is_new_deal": False,
                    "research_priority": 4,
                    "document_titles": "PHIP",
                    "source_urls": "https://example.com/phip.pdf",
                    "raw_text": "Applicant: Direct Drive Tech Limited",
                },
                {
                    "posting_date": date(2026, 6, 15),
                    "company": "Liuliumei Co., Ltd. - H Shares",
                    "stage": "Listed",
                    "stock_code": "06658",
                    "is_new_deal": False,
                    "research_priority": 3,
                    "document_titles": "New Listing Report - Main Board",
                    "source_urls": "https://example.com/NLR2026_Eng.xlsx",
                    "raw_text": "Company: Liuliumei Co., Ltd. - H Shares",
                },
            ]
        )

        export_df = tracker.prepare_events_for_export(
            df,
            period_key="this-trading-week",
            start_date=date(2026, 6, 22),
            end_date=date(2026, 6, 30),
        )

        self.assertEqual({"北京中科闻歌科技", "本末动力（北京）科技", "溜溜梅"}, set(export_df["company"]))
        self.assertFalse(export_df["company"].str.contains("股份有限公司|H股|H Shares", regex=True).any())

    def test_scraper_switches_hkex_appindex_to_simplified_chinese_view(self):
        source = SCRIPT.read_text(encoding="utf-8")

        self.assertIn("def switch_to_hkex_simplified_chinese", source)
        self.assertIn('a[title="Simplified Chinese"]', source)
        self.assertIn("switch_to_hkex_simplified_chinese(page)", source)

    def test_hkex_chart_timestamp_matches_hong_kong_listing_date(self):
        tracker = load_tracker_module()

        original_widget = tracker.fetch_hkex_widget_json
        tracker.fetch_hkex_widget_json = lambda api, params, stock_code: {
            "data": {
                "datalist": [
                    [1782403200000, 110.0, 125.0, 105.0, 111.7, 6313076, 712772062],
                ]
            }
        }
        try:
            close = tracker.fetch_hkex_first_day_close("01956", date(2026, 6, 26))
        finally:
            tracker.fetch_hkex_widget_json = original_widget

        self.assertEqual(111.7, close)

    def test_appindex_parser_keeps_each_applicant_block_separate(self):
        tracker = load_tracker_module()

        html = """
        <html>
          <body>
            <nav>
              <a href="/app/appindex.html">Application Proof, OC Announcements, PHIP and Related Materials</a>
            </nav>
            <table>
              <tbody>
                <tr class="record-ap-phip">
                  <td class="col-posting-date">
                    <span class="mobile-list-heading">Latest Posting Date: </span>
                    <span class="mobile-list-body">25/06/2026</span>
                  </td>
                  <td class="col-sponsors">
                    <span class="mobile-list-heading">Sponsors: </span>
                    <div class="mobile-list-body">
                      Alpha Capital Limited<br />
                      Beta Securities Limited
                    </div>
                  </td>
                  <td class="col-applicants" id="108680">
                    <span class="mobile-list-heading">Applicant: </span>
                    <div class="mobile-list-body">
                      <div class="applicant-name">Consumer Solutions Worldwide (CSW), (Cayman) Limited</div>
                      <div class="application-proof">
                        <div class="application-record">
                          <span class="application-record-date">25/06/2026</span>
                          <span class="doc-type"></span>
                          <a href="sehk/2026/108680/documents/sehk26062502233.pdf">OC Announcement - Appointment</a>
                        </div>
                        <div class="application-record">
                          <span class="application-record-date">25/06/2026</span>
                          <span class="doc-type">Application Proof (1st submission)&nbsp;</span>
                          <a href="sehk/2026/108680/documents/sehk26062502081.pdf">Full Version</a>
                          | <a href="sehk/2026/108680/2026062502074.htm">Multi-Files</a>
                        </div>
                      </div>
                    </div>
                  </td>
                </tr>
                <tr class="record-ap-phip">
                  <td class="col-posting-date">
                    <span class="mobile-list-heading">Latest Posting Date: </span>
                    <span class="mobile-list-body">25/06/2026</span>
                  </td>
                  <td class="col-applicants" id="108676">
                    <span class="mobile-list-heading">Applicant: </span>
                    <div class="mobile-list-body">
                      <div class="applicant-name">Hangzhou Lygo Technology Co., Ltd.</div>
                      <div class="application-proof">
                        <div class="application-record">
                          <span class="application-record-date">25/06/2026</span>
                          <span class="doc-type"></span>
                          <a href="sehk/2026/108676/documents/sehk26062500409.pdf">OC Announcement - Appointment</a>
                        </div>
                        <div class="application-record">
                          <span class="application-record-date">25/06/2026</span>
                          <span class="doc-type">Application Proof (1st submission)&nbsp;</span>
                          <a href="sehk/2026/108676/documents/sehk26062500407.pdf">Full Version</a>
                          | <a href="sehk/2026/108676/2026062500336.htm">Multi-Files</a>
                        </div>
                      </div>
                    </div>
                  </td>
                </tr>
                <tr class="record-ap-phip">
                  <td class="col-posting-date">
                    <span class="mobile-list-heading">Latest Posting Date: </span>
                    <span class="mobile-list-body">25/06/2026</span>
                  </td>
                  <td class="col-applicants" id="108690">
                    <span class="mobile-list-heading">Applicant: </span>
                    <div class="mobile-list-body">
                      <div class="applicant-name">Example PHIP Robotics Co., Ltd.</div>
                      <div class="application-proof">
                        <div class="application-record">
                          <span class="application-record-date">25/06/2026</span>
                          <span class="doc-type">PHIP (1st submission)&nbsp;</span>
                          <a href="sehk/2026/108690/documents/sehk26062509999.pdf">Full Version</a>
                          | <a href="sehk/2026/108690/2026062509999.htm">Multi-Files</a>
                        </div>
                      </div>
                    </div>
                  </td>
                </tr>
              </tbody>
            </table>
          </body>
        </html>
        """

        original_fetch = tracker.fetch_hkex_html
        original_listed = tracker.scrape_hkex_listed_companies
        tracker.fetch_hkex_html = lambda **_: html
        tracker.scrape_hkex_listed_companies = lambda **_: pd.DataFrame()
        try:
            events = tracker.scrape_hkex_lifecycle(
                period_key="today",
                headless=True,
                debug=False,
                today=date(2026, 6, 25),
            )
        finally:
            tracker.fetch_hkex_html = original_fetch
            tracker.scrape_hkex_listed_companies = original_listed

        initial_filings = events[events["stage"] == "Initial Filing"]
        oc_announcements = events[events["stage"] == "OC Announcement"]
        phips = events[events["stage"] == "PHIP"]
        self.assertEqual(2, len(initial_filings))
        self.assertEqual(2, len(oc_announcements))
        self.assertEqual(1, len(phips))
        self.assertEqual(
            {
                "Consumer Solutions Worldwide (CSW), (Cayman) Limited",
                "Hangzhou Lygo Technology Co., Ltd.",
            },
            set(initial_filings["company"]),
        )
        self.assertEqual(
            {
                "Consumer Solutions Worldwide (CSW), (Cayman) Limited",
                "Hangzhou Lygo Technology Co., Ltd.",
            },
            set(oc_announcements["company"]),
        )
        self.assertFalse(any("Application Proof, OC Announcements" in company for company in events["company"]))
        self.assertEqual({"Example PHIP Robotics Co., Ltd."}, set(phips["company"]))

        consumer = initial_filings[
            initial_filings["company"] == "Consumer Solutions Worldwide (CSW), (Cayman) Limited"
        ].iloc[0]
        self.assertIn("sehk26062502081.pdf", consumer["source_urls"])
        self.assertNotIn("sehk26062502233.pdf", consumer["source_urls"])
        self.assertNotIn("Hangzhou Lygo Technology Co., Ltd.", consumer["raw_text"])
        self.assertEqual(1, consumer["raw_text"].count("Latest Posting Date:"))
        self.assertEqual("Alpha Capital Limited / Beta Securities Limited", consumer.get("sponsor", ""))

        consumer_oc = oc_announcements[
            oc_announcements["company"] == "Consumer Solutions Worldwide (CSW), (Cayman) Limited"
        ].iloc[0]
        self.assertIn("sehk26062502233.pdf", consumer_oc["source_urls"])
        self.assertNotIn("sehk26062502081.pdf", consumer_oc["source_urls"])
        self.assertEqual("Alpha Capital Limited / Beta Securities Limited", consumer_oc.get("sponsor", ""))

    def test_chinese_appindex_parser_uses_chinese_names_titles_and_pdf_links(self):
        tracker = load_tracker_module()

        html = """
        <html>
          <body>
            <table>
              <tbody>
                <tr class="record-ap-phip">
                  <td class="col-posting-date">
                    <span class="mobile-list-heading">最新發佈日期: </span>
                    <span class="mobile-list-body">25/06/2026</span>
                  </td>
                  <td class="col-applicants" id="108676">
                    <span class="mobile-list-heading">申請人: </span>
                    <div class="mobile-list-body">
                      <div class="applicant-name">杭州靈卡科技股份有限公司</div>
                      <div class="application-proof">
                        <div class="application-record">
                          <span class="application-record-date">25/06/2026</span>
                          <span class="doc-type"></span>
                          <a href="sehk/2026/108676/documents/sehk26062500408_c.pdf">整體協調人公告－委任</a>
                        </div>
                        <div class="application-record">
                          <span class="application-record-date">25/06/2026</span>
                          <span class="doc-type">申請版本（第一次呈交）&nbsp;</span>
                          <a href="sehk/2026/108676/documents/sehk26062500406.pdf">全文檔案</a>
                          | <a href="sehk/2026/108676/2026062500337_c.htm">多檔案</a>
                        </div>
                      </div>
                    </div>
                  </td>
                </tr>
                <tr class="record-ap-phip">
                  <td class="col-posting-date">
                    <span class="mobile-list-heading">最新發佈日期: </span>
                    <span class="mobile-list-body">24/06/2026</span>
                  </td>
                  <td class="col-applicants" id="108013">
                    <span class="mobile-list-heading">申請人: </span>
                    <div class="mobile-list-body">
                      <div class="applicant-name">易控智駕有限公司</div>
                      <div class="application-proof">
                        <div class="application-record">
                          <span class="application-record-date">24/06/2026</span>
                          <span class="doc-type">聆訊後資料集（第一次呈交）&nbsp;</span>
                          <a href="sehk/2025/108013/documents/sehk26062401938.pdf">全文檔案</a>
                          | <a href="sehk/2025/108013/2026062401935_c.htm">多檔案</a>
                        </div>
                      </div>
                    </div>
                  </td>
                </tr>
              </tbody>
            </table>
          </body>
        </html>
        """

        records = tracker.parse_structured_appindex_records(
            tracker.BeautifulSoup(html, "html.parser"),
            start_date=date(2026, 6, 24),
            end_date=date(2026, 6, 25),
        )
        events = pd.DataFrame(records)

        initial = events[events["stage"] == "Initial Filing"].iloc[0]
        oc = events[events["stage"] == "OC Announcement"].iloc[0]
        phip = events[events["stage"] == "PHIP"].iloc[0]

        self.assertEqual("杭州靈卡科技股份有限公司", initial["company"])
        self.assertEqual("全文檔案", initial["document_title"])
        self.assertIn("sehk26062500406.pdf", initial["source_url"])
        self.assertNotIn("sehk26062500407.pdf", initial["source_url"])
        self.assertEqual("整體協調人公告－委任", oc["document_title"])
        self.assertEqual("易控智駕有限公司", phip["company"])
        self.assertEqual("全文檔案", phip["document_title"])
        self.assertIn("申請版本", initial["raw_text"])
        self.assertIn("聆訊後資料集", phip["raw_text"])

    def test_export_outputs_writes_only_to_outputs_directory(self):
        tracker = load_tracker_module()

        df = pd.DataFrame(
            [
                {
                    "posting_date": date(2026, 6, 18),
                    "company": "Example Biotech Limited",
                    "stage": "Initial Filing",
                    "is_new_deal": True,
                    "research_priority": 5,
                    "document_titles": "Application Proof",
                    "source_urls": "https://example.com/proof.pdf",
                    "raw_text": "Applicant Example Biotech Limited Application Proof",
                }
            ]
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            output_dir = Path(tmpdir) / "outputs"
            frontend_dir = Path(tmpdir) / "frontend-data"
            tracker.OUTPUT_DIR = output_dir
            tracker.FRONTEND_DATA_DIR = frontend_dir

            saved_paths = tracker.export_outputs(
                df,
                period_key="last-trading-week",
                start_date=date(2026, 6, 15),
                end_date=date(2026, 6, 19),
            )

            expected_path = output_dir / "hkipo_weekly_2026-06-15_to_2026-06-19.xlsx"
            self.assertEqual([expected_path], saved_paths)
            self.assertTrue(expected_path.exists())
            self.assertFalse(frontend_dir.exists())

    def test_export_outputs_writes_one_deduped_workbook_with_all_stage_sheets(self):
        tracker = load_tracker_module()

        df = pd.DataFrame(
            [
                {
                    "posting_date": date(2026, 6, 18),
                    "company": "Example Biotech Limited",
                    "stage": "Initial Filing",
                    "stock_code": float("nan"),
                    "is_new_deal": True,
                    "research_priority": 5,
                    "document_titles": "Application Proof",
                    "source_urls": "https://example.com/proof.pdf",
                    "raw_text": "Applicant Example Biotech Limited Application Proof",
                },
                {
                    "posting_date": date(2026, 6, 18),
                    "company": "Example Biotech Limited",
                    "stage": "Initial Filing",
                    "is_new_deal": True,
                    "research_priority": 5,
                    "document_titles": "Application Proof",
                    "source_urls": "https://example.com/proof.pdf",
                    "raw_text": "Duplicate row should collapse",
                },
                {
                    "posting_date": date(2026, 6, 20),
                    "company": "Example Mobility Technology Limited",
                    "stage": "PHIP",
                    "is_new_deal": False,
                    "research_priority": 4,
                    "document_titles": "PHIP",
                    "source_urls": "https://example.com/phip.pdf",
                    "raw_text": "Applicant Example Mobility Technology Limited PHIP",
                },
                {
                    "posting_date": date(2026, 6, 19),
                    "company": "Example Listed Limited",
                    "stage": "Listed",
                    "stock_code": "01234",
                    "is_new_deal": False,
                    "research_priority": 3,
                    "document_titles": "New Listing Report",
                    "source_urls": "https://example.com/new-listing-report.xlsx",
                    "raw_text": "Stock Code 01234 Date of Listing 19/06/26",
                },
            ]
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            output_dir = Path(tmpdir) / "outputs"
            tracker.OUTPUT_DIR = output_dir
            tracker.FRONTEND_DATA_DIR = output_dir
            period_label = "2026-06-15_to_2026-06-19"

            saved_paths = tracker.export_outputs(
                df,
                period_key="last-trading-week",
                start_date=date(2026, 6, 15),
                end_date=date(2026, 6, 19),
            )

            workbook_path = output_dir / f"hkipo_weekly_{period_label}.xlsx"
            self.assertEqual([workbook_path], saved_paths)
            self.assertEqual({workbook_path.name}, {path.name for path in output_dir.iterdir()})
            self.assertEqual(
                [
                    "All Events",
                    "Initial Filings",
                    "Updated Filings",
                    "PHIP",
                    "OC Announcements",
                    "Listed",
                ],
                pd.ExcelFile(workbook_path).sheet_names,
            )

            tracker.export_outputs(
                df,
                period_key="last-trading-week",
                start_date=date(2026, 6, 15),
                end_date=date(2026, 6, 19),
            )

            all_events = pd.read_excel(workbook_path, sheet_name="All Events", dtype={"stock_code": str})
            initial = pd.read_excel(workbook_path, sheet_name="Initial Filings", dtype={"stock_code": str})
            updated = pd.read_excel(workbook_path, sheet_name="Updated Filings", dtype={"stock_code": str})
            phip = pd.read_excel(workbook_path, sheet_name="PHIP", dtype={"stock_code": str})
            oc = pd.read_excel(workbook_path, sheet_name="OC Announcements", dtype={"stock_code": str})
            listed = pd.read_excel(workbook_path, sheet_name="Listed", dtype={"stock_code": str})

            self.assertEqual(3, len(all_events))
            self.assertEqual(1, len(initial))
            self.assertEqual(0, len(updated))
            self.assertEqual(1, len(phip))
            self.assertEqual(0, len(oc))
            self.assertEqual(1, len(listed))
            self.assertEqual(
                len(all_events),
                sum(len(frame) for frame in [initial, updated, phip, oc, listed]),
            )
            self.assertFalse(initial["company"].astype(str).str.contains("Date of return").any())
            self.assertFalse(initial["company"].astype(str).str.contains("who have issued").any())
            self.assertFalse(initial["company"].astype(str).str.contains(r"\d{1,2}/\d{1,2}/\d{4}", regex=True).any())
            self.assertEqual({"period_key", "period_start", "period_end"} <= set(initial.columns), True)
            self.assertEqual({"last-trading-week"}, set(initial["period_key"]))
            self.assertEqual("01234", listed.loc[0, "stock_code"])

            workbook = load_workbook(workbook_path)
            all_events_sheet = workbook["All Events"]
            self.assertEqual("A2", all_events_sheet.freeze_panes)
            self.assertGreaterEqual(all_events_sheet.column_dimensions["A"].width, 40)
            self.assertTrue(all_events_sheet["F2"].alignment.wrap_text)
            self.assertEqual("yyyy-mm-dd", all_events_sheet["E2"].number_format)
            self.assertEqual("@", workbook["Listed"]["H2"].number_format)

    def test_enrich_existing_workbooks_updates_all_events_and_stage_sheets(self):
        tracker = load_tracker_module()
        period_label = "2026-06-22_to_2026-06-26"
        seed = tracker.prepare_events_for_export(
            pd.DataFrame(
                [
                    {
                        "posting_date": date(2026, 6, 26),
                        "company": "Example Robotics Limited",
                        "stage": "PHIP",
                        "research_priority": 4,
                        "document_titles": "聆訊後資料集",
                        "source_urls": "https://example.com/phip.pdf",
                        "raw_text": "PHIP",
                    }
                ]
            ),
            period_key="last-trading-week",
            start_date=date(2026, 6, 22),
            end_date=date(2026, 6, 26),
        )
        pdf_text = """
        SUMMARY
        OVERVIEW
        We are a leading robotics solution provider serving automotive customers.
        We apply for listing on the Main Board under Rule 8.05(1) of the Listing Rules.
        OUR COMPETITIVE STRENGTHS

        RISK FACTORS
        We depend on a limited number of major customers and may experience revenue volatility.
        INDUSTRY OVERVIEW

        INDUSTRY OVERVIEW
        The global industrial robotics market amounted to US$20.0 billion in 2025.
        REGULATORY OVERVIEW
        """

        with tempfile.TemporaryDirectory() as tmpdir:
            data_dir = Path(tmpdir)
            workbook_path = data_dir / f"hkipo_weekly_{period_label}.xlsx"
            tracker.write_weekly_workbook(seed, workbook_path)

            original_fetch = tracker.fetch_url_bytes
            original_extract = tracker.extract_pdf_text_from_bytes
            tracker.fetch_url_bytes = lambda url: b"%PDF mocked"
            tracker.extract_pdf_text_from_bytes = lambda pdf_bytes: pdf_text
            try:
                saved_paths = tracker.enrich_existing_workbooks(
                    data_dir,
                    period_label=period_label,
                )
            finally:
                tracker.fetch_url_bytes = original_fetch
                tracker.extract_pdf_text_from_bytes = original_extract

            self.assertEqual([workbook_path], saved_paths)
            all_events = pd.read_excel(workbook_path, sheet_name="All Events")
            phip = pd.read_excel(workbook_path, sheet_name="PHIP")
            self.assertEqual("Main Board Rule 8.05(1)", all_events.loc[0, "listing_rule"])
            self.assertEqual(all_events.loc[0, "listing_rule"], phip.loc[0, "listing_rule"])
            self.assertIn("robotics solution provider", all_events.loc[0, "core_business_summary_cn"])
            self.assertIn("limited number of major customers", all_events.loc[0, "key_risks_summary_cn"])

    def test_enrich_existing_stage_files_backfills_current_frontend_csvs(self):
        tracker = load_tracker_module()

        old_columns = [
            "event_id",
            "period_key",
            "period_start",
            "period_end",
            "posting_date",
            "company",
            "stage",
            "stock_code",
            "listing_board",
            "prospectus_date",
            "is_new_deal",
            "research_priority",
            "document_titles",
            "source_urls",
            "sponsor",
            "raw_text",
        ]
        period_label = "2026-06-22_to_2026-06-26"
        pdf_text = """
        SUMMARY
        OVERVIEW
        We are a leading robotics solution provider serving automotive and electronics customers.
        We apply for listing on the Main Board under Rule 8.05(1) of the Listing Rules.
        OUR COMPETITIVE STRENGTHS

        RISK FACTORS
        We depend on a limited number of major customers and may experience revenue volatility.
        INDUSTRY OVERVIEW

        INDUSTRY OVERVIEW
        The global industrial robotics market amounted to US$20.0 billion in 2025.
        REGULATORY OVERVIEW
        """

        with tempfile.TemporaryDirectory() as tmpdir:
            data_dir = Path(tmpdir)
            updated_path = data_dir / f"hkipo_updated_filings_{period_label}.csv"
            phip_path = data_dir / f"hkipo_phip_{period_label}.csv"
            pd.DataFrame(
                [
                    {
                        "event_id": "updated-1",
                        "period_key": "last-trading-week",
                        "period_start": "2026-06-22",
                        "period_end": "2026-06-26",
                        "posting_date": "2026-06-24",
                        "company": "Example Robotics",
                        "stage": "Updated Filing",
                        "stock_code": "",
                        "listing_board": "",
                        "prospectus_date": "",
                        "is_new_deal": False,
                        "research_priority": 3,
                        "document_titles": "全文檔案",
                        "source_urls": "https://example.com/prospectus.pdf",
                        "sponsor": "CICC",
                        "raw_text": "Old CSV without enrichment columns",
                    }
                ],
                columns=old_columns,
            ).to_csv(updated_path, index=False, encoding="utf-8-sig")
            pd.DataFrame(
                [
                    {
                        "event_id": "phip-1",
                        "period_key": "last-trading-week",
                        "period_start": "2026-06-22",
                        "period_end": "2026-06-26",
                        "posting_date": "2026-06-26",
                        "company": "Example PHIP",
                        "stage": "PHIP",
                        "stock_code": "",
                        "listing_board": "",
                        "prospectus_date": "",
                        "is_new_deal": False,
                        "research_priority": 4,
                        "document_titles": "聆訊後資料集",
                        "source_urls": "https://example.com/phip.pdf",
                        "sponsor": "CICC",
                        "raw_text": "Old CSV without enrichment columns",
                    }
                ],
                columns=old_columns,
            ).to_csv(phip_path, index=False, encoding="utf-8-sig")

            original_fetch = tracker.fetch_url_bytes
            original_extract = tracker.extract_pdf_text_from_bytes
            tracker.fetch_url_bytes = lambda url: b"%PDF mocked"
            tracker.extract_pdf_text_from_bytes = lambda pdf_bytes: pdf_text
            try:
                saved_paths = tracker.enrich_existing_stage_files(data_dir, period_label=period_label)
            finally:
                tracker.fetch_url_bytes = original_fetch
                tracker.extract_pdf_text_from_bytes = original_extract

            self.assertEqual({updated_path, phip_path}, set(saved_paths))
            updated = pd.read_csv(updated_path)
            phip = pd.read_csv(phip_path)

            for frame in [updated, phip]:
                self.assertEqual("Main Board Rule 8.05(1)", frame.loc[0, "listing_rule"])
                self.assertEqual("科技 / 先进制造", frame.loc[0, "industry"])
                self.assertIn("robotics solution provider", frame.loc[0, "core_business_summary_cn"])
                self.assertIn("limited number of major customers", frame.loc[0, "key_risks_summary_cn"])

    def test_enrich_existing_stage_files_backfills_listed_rows_and_missing_sponsor(self):
        tracker = load_tracker_module()

        columns = [
            "event_id",
            "period_key",
            "period_start",
            "period_end",
            "posting_date",
            "company",
            "stage",
            "stock_code",
            "listing_board",
            "prospectus_date",
            "is_new_deal",
            "research_priority",
            "document_titles",
            "source_urls",
            "sponsor",
            "raw_text",
        ]
        period_label = "2026-06-22_to_2026-06-26"
        pdf_text = """
        GLOBAL OFFERING
        Sole Sponsor
        CICC

        SUMMARY
        OVERVIEW
        We are a leading robotics solution provider serving automotive and electronics customers.
        We apply for listing on the Main Board under Rule 8.05(1) of the Listing Rules.
        OUR COMPETITIVE STRENGTHS

        RISK FACTORS
        We depend on a limited number of major customers and may experience revenue volatility.
        INDUSTRY OVERVIEW

        INDUSTRY OVERVIEW
        The global industrial robotics market amounted to US$20.0 billion in 2025.
        REGULATORY OVERVIEW
        """

        with tempfile.TemporaryDirectory() as tmpdir:
            data_dir = Path(tmpdir)
            listed_path = data_dir / f"hkipo_listed_{period_label}.csv"
            pd.DataFrame(
                [
                    {
                        "event_id": "listed-1",
                        "period_key": "last-trading-week",
                        "period_start": "2026-06-22",
                        "period_end": "2026-06-26",
                        "posting_date": "2026-06-26",
                        "company": "Example Listed",
                        "stage": "Listed",
                        "stock_code": "01234",
                        "listing_board": "Main Board",
                        "prospectus_date": "2026-06-18",
                        "is_new_deal": False,
                        "research_priority": 3,
                        "document_titles": "New Listing Report",
                        "source_urls": "https://example.com/listed-prospectus.pdf",
                        "sponsor": "",
                        "raw_text": "Old listed CSV without monitor fields or sponsor",
                    }
                ],
                columns=columns,
            ).to_csv(listed_path, index=False, encoding="utf-8-sig")

            original_fetch = tracker.fetch_url_bytes
            original_extract = tracker.extract_pdf_text_from_bytes
            tracker.fetch_url_bytes = lambda url: b"%PDF mocked"
            tracker.extract_pdf_text_from_bytes = lambda pdf_bytes: pdf_text
            try:
                saved_paths = tracker.enrich_existing_stage_files(data_dir, period_label=period_label)
            finally:
                tracker.fetch_url_bytes = original_fetch
                tracker.extract_pdf_text_from_bytes = original_extract

            self.assertEqual([listed_path], saved_paths)
            listed = pd.read_csv(listed_path)
            self.assertEqual("CICC", listed.loc[0, "sponsor"])
            self.assertEqual("Main Board Rule 8.05(1)", listed.loc[0, "listing_rule"])
            self.assertEqual("科技 / 先进制造", listed.loc[0, "industry"])
            self.assertIn("robotics solution provider", listed.loc[0, "core_business_summary_cn"])
            self.assertIn("limited number of major customers", listed.loc[0, "key_risks_summary_cn"])

    def test_allotment_result_text_parser_extracts_listing_metrics_and_cornerstones(self):
        tracker = load_tracker_module()

        pdf_text = """
        價格資料
        最終發售價 85.50港元

        配發結果詳情
        香港公開發售
        有效申請數目 182,737
        認購水平 4,571.99倍
        香港公開發售項下發售股份佔全球發售的百分比 20%

        國際發售
        承配人數目 93
        認購水平 7.89倍
        國際發售項下發售股份佔全球發售的百分比 80%

        基石投資者
        佔發售股份 H股總數 股本總數 是否為現有
        投資者 股份數目 的百分比 的百分比 的百分比 股東
        OAKTREE CAPITAL MANAGEMENT, 916,400 6.82% 0.89% 0.89% 否
        L.P.
        明山資本有限公司 916,400 6.82% 0.89% 0.89% 否
        嘉實國際資產管理有限公司 733,100 5.45% 0.71% 0.71% 否
        小計 5,040,000 37.52% 4.90% 4.90%
        附註：
        """

        fields = tracker.extract_allotment_result_fields(pdf_text)

        self.assertEqual("85.50", fields["final_offer_price_hkd"])
        self.assertEqual("4571.99", fields["public_offer_subscription_multiple"])
        self.assertEqual("7.89", fields["international_offer_subscription_multiple"])
        self.assertEqual("37.52%", fields["cornerstone_investment_proportion"])
        self.assertIn("OAKTREE CAPITAL MANAGEMENT, L.P.", fields["cornerstone_investors"])
        self.assertIn("明山資本有限公司", fields["cornerstone_investors"])
        self.assertIn("嘉實國際資產管理有限公司", fields["cornerstone_investors"])

    def test_allotment_result_parser_ignores_global_offering_summary_headings(self):
        tracker = load_tracker_module()

        pdf_text = """
        全球發售
        香港發售股份數目 2,688,400股H股
        國際發售股份數目 10,753,500股H股
        最終發售價 : 每股H股85.50港元

        配發結果詳情
        香港公開發售
        認購水平 4,571.99倍
        香港公開發售項下發售股份佔全球發售的百分比 20%

        國際發售
        承配人數目 93
        認購水平 7.89倍
        國際發售項下發售股份佔全球發售的百分比 80%
        """

        fields = tracker.extract_allotment_result_fields(pdf_text)

        self.assertEqual("4571.99", fields["public_offer_subscription_multiple"])
        self.assertEqual("7.89", fields["international_offer_subscription_multiple"])

    def test_allotment_result_parser_accepts_subscription_multiple_and_amount_labels(self):
        tracker = load_tracker_module()

        pdf_text = """
        配發結果詳情
        香港公開發售
        有效申請數目 207,986
        認購倍數 1,007.22倍
        香港公開發售項下最終發售股份數目 1,283,900

        國際發售
        承配人數目 200
        認購額 27.22倍
        國際發售項下最終發售股份數目 11,241,150
        """

        fields = tracker.extract_allotment_result_fields(pdf_text)

        self.assertEqual("1007.22", fields["public_offer_subscription_multiple"])
        self.assertEqual("27.22", fields["international_offer_subscription_multiple"])

    def test_allotment_result_parser_uses_section_headings_and_accepts_missing_times_suffix(self):
        tracker = load_tracker_module()

        pdf_text = """
        國際發售股份數目 : 730,630,560股H股
        香港公開發售最終發售股份數目 81,181,320
        國際發售最終發售股份數目 730,630,560

        香港公開發售
        認購水平 96.16倍
        香港公開發售項下最終發售股份數目 81,181,320

        國際發售
        承配人數目 152
        認購水平 10.27
        國際發售項下最終發售股份數目 730,630,560
        """

        fields = tracker.extract_allotment_result_fields(pdf_text)

        self.assertEqual("96.16", fields["public_offer_subscription_multiple"])
        self.assertEqual("10.27", fields["international_offer_subscription_multiple"])

    def test_allotment_result_parser_extracts_chinese_cornerstone_names(self):
        tracker = load_tracker_module()

        pdf_text = """
        董事確認，聯交所准許本公司向基石投資者及╱或其緊密聯繫人配售若干H股。
        國際發售的承配人包括：
        基石投資者
        投資者附註1 數目 附註2 附註2 附註2 聯繫人
        貝萊德基金附註3 3,113,300 19.06% 2.86% 2.86% 無
        霸菱附註3 1,037,700 6.35% 0.95% 0.95% 無
        泰康人壽附註3 1,037,700 6.35% 0.95% 0.95% 無
        上海景林及GTINV
        （與景林場外掉期有
        關）附註4 778,300 4.77% 0.71% 0.71% 無
        大成投資者 726,400 4.45% 0.67% 0.67% 無
        小計 8,146,100 49.88% 7.48% 7.48%
        附註：
        """

        fields = tracker.extract_allotment_result_fields(pdf_text)

        self.assertEqual("49.88%", fields["cornerstone_investment_proportion"])
        self.assertIn("貝萊德基金", fields["cornerstone_investors"])
        self.assertIn("霸菱", fields["cornerstone_investors"])
        self.assertIn("泰康人壽", fields["cornerstone_investors"])
        self.assertIn("大成投資者", fields["cornerstone_investors"])

    def test_cornerstone_parser_uses_standalone_heading_not_paragraph_mention(self):
        tracker = load_tracker_module()

        pdf_text = """
        董事確認，除允許本公司於國際發售中向基石投資者、現有股東及彼等
        緊密聯繫人進一步分配發售預託證券外，承配人及公眾人士認購的發售預託證券
        概非由本公司任何董事提供資金。

        基石投資者
        投資者 預託證券數目 證券百分 行預託證券總數百 已發行股本總 現有股東或其
        中國平安資產管理 8,838,200 9.86% 9.86% 0.60% 否
        （香港）有限公司
        （「平安資產管理」）
        萬國黃金集團有限 5,892,100 6.57% 6.57% 0.40% 否
        公司（「萬國」）
        Glencore International AG 5,892,100 6.57% 6.57% 0.40% 否
        （「嘉能可」）
        小計 44,779,800 49.94% 49.94% 3.04%
        附註：
        """

        investors, ratio = tracker.extract_cornerstone_fields(pdf_text)

        self.assertEqual("49.94%", ratio)
        self.assertNotIn("承配人及公眾人士", investors)
        self.assertIn("中國平安資產管理", investors)
        self.assertIn("萬國黃金集團有限 公司", investors)
        self.assertIn("Glencore International AG", investors)

    def test_cornerstone_parser_accepts_total_label_and_two_percent_columns(self):
        tracker = load_tracker_module()

        pdf_text = """
        國際發售的承配人包括以下各項：
        基石投資者
        佔全球發售後 已發行股本
        投資者 數目 百分比 百分比 現有股東
        China Orient Enhanced Income Fund 774,400 5.22% 0.45% 否
        嘉實國際資產管理有限公司 774,400 5.22% 0.45% 否
        前海國際基金管理有限公司 645,200 4.35% 0.37% 否
        國惠（香港）控股有限公司 645,200 4.35% 0.37% 否
        華泰資本投資有限公司 645,200 4.35% 0.37% 否
        民銀國際投資（香港）有限公司 516,200 3.48% 0.30% 否
        總計 4,000,600 26.97% 2.31%
        附註：
        """

        investors, ratio = tracker.extract_cornerstone_fields(pdf_text)

        self.assertEqual("26.97%", ratio)
        self.assertIn("China Orient Enhanced Income Fund", investors)
        self.assertIn("嘉實國際資產管理有限公司", investors)
        self.assertIn("民銀國際投資（香港）有限公司", investors)

    def test_cornerstone_parser_handles_multiline_names_before_numeric_row(self):
        tracker = load_tracker_module()

        pdf_text = """
        基石投資者
        投資者 股份數目 百分比 百分比 現有股東
        GIC Private Limited 4,597,700 8.51% 0.68% 是
        JPMorgan Asset Management
        (Asia Pacific) Limited 4,505,700 8.34% 0.67% 是
        CPE Ginkgo Investment 3,494,200 6.47% 0.52% 否
        Limited（「CPE Ginkgo」）
        Da Cheng International Asset
        Management Company
        275,800 0.51% 0.04% 否
        Limited（「Da Cheng International」）
        總計 26,941,300 49.89% 3.99%
        附註：
        """

        investors, ratio = tracker.extract_cornerstone_fields(pdf_text)

        self.assertEqual("49.89%", ratio)
        self.assertIn("GIC Private Limited", investors)
        self.assertIn("JPMorgan Asset Management (Asia Pacific) Limited", investors)
        self.assertIn("CPE Ginkgo Investment", investors)

    def test_cornerstone_parser_skips_wrapped_headers_and_stops_before_waiver_section(self):
        tracker = load_tracker_module()

        pdf_text = """
        基石投資者
        佔全球
        發售後
        已發行股本
        佔發售股份 總額的
        的百分比 百分比
        獲分配的 （假設超額 （假設超額 現有股東
        發售股份 配股權 配股權 或其緊密
        投資者 數目 未獲行使） 未獲行使） 聯繫人
        China Orient Enhanced Income Fund 774,400 5.22% 0.45% 否
        嘉實國際資產管理有限公司 774,400 5.22% 0.45% 否
        總計 4,000,600 26.97% 2.31%
        附註：
        1. 假設超額配股權未獲行使。
        獲得豁免╱同意的獲配發者
        農銀國際資產管理有限公司 1,000 1.00% 0.01% 關連客戶
        """

        investors, ratio = tracker.extract_cornerstone_fields(pdf_text)

        self.assertEqual("26.97%", ratio)
        self.assertIn("China Orient Enhanced Income Fund", investors)
        self.assertIn("嘉實國際資產管理有限公司", investors)
        self.assertNotIn("發售股份", investors)
        self.assertNotIn("獲得豁免", investors)
        self.assertNotIn("農銀國際資產管理有限公司", investors)

    def test_cornerstone_parser_skips_non_numeric_header_fragments(self):
        tracker = load_tracker_module()

        pdf_text = """
        基石投資者
        佔全球發售
        後已發行
        獲分配的 佔發售 股本總額 現有股東
        發售股份 股份的概約 的概約 或其緊密
        名稱 數目 百分比 百分比 聯繫人
        HHLR Advisors, Ltd（.「HHLRA」） 1,156,650 11.02% 1.05% 無
        Yuanbao Family Office Limited
        （「元寶家辦」） 1,156,650 11.02% 1.05% 無
        3W Fund Management Limited
        （「3W Fund」） 771,100 7.35% 0.70% 無
        小計 4,549,400 43.34% 4.12%
        附註：
        """

        investors, ratio = tracker.extract_cornerstone_fields(pdf_text)

        self.assertEqual("43.34%", ratio)
        self.assertIn("HHLR Advisors", investors)
        self.assertIn("Yuanbao Family Office Limited", investors)
        self.assertIn("3W Fund Management Limited", investors)
        self.assertNotIn("發售股份 股份的概約", investors)

    def test_cornerstone_parser_does_not_append_next_limited_name_to_previous_row(self):
        tracker = load_tracker_module()

        pdf_text = """
        基石投資者
        名稱 數目 百分比 百分比
        HHLR Advisors, Ltd（.「HHLRA」） 1,156,650 11.02% 1.05% 無
        Yuanbao Family Office Limited
        （「元寶家辦」） 1,156,650 11.02% 1.05% 無
        3W Fund Management Limited
        （「3W Fund」） 771,100 7.35% 0.70% 無
        小計 4,549,400 43.34% 4.12%
        附註：
        """

        investors, ratio = tracker.extract_cornerstone_fields(pdf_text)

        self.assertEqual("43.34%", ratio)
        self.assertIn("HHLR Advisors", investors)
        self.assertIn("Yuanbao Family Office Limited", investors)
        self.assertIn("3W Fund Management Limited", investors)
        self.assertNotIn("HHLRA」） Yuanbao", investors)

    def test_cornerstone_parser_stops_at_waiver_section_without_notes_heading(self):
        tracker = load_tracker_module()

        pdf_text = """
        基石投資者
        投資者 數目 百分比 百分比
        China Orient Enhanced Income Fund 774,400 5.22% 0.45% 否
        嘉實國際資產管理有限公司 774,400 5.22% 0.45% 否
        總計 4,000,600 26.97% 2.31%
        獲得豁免╱同意的獲配發者
        農銀國際資產管理有限公司 1,000 1.00% 0.01% 關連客戶
        """

        investors, ratio = tracker.extract_cornerstone_fields(pdf_text)

        self.assertEqual("26.97%", ratio)
        self.assertIn("China Orient Enhanced Income Fund", investors)
        self.assertNotIn("獲得豁免", investors)
        self.assertNotIn("農銀國際資產管理有限公司", investors)

    def test_cornerstone_parser_skips_numeric_header_fragments(self):
        tracker = load_tracker_module()

        pdf_text = """
        基石投資者
        根據2024年股
        票期權激勵計
        劃將予發行的
        任何額外A股）附註3 緊密聯繫人
        廣發基金管理有限公司 24,634,500 3.03% 0.30% 是
        Kaide Global Investment Ltd 24,634,500 3.03% 0.30% 否
        總計 313,270,080 38.59% 3.78%
        附註：
        """

        investors, ratio = tracker.extract_cornerstone_fields(pdf_text)

        self.assertEqual("38.59%", ratio)
        self.assertIn("廣發基金管理有限公司", investors)
        self.assertIn("Kaide Global Investment Ltd", investors)
        self.assertNotIn("根據2024年股", investors)

    def test_listed_rows_are_enriched_from_allotment_result_announcements(self):
        tracker = load_tracker_module()

        listed = pd.DataFrame(
            [
                {
                    "posting_date": date(2026, 6, 30),
                    "company": "来福谐波",
                    "stage": "Listed",
                    "stock_code": "03952",
                    "listing_board": "",
                    "prospectus_date": "",
                    "is_new_deal": False,
                    "research_priority": 3,
                    "document_titles": "新上市证券 - 新上市",
                    "source_urls": "https://example.com/newly-listed",
                    "sponsor": "",
                    "funds_raised_hkd": "",
                    "ipo_subscription_price_hkd": "",
                    "raw_text": "Source: HKEX Newly Listed Securities",
                }
            ]
        )
        pdf_text = """
        最終發售價 85.50港元
        香港公開發售
        認購水平 4,571.99倍
        國際發售
        認購水平 7.89倍
        基石投資者
        投資者 股份數目 的百分比
        OAKTREE CAPITAL MANAGEMENT, 916,400 6.82% 0.89% 0.89% 否
        L.P.
        明山資本有限公司 916,400 6.82% 0.89% 0.89% 否
        小計 1,832,800 13.64% 1.78% 1.78%
        附註：
        """

        original_find = tracker.find_hkex_allotment_result_announcement
        original_fetch = tracker.fetch_url_bytes
        original_extract = tracker.extract_pdf_text_from_bytes
        tracker.find_hkex_allotment_result_announcement = lambda stock_code, listing_date=None: {
            "title": "最終發售價及配發結果公告",
            "url": "https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0629/2026062902090_c.pdf",
        }
        tracker.fetch_url_bytes = lambda url: b"%PDF mocked"
        tracker.extract_pdf_text_from_bytes = lambda pdf_bytes: pdf_text
        try:
            enriched = tracker.enrich_listed_events_with_allotment_results(listed)
        finally:
            tracker.find_hkex_allotment_result_announcement = original_find
            tracker.fetch_url_bytes = original_fetch
            tracker.extract_pdf_text_from_bytes = original_extract

        row = enriched.iloc[0]
        self.assertEqual("85.50", row["final_offer_price_hkd"])
        self.assertEqual("85.50", row["ipo_subscription_price_hkd"])
        self.assertEqual("4571.99", row["public_offer_subscription_multiple"])
        self.assertEqual("7.89", row["international_offer_subscription_multiple"])
        self.assertEqual("13.64%", row["cornerstone_investment_proportion"])
        self.assertIn("OAKTREE CAPITAL MANAGEMENT, L.P.", row["cornerstone_investors"])
        self.assertIn("最終發售價及配發結果公告", row["document_titles"])
        self.assertIn("2026062902090_c.pdf", row["source_urls"])

    def test_allotment_lookup_falls_back_to_title_search_when_lci_window_misses(self):
        tracker = load_tracker_module()

        original_iter = tracker.iter_hkex_lci_announcements
        tracker.iter_hkex_lci_announcements = lambda **kwargs: iter(())
        tracker.find_hkex_title_search_announcement = lambda **kwargs: {
            "title": "配發結果公告",
            "url": "https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0623/2026062301234_c.pdf",
            "release_date": date(2026, 6, 23),
        }
        try:
            announcement = tracker.find_hkex_allotment_result_announcement("06106", "2026-06-24")
        finally:
            tracker.iter_hkex_lci_announcements = original_iter
            del tracker.find_hkex_title_search_announcement

        self.assertEqual("配發結果公告", announcement["title"])
        self.assertIn("2026062301234_c.pdf", announcement["url"])

    def test_lci_announcements_keep_first_page_when_later_page_times_out(self):
        tracker = load_tracker_module()

        requested_pages = []

        def fake_fetch_lci_json(*, page_number, **_):
            requested_pages.append(page_number)
            if page_number == 1:
                return {
                    "maxNumOfFile": 3,
                    "newsInfoLst": [
                        {
                            "stock": [{"sc": "03952"}],
                            "title": "配發結果公告",
                            "sTxt": "配發結果",
                            "webPath": "/listedco/listconews/sehk/2026/0629/2026062902090_c.pdf",
                            "relTime": "2026/06/29 22:30",
                        }
                    ],
                }
            raise TimeoutError("LCI page timed out")

        original_fetch = tracker.fetch_hkex_lci_json
        tracker.HKEX_LCI_ANNOUNCEMENT_CACHE.clear()
        tracker.fetch_hkex_lci_json = fake_fetch_lci_json
        try:
            announcements = list(tracker.iter_hkex_lci_announcements(board="sehk", range_days=7, lang="c"))
        finally:
            tracker.fetch_hkex_lci_json = original_fetch
            tracker.HKEX_LCI_ANNOUNCEMENT_CACHE.clear()

        self.assertEqual(1, len(announcements))
        self.assertEqual("配發結果公告", announcements[0]["title"])
        self.assertEqual([1, 2], requested_pages)

    def test_allotment_lookup_falls_back_to_title_search_when_lci_times_out(self):
        tracker = load_tracker_module()

        original_fetch = tracker.fetch_hkex_lci_json
        original_title_search = tracker.find_hkex_title_search_announcement
        tracker.HKEX_LCI_ANNOUNCEMENT_CACHE.clear()
        tracker.fetch_hkex_lci_json = lambda **kwargs: (_ for _ in ()).throw(TimeoutError("LCI timed out"))
        tracker.find_hkex_title_search_announcement = lambda **kwargs: {
            "title": "配發結果公告",
            "url": "https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0629/2026062902090_c.pdf",
            "release_date": date(2026, 6, 29),
        }
        try:
            announcement = tracker.find_hkex_allotment_result_announcement("03952", "2026-06-30")
        finally:
            tracker.fetch_hkex_lci_json = original_fetch
            tracker.find_hkex_title_search_announcement = original_title_search
            tracker.HKEX_LCI_ANNOUNCEMENT_CACHE.clear()

        self.assertEqual("配發結果公告", announcement["title"])
        self.assertIn("2026062902090_c.pdf", announcement["url"])

    def test_lci_json_fetch_returns_empty_when_deadline_expires(self):
        tracker = load_tracker_module()

        class FakeResponse:
            text = '{"maxNumOfFile": 1}'

            def raise_for_status(self):
                return None

        def slow_get(*_, **__):
            time.sleep(0.2)
            return FakeResponse()

        original_get = tracker.requests.get
        original_deadline = tracker.HKEX_LCI_REQUEST_DEADLINE_SECONDS
        tracker.requests.get = slow_get
        tracker.HKEX_LCI_REQUEST_DEADLINE_SECONDS = 0.05
        started_at = time.monotonic()
        try:
            payload = tracker.fetch_hkex_lci_json(board="sehk", range_days=7, page_number=1, lang="c")
        finally:
            tracker.requests.get = original_get
            tracker.HKEX_LCI_REQUEST_DEADLINE_SECONDS = original_deadline

        self.assertEqual({}, payload)
        self.assertLess(time.monotonic() - started_at, 0.15)

    def test_allotment_lookup_prefers_result_announcement_over_clarification(self):
        tracker = load_tracker_module()

        original_iter = tracker.iter_hkex_lci_announcements
        tracker.iter_hkex_lci_announcements = lambda **kwargs: iter(
            [
                {
                    "stock": [{"sc": "06067"}],
                    "title": "澄清公告",
                    "sTxt": "配發結果",
                    "lTxt": "",
                    "t1Code": "",
                    "t2Code": "",
                    "webPath": "/listedco/listconews/sehk/2026/0623/2026062300142_c.pdf",
                    "relTime": "2026/06/23 06:00",
                },
                {
                    "stock": [{"sc": "06067"}],
                    "title": "配發結果公告",
                    "sTxt": "配發結果",
                    "lTxt": "",
                    "t1Code": "",
                    "t2Code": "",
                    "webPath": "/listedco/listconews/sehk/2026/0622/2026062202077_c.pdf",
                    "relTime": "2026/06/22 23:00",
                },
            ]
        )
        try:
            announcement = tracker.find_hkex_allotment_result_announcement("06067", "2026-06-23")
        finally:
            tracker.iter_hkex_lci_announcements = original_iter

        self.assertEqual("配發結果公告", announcement["title"])
        self.assertIn("2026062202077_c.pdf", announcement["url"])

    def test_allotment_title_search_prefers_result_announcement_over_clarification(self):
        tracker = load_tracker_module()

        records = [
            {
                "TITLE": "澄清公告",
                "LONG_TEXT": "公告及通告 - [配發結果]",
                "FILE_TYPE": "PDF",
                "FILE_LINK": "/listedco/listconews/sehk/2026/0623/2026062300142_c.pdf",
                "DATE_TIME": "23/06/2026 07:07",
            },
            {
                "TITLE": "配發結果公告",
                "LONG_TEXT": "公告及通告 - [配發結果]",
                "FILE_TYPE": "PDF",
                "FILE_LINK": "/listedco/listconews/sehk/2026/0622/2026062202142_c.pdf",
                "DATE_TIME": "22/06/2026 22:58",
            },
        ]

        original_iter = tracker.iter_hkex_lci_announcements
        original_stock_id = tracker.hkex_title_search_stock_id
        original_fetch = tracker.fetch_url_text
        tracker.iter_hkex_lci_announcements = lambda **kwargs: iter(())
        tracker.hkex_title_search_stock_id = lambda stock_code: "1000306895"
        tracker.fetch_url_text = lambda url: json.dumps({"result": json.dumps(records)})
        try:
            announcement = tracker.find_hkex_allotment_result_announcement("06067", "2026-06-23")
        finally:
            tracker.iter_hkex_lci_announcements = original_iter
            tracker.hkex_title_search_stock_id = original_stock_id
            tracker.fetch_url_text = original_fetch

        self.assertEqual("配發結果公告", announcement["title"])
        self.assertIn("2026062202142_c.pdf", announcement["url"])

    def test_listed_prospectus_enrichment_finds_prospectus_via_title_search(self):
        tracker = load_tracker_module()

        listed = pd.DataFrame(
            [
                {
                    "posting_date": date(2026, 6, 26),
                    "company": "中科聞歌",
                    "stage": "Listed",
                    "stock_code": "01956",
                    "listing_board": "Main Board",
                    "prospectus_date": "2026-06-17",
                    "is_new_deal": False,
                    "research_priority": 3,
                    "document_titles": "新上市公司報告 - 主板",
                    "source_urls": "https://example.com/NLR2026_Chi.xlsx",
                    "sponsor": "",
                    "raw_text": "Listed row without prospectus PDF URL",
                }
            ]
        )
        pdf_text = """
        Sole Sponsor
        CICC

        SUMMARY
        OVERVIEW
        We are a leading AI software company serving enterprise customers.
        Our products include visual intelligence platforms and data products.
        Our services help enterprise customers deploy AI technology across their workflows.
        LISTING RULES
        Chapter 18C

        RISK FACTORS
        We depend on a limited number of major customers and face intense competition.

        INDUSTRY OVERVIEW
        The AI software market amounted to US$20.0 billion in 2025 and is expected to grow rapidly.
        Enterprise customers are adopting AI software platforms, visual intelligence technology, and data products.
        Competition in the technology platform market is driven by product capability and customer demand.
        REGULATORY OVERVIEW
        """

        tracker.find_hkex_prospectus_announcement = lambda stock_code, prospectus_date=None, listing_date=None: {
            "title": "全球發售",
            "url": "https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0617/2026061700008_c.pdf",
            "release_date": date(2026, 6, 17),
        }
        original_fetch = tracker.fetch_url_bytes
        original_extract = tracker.extract_pdf_text_from_bytes
        tracker.fetch_url_bytes = lambda url: b"%PDF mocked"
        tracker.extract_pdf_text_from_bytes = lambda pdf_bytes: pdf_text
        try:
            enriched = tracker.enrich_prospectus_summaries(listed)
        finally:
            del tracker.find_hkex_prospectus_announcement
            tracker.fetch_url_bytes = original_fetch
            tracker.extract_pdf_text_from_bytes = original_extract

        row = enriched.iloc[0]
        self.assertIn("2026061700008_c.pdf", row["prospectus_pdf_url"])
        self.assertIn("全球發售", row["document_titles"])
        self.assertIn("2026061700008_c.pdf", row["source_urls"])
        self.assertEqual("Chapter 18C", row["listing_rule"])
        self.assertEqual("科技 / 先进制造", row["industry"])
        self.assertIn("AI software company", row["core_business_summary_cn"])
        self.assertIn("major customers", row["key_risks_summary_cn"])

    def test_listed_prospectus_enrichment_does_not_treat_allotment_pdf_as_prospectus(self):
        tracker = load_tracker_module()

        listed = pd.DataFrame(
            [
                {
                    "posting_date": date(2026, 6, 26),
                    "company": "中科聞歌",
                    "stage": "Listed",
                    "stock_code": "01956",
                    "listing_board": "Main Board",
                    "prospectus_date": "2026-06-17",
                    "is_new_deal": False,
                    "research_priority": 3,
                    "document_titles": "新上市公司報告 - 主板 | 配發結果公告",
                    "source_urls": "https://example.com/NLR2026_Chi.xlsx\nhttps://example.com/allotment-result.pdf",
                    "sponsor": "",
                    "raw_text": "Listed row with allotment result PDF only",
                }
            ]
        )
        fetched_urls = []

        tracker.find_hkex_prospectus_announcement = lambda stock_code, prospectus_date=None, listing_date=None: {
            "title": "全球發售",
            "url": "https://example.com/prospectus.pdf",
            "release_date": date(2026, 6, 17),
        }
        original_fetch = tracker.fetch_url_bytes
        original_extract = tracker.extract_pdf_text_from_bytes
        tracker.fetch_url_bytes = lambda url: fetched_urls.append(url) or b"%PDF mocked"
        tracker.extract_pdf_text_from_bytes = lambda pdf_bytes: """
        SUMMARY
        OVERVIEW
        We are a leading AI software platform provider serving enterprise customers.
        Our products include visual intelligence platforms and data products.
        RISK FACTORS
        We depend on a limited number of major customers.
        INDUSTRY OVERVIEW
        The technology platform market amounted to US$20.0 billion in 2025 and is growing.
        REGULATORY OVERVIEW
        """
        try:
            enriched = tracker.enrich_prospectus_summaries(listed)
        finally:
            del tracker.find_hkex_prospectus_announcement
            tracker.fetch_url_bytes = original_fetch
            tracker.extract_pdf_text_from_bytes = original_extract

        self.assertEqual(["https://example.com/prospectus.pdf"], fetched_urls)
        self.assertEqual("https://example.com/prospectus.pdf", enriched.loc[0, "prospectus_pdf_url"])

    def test_pdf_text_extraction_prefers_pdfplumber_for_chinese_hkex_pdfs(self):
        tracker = load_tracker_module()

        class FakePdf:
            pages = [
                SimpleNamespace(extract_text=lambda: "概要\n我們是中國領先的平台。\n上市規則第18C章\n"),
                SimpleNamespace(extract_text=lambda: "風險因素\n我們依賴主要客戶。\n行業概覽\n"),
            ]

            def __enter__(self):
                return self

            def __exit__(self, exc_type, exc, traceback):
                return False

        sentinel = object()
        original_pdfplumber = sys.modules.get("pdfplumber", sentinel)
        sys.modules["pdfplumber"] = SimpleNamespace(open=lambda _: FakePdf())
        try:
            text = tracker.extract_pdf_text_from_bytes(b"not a real pdf")
        finally:
            if original_pdfplumber is sentinel:
                sys.modules.pop("pdfplumber", None)
            else:
                sys.modules["pdfplumber"] = original_pdfplumber

        self.assertIn("概要", text)
        self.assertIn("上市規則第18C章", text)
        self.assertIn("風險因素", text)

    def test_industry_inference_uses_specific_business_terms_before_generic_noise(self):
        tracker = load_tracker_module()

        self.assertEqual(
            "科技 / 先进制造",
            tracker.infer_industry_from_summary("financial health improved 我們是全球領先的智能終端一體化感知交互解決方案供應商"),
        )
        self.assertEqual(
            "物流 / 基础设施",
            tracker.infer_industry_from_summary("我們是新加坡領先的集裝箱堆場營運商，服務集裝箱航運公司"),
        )
        self.assertEqual(
            "新能源",
            tracker.infer_industry_from_summary("我們是中國內地領先的新能源導電碳材料科技公司"),
        )

    def test_rule_summary_uses_nonblank_fallbacks_for_missing_rule_or_risk_sentences(self):
        tracker = load_tracker_module()

        summary = tracker.build_rule_based_prospectus_summary(
            """
            概要
            我們是一家主要銷售南酸棗食品產品的果類零食公司。
            我們的產品通過零售及電商渠道銷售。
            我們的競爭優勢

            行業概覽
            中國果類零食市場持續增長。
            監管概覽
            """
        )

        self.assertEqual("待核对", summary["listing_rule"])
        self.assertIn("詳見招股書", summary["key_risks_summary_cn"])

    def test_rule_summary_extracts_industry_and_company_overview(self):
        tracker = load_tracker_module()

        text = """
        CONTENTS
        SUMMARY .......................................... 1
        RISK FACTORS ..................................... 28
        INDUSTRY OVERVIEW ................................ 62
        REGULATORY OVERVIEW ............................. 77

        SUMMARY
        OVERVIEW
        We are a leading robotics solution provider serving automotive and electronics customers.
        We apply for listing on the Main Board under Rule 8.05(1) of the Listing Rules.
        During the Track Record Period, our revenue amounted to HK$100.0 million, HK$150.0 million
        and HK$210.0 million for 2023, 2024 and 2025, respectively.
        Our production facilities are located in Shenzhen and Suzhou.
        OUR COMPETITIVE STRENGTHS

        RISK FACTORS
        We depend on a limited number of major customers and may experience revenue volatility.
        We face intense competition from domestic and international robotics solution providers.
        Our business may be affected by supply chain disruptions and shortage of key components.
        INDUSTRY OVERVIEW

        DEFINITIONS

        INDUSTRY OVERVIEW
        The global industrial robotics market amounted to US$20.0 billion in 2025.
        It is expected to grow at a CAGR of 8.5% from 2025 to 2030.
        Key growth drivers include factory automation, labor cost pressure and AI-enabled vision systems.
        Automotive and electronics customers represented the largest downstream segments.
        REGULATORY OVERVIEW
        """

        summary = tracker.build_rule_based_prospectus_summary(text)

        self.assertEqual("ok", summary["prospectus_summary_status"])
        self.assertIn("行业规模/增长", summary["industry_overview_summary_cn"])
        self.assertIn("US$20.0 billion", summary["industry_overview_summary_cn"])
        self.assertIn("主营业务/定位", summary["company_overview_summary_cn"])
        self.assertIn("robotics solution provider", summary["company_overview_summary_cn"])
        self.assertEqual("Main Board Rule 8.05(1)", summary["listing_rule"])
        self.assertEqual("科技 / 先进制造", summary["industry"])
        self.assertIn("核心业务", summary["core_business_summary_cn"])
        self.assertIn("robotics solution provider", summary["core_business_summary_cn"])
        self.assertIn("关键风险", summary["key_risks_summary_cn"])
        self.assertIn("limited number of major customers", summary["key_risks_summary_cn"])

    def test_rule_summary_extracts_sponsor_from_prospectus_cover(self):
        tracker = load_tracker_module()

        summary = tracker.build_rule_based_prospectus_summary(
            """
            GLOBAL OFFERING
            Joint Sponsors
            CICC
            CITIC Securities (Hong Kong) Limited

            SUMMARY
            OVERVIEW
            We are a leading robotics solution provider serving automotive customers.
            OUR COMPETITIVE STRENGTHS

            RISK FACTORS
            We depend on a limited number of major customers.
            INDUSTRY OVERVIEW
            """
        )

        self.assertEqual("CICC / CITIC Securities (Hong Kong) Limited", summary["sponsor"])

    def test_rule_summary_ignores_warning_sponsor_text_and_uses_parties_section(self):
        tracker = load_tracker_module()

        summary = tracker.build_rule_based_prospectus_summary(
            """
            警告
            閣下確認、接受並同意本公司、其獨家保薦人、整體協調人、顧問或承銷團成員：

            董事及參與[編纂]的各方
            [編纂]相關方
            獨家保薦人 海通國際資本有限公司
            香港中環
            [編纂] [編纂]

            概要
            我們是中國領先的工業級3D打印綜合解決方案供應商。
            我們的競爭優勢

            風險因素
            我們的大部分收入來自數目有限的主要客戶。
            行業概覽
            """
        )

        self.assertEqual("海通國際資本有限公司", summary["sponsor"])

    def test_rule_summary_extracts_chinese_industry_and_company_overview(self):
        tracker = load_tracker_module()

        text = """
        目錄
        概要 ..................................................... 1
        釋義 ..................................................... 19
        行業概覽 .................................................. 69
        監管概覽 .................................................. 79

        概要
        我們是中國領先的靈活用工平台，向餐廳、零售、茶飲及咖啡以及酒店等行業的企業提供解決方案。
        我們根據上市規則第18C章申請於主板上市。
        截至2025年12月31日止年度，我們的收入為人民幣24億元，關鍵客戶留存率為100.0%。
        我們的平台通過AI驅動的匹配工具提升任務分配、培訓及結算效率。
        我們的競爭優勢

        風險因素
        我們依賴主要客戶，倘主要客戶需求下降，我們的業務及經營業績可能受到重大不利影響。
        我們面臨激烈競爭，未必能維持市場份額。
        行業概覽

        行業概覽
        根據灼識諮詢的資料，中國靈活用工市場規模於2025年達人民幣1,000億元。
        預期該市場於2025年至2030年按複合年增長率12.0%增長。
        主要增長驅動因素包括企業降本增效、服務業用工波動及AI工具普及。
        餐飲、零售及酒店客戶為最大的下游客戶群。
        監管概覽
        """

        summary = tracker.build_rule_based_prospectus_summary(text)

        self.assertEqual("ok", summary["prospectus_summary_status"])
        self.assertIn("行業規模/增長", summary["industry_overview_summary_cn"])
        self.assertIn("人民幣1,000億元", summary["industry_overview_summary_cn"])
        self.assertIn("主營業務/定位", summary["company_overview_summary_cn"])
        self.assertIn("中國領先的靈活用工平台", summary["company_overview_summary_cn"])
        self.assertEqual("Chapter 18C", summary["listing_rule"])
        self.assertEqual("科技 / 先进制造", summary["industry"])
        self.assertIn("核心業務", summary["core_business_summary_cn"])
        self.assertIn("中國領先的靈活用工平台", summary["core_business_summary_cn"])
        self.assertIn("關鍵風險", summary["key_risks_summary_cn"])
        self.assertIn("依賴主要客戶", summary["key_risks_summary_cn"])


if __name__ == "__main__":
    unittest.main()
