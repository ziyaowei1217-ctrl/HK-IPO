# HK IPO Weekly Excel Tracker

从港交所公开页面抓取港股 IPO 生命周期事件，并生成一个统一的周度 Excel 工作簿。

## 功能

- 抓取首次递表、更新递表、聆讯后资料集、整体协调人公告和正式上市事件
- 补充股票代码、保荐人、募资与上市表现等可获取字段
- 按事件 ID 去重，重复运行同一周期不会重复累积记录
- 固定生成完整工作表结构，某个阶段没有记录时也保留表头
- 可选下载招股书并生成规则式业务、行业和风险摘要

## 安装

需要 Python 3.12 或兼容版本。

```bash
python3 -m venv .venv
.venv/bin/python -m pip install --upgrade pip
.venv/bin/python -m pip install -r scraper/requirements.txt
.venv/bin/playwright install chromium
```

## 生成上一个交易周的 Excel

```bash
.venv/bin/python scraper/hkipo_weekly_lifecycle_tracker.py \
  --period last-trading-week \
  --headless \
  --no-debug
```

结果保存在：

```text
outputs/hkipo_weekly_<开始日期>_to_<结束日期>.xlsx
```

工作簿固定包含：

- `All Events`
- `Initial Filings`
- `Updated Filings`
- `PHIP`
- `OC Announcements`
- `Listed`

## 有Excel文件后可以直接把文件以及模版tex文件放入任意ai（gemini，chatgpt，deepseek等）让其整合及补充或验证
