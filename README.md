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

## 可选：招股书摘要

加入 `--enrich-prospectus` 后，会下载相关 Full Version PDF，并用规则提取上市规则、核心业务、关键风险和行业概览等字段：

```bash
.venv/bin/python scraper/hkipo_weekly_lifecycle_tracker.py \
  --period last-trading-week \
  --headless \
  --no-debug \
  --enrich-prospectus
```

首次试跑可以用 `--enrich-limit 3` 限制最多处理三份 PDF。

## 自定义日期

```bash
.venv/bin/python scraper/hkipo_weekly_lifecycle_tracker.py \
  --start-date 2026-08-03 \
  --end-date 2026-08-07 \
  --headless \
  --no-debug
```

## 测试

```bash
.venv/bin/python -m pytest tests/test_scraper_outputs.py -q
```

生成的 Excel、调试文件、下载缓存和本地 Python 环境均由 `.gitignore` 排除，不会上传到 GitHub。
