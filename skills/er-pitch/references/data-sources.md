# 数据源

## 取数顺序

前一步能解决，就走前一步：

1. **iFinD 结构化接口**：行情、市值、股本、估值、三表、比率、股东、事件、一致预期。
2. **公司披露**：年报、中报、招股书、业绩公告、分部、客户、订单、KPI、指引。
3. **交易所与监管文件**：公告原件、问询回复、监管信息。
4. **同业可比公司的年报、中报、招股书**：按业务定义、报告期、会计口径选可比。
5. **可靠二手**：用于定位原文，或明确标注二手。
6. **公开路径走完仍取不到**：进缺口表，说明影响。

## iFinD 工具（用当前环境暴露的完整 MCP 名称）

- **A 股**：`get_stock_summary`、`get_stock_financials`、`get_stock_performance`、`get_stock_info`、`get_stock_shareholders`、`get_stock_events`、`get_risk_indicators`、`search_stocks`、`stock_highfreq_quotes`
- **港股 / 美股**：`global_stock_profile`、`global_stock_financial`、`global_stock_quotes`、`global_stock_events`、`search_global_stocks`
- **指数 / 行业 / 宏观**：`index_data`、`sector_data`、`search_edb` / `get_edb_data`
- **新闻公告**：`search_news`、`search_notice`、`search_trending_news`

查询写死日期范围 `YYYYMMDD-YYYYMMDD`；财务指标写报告期；查询收窄到证券、指标、期间。

## 官方入口

- A 股：巨潮 `cninfo.com.cn`、沪深交易所
- 港股：`hkexnews.hk`
- 美股：`sec.gov/edgar`
- 宏观行业：`stats.gov.cn`、`miit.gov.cn`、`customs.gov.cn`

`WebFetch` 遇到官方站点拦截时，用 `curl -L -A "Mozilla/5.0" -o` 直连下载公告 PDF。

## PDF 走 MinerU

```bash
python scripts/mineru_parse.py <pdf> --out <输出目录>
```

解析后用 `tools/arq.py` 定位原文和表格：

```bash
python tools/arq.py list
python tools/arq.py outline annual2025
python tools/arq.py find annual2025 "NON-CURRENT ASSETS"
python tools/arq.py read annual2025 232329 --chars 6000
python tools/arq.py table annual2025 232329
```

年报里的数字和文字，经 `arq.py` 取出并落到证据表，证据能写清「哪份文件、字符位置多少」，方便复核。

## 常见口径坑

| 指标 | 坑 | 处理 |
| --- | --- | --- |
| 管理费用率 | iFinD「管理费用」可能含研发 | 用原始金额自己拆 |
| 营业利润 | 可能不等于公司报表口径 | 以公司报表为准，全文统一 |
| TTM 收入 | 不能中期 × 2 | 上年全年 + 本期累计 − 上年同期累计 |
| 市值 / EV | 港元市值配人民币收入；少数股东权益；净债务 | 先换币种；EV = 市值 + 净债务 + 少数股东权益 |
| 股数 / 单位 | 总股本、流通股、稀释后、A/H；百万/亿 | 明确用哪个，全文统一 |
| 分部 vs 整体 | 子市场份额当整体份额 | 明确市场边界和分母 |
| 一致预期 | 单家券商或媒体摘要写成「市场共识」 | 标明机构名和日期；没有共识就说没有 |

## 股权、诉讼与知识产权的取数

- 股权、实控人、子公司、对外投资：年报/招股书股东章节、`get_stock_shareholders`。
- 高管履历：招股书/年报董监高章节、`get_stock_events`。
- 诉讼、被执行、失信：交易所与公司公告、`search_notice`、官方司法网站。
- 专利商标：国家知识产权局、公司公告。
