# Crawler v6 API 使用说明

## 基本信息
- 内容类型：JSON 请求需设置 `Content-Type: application/json`
- 参数优先级：`JSON > 表单(multipart / urlencoded) > Query > 路径参数`
- 日期格式：前端/调用方传 `YYYY-MM-DD`，后端自动转换为 `MM/DD/YYYY`


## JSON 请求示例

> 将以下 JSON 作为请求体发送到对应路径，需设置 `Content-Type: application/json`

### 全流程（爬取 + 分析）
- 接口路径：`POST /run_crawler`

示例 A：全部银行，自动增量（不提供日期）
```json
{
  "bank": "all",
  "use_provided_dates": false
}
```

示例 B：仅美联储（FED），按日期范围并指定演讲者
```json
{
  "bank": "fed",
  "data_types": ["releases", "ecop", "speech"],
  "use_provided_dates": true,
  "releases_start_date": "2024-01-01",
  "releases_end_date": "2024-01-31",
  "ecop_start_date": "2024-01-01",
  "ecop_end_date": "2024-01-31",
  "speech_start_date": "2024-01-01",
  "speech_end_date": "2024-01-31",
  "speakers": ["Powell", "Jefferson"]
}
```

### 仅爬取
- 接口路径：`POST /crawl`

示例 C：FED 新闻稿，指定日期范围
```json
{
  "bank": "fed",
  "data_types": ["press_releases"],
  "use_provided_dates": true,
  "releases_start_date": "2024-01-01",
  "releases_end_date": "2024-01-02"
}
```

示例 D：ECB 的 MPD + 演讲，自动增量
```json
{
  "bank": "ecb",
  "data_types": ["mpd", "speeches"],
  "use_provided_dates": false
}
```

示例 E：JCB 的 CGMMO + HOEAP + 演讲，指定日期
```json
{
  "bank": "jcb",
  "data_types": ["cgmmo", "hoeap", "speeches"],
  "use_provided_dates": true,
  "cgmmo_start_date": "2024-01-01",
  "cgmmo_end_date": "2024-01-31",
  "hoeap_start_date": "2024-01-01",
  "hoeap_end_date": "2024-01-31",
  "speech_start_date": "2024-01-01",
  "speech_end_date": "2024-01-31"
}
```

示例 F：JCB 的 SOMPM，仅结束日期
```json
{
  "bank": "jcb",
  "data_types": ["sompm"],
  "use_provided_dates": true,
  "sompm_end_date": "2024-06-30"
}
```

### 仅分析
- 接口路径：`POST /analyze`

示例 G：FED 分析 新闻稿 + 经济预测
```json
{
  "bank": "fed",
  "data_types": ["press_releases", "economic_projection"]
}
```

示例 H：ECB 仅分析 MPD
```json
{
  "bank": "ecb",
  "data_types": ["mpd"]
}
```

示例 I：JCB 仅分析演讲
```json
{
  "bank": "jcb",
  "data_types": ["speeches"]
}
```

### 下载（个人分析压缩包）
- 接口路径：`POST /api/individual-analysis/download`

示例 J：FED，筛选类型与关键词并限定年月
```json
{
  "bank": "fed",
  "year": 2024,
  "month": "10",
  "data_types": ["press_release", "speech"],
  "filename_contains": ["Powell", "FOMC"]
}
```

示例 K：FED，按年份打包所有类型
```json
{
  "bank": "fed",
  "year": 2023,
  "data_types": ["press_release", "ecop", "speech"]
}
```

> 说明：下载接口的数据类型命名与爬取/分析接口不同，FED 使用 `press_release`、`ecop`、`speech`；ECB/JCB 建议用 `speech` 或结合 `filename_contains` 做筛选。
