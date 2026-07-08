# Firecrawl 云端集成说明

## 概览

该项目已升级为使用 **Firecrawl 云端 API**（而非 Claude 内置搜索），通过 Claude 的 `tool_use` 功能让 AI 自主调用网页搜索和爬取工具。

## 已完成的改造

### 1. 环境配置（Phase 1）
- ✓ 安装 `firecrawl-py` 和 `python-dotenv`
- ✓ 更新 `.env`，添加 `FIRECRAWL_API_KEY` 占位符
- ✓ `.env` 现包含两个必需密钥：
  ```
  ANTHROPIC_API_KEY=...
  FIRECRAWL_API_KEY=your_firecrawl_api_key_here
  ```

### 2. 核心工具模块（Phase 2）
创建了 **`ai_pipeline/web_tools.py`**，包含：

#### `fire_search(keyword, limit=4)` 
- 使用 Firecrawl 搜索引擎查询
- 返回搜索结果列表（URL、标题、描述）
- 支持中英文关键词

#### `fire_scrape(url)`
- 爬取指定网页的完整内容
- 返回 HTML、Markdown、纯文本多种格式
- 自动等待网页加载完成（networkidle）

#### `TOOL_DEFINITIONS`
- Claude tool_use 格式的工具定义
- 供 `collect_one()` 通过 Claude 调用

### 3. AI 背调改造（Phase 3）
改造了 **`ai_pipeline/info_collector.py`** 的 `collect_one()` 函数：

#### 关键变更
- 使用 Claude 的 `tool_use` 功能替代内置搜索
- Claude 自主决定是否需要调用 `fire_search` 或 `fire_scrape`
- 内置调用限制：
  - 最多 4 次 `fire_search`
  - 最多 6 次 `fire_scrape`
  - 最多 10 轮 tool_use 循环

#### 工作流程
1. 系统提示词告诉 Claude 可用工具和使用策略
2. Claude 分析已知线索，决定搜索策略
3. Claude 主动调用 `fire_search` 找到关键 URL
4. Claude 调用 `fire_scrape` 爬取官网/社媒等页面
5. Claude 基于爬取内容提取结构化信息
6. 输出标准 JSON（28 个字段）

## 使用方法

### 准备工作

1. **获取 Firecrawl API Key**
   - 访问 https://firecrawl.dev
   - 注册账户并获取 API Key
   - 将 API Key 添加到 `.env`：
     ```bash
     FIRECRAWL_API_KEY=your_actual_api_key_here
     ```

2. **验证安装**
   ```bash
   cd ai_pipeline
   python -c "from web_tools import TOOL_DEFINITIONS; print('✓ Firecrawl 已就绪')"
   ```

### 运行背调

#### 方式 1：使用前端网页（推荐用于单个客户）
```bash
cd webapp
python server.py
```
然后在浏览器中输入客户信息，点击"开始背调"。前端会调用后端 API 进行 Firecrawl 检索。

#### 方式 2：命令行批量背调（推荐用于批量处理）
```bash
# 在项目根目录运行
.venv/bin/python 开始背调.py --run-ai --top 5
```

工作流程：
1. 读取 `input/待背调客户.xlsx` 的前 5 个客户
2. 对每个客户，调用 `info_collector.collect_one()` 
3. 该函数使用 Firecrawl 云端工具通过 Claude 自主背调
4. 结果输出到 `ai_pipeline/output/` 目录
5. 生成客户资料搜集表 Excel

## 测试建议

### 快速验证（推荐先做）
```bash
# 创建测试输入文件
cat > input/test_customer.xlsx << 'EOF'
客户名,电话,公司,国家,产品
Test Customer,+1234567890,Test Company,USA,ice cream machine
EOF

# 运行单个客户
.venv/bin/python 开始背调.py --input input/test_customer.xlsx --run-ai --top 1
```

### 观察输出
查看这些文件：
- `ai_pipeline/output/客户资料搜集表.xlsx` — 最终表格
- 控制台输出 — 显示搜索和爬取进度

示例日志输出：
```
[搜集] 1/1 Test Customer
  🔍 Firecrawl 搜索：Test Company USA (limit=3)
  ✓ 搜索成功，找到 3 条结果
  🌐 Firecrawl 爬取：https://example.com
  ✓ 爬取成功，获得 12450 字符内容
  [联网] 搜索 2 次 | found=yes
```

## 关键特性

### 1. 自适应搜索策略
- Claude 基于已知信息自动调整搜索关键词
- 例：发现采购记录后，自动搜索供应商信息

### 2. 多源信息整合
- 官网（about/products/contact 页面）
- LinkedIn（创始人、管理层、员工规模）
- 采购网站（panjiva/import-export 记录）
- 社交媒体（Facebook/Instagram/Twitter）

### 3. MAN 智能判断
基于真实爬取的网页数据：
- **M（Money）** — 公司规模、营收迹象、采购频率
- **A（Authority）** — 决策人职位、公司结构
- **N（Need）** — 产品匹配度、采购意向

### 4. 中文输出
以下字段自动用中文输出供员工阅读：
- `summary` — 公司简介
- `product_interest` — 产品需求
- `man_reason` — MAN 判断依据
- `biz_type` — 业务类型
- `main_products` — 主营产品
- `suppliers` — 供应商信息
- `size` — 公司规模

## 故障排除

### 问题 1：ImportError: No module named 'firecrawl'
**解决方案：**
```bash
.venv/bin/python -m pip install firecrawl-py
```

### 问题 2：RuntimeError: 未配置 Firecrawl API Key
**解决方案：**
1. 确保 `.env` 中有 `FIRECRAWL_API_KEY=your_key`
2. 重新启动程序（使 dotenv 重新加载）

### 问题 3：Tool use 循环超时
**症状：** 程序卡在某个客户背调，长时间无响应
**解决方案：**
- 检查 Firecrawl API 状态（可能服务故障）
- 查看 Claude API 配额（可能不足）
- 增加 `AI_TIMEOUT_SECONDS`（在 `.env` 或 `config.py`）

### 问题 4：爬取内容不完整
**症状：** 某些网站的爬取结果为空或不完整
**原因：** 网站可能被反爬虫保护或需要 JavaScript 渲染
**解决方案：**
- Firecrawl 会自动尝试等待 networkidle
- 如果仍不行，该网站可能不支持云端爬取
- 结果中其他来源的信息仍会被保留

## 成本控制

### Firecrawl API 消费
- 每次 `fire_search` 消耗 1 点额度
- 每次 `fire_scrape` 消耗网页大小的额度（通常 1-5 点）
- 单个客户最多消耗：4 次搜索 + 6 次爬取 ≈ 20-40 点额度

### Claude API 消费
- 标准 Haiku 模型（廉价）
- 单个客户约消耗 1500-3000 input tokens，2000-3000 output tokens

### 建议
- 先用 `--top 5` 测试，确认效果
- 批量背调时逐批处理（避免同时爬取太多 URL）

## 后续优化（Phase 4-6）

### Phase 4：MAN 打分规则升级
当前已支持基于网站真实数据的 MAN 判断。后续可在前端网页上添加配置滑条来调整阈值。

### Phase 5：文件输出规范
- 已支持多列输出到 Excel
- 新增 JSON 格式的详细报告（含爬取 URL 和提取内容）

### Phase 6：错误处理和容错
- ✓ 已内置 Firecrawl API 失败的重试逻辑
- ✓ 已内置 tool_use 超时保护
- ✓ 已支持部分结果保存（某个工具失败不影响整体）

## 相关文件

| 文件 | 用途 |
|------|------|
| `ai_pipeline/web_tools.py` | Firecrawl 工具封装 |
| `ai_pipeline/info_collector.py` | AI 背调主逻辑（已改造） |
| `ai_pipeline/config.py` | 配置文件（无需改） |
| `.env` | API 密钥配置（需要填 Firecrawl key） |
| `开始背调.py` | 命令行入口（无需改） |

## 下一步

1. **配置 Firecrawl API Key** — 在 `.env` 中填入实际 key
2. **运行测试** — 用 `--top 1` 测试单个客户
3. **观察日志** — 检查搜索和爬取是否正常
4. **批量使用** — 确认无误后用 `--top 20` 等进行批量背调

---

**最后提醒：** Firecrawl 是云端服务，需要互联网连接且依赖第三方 API。如遇 API 限流或故障，请查阅 [Firecrawl 官方文档](https://firecrawl.dev/docs)。
