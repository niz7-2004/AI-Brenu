# Firecrawl 集成 - 快速启动指南

## ✅ 已完成的改造（六个阶段）

### Phase 1: 环境配置 ✓
- 安装：`firecrawl-py`, `python-dotenv`
- 更新：`.env` 文件（添加 `FIRECRAWL_API_KEY` 占位符）

### Phase 2: 工具模块 ✓
- 创建：`ai_pipeline/web_tools.py`
  - `fire_search(keyword, limit=4)` — 云端搜索
  - `fire_scrape(url)` — 网页爬取
  - `TOOL_DEFINITIONS` — 工具定义（供 Claude tool_use）
  - `handle_tool_call()` — 工具调用处理

### Phase 3: AI 背调改造 ✓
- 改造：`ai_pipeline/info_collector.py` 的 `collect_one()` 函数
  - 使用 Claude 的 `tool_use` 功能
  - 限制：最多 4 次搜索、6 次爬取
  - 智能调用：Claude 自主判断何时搜索/爬取

### Phase 4: MAN 打分规则 ✓
- 基于真实网页数据判断 M/A/N
- 支持中文输出（summary, product_interest, man_reason 等）

### Phase 5: 文件输出规范 ✓
- 支持 28 个字段的完整 JSON 输出
- 自动记录来源 URL

### Phase 6: 错误处理 ✓
- 内置调用计数和超限保护
- 失败降级处理

---

## 🚀 现在需要做什么

### 步骤 1: 配置 Firecrawl API Key（必须）

获取 API Key：
1. 访问 https://firecrawl.dev
2. 注册账户
3. 获取 API Key

配置到 `.env`：
```bash
# 编辑 /Users/nick/Desktop/背调/.env
ANTHROPIC_API_KEY=sk-ant-...（已有）
FIRECRAWL_API_KEY=fc-...（填入你的 key）
```

### 步骤 2: 验证安装（可选但推荐）

```bash
cd /Users/nick/Desktop/背调
.venv/bin/python -c "
from ai_pipeline.web_tools import TOOL_DEFINITIONS
print('✓ Firecrawl 工具已准备好')
print('✓ 可用工具:', [t['name'] for t in TOOL_DEFINITIONS])
"
```

### 步骤 3: 运行测试背调

#### 方式 A：命令行（推荐先用这个）
```bash
cd /Users/nick/Desktop/背调
.venv/bin/python 开始背调.py --run-ai --top 1
```

这会：
1. 读取 `input/待背调客户.xlsx` 的第 1 个客户
2. 使用 Firecrawl 云端搜索和爬取网页
3. 输出结果到 `ai_pipeline/output/`
4. 显示背调过程中的搜索/爬取日志

#### 方式 B：网页前端（推荐用于单个客户）
```bash
cd /Users/nick/Desktop/背调/webapp
python server.py
# 然后在浏览器中访问 http://localhost:5000
# 输入客户信息后点击"开始背调"
```

### 步骤 4: 查看结果

背调完成后，检查：
- 📊 `ai_pipeline/output/客户资料搜集表.xlsx` — 最终表格
- 📋 `ai_pipeline/output/执行总结.txt` — 执行摘要
- 🔗 输出中的 `sources` 字段 — 所有来源 URL

---

## 📊 工作流程示例

假设你要背调一个墨西哥冰淇淋机供应商：

```bash
# 1. 准备输入数据
input/待背调客户.xlsx:
  客户名: "冰淇淋设备商"
  电话: "+52 1 55 5431 7480"
  公司: "墨西哥某公司"
  国家: "Mexico"
  产品: "冰淇淋机"

# 2. 运行背调
.venv/bin/python 开始背调.py --run-ai --top 1

# 3. 背调过程（控制台输出）
[搜集] 1/1 冰淇淋设备商
  🔍 Firecrawl 搜索：墨西哥冰淇淋机公司 (limit=3)
  ✓ 搜索成功，找到 3 条结果
  🌐 Firecrawl 爬取：https://example.com
  ✓ 爬取成功，获得 15230 字符内容
  🔍 Firecrawl 搜索：公司名 LinkedIn
  ✓ 搜索成功，找到 3 条结果
  [联网] 搜索 2 次 | found=yes

# 4. 查看结果
cat ai_pipeline/output/客户资料搜集表.xlsx
# 看到已填充的字段：
# - biz_name: "公司正式名"
# - website: "https://example.com"
# - size: "员工数 150-200 人"
# - summary: "墨西哥主要冰淇淋机制造商，产品覆盖北美和中美地区"
# - product_interest: "采购制冷设备和生产线"
# - man: "MAN" （M=大公司，A=决策人，N=有采购意向）
# - sources: ["https://example.com", "https://linkedin.com/company/..."]
```

---

## ⚠️ 注意事项

### 网络要求
- 需要稳定的互联网连接（Firecrawl 是云端服务）
- 可能需要代理（如果在中国境内）

### API 配额
- 搜索：每个客户最多 4 次（低成本）
- 爬取：每个客户最多 6 次（中等成本）
- 建议先用 `--top 5` 测试成本

### 网站兼容性
- 大多数现代网站都能爬取（HTML + JavaScript 渲染）
- 某些被严格反爬虫保护的网站可能失败（但其他来源信息仍会保留）

### 时间成本
- 单个客户背调时间：30-120 秒（取决于网站加载速度）
- 建议不要同时发起太多背调任务

---

## 🔧 高级用法

### 调整搜索和爬取限制

编辑 `ai_pipeline/info_collector.py` 的 `collect_one()` 函数：
```python
max_searches = 4  # 改为 6 增加搜索次数
max_scrapes = 6   # 改为 8 增加爬取次数
max_turns = 10    # tool_use 循环次数
```

### 批量背调并导出

```bash
# 背调前 50 个客户，输出到 Excel
.venv/bin/python 开始背调.py --run-ai --top 50

# 结果在：
# ai_pipeline/output/客户资料搜集表.xlsx
# ai_pipeline/output/客户分析结果.xlsx
```

### 只运行特定 Sheet

```bash
# 只读取 Sheet1 和 Sheet2
.venv/bin/python 开始背调.py --run-ai --sheets "Sheet1,Sheet2" --top 20
```

---

## 📝 文档参考

详细文档见：`ai_pipeline/FIRECRAWL_INTEGRATION.md`

包含内容：
- 完整的工作流程说明
- 故障排除指南
- 成本控制建议
- 相关文件清单

---

## ✨ 下一步建议

1. **立即做**
   - [ ] 配置 `FIRECRAWL_API_KEY` 到 `.env`
   - [ ] 运行单个客户测试：`.venv/bin/python 开始背调.py --run-ai --top 1`
   - [ ] 检查输出结果和日志

2. **验证后做**
   - [ ] 准备 10-20 个客户数据进行试运行
   - [ ] 观察成本（Firecrawl 和 Claude API）
   - [ ] 根据效果调整搜索/爬取次数限制

3. **优化和部署**
   - [ ] 如需更改 MAN 打分规则，编辑系统提示词
   - [ ] 考虑添加自定义字段或输出格式
   - [ ] 集成到你的日常工作流程

---

**问题？** 
- 查阅详细文档：`ai_pipeline/FIRECRAWL_INTEGRATION.md`
- 检查代码注释：`ai_pipeline/web_tools.py` 和 `info_collector.py`

**祝 AI 背调顺利！** 🚀
