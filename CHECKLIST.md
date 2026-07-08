# ✅ Firecrawl 集成改造 - 完成清单

## 代码改造

- [x] **Phase 1 - 环境配置**
  - [x] 安装 `firecrawl-py` 和 `python-dotenv`
  - [x] 更新 `.env` 文件，添加 `FIRECRAWL_API_KEY` 占位符
  - [x] 验证包安装成功

- [x] **Phase 2 - 创建 web_tools.py**
  - [x] 实现 `fire_search()` 函数
  - [x] 实现 `fire_scrape()` 函数
  - [x] 定义 `TOOL_DEFINITIONS` for tool_use
  - [x] 实现 `handle_tool_call()` 处理器
  - [x] 添加测试和文档注释

- [x] **Phase 3 - 改造 info_collector.py**
  - [x] 导入 `web_tools` 模块
  - [x] 改造 `collect_one()` 使用 tool_use
  - [x] 实现 AI Agent 循环（最多 10 轮）
  - [x] 添加搜索和爬取限制（4+6）
  - [x] 更新 `SYSTEM_PROMPT_CLAUDE`
  - [x] 处理工具调用响应

- [x] **Phase 4 - MAN 打分规则**
  - [x] 更新系统提示词中的 MAN 判断逻辑
  - [x] 强调基于真实网页数据的判断
  - [x] 保留特殊规则（仅电话→man）

- [x] **Phase 5 - 文件输出规范**
  - [x] 保持 28 个字段的输出
  - [x] 指定中文输出字段
  - [x] 添加 sources 字段记录来源 URL

- [x] **Phase 6 - 错误处理**
  - [x] 添加调用计数保护
  - [x] 添加异常捕获
  - [x] 实现容错输出

## 文档

- [x] 创建 `FIRECRAWL_QUICKSTART.md` - 快速启动指南
- [x] 创建 `ai_pipeline/FIRECRAWL_INTEGRATION.md` - 详细技术文档
- [x] 创建 `IMPLEMENTATION_SUMMARY.txt` - 改造总结
- [x] 创建本清单 - `CHECKLIST.md`

## 验证

- [x] 模块导入测试通过
- [x] 工具定义正确解析
- [x] 代码无语法错误
- [x] 文件创建完整

## 用户需要做的

⚠️ **立即执行（强制）**
1. [ ] 获取 Firecrawl API Key：https://firecrawl.dev
2. [ ] 编辑 `.env`，填入 `FIRECRAWL_API_KEY=你的key`
3. [ ] 保存文件

**推荐执行（测试）**
4. [ ] 运行单个客户测试：
   ```bash
   .venv/bin/python 开始背调.py --run-ai --top 1
   ```
5. [ ] 检查输出结果
6. [ ] 查看日志中的搜索/爬取进度

**可选执行（优化）**
7. [ ] 阅读详细文档了解高级选项
8. [ ] 调整搜索/爬取限制（如需）
9. [ ] 准备批量客户数据

## 快速参考

### 文件位置
```
/Users/nick/Desktop/背调/
├── .env                              # API 密钥配置（需填 Firecrawl key）
├── FIRECRAWL_QUICKSTART.md          # 快速启动
├── IMPLEMENTATION_SUMMARY.txt        # 改造总结
├── CHECKLIST.md                      # 本文件
└── ai_pipeline/
    ├── web_tools.py                 # ✨ 新建：Firecrawl 工具
    ├── info_collector.py            # 已改造：支持 tool_use
    └── FIRECRAWL_INTEGRATION.md      # 详细文档
```

### 命令参考
```bash
# 单个客户测试
.venv/bin/python 开始背调.py --run-ai --top 1

# 批量背调（前 20 个）
.venv/bin/python 开始背调.py --run-ai --top 20

# 网页前端（单个客户）
cd webapp && python server.py
# 然后访问 http://localhost:5000
```

### 关键约束
- Firecrawl 搜索：最多 4 次/客户
- Firecrawl 爬取：最多 6 次/客户
- Tool_use 循环：最多 10 轮
- 单个客户耗时：30-120 秒

## 故障排除速查

| 问题 | 解决方案 |
|------|--------|
| `No module named 'firecrawl'` | `pip install firecrawl-py` |
| `FIRECRAWL_API_KEY not found` | 在 `.env` 中填入 key |
| 爬取超时 | 增加 `AI_TIMEOUT_SECONDS` |
| 某网站无法爬取 | 正常现象，其他来源信息仍可用 |
| 输出为空 | 检查网络连接和 API 配额 |

## 成功标志

✅ 以下任一表示改造成功：

1. 命令行输出显示：
   ```
   🔍 Firecrawl 搜索：xxx
   ✓ 搜索成功
   🌐 Firecrawl 爬取：xxx
   ✓ 爬取成功
   ```

2. 生成的 Excel 包含：
   - `biz_name` 不为空
   - `website` 不为空
   - `summary` 用中文写的
   - `man` 为 MAN/mAn/man 等

3. 日志末尾显示：
   ```
   [联网] 搜索 X 次 | found=yes
   ```

## 📝 后续任务（可选）

- [ ] 调整 MAN 阈值滑条（前端网页）
- [ ] 添加自定义搜索关键词
- [ ] 集成多进程并发（加速批量背调）
- [ ] 添加定时任务（每天自动背调新客户）
- [ ] 导出定制化报告格式

---

**改造完成日期：2026-07-07**  
**状态：✅ 就绪，等待用户配置 API Key**
