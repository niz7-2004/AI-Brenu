"""
Firecrawl 云端网页查询和爬取工具。

提供两个主要函数供 Claude AI 通过 tool_use 调用：
- fire_search(keyword, limit=4): 基于关键词搜索网页
- fire_scrape(url): 爬取指定网页内容
"""
import os
import json
from typing import Optional, List, Dict, Any
from dotenv import load_dotenv

# 加载 .env 配置
load_dotenv()

FIRECRAWL_API_KEY = os.getenv("FIRECRAWL_API_KEY", "").strip()

# 延迟导入，避免初始化时就需要 API key
_fc_client = None


def _get_firecrawl_client():
    """获取 Firecrawl 客户端（单例）"""
    global _fc_client
    if _fc_client is None:
        if not FIRECRAWL_API_KEY:
            raise RuntimeError(
                "未配置 Firecrawl API Key。"
                "请在项目根目录 .env 中设置 FIRECRAWL_API_KEY。"
            )
        try:
            from firecrawl import FirecrawlApp
            _fc_client = FirecrawlApp(api_key=FIRECRAWL_API_KEY)
        except ImportError:
            raise RuntimeError(
                "firecrawl 包未安装。请运行: pip install firecrawl-py"
            )
    return _fc_client


def fire_search(keyword: str, limit: int = 4) -> List[Dict[str, Any]]:
    """
    使用 Firecrawl 云端搜索功能查询关键词，返回搜索结果列表。

    参数：
    - keyword: 搜索关键词（中文/英文均可）
    - limit: 返回结果数量（默认4个）

    返回：
    搜索结果列表，每个元素包含：
    {
        "url": "https://example.com",
        "title": "页面标题",
        "description": "页面描述"
    }
    """
    try:
        fc = _get_firecrawl_client()
        print(f"  🔍 Firecrawl 搜索：{keyword} (limit={limit})")

        # 调用 Firecrawl 搜索 API - 返回 SearchData 对象
        result = fc.search(keyword, limit=limit)

        # SearchData 对象有 web, news, images 等属性
        # web 是网页搜索结果列表
        search_results = result.web if hasattr(result, "web") else []

        # 标准化输出格式
        normalized = []
        for item in search_results[:limit]:
            # SearchResult 对象有 url, title, description 等属性
            url = item.url if hasattr(item, "url") else item.get("url", "")
            title = item.title if hasattr(item, "title") else item.get("title", "")
            description = item.description if hasattr(item, "description") else item.get("description", "")

            if url:  # 只有有 URL 才算有效结果
                normalized.append({
                    "url": str(url),
                    "title": str(title),
                    "description": str(description),
                })

        print(f"  ✓ 搜索成功，找到 {len(normalized)} 条结果")
        return normalized

    except Exception as e:
        print(f"  ✗ Firecrawl 搜索失败：{e}")
        return []


def fire_scrape(url: str, timeout: int = 30) -> Dict[str, Any]:
    """
    使用 Firecrawl 云端爬取功能获取网页内容。

    参数：
    - url: 要爬取的网页 URL
    - timeout: 超时时间（秒）

    返回：
    {
        "url": "网页URL",
        "title": "网页标题",
        "content": "网页正文内容（已清理）",
        "markdown": "Markdown 格式内容",
        "extract": {...},  # 结构化数据（如有）
    }
    """
    try:
        fc = _get_firecrawl_client()
        print(f"  🌐 Firecrawl 爬取：{url}")

        # 调用 Firecrawl 爬取 API - 使用 **kwargs 传递参数
        result = fc.scrape_url(
            url,
            formats=["markdown"],  # 返回 markdown 格式
            timeout=timeout,
            wait_for="networkidle",  # 等待网页加载完成
        )

        # result 是一个对象，有 success, data 等属性
        if hasattr(result, "success") and result.success:
            data = result.data if hasattr(result, "data") else {}
        else:
            data = {}

        # 标准化输出
        url_val = data.get("url") if isinstance(data, dict) else (data.url if hasattr(data, "url") else url)
        title_val = data.get("title", "") if isinstance(data, dict) else (data.title if hasattr(data, "title") else "")
        content_val = data.get("content", "") or data.get("text", "") if isinstance(data, dict) else (data.content if hasattr(data, "content") else "")
        markdown_val = data.get("markdown", "") if isinstance(data, dict) else (data.markdown if hasattr(data, "markdown") else "")

        output = {
            "url": str(url_val),
            "title": str(title_val),
            "content": str(content_val),
            "markdown": str(markdown_val),
            "extract": {},
        }

        content_len = len(output.get("content", ""))
        print(f"  ✓ 爬取成功，获得 {content_len} 字符内容")
        return output

    except Exception as e:
        print(f"  ✗ Firecrawl 爬取失败：{e}")
        return {
            "url": url,
            "title": "",
            "content": "",
            "markdown": "",
            "extract": {},
        }


def fire_scrape_batch(urls: List[str], max_concurrent: int = 3) -> List[Dict[str, Any]]:
    """
    批量爬取多个 URL（可控并发数）。

    参数：
    - urls: URL 列表
    - max_concurrent: 最大并发数（默认3）

    返回：
    爬取结果列表
    """
    results = []
    for url in urls:
        result = fire_scrape(url)
        results.append(result)
    return results


# ============ Tool Definitions for Claude tool_use ============
# 这些定义用于 Claude 的 tool_use 功能，让 Claude 能自主调用这两个函数

TOOL_DEFINITIONS = [
    {
        "name": "fire_search",
        "description": "使用 Firecrawl 云端搜索功能查询网页（支持中英文关键词）",
        "input_schema": {
            "type": "object",
            "properties": {
                "keyword": {
                    "type": "string",
                    "description": "搜索关键词，可以是中文或英文。例如：'墨西哥冰淇淋设备', 'Mexico ice cream machine supplier'"
                },
                "limit": {
                    "type": "integer",
                    "description": "返回结果数量，默认4个，范围1-10",
                    "default": 4
                }
            },
            "required": ["keyword"]
        }
    },
    {
        "name": "fire_scrape",
        "description": "使用 Firecrawl 云端爬取功能获取指定网页的完整内容（HTML/Markdown/文本）",
        "input_schema": {
            "type": "object",
            "properties": {
                "url": {
                    "type": "string",
                    "description": "要爬取的网页 URL，必须是完整的 http:// 或 https:// 开头的地址"
                }
            },
            "required": ["url"]
        }
    }
]


def handle_tool_call(tool_name: str, tool_input: Dict[str, Any]) -> str:
    """
    处理 Claude 的 tool_use 调用，执行相应的 Firecrawl 操作。

    参数：
    - tool_name: 工具名称（'fire_search' 或 'fire_scrape'）
    - tool_input: 工具输入参数字典

    返回：
    工具执行结果的 JSON 字符串
    """
    try:
        if tool_name == "fire_search":
            keyword = tool_input.get("keyword", "").strip()
            limit = min(int(tool_input.get("limit", 4)), 10)  # 限制最多10条

            if not keyword:
                return json.dumps({"error": "keyword 不能为空"}, ensure_ascii=False)

            results = fire_search(keyword, limit=limit)
            return json.dumps({"success": True, "results": results}, ensure_ascii=False)

        elif tool_name == "fire_scrape":
            url = tool_input.get("url", "").strip()

            if not url:
                return json.dumps({"error": "url 不能为空"}, ensure_ascii=False)

            # 补充 http:// 前缀（如果缺失）
            if not url.startswith(("http://", "https://")):
                url = "https://" + url

            result = fire_scrape(url)
            return json.dumps(result, ensure_ascii=False)

        else:
            return json.dumps({"error": f"未知工具：{tool_name}"}, ensure_ascii=False)

    except Exception as e:
        return json.dumps({"error": str(e)}, ensure_ascii=False)


if __name__ == "__main__":
    # 简单的测试代码
    print("Web Tools 模块已加载。供 info_collector.py 调用。")
