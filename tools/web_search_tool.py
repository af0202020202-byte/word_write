from pathlib import Path
import sys

import serpapi

_project_root = Path(__file__).resolve().parent.parent
if str(_project_root) not in sys.path:
    sys.path.insert(0, str(_project_root))

from core.config import require_env


def _client():
    return serpapi.Client(api_key=require_env("SEARCH_API_KEY", project_root=_project_root))


def web_search(query: str, num_results: int = 10):
    """
    使用serpapi进行网络搜索,获取相关信息

    Args:
        query (str): 搜索查询
        num_results (int): 返回的搜索结果数量,默认为10

    returns:
        list: 搜索结果列表，每个结果包含标题、链接和摘要等信息
    """

    results = _client().search({
        "engine": "google",
        "q" : query,
        "hl": "en",
        "gl": "us",
        "google_domain": "google.com",
        "start": "0",
        "safe": "active"
    })

    return results.get("organic_results", [])[:num_results]
