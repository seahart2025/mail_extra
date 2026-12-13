# -*- coding: utf-8 -*-
"""
update_checker.py —— 检查更新

从官网取一份版本清单（JSON），和本机 APP_BUILD 比大小。
清单格式（放在 UPDATE_URL 上即可）：

    {
      "version": "2026年12月版",
      "build":   20261213,
      "date":    "2026-12-13",
      "url":     "https://ai.excelyun.cn/... 下载页",
      "notes":   "1. 支持发票附件；2. 自动回复"
    }

原则：取不到就诚实说取不到，绝不假装「已是最新」——那等于骗人。
"""
from __future__ import annotations

import json
import urllib.request

from config import APP_BUILD, APP_VERSION, UPDATE_URL


def check_for_update(current_build: str = APP_BUILD,
                     current_version: str = APP_VERSION,
                     url: str = UPDATE_URL,
                     timeout: int = 6) -> dict:
    """返回 {status: newer|latest|unknown, info: dict, error: str}。"""
    request = urllib.request.Request(
        url, headers={"User-Agent": f"MailCollector/{current_build}",
                      "Cache-Control": "no-cache"})
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            raw = response.read(64 * 1024)
        info = json.loads(raw.decode("utf-8", "ignore"))
        if not isinstance(info, dict):
            raise ValueError("版本清单格式不对（应为 JSON 对象）")
    except Exception as exc:
        return {"status": "unknown", "info": {}, "error": str(exc)}

    remote_build = str(info.get("build") or "").strip()
    if remote_build.isdigit() and str(current_build).isdigit():
        newer = int(remote_build) > int(current_build)
    else:
        # 没给 build 就退回比版本号文本：只要不同就提示去看看
        remote_version = str(info.get("version") or "").strip()
        newer = bool(remote_version) and remote_version != current_version
    return {"status": "newer" if newer else "latest", "info": info, "error": ""}
