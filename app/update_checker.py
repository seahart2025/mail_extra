# -*- coding: utf-8 -*-
"""
update_checker.py —— 检查更新

从官网取一份版本清单（JSON），和本机 APP_BUILD 比大小。
清单格式（放在 UPDATE_URLS 上即可）：

    {
      "version": "2026年12月版",
      "build":   20261213,
      "date":    "2026-12-13",
      "url":     "http://ai.excelyun.cn/mail_extra/download.asp",
      "notes":   "1. 支持发票附件；2. 自动回复"
    }

原则：取不到就诚实说取不到，绝不假装「已是最新」——那等于骗人。
"""
from __future__ import annotations

import json
import urllib.error
import urllib.request

from config import APP_BUILD, APP_VERSION, UPDATE_URL, UPDATE_URLS


def _explain(exc: Exception) -> str:
    """把底层异常翻译成用户看得懂的一句话，别甩裸英文给用户。"""
    text = str(exc)
    low = text.lower()
    if "timed out" in low or "timeout" in low:
        return "连接官网超时（服务器没响应，或本机网络访问不了这个地址）"
    if "name or service not known" in low or "getaddrinfo" in low or "nodename" in low:
        return "域名解析失败（本机 DNS 解析不了官网域名）"
    if "certificate" in low or "ssl" in low:
        return "HTTPS 证书校验没通过（官网证书过期或不被信任）"
    if "connection refused" in low:
        return "官网拒绝连接（服务器没在监听这个端口）"
    if "503" in text or "502" in text or "504" in text:
        return "官网暂时不可用（服务器返回网关错误）"
    if "404" in text:
        return "官网找不到版本清单文件（清单没上传或路径不对）"
    return text[:160]


def check_for_update(current_build: str = APP_BUILD,
                     current_version: str = APP_VERSION,
                     url=UPDATE_URL,
                     timeout: int = 8) -> dict:
    """返回 {status: newer|latest|unknown, info: dict, error: str}。

    url 可以是单个地址，也可以是一组地址；按顺序试，第一个取到就用。
    这样官网将来换了协议或目录，只要把新地址加进列表就行，
    老版本程序仍能靠剩下的地址取到清单。
    """
    if isinstance(url, str):
        urls = (url,)
    else:
        urls = tuple(url) or UPDATE_URLS

    failures: list[str] = []
    for one in urls:
        request = urllib.request.Request(
            one, headers={"User-Agent": f"MailCollector/{current_build}",
                          "Cache-Control": "no-cache"})
        try:
            with urllib.request.urlopen(request, timeout=timeout) as response:
                raw = response.read(64 * 1024)
            info = json.loads(raw.decode("utf-8", "ignore"))
            if not isinstance(info, dict):
                raise ValueError("版本清单格式不对（应为 JSON 对象）")
        except Exception as exc:
            failures.append(f"{_explain(exc)}（{one}）")
            continue

        remote_build = str(info.get("build") or "").strip()
        if remote_build.isdigit() and str(current_build).isdigit():
            newer = int(remote_build) > int(current_build)
        else:
            # 没给 build 就退回比版本号文本：只要不同就提示去看看
            remote_version = str(info.get("version") or "").strip()
            newer = bool(remote_version) and remote_version != current_version
        return {"status": "newer" if newer else "latest", "info": info, "error": ""}

    # 所有地址都失败，把每一条的原因都带上，便于排查到底卡在哪
    return {"status": "unknown", "info": {}, "error": "；".join(failures)}
