# -*- coding: utf-8 -*-
"""tools/test_update.py —— 检查更新的判定逻辑（不真的连外网）"""
import io
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import update_checker as uc  # noqa: E402

FAILS: list[str] = []


class Resp(io.BytesIO):
    def __enter__(self):
        return self

    def __exit__(self, *args):
        return False


def patch(payload: bytes | None = None, error: Exception | None = None) -> None:
    def fake(request, timeout=None):
        if error:
            raise error
        return Resp(payload or b"{}")
    uc.urllib.request.urlopen = fake      # type: ignore[assignment]


def check(cond: bool, label: str) -> None:
    print(("  [通过] " if cond else "  [失败] ") + label)
    if not cond:
        FAILS.append(label)


def main() -> int:
    print("\n场景 1：官网有新版本")
    patch(json.dumps({"version": "2027年1月版", "build": 20270110,
                      "date": "2027-01-10", "url": "https://ai.excelyun.cn/x",
                      "notes": "新增发票识别"}, ensure_ascii=False).encode())
    result = uc.check_for_update("20261213", "2026年12月版", "https://ai.excelyun.cn/u.json")
    check(result["status"] == "newer", f"应判定为有新版本（{result['status']}）")
    check(result["info"].get("build") == 20270110, "能读出远端 build 号")

    print("\n场景 2：版本相同")
    patch(json.dumps({"version": "2026年12月版", "build": 20261213}).encode())
    result = uc.check_for_update("20261213", "2026年12月版", "https://x")
    check(result["status"] == "latest", "同 build 应判定为已是最新")

    print("\n场景 3：远端反而更旧")
    patch(json.dumps({"version": "旧", "build": 20261001}).encode())
    check(uc.check_for_update("20261213", "x", "https://x")["status"] == "latest",
          "远端更旧不应提示更新")

    print("\n场景 4：清单没写 build，退回比版本号")
    patch(json.dumps({"version": "2027年1月版"}, ensure_ascii=False).encode())
    check(uc.check_for_update("20261213", "2026年12月版", "https://x")["status"] == "newer",
          "版本号不同时提示去看一眼")
    patch(json.dumps({"version": "2026年12月版"}, ensure_ascii=False).encode())
    check(uc.check_for_update("20261213", "2026年12月版", "https://x")["status"] == "latest",
          "版本号相同则为最新")

    print("\n场景 5：连不上 / 清单格式坏")
    patch(error=TimeoutError("timed out"))
    bad = uc.check_for_update("20261213", "x", "https://x")
    check(bad["status"] == "unknown", "网络失败应返回 unknown")
    check("timed out" in bad["error"], "错误原因要带出来，不能吞掉")
    patch(b"<html>404</html>")
    check(uc.check_for_update("20261213", "x", "https://x")["status"] == "unknown",
          "返回非 JSON（比如 404 页面）也算 unknown，不冒充最新")

    print("\n===== 结论 =====")
    if FAILS:
        print(f"共 {len(FAILS)} 项未通过：" + "；".join(FAILS))
        return 1
    print("全部通过：有新版本、已最新、连不上三种情况都说得清楚。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
