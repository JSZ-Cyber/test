"""
Token 抓取辅助工具
==================
使用 mitmproxy 拦截微信小程序的 HTTPS 请求，自动提取 token 和 API 接口。

使用方法 (详见 README.md):
  1. pip install mitmproxy
  2. python sniff_token.py
  3. 手机设置代理指向本机 IP:8080
  4. 在手机微信中打开「快预约」并操作一次
  5. 脚本会自动捕获 token 和所有 API 请求

如果不想装 mitmproxy，也可以用 Fiddler / Charles 手动抓包（见 README）。
"""

import sys
import json
import os
from datetime import datetime

# 保存抓到的数据
CAPTURED_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "captured_api.json")
captured_data = {
    "token": None,
    "requests": [],
    "capture_time": None,
}


def response(flow):
    """mitmproxy addon: intercept all zuduijun.com requests"""
    if "zuduijun.com" not in flow.request.pretty_host:
        return

    # Extract token from headers
    auth = flow.request.headers.get("Authorization", "")
    token_val = flow.request.headers.get("token", "")

    if auth and "Bearer" in auth:
        t = auth.replace("Bearer ", "").strip()
        if t and t != captured_data["token"]:
            captured_data["token"] = t
            print(f"\n{'='*60}")
            print(f"  TOKEN CAPTURED!")
            print(f"  {t}")
            print(f"{'='*60}\n")

    if token_val and not captured_data["token"]:
        captured_data["token"] = token_val
        print(f"\n{'='*60}")
        print(f"  TOKEN CAPTURED (header)!")
        print(f"  {token_val}")
        print(f"{'='*60}\n")

    # Log the request
    entry = {
        "method": flow.request.method,
        "url": flow.request.pretty_url,
        "path": flow.request.path,
        "request_headers": dict(flow.request.headers),
        "request_body": None,
        "response_status": flow.response.status_code,
        "response_body": None,
    }

    # Request body
    if flow.request.content:
        try:
            entry["request_body"] = json.loads(flow.request.content)
        except:
            entry["request_body"] = flow.request.content.decode("utf-8", errors="replace")

    # Response body
    if flow.response.content:
        try:
            entry["response_body"] = json.loads(flow.response.content)
        except:
            entry["response_body"] = flow.response.content.decode("utf-8", errors="replace")[:500]

    captured_data["requests"].append(entry)
    captured_data["capture_time"] = datetime.now().isoformat()

    # Print summary
    print(f"  [{flow.request.method}] {flow.request.path} -> {flow.response.status_code}")

    # Save to file after each request
    with open(CAPTURED_FILE, "w", encoding="utf-8") as f:
        json.dump(captured_data, f, ensure_ascii=False, indent=2)


# If run directly (not as mitmproxy addon), show instructions
if __name__ == "__main__":
    print("=" * 60)
    print("  快预约 Token 抓取工具")
    print("=" * 60)
    print()
    print("方式一：使用 mitmproxy（推荐）")
    print("  1. pip install mitmproxy")
    print("  2. 运行: mitmdump -s sniff_token.py -p 8080")
    print("  3. 手机 WiFi 设置代理 -> 你的电脑IP:8080")
    print("  4. 手机浏览器访问 mitm.it 安装证书")
    print("  5. 在微信中打开「快预约」并操作")
    print("  6. token 会自动保存到 captured_api.json")
    print()
    print("方式二：使用 Fiddler（更简单，见 README）")
    print()
    print("方式三：使用 PC 微信开发者工具（最简单）")
    print("  1. 打开微信开发者工具")
    print("  2. 选择「微信小程序」打开")
    print("  3. Network 面板查看请求")
    print("  4. 找到 Authorization 或 token 头")
