"""
快预约 - 全自动抢预约脚本 (TEST 版)
==========================================
测试活动: 实验室预约 (code=73eyYf)
每周日 13:00 自动开始抢下一周的预约。

核心特性:
  1. 日期自动更新: 无需手动改日期，自动计算下周对应星期几的日期
  2. 全自动重试: 13:00 起每秒并发提交，直到全部成功
  3. 零人工干预: 启动后无需任何操作

Excel 只需填写:
  - 星期几对应的时间段、仪器、姓名等（日期列填星期几即可，如"周二"或数字2）
  - 或者填具体日期也行，脚本会自动计算下一周同星期几的日期

用法:
  python fast_booking.py              # 立即开始抢（测试用）
  python fast_booking.py --wait       # 等到本周日 13:00 自动开始
  python fast_booking.py --probe      # 探测 API 结构
"""

import requests
import json
import time
import os
import sys
import pandas as pd
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading

# ============================================================
# ==================== 配置区 (只需改这里) ====================
# ============================================================

# Token: 从抓包工具获取 (见 README.md)
TOKEN = ""

# 活动 code (测试活动: 实验室预约, code=73eyYf)
ACTIVITY_CODE = "73eyYf"
APP_ID = "13"

# API 基础地址
BASE_URL = "https://xcx-api.zuduijun.com"

# Excel 数据路径
EXCEL_PATH = r"C:\Users\jisizhe\Desktop\新建 Microsoft Excel 工作表.xlsx"

# 每周日几点开抢 (24小时制)
GRAB_HOUR = 13
GRAB_MINUTE = 0

# 重试间隔 (秒)
RETRY_INTERVAL = 1.0

# 最大重试时长 (秒), 超过后停止。600 = 10分钟
MAX_RETRY_DURATION = 600

# 单次请求超时 (秒)
REQUEST_TIMEOUT = 5

# ============================================================
# ==================== 以下无需修改 ==========================
# ============================================================

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_FILE = os.path.join(SCRIPT_DIR, "booking_log.txt")


def log(msg):
    """Print and write to log file."""
    ts = datetime.now().strftime("%H:%M:%S.%f")[:-3]
    line = f"[{ts}] {msg}"
    print(line)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line + "\n")


# ============================================================
# Token 管理
# ============================================================

def load_token():
    global TOKEN
    if TOKEN:
        return

    cap_file = os.path.join(SCRIPT_DIR, "captured_api.json")
    if os.path.exists(cap_file):
        with open(cap_file, "r", encoding="utf-8") as f:
            data = json.load(f)
            if data.get("token"):
                TOKEN = data["token"]
                log(f"Token loaded from captured_api.json")
                return

    log("ERROR: No token! 请先抓包获取 token (见 README.md)")
    log("  方法: 填入本脚本的 TOKEN 变量，或保存到 captured_api.json")
    sys.exit(1)


def get_headers():
    return {
        "Authorization": f"Bearer {TOKEN}",
        "Content-Type": "application/json",
        "User-Agent": "Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) "
                      "AppleWebKit/605.1.15 (KHTML, like Gecko) "
                      "Mobile/15E148 MicroMessenger/8.0.0",
    }


def api_get(path, params=None):
    url = BASE_URL + path
    r = requests.get(url, params=params, headers=get_headers(), timeout=REQUEST_TIMEOUT)
    try:
        return r.status_code, r.json()
    except:
        return r.status_code, r.text


def api_post(path, data=None):
    url = BASE_URL + path
    r = requests.post(url, json=data, headers=get_headers(), timeout=REQUEST_TIMEOUT)
    try:
        return r.status_code, r.json()
    except:
        return r.status_code, r.text


# ============================================================
# 日期自动计算
# ============================================================

def get_next_week_date(weekday_target):
    """
    给定目标星期几 (0=周一, 6=周日), 返回【下一周】该星期几的日期。
    脚本在周日运行, 抢的是下周一~下周五的预约。

    参数:
      weekday_target: 0=周一, 1=周二, ..., 4=周五

    返回:
      datetime.date 对象
    """
    today = datetime.now().date()
    today_weekday = today.weekday()  # 0=Mon, 6=Sun

    if today_weekday == 6:
        # 今天是周日, 下周一 = 明天
        next_monday = today + timedelta(days=1)
    else:
        # 其他日子, 计算到下一个周一
        days_until_monday = 7 - today_weekday
        next_monday = today + timedelta(days=days_until_monday)

    # 从下周一算出目标星期几
    target_date = next_monday + timedelta(days=weekday_target)
    return target_date


def parse_weekday_from_excel(date_val):
    """
    从 Excel 的日期列解析出星期几 (0=周一 ... 4=周五)。

    支持多种格式:
      - "周二", "周三", "星期二" -> 直接解析
      - 5.27 -> 算出是星期几
      - 2 -> 直接当作周二 (周一=1, 周二=2 ... 周五=5)
    """
    val = str(date_val).strip()

    # 中文星期
    weekday_map = {
        "周一": 0, "周二": 1, "周三": 2, "周四": 3, "周五": 4,
        "星期一": 0, "星期二": 1, "星期三": 2, "星期四": 3, "星期五": 4,
        "Monday": 0, "Tuesday": 1, "Wednesday": 2, "Thursday": 3, "Friday": 4,
        "Mon": 0, "Tue": 1, "Wed": 2, "Thu": 3, "Fri": 4,
    }
    if val in weekday_map:
        return weekday_map[val]

    # 纯数字 1~5 当作周一~周五
    try:
        n = int(float(val))
        if 1 <= n <= 5:
            return n - 1  # 转为 0-based
    except:
        pass

    # M.DD 或 M/DD 格式: 解析为日期再算星期几
    try:
        if '.' in val:
            parts = val.split('.')
        elif '/' in val:
            parts = val.split('/')
        elif '-' in val:
            parts = val.split('-')
        else:
            fval = float(val)
            month = int(fval)
            day = int(round((fval - month) * 100))
            dt = datetime(datetime.now().year, month, day)
            return dt.weekday()

        month, day = int(parts[0]), int(parts[1])
        dt = datetime(datetime.now().year, month, day)
        return dt.weekday()
    except:
        pass

    log(f"  WARNING: 无法解析日期 '{date_val}', 默认周一")
    return 0


def compute_booking_date(date_val):
    """
    从 Excel 日期值计算出下一周实际预约日期。
    返回 "YYYY-MM-DD" 字符串。
    """
    weekday = parse_weekday_from_excel(date_val)
    target_date = get_next_week_date(weekday)
    weekday_names = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
    log(f"  日期 '{date_val}' -> {weekday_names[weekday]} -> {target_date.strftime('%Y-%m-%d')}")
    return target_date.strftime("%Y-%m-%d")


# ============================================================
# 读取 Excel 并构建预约数据
# ============================================================

def load_bookings():
    """Load Excel and build booking payloads with auto-computed dates."""
    if not os.path.exists(EXCEL_PATH):
        log(f"ERROR: Excel not found: {EXCEL_PATH}")
        sys.exit(1)

    df = pd.read_excel(EXCEL_PATH)
    log(f"读取到 {len(df)} 条预约记录:")

    bookings = []
    for idx, row in df.iterrows():
        date_formatted = compute_booking_date(row["日期"])

        phone_col = "手机号 " if "手机号 " in row.index else "手机号"
        phone = str(int(row[phone_col])) if pd.notna(row[phone_col]) else ""

        payload = {
            "code": ACTIVITY_CODE,
            "app": APP_ID,
            "date": date_formatted,
            "time_slot": str(row["时间段"]).strip(),
            "instrument": str(row["仪器"]).strip(),
            "name": str(row["姓名"]).strip(),
            "phone": phone,
            "teacher": str(row["导师"]).strip(),
            "sample_type": str(row["样品类型"]).strip(),
            "sample_count": str(int(row["样品数量"])),
        }
        bookings.append(payload)
        log(f"  #{idx+1}: {payload['name']} | {payload['date']} "
            f"{payload['time_slot']} | {payload['instrument']}")

    return bookings


# ============================================================
# API 探测
# ============================================================

def probe_api():
    """Probe API endpoints to discover field structure."""
    log("\n[Probe] 探测 API 结构...")
    results = {}

    for path in ["/api/activity/detail", "/api/activity/schedule",
                 "/api/activity/timeslot", "/api/activity/enroll",
                 "/api/activity/signup", "/api/activity/book",
                 "/api/activity/order", "/api/activity/join",
                 "/api/activity/apply", "/api/activity/reserve"]:
        try:
            code, resp = api_get(path, {"code": ACTIVITY_CODE, "app": APP_ID})
            if code != 404:
                results[path] = {"status": code, "response": resp}
                log(f"  [{code}] {path} -> {json.dumps(resp, ensure_ascii=False)[:300]}")
        except Exception as e:
            log(f"  [ERR] {path} -> {e}")

    probe_file = os.path.join(SCRIPT_DIR, "probe_results.json")
    with open(probe_file, "w", encoding="utf-8") as f:
        json.dump(results, f, ensure_ascii=False, indent=2)
    log(f"\n  结果已保存到: {probe_file}")
    log(f"  请查看 JSON 内容，根据实际字段名修改 build_booking_payload()")


# ============================================================
# 提交预约 (单条)
# ============================================================

def submit_one(payload, index, endpoint="/api/activity/enroll"):
    """
    提交单条预约。
    返回 (success: bool, response, elapsed_seconds)
    """
    try:
        start = time.perf_counter()
        code, resp = api_post(endpoint, payload)
        elapsed = time.perf_counter() - start

        resp_str = json.dumps(resp, ensure_ascii=False)[:200] if isinstance(resp, dict) else str(resp)[:200]

        if code == 200:
            # 检查是否真正成功 (有些 API 返回 200 但 body 里有 error)
            if isinstance(resp, dict) and resp.get("error"):
                log(f"  [FAIL] #{index+1} {payload['name']} {payload['time_slot']} "
                    f"-> {elapsed:.3f}s | {resp_str}")
                return False, resp, elapsed
            else:
                log(f"  [ OK ] #{index+1} {payload['name']} {payload['time_slot']} "
                    f"-> {elapsed:.3f}s | {resp_str}")
                return True, resp, elapsed
        else:
            log(f"  [HTTP {code}] #{index+1} {payload['name']} {payload['time_slot']} "
                f"-> {elapsed:.3f}s | {resp_str}")
            return False, resp, elapsed

    except requests.exceptions.Timeout:
        log(f"  [TIMEOUT] #{index+1} {payload['name']} {payload['time_slot']}")
        return False, None, REQUEST_TIMEOUT
    except Exception as e:
        log(f"  [ERROR] #{index+1} {payload['name']}: {e}")
        return False, None, 0


# ============================================================
# 并发提交所有预约 (一轮)
# ============================================================

def submit_all_concurrent(bookings, pending_indices):
    """
    并发提交 pending_indices 中的预约。
    返回仍未成功的 index 列表。
    """
    still_pending = []

    with ThreadPoolExecutor(max_workers=len(pending_indices)) as executor:
        futures = {}
        for idx in pending_indices:
            f = executor.submit(submit_one, bookings[idx], idx)
            futures[f] = idx

        for f in as_completed(futures):
            idx = futures[f]
            success, resp, elapsed = f.result()
            if not success:
                still_pending.append(idx)

    return still_pending


# ============================================================
# 等待到目标时间
# ============================================================

def wait_until_sunday_1300():
    """Wait until next Sunday 13:00 (or current Sunday 13:00 if not passed)."""
    now = datetime.now()
    today_weekday = now.weekday()  # 0=Mon, 6=Sun

    if today_weekday == 6 and now.hour < GRAB_HOUR:
        # 今天是周日且还没到 13:00
        target = now.replace(hour=GRAB_HOUR, minute=GRAB_MINUTE, second=0, microsecond=0)
    elif today_weekday == 6 and now.hour == GRAB_HOUR and now.minute < GRAB_MINUTE:
        target = now.replace(hour=GRAB_HOUR, minute=GRAB_MINUTE, second=0, microsecond=0)
    else:
        # 计算到下一个周日
        days_until_sunday = (6 - today_weekday) % 7
        if days_until_sunday == 0:
            days_until_sunday = 7  # 今天是周日但已过时间，等下周日
        target = (now + timedelta(days=days_until_sunday)).replace(
            hour=GRAB_HOUR, minute=GRAB_MINUTE, second=0, microsecond=0)

    log(f"目标时间: {target.strftime('%Y-%m-%d %H:%M:%S')} (周日)")
    diff = (target - datetime.now()).total_seconds()
    log(f"距离开抢: {diff:.0f}s ({diff/3600:.1f}h)")

    while True:
        now = datetime.now()
        diff = (target - now).total_seconds()

        if diff <= 0:
            log(f"GO! 当前: {now.strftime('%H:%M:%S.%f')[:-3]}")
            return

        if diff > 300:
            log(f"  等待中... 还剩 {diff/60:.0f} 分钟")
            time.sleep(60)
        elif diff > 30:
            log(f"  等待中... 还剩 {diff:.0f} 秒")
            time.sleep(10)
        elif diff > 3:
            print(f"  倒计时 {diff:.1f}s ...", end="\r")
            time.sleep(1)
        else:
            # 最后 3 秒: 忙等待 (最高精度)
            while datetime.now() < target:
                pass
            log(f"GO! 当前: {datetime.now().strftime('%H:%M:%S.%f')[:-3]}")
            return


# ============================================================
# 主程序
# ============================================================

def main():
    log("=" * 60)
    log("  快预约 - 全自动抢预约脚本")
    log("  每周日 13:00 自动抢 | 日期自动更新 | 并发提交")
    log("=" * 60)

    # Load token
    load_token()
    token_display = f"{TOKEN[:15]}...{TOKEN[-8:]}" if len(TOKEN) > 23 else TOKEN
    log(f"Token: {token_display}")

    # Probe mode
    if "--probe" in sys.argv:
        probe_api()
        return

    # Load bookings (with auto date computation)
    log("\n[1/3] 加载预约数据 (日期自动计算为下一周)...")
    bookings = load_bookings()

    # Wait mode
    if "--wait" in sys.argv:
        log(f"\n[2/3] 等待模式: 等到周日 {GRAB_HOUR:02d}:{GRAB_MINUTE:02d}...")
        wait_until_sunday_1300()
    else:
        log(f"\n[2/3] 立即模式: 直接开始提交")

    # Retry loop
    log(f"\n[3/3] 开始抢预约! 每 {RETRY_INTERVAL}s 重试, 最长 {MAX_RETRY_DURATION}s")
    log(f"{'─'*60}")

    pending = list(range(len(bookings)))  # all indices pending
    round_num = 0
    start_time = time.perf_counter()

    while pending:
        elapsed_total = time.perf_counter() - start_time

        if elapsed_total > MAX_RETRY_DURATION:
            log(f"\n已超过最大重试时长 {MAX_RETRY_DURATION}s, 停止。")
            log(f"未成功的预约: {[f'#{i+1}' for i in pending]}")
            break

        round_num += 1
        log(f"\n--- 第 {round_num} 轮 (已用 {elapsed_total:.1f}s) "
            f"待提交: {len(pending)} 条 ---")

        pending = submit_all_concurrent(bookings, pending)

        if not pending:
            break

        log(f"  还剩 {len(pending)} 条未成功, {RETRY_INTERVAL}s 后重试...")
        time.sleep(RETRY_INTERVAL)

    # Final summary
    total_elapsed = time.perf_counter() - start_time
    success_count = len(bookings) - len(pending)
    log(f"\n{'='*60}")
    log(f"  完成! 成功: {success_count}/{len(bookings)} | 总轮次: {round_num}")
    log(f"  总耗时: {total_elapsed:.3f}s")
    log(f"  结束时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S.%f')[:-3]}")
    if pending:
        failed_list = [f"#{i+1} {bookings[i]['name']} {bookings[i]['time_slot']}" for i in pending]
        log(f"  未成功: {failed_list}")
    log(f"{'='*60}")
    log(f"  日志已保存: {LOG_FILE}")


if __name__ == "__main__":
    main()
