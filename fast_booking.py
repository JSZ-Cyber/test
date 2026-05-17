"""
快预约 - 全自动监控+抢预约脚本
===================================
自动监控新活动 -> 发现后立即并发抢预约 -> 失败每秒重试

核心特性:
  1. 自动发现新活动: 不需要提前知道 code，按活动名称匹配
  2. 日期自动更新: 无需手动改日期，自动计算下周对应星期几
  3. 全自动重试: 发现活动后每秒并发提交，直到全部成功
  4. 零人工干预: 启动后无需任何操作

用法:
  python fast_booking.py                # 立即开始监控，发现新活动就抢
  python fast_booking.py --wait         # 等到周日 13:00 再开始监控
  python fast_booking.py --probe        # 探测 API 结构 (需要先填 ACTIVITY_CODE)
"""

import requests
import json
import time
import os
import sys
import pandas as pd
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed

# ============================================================
# ==================== 配置区 (只需改这里) ====================
# ============================================================

# Token: 从抓包工具获取 (见 README.md)
TOKEN = ""

# 要抢的活动名称关键词 (脚本自动在活动列表中匹配包含此关键词的活动)
# 支持填多个关键词，任一匹配即可
ACTIVITY_KEYWORDS = ["实验室预约"]

# 已知的旧活动 code (这些会被跳过，只抢新出现的活动)
# 每次成功抢到后，脚本会自动把新 code 追加到这里
KNOWN_OLD_CODES = ["73eyYf"]

# APP ID (一般不变)
APP_ID = "13"

# API 基础地址
BASE_URL = "https://xcx-api.zuduijun.com"

# Excel 数据路径
EXCEL_PATH = r"C:\Users\jisizhe\Desktop\新建 Microsoft Excel 工作表.xlsx"

# 每周日几点开抢 (24小时制)
GRAB_HOUR = 13
GRAB_MINUTE = 0

# 监控轮询间隔 (秒): 每隔多久查一次活动列表
POLL_INTERVAL = 3.0

# 提交失败后重试间隔 (秒)
RETRY_INTERVAL = 1.0

# 最大监控时长 (秒): 超过后停止。1800 = 30分钟
MAX_MONITOR_DURATION = 1800

# 最大提交重试时长 (秒): 发现活动后最多重试多久。600 = 10分钟
MAX_RETRY_DURATION = 600

# 单次请求超时 (秒)
REQUEST_TIMEOUT = 5

# ============================================================
# ====== 以下是备用配置: 如果你已经知道 code 可以直接填 ======
# ============================================================

# 如果提前知道 code, 填在这里, 脚本会跳过监控直接抢
# 留空 = 自动监控发现新活动
ACTIVITY_CODE = ""

# ============================================================
# ==================== 以下无需修改 ==========================
# ============================================================

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_FILE = os.path.join(SCRIPT_DIR, "booking_log.txt")
KNOWN_CODES_FILE = os.path.join(SCRIPT_DIR, "known_codes.json")


def log(msg):
    """Print and write to log file."""
    ts = datetime.now().strftime("%H:%M:%S.%f")[:-3]
    line = f"[{ts}] {msg}"
    print(line)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line + "\n")


# ============================================================
# 已知 code 持久化 (自动记住已经抢过的活动)
# ============================================================

def load_known_codes():
    """Load known old codes from file + config."""
    codes = set(KNOWN_OLD_CODES)
    if os.path.exists(KNOWN_CODES_FILE):
        with open(KNOWN_CODES_FILE, "r", encoding="utf-8") as f:
            saved = json.load(f)
            codes.update(saved)
    return codes


def save_known_code(code):
    """Append a new code to the persistent known list."""
    codes = list(load_known_codes())
    if code not in codes:
        codes.append(code)
    with open(KNOWN_CODES_FILE, "w", encoding="utf-8") as f:
        json.dump(codes, f, ensure_ascii=False, indent=2)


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
                log("Token loaded from captured_api.json")
                return

    log("ERROR: No token! Please capture token first (see README.md)")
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
# 活动自动发现
# ============================================================

LIST_ENDPOINTS = [
    "/api/activity/list",
    "/api/activity/latest",
    "/api/activity/recent",
    "/api/activity/search",
    "/api/activity/feed",
    "/api/activity/home",
    "/api/activity/index",
    "/api/activities",
    "/api/activity/my",
]


def discover_new_activity(known_codes):
    """
    Poll activity list APIs to find a new activity matching ACTIVITY_KEYWORDS.
    Returns (code, name) if found, else (None, None).

    Strategy: try multiple list endpoints, parse response looking for
    activity entries with matching name and unknown code.
    """
    for endpoint in LIST_ENDPOINTS:
        try:
            status, resp = api_get(endpoint, {"app": APP_ID})
            if status != 200 or not isinstance(resp, (dict, list)):
                continue

            # Response could be: {"data": [...]} or {"data": {"list": [...]}} or [...]
            activities = []
            if isinstance(resp, list):
                activities = resp
            elif isinstance(resp, dict):
                data = resp.get("data", resp)
                if isinstance(data, list):
                    activities = data
                elif isinstance(data, dict):
                    # Try common nested keys
                    for key in ["list", "items", "activities", "records", "rows"]:
                        if key in data and isinstance(data[key], list):
                            activities = data[key]
                            break
                    if not activities:
                        # Maybe top-level dict has activity fields
                        activities = [data]

            # Search for matching activity
            for act in activities:
                if not isinstance(act, dict):
                    continue

                # Extract name and code from activity object
                act_name = ""
                act_code = ""
                for name_key in ["name", "title", "activity_name", "activityName", "subject"]:
                    if name_key in act and act[name_key]:
                        act_name = str(act[name_key])
                        break
                for code_key in ["code", "activity_code", "activityCode", "id", "short_code"]:
                    if code_key in act and act[code_key]:
                        act_code = str(act[code_key])
                        break

                if not act_name or not act_code:
                    continue

                # Check keyword match
                matched = any(kw in act_name for kw in ACTIVITY_KEYWORDS)
                if matched and act_code not in known_codes:
                    log(f"  [FOUND!] New activity: '{act_name}' code={act_code}")
                    log(f"           via endpoint: {endpoint}")
                    return act_code, act_name

        except requests.exceptions.Timeout:
            continue
        except Exception as e:
            continue

    return None, None


def monitor_for_new_activity():
    """
    Continuously poll APIs until a new matching activity is found.
    Returns the new activity code.
    """
    known_codes = load_known_codes()
    log(f"\n[Monitor] Watching for new activity...")
    log(f"  Keywords: {ACTIVITY_KEYWORDS}")
    log(f"  Known old codes: {known_codes}")
    log(f"  Poll interval: {POLL_INTERVAL}s")
    log(f"  Max duration: {MAX_MONITOR_DURATION}s")

    start_time = time.perf_counter()
    round_num = 0

    while True:
        elapsed = time.perf_counter() - start_time

        if elapsed > MAX_MONITOR_DURATION:
            log(f"\n  Monitor timeout after {MAX_MONITOR_DURATION}s. Stopping.")
            return None

        round_num += 1
        if round_num % 10 == 1:
            log(f"  Polling... (round {round_num}, elapsed {elapsed:.0f}s)")

        new_code, new_name = discover_new_activity(known_codes)
        if new_code:
            log(f"\n{'='*60}")
            log(f"  NEW ACTIVITY DETECTED!")
            log(f"  Name: {new_name}")
            log(f"  Code: {new_code}")
            log(f"  Time: {datetime.now().strftime('%H:%M:%S.%f')[:-3]}")
            log(f"{'='*60}")
            return new_code

        time.sleep(POLL_INTERVAL)


# ============================================================
# 日期自动计算
# ============================================================

def get_next_week_date(weekday_target):
    today = datetime.now().date()
    today_weekday = today.weekday()
    if today_weekday == 6:
        next_monday = today + timedelta(days=1)
    else:
        days_until_monday = 7 - today_weekday
        next_monday = today + timedelta(days=days_until_monday)
    target_date = next_monday + timedelta(days=weekday_target)
    return target_date


def parse_weekday_from_excel(date_val):
    val = str(date_val).strip()
    weekday_map = {
        "周一": 0, "周二": 1, "周三": 2, "周四": 3, "周五": 4,
        "星期一": 0, "星期二": 1, "星期三": 2, "星期四": 3, "星期五": 4,
        "Monday": 0, "Tuesday": 1, "Wednesday": 2, "Thursday": 3, "Friday": 4,
        "Mon": 0, "Tue": 1, "Wed": 2, "Thu": 3, "Fri": 4,
    }
    if val in weekday_map:
        return weekday_map[val]
    try:
        n = int(float(val))
        if 1 <= n <= 5:
            return n - 1
    except:
        pass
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
    log(f"  WARNING: Cannot parse date '{date_val}', defaulting to Monday")
    return 0


def compute_booking_date(date_val):
    weekday = parse_weekday_from_excel(date_val)
    target_date = get_next_week_date(weekday)
    weekday_names = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
    log(f"  Date '{date_val}' -> {weekday_names[weekday]} -> {target_date.strftime('%Y-%m-%d')}")
    return target_date.strftime("%Y-%m-%d")


# ============================================================
# 读取 Excel 并构建预约数据
# ============================================================

def load_bookings(activity_code):
    if not os.path.exists(EXCEL_PATH):
        log(f"ERROR: Excel not found: {EXCEL_PATH}")
        sys.exit(1)

    df = pd.read_excel(EXCEL_PATH)
    log(f"Loaded {len(df)} booking records:")

    bookings = []
    for idx, row in df.iterrows():
        date_formatted = compute_booking_date(row["日期"])
        phone_col = "手机号 " if "手机号 " in row.index else "手机号"
        phone = str(int(row[phone_col])) if pd.notna(row[phone_col]) else ""

        payload = {
            "code": activity_code,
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

def probe_api(code):
    log(f"\n[Probe] Probing API for code={code} ...")
    results = {}
    for path in ["/api/activity/detail", "/api/activity/schedule",
                 "/api/activity/timeslot", "/api/activity/enroll",
                 "/api/activity/signup", "/api/activity/book",
                 "/api/activity/order", "/api/activity/join",
                 "/api/activity/apply", "/api/activity/reserve",
                 "/api/activity/list", "/api/activity/latest",
                 "/api/activity/my"]:
        try:
            status, resp = api_get(path, {"code": code, "app": APP_ID})
            if status != 404:
                results[path] = {"status": status, "response": resp}
                log(f"  [{status}] {path} -> {json.dumps(resp, ensure_ascii=False)[:300]}")
        except Exception as e:
            log(f"  [ERR] {path} -> {e}")

    probe_file = os.path.join(SCRIPT_DIR, "probe_results.json")
    with open(probe_file, "w", encoding="utf-8") as f:
        json.dump(results, f, ensure_ascii=False, indent=2)
    log(f"\n  Saved to: {probe_file}")


# ============================================================
# 提交预约
# ============================================================

def submit_one(payload, index, endpoint="/api/activity/enroll"):
    try:
        start = time.perf_counter()
        code, resp = api_post(endpoint, payload)
        elapsed = time.perf_counter() - start

        resp_str = json.dumps(resp, ensure_ascii=False)[:200] if isinstance(resp, dict) else str(resp)[:200]

        if code == 200:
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


def submit_all_concurrent(bookings, pending_indices):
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

def wait_until_sunday():
    now = datetime.now()
    today_weekday = now.weekday()

    if today_weekday == 6 and (now.hour < GRAB_HOUR or
       (now.hour == GRAB_HOUR and now.minute < GRAB_MINUTE)):
        target = now.replace(hour=GRAB_HOUR, minute=GRAB_MINUTE, second=0, microsecond=0)
    else:
        days_until_sunday = (6 - today_weekday) % 7
        if days_until_sunday == 0:
            days_until_sunday = 7
        target = (now + timedelta(days=days_until_sunday)).replace(
            hour=GRAB_HOUR, minute=GRAB_MINUTE, second=0, microsecond=0)

    log(f"Target: {target.strftime('%Y-%m-%d %H:%M:%S')} (Sunday)")
    diff = (target - datetime.now()).total_seconds()
    log(f"Waiting: {diff:.0f}s ({diff/3600:.1f}h)")

    while True:
        now = datetime.now()
        diff = (target - now).total_seconds()
        if diff <= 0:
            log(f"GO! Now: {now.strftime('%H:%M:%S.%f')[:-3]}")
            return
        if diff > 300:
            log(f"  Waiting... {diff/60:.0f} min left")
            time.sleep(60)
        elif diff > 30:
            log(f"  Waiting... {diff:.0f}s left")
            time.sleep(10)
        elif diff > 3:
            print(f"  Countdown {diff:.1f}s ...", end="\r")
            time.sleep(1)
        else:
            while datetime.now() < target:
                pass
            log(f"GO! Now: {datetime.now().strftime('%H:%M:%S.%f')[:-3]}")
            return


# ============================================================
# 抢预约主循环
# ============================================================

def grab_bookings(activity_code):
    """Load bookings and submit with retry loop."""
    bookings = load_bookings(activity_code)

    log(f"\n[Grab] Starting! Retry every {RETRY_INTERVAL}s, max {MAX_RETRY_DURATION}s")

    pending = list(range(len(bookings)))
    round_num = 0
    start_time = time.perf_counter()

    while pending:
        elapsed_total = time.perf_counter() - start_time
        if elapsed_total > MAX_RETRY_DURATION:
            log(f"\nRetry timeout after {MAX_RETRY_DURATION}s.")
            break

        round_num += 1
        log(f"\n--- Round {round_num} ({elapsed_total:.1f}s elapsed) "
            f"| {len(pending)} pending ---")

        pending = submit_all_concurrent(bookings, pending)

        if not pending:
            break

        log(f"  {len(pending)} still pending, retry in {RETRY_INTERVAL}s...")
        time.sleep(RETRY_INTERVAL)

    total_elapsed = time.perf_counter() - start_time
    success_count = len(bookings) - len(pending)
    log(f"\n{'='*60}")
    log(f"  Done! Success: {success_count}/{len(bookings)} | Rounds: {round_num}")
    log(f"  Total time: {total_elapsed:.3f}s")
    log(f"  Finished at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S.%f')[:-3]}")
    if pending:
        failed_list = [f"#{i+1} {bookings[i]['name']} {bookings[i]['time_slot']}" for i in pending]
        log(f"  Failed: {failed_list}")
    log(f"{'='*60}")

    # Save this code as known
    save_known_code(activity_code)
    return success_count == len(bookings)


# ============================================================
# 主程序
# ============================================================

def main():
    log("=" * 60)
    log("  快预约 - 全自动监控 + 抢预约")
    log("  自动发现新活动 | 日期自动更新 | 并发提交 | 自动重试")
    log("=" * 60)

    # Load token
    load_token()
    token_display = f"{TOKEN[:15]}...{TOKEN[-8:]}" if len(TOKEN) > 23 else TOKEN
    log(f"Token: {token_display}")

    # Probe mode
    if "--probe" in sys.argv:
        code = ACTIVITY_CODE if ACTIVITY_CODE else KNOWN_OLD_CODES[0] if KNOWN_OLD_CODES else ""
        if not code:
            log("ERROR: --probe requires ACTIVITY_CODE or KNOWN_OLD_CODES")
            sys.exit(1)
        probe_api(code)
        return

    # Wait mode
    if "--wait" in sys.argv:
        log(f"\n[1/3] Waiting until Sunday {GRAB_HOUR:02d}:{GRAB_MINUTE:02d}...")
        wait_until_sunday()
    else:
        log(f"\n[1/3] Immediate mode")

    # Determine activity code
    if ACTIVITY_CODE:
        # Code is pre-configured, skip monitoring
        log(f"\n[2/3] Using pre-configured code: {ACTIVITY_CODE}")
        target_code = ACTIVITY_CODE
    else:
        # Monitor for new activity
        log(f"\n[2/3] Monitoring for new activity...")
        target_code = monitor_for_new_activity()
        if not target_code:
            log("No new activity found within timeout. Exiting.")
            sys.exit(1)

    # Grab!
    log(f"\n[3/3] Grabbing bookings for code={target_code}")
    grab_bookings(target_code)
    log(f"\nLog saved to: {LOG_FILE}")


if __name__ == "__main__":
    main()
