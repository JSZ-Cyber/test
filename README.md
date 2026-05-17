# 快预约 - 全自动抢预约脚本 (TEST 版)

> 本仓库为测试版本，活动 code = `73eyYf`（实验室预约 by Sss）
> 正式版活动 code = `bemIne`（826精密仪器预约）见 equipment_booking 仓库

## 你的 3 个问题的解答

### Q1: 日期每周都要手动改吗？
**不需要。** 脚本会自动计算下一周的日期。

Excel 里的日期列你可以填以下任意格式，脚本全部能识别：

| Excel 写法 | 含义 | 脚本自动算出的日期 (假设本周日是5/25) |
|-----------|------|--------------------------------------|
| `5.27` | 5月27日是周二 | 下周二 → 2026-06-02 |
| `周二` | 周二 | 下周二 → 2026-06-02 |
| `2` | 周二 | 下周二 → 2026-06-02 |

**推荐直接写 `周二`、`周三` 这种格式**，这样永远不用改 Excel。

### Q2: 哪些需要手动执行？
**只有 2 件事需要你做一次**，之后全自动：

| 事项 | 频率 | 说明 |
|------|------|------|
| 抓包获取 token | token 过期时 | 用 Fiddler 抓一次 (约 5 分钟) |
| 启动脚本 | 每周一次 | `python fast_booking.py --wait` 然后就不用管了 |

脚本启动后的流程是 **100% 全自动**：
```
启动脚本 → 自动倒计时等到周日13:00
         → 到点立即并发提交
         → 失败则每秒自动重试
         → 全部成功后自动停止
```
没有任何 input()、确认弹窗、手动操作。

### Q3: Excel 已更新
已读取最新数据：
- 第1条: 5.27 (周二) 14:30-15:00 转盘共聚焦显微镜
- 第2条: 5.27 (周二) 15:00-15:30 转盘共聚焦显微镜

---

## 运行方式

### 方式 1：周日前启动，自动等到 13:00 开抢
```bash
python fast_booking.py --wait
```
脚本会自动倒计时，到周日 13:00 瞬间开抢。可以提前几小时甚至前一天启动。

### 方式 2：立即开始抢（测试或者已经到时间了）
```bash
python fast_booking.py
```

### 方式 3：探测 API（首次使用必须先跑一次）
```bash
python fast_booking.py --probe
```

---

## 抢预约流程

```
13:00:00.000  并发发出 2 条请求 ──→ 全部成功? ──→ 结束 (< 1秒)
                                      │
                                      ↓ 失败
13:00:01.000  重试未成功的 ──────→ 全部成功? ──→ 结束
                                      │
                                      ↓ 失败
13:00:02.000  继续重试 ...
              (最多持续 10 分钟)
```

---

## 首次使用：获取 Token

### 推荐：Fiddler 抓包 (5分钟搞定)

1. 下载 Fiddler Classic: https://www.telerik.com/fiddler/fiddler-classic
2. 打开 Fiddler → Tools → Options → HTTPS → 勾选 `Decrypt HTTPS traffic`
3. 手机和电脑连同一 WiFi
4. 手机 WiFi → 代理 → 手动 → 电脑 IP:8888
5. iOS 额外步骤: 手机浏览器打开 `http://电脑IP:8888` 下载证书 → 设置 → 通用 → 关于本机 → 证书信任设置 → 启用
6. 在微信中打开「快预约」随便点一下
7. Fiddler 中找到 `xcx-api.zuduijun.com` 的请求 → Headers 里复制 `Authorization: Bearer xxx` 中的 xxx
8. 填入 `fast_booking.py` 顶部的 `TOKEN = "xxx"`

---

## 文件结构

```
kuaiyuyue_fast/
├── fast_booking.py      # 主脚本 (全自动)
├── sniff_token.py       # Token 抓取工具 (mitmproxy 方式)
├── requirements.txt     # 依赖
├── README.md            # 本文档
├── captured_api.json    # [自动生成] 抓包结果
├── probe_results.json   # [自动生成] API 探测结果
└── booking_log.txt      # [自动生成] 运行日志
```

## 配置项

在 `fast_booking.py` 顶部可调整：

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `TOKEN` | 空 | 必填，从抓包获取 |
| `GRAB_HOUR` | 13 | 开抢时间 (时) |
| `GRAB_MINUTE` | 0 | 开抢时间 (分) |
| `RETRY_INTERVAL` | 1.0 | 重试间隔 (秒) |
| `MAX_RETRY_DURATION` | 600 | 最大重试时长 (秒) |
| `EXCEL_PATH` | 桌面 Excel | 数据文件路径 |
