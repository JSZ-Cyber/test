# 人工操作流程手册

本文档列出了使用「快预约抢预约脚本」过程中**所有需要人工操作的步骤**。脚本启动后的抢预约过程是全自动的，人工只需完成以下准备工作。

---

## 一、首次使用（一次性操作，约 15 分钟）

### 1.1 安装 Python 环境

如果电脑上已有 Python，跳过此步。

1. 打开 https://www.python.org/downloads/
2. 下载最新版 Python，安装时**勾选 `Add Python to PATH`**
3. 安装完成后，打开命令提示符（`Win+R` → 输入 `cmd`），输入 `python --version` 确认安装成功

### 1.2 安装依赖包

打开命令提示符，执行：

```
cd C:\Users\jisizhe\Downloads\kuaiyuyue_fast
pip install -r requirements.txt
```

### 1.3 安装 Fiddler

1. 打开 https://www.telerik.com/fiddler/fiddler-classic
2. 点击 `Download` 下载 Fiddler Classic（免费）
3. 安装，一路默认下一步即可

### 1.4 配置 Fiddler HTTPS 解密（一次性）

1. 打开 Fiddler
2. 顶部菜单 `Tools` → `Options`
3. 切到 `HTTPS` 标签页
4. 勾选 `Decrypt HTTPS traffic`
5. 弹出的安全警告全部点 `Yes`，安装根证书
6. 点 `OK` 关闭设置

### 1.5 iPhone 安装 Fiddler 证书（一次性）

> 前提：手机和电脑连接同一个 WiFi

1. **查电脑 IP**：
   - 按 `Win+R` → 输入 `cmd` → 输入 `ipconfig`
   - 找到 `无线局域网适配器 WLAN` 下的 `IPv4 地址`（如 `192.168.1.100`）
   - 记住这个 IP

2. **手机设代理**：
   - iPhone → `设置` → `Wi-Fi`
   - 点当前连接的 WiFi 名称右侧的 `i` 图标
   - 滑到最底部 → `HTTP 代理` → 选择 `手动`
   - 服务器：填电脑 IP（如 `192.168.1.100`）
   - 端口：`8888`
   - 点右上角 `存储`

3. **下载证书**：
   - iPhone Safari 浏览器打开 `http://你的电脑IP:8888`
     （例如 `http://192.168.1.100:8888`，注意是 **http** 不是 https）
   - 点击页面上的 `FiddlerRoot certificate` 下载

4. **安装证书**：
   - iPhone → `设置` → `通用` → `VPN与设备管理`
   - 找到 `DO_NOT_TRUST_FiddlerRoot` → 点击 `安装` → 输入手机密码 → `安装`

5. **信任证书**：
   - iPhone → `设置` → `通用` → `关于本机` → 滑到最底部 → `证书信任设置`
   - 找到 `DO_NOT_TRUST_FiddlerRoot` → **打开开关**
   - 弹窗点 `继续`

> 此步骤只需做一次。以后抓包只需重复 "手机设代理" 这一步。

---

## 二、每周抢预约前的准备（每周约 5 分钟）

### 2.1 抓取 Token

Token 是你的微信登录凭证，用于让脚本代替你提交预约。**建议每周日抢预约前 1~2 小时重新抓一次。**

1. **电脑**：打开 Fiddler（保持运行）

2. **手机设代理**（如果之前关了的话）：
   - iPhone → `设置` → `Wi-Fi` → 点 WiFi 的 `i` → `HTTP 代理` → `手动`
   - 服务器：电脑 IP，端口：`8888`

3. **手机操作**：
   - 打开微信 → 进入「快预约」小程序
   - 随便操作一下（比如切换一下日期、点一下仪器）
   - 目的是让小程序发出 API 请求

4. **电脑上找 Token**：
   - 回到 Fiddler，左侧请求列表中找到 Host 为 `xcx-api.zuduijun.com` 的请求（通常是蓝色或绿色的行）
   - 点击该请求
   - 右侧面板点 `Inspectors` 标签 → 点 `Headers` 子标签
   - 在 `Request Headers` 中找到这一行：
     ```
     Authorization: Bearer eyJhbGciOiJIUzI1NiIs...（很长一串）
     ```
   - **复制 `Bearer` 后面的那一整串字符**（不包含 `Bearer ` 这个词）

5. **填入脚本**：
   - 用记事本或 VS Code 打开 `C:\Users\jisizhe\Downloads\kuaiyuyue_fast\fast_booking.py`
   - 找到顶部的 `TOKEN = ""`
   - 把复制的 token 粘贴进引号里，变成：
     ```python
     TOKEN = "eyJhbGciOiJIUzI1NiIs..."
     ```
   - 保存文件

6. **关闭手机代理**（重要！否则断开 Fiddler 后手机上不了网）：
   - iPhone → `设置` → `Wi-Fi` → 点 WiFi 的 `i` → `HTTP 代理` → 改回 `关闭`

### 2.2 检查 / 更新 Excel（如需要）

如果下周要预约的时间段或仪器有变化，编辑 Excel：

文件路径：`C:\Users\jisizhe\Desktop\新建 Microsoft Excel 工作表.xlsx`

| 日期 | 时间段 | 仪器 | 姓名 | 手机号 | 导师 | 样品类型 | 样品数量 |
|------|--------|------|------|--------|------|----------|----------|
| 周三 | 14:30-15:00 | 转盘共聚焦显微镜 | 杨炣潼 | 18081734886 | 李思桥 | 固定细胞 | 6 |
| 周三 | 15:00-15:30 | 转盘共聚焦显微镜 | 杨炣潼 | 18081734886 | 李思桥 | 固定细胞 | 6 |

- **日期列**：填"周三"、"周四"等，脚本自动算下周的具体日期，永远不用改
- **时间段**：如有变化才需要改
- **其余字段**：如果每周都一样就不用动

---

## 三、启动脚本抢预约（每周约 1 分钟）

### 方式 A：提前启动，自动等到 13:00（推荐）

可以在周日任意时间启动，脚本自动倒计时。

```
cd C:\Users\jisizhe\Downloads\kuaiyuyue_fast
python fast_booking.py --wait
```

启动后屏幕会显示：
```
目标时间: 2026-05-17 13:00:00 (周日)
距离开抢: 3600s (1.0h)
  等待中... 还剩 59 分钟
```

**然后就不用管了**，到 13:00 会自动开抢。

### 方式 B：13:00 到了直接启动

如果已经到了 13:00 附近：

```
cd C:\Users\jisizhe\Downloads\kuaiyuyue_fast
python fast_booking.py
```

立即开始提交，失败则每秒重试。

---

## 四、查看结果

脚本运行时屏幕会实时打印每次请求的结果：
```
[ OK ] #1 杨炣潼 14:30-15:00 -> 0.342s
[ OK ] #2 杨炣潼 15:00-15:30 -> 0.287s

完成! 成功: 2/2 | 总耗时: 0.385s
```

详细日志保存在：`C:\Users\jisizhe\Downloads\kuaiyuyue_fast\booking_log.txt`

---

## 五、常见问题处理

### Token 过期了怎么办？

脚本日志会显示类似：
```
[HTTP 401] #1 杨炣潼 14:30-15:00 -> {"error":"token_expired"}
```

**解决**：重新执行「二、2.1 抓取 Token」的步骤，获取新 token 填入脚本。

### Token 一般多久过期？

微信小程序的 token 通常有效期为 **24 小时到 7 天**，具体取决于「快预约」的服务端设置。**建议每次抢预约前重新抓一次**，确保万无一失。

### Fiddler 抓不到请求？

1. 确认手机和电脑在同一 WiFi
2. 确认手机代理设置正确（IP 和端口 8888）
3. 确认 Fiddler 的 HTTPS 解密已开启
4. 确认 iPhone 证书已安装且已信任
5. 尝试在 Fiddler 中清空请求列表（`Edit` → `Remove` → `All Sessions`），然后重新操作小程序

### 脚本报错 "No token"？

Token 没填或格式不对。检查 `fast_booking.py` 中的 `TOKEN = "..."` 是否正确，引号内不能有多余的空格或换行。

### 想临时终止脚本？

在命令提示符窗口按 `Ctrl+C` 即可终止。

---

## 操作频率总结

| 操作 | 频率 | 耗时 |
|------|------|------|
| 安装 Python / Fiddler / 证书 | 一次性 | ~15 分钟 |
| 抓 Token | 每周一次 | ~3 分钟 |
| 更新 Excel | 仅时间段变化时 | ~1 分钟 |
| 启动脚本 | 每周一次 | ~30 秒 |
| **抢预约过程** | **全自动** | **< 3 秒** |
