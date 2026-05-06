---
name: tmall-collector
description: 天猫数据采集 — DrissionPage 独立 Chromium。登录千牛→昨日上新→生意参谋→万相台→品销宝。触发词：采集天猫/跑天猫/天猫汇总/天猫数据
trigger: "采集天猫 | 跑天猫 | 天猫汇总 | 天猫数据"
category: automation
---

# 天猫数据采集 v6（DrissionPage 独立 Chromium）

## 自进化规则

> ⚠️ 每次采集完成后，**自动追加**到 `Learnings.md`。
> 记录格式：「结果 / 异常 / 规律 / 改进」，积累后由 AI 提炼固化为 SKILL.md 规则。

**追加示例：**
```
## YYYY-MM-DD 执行记录

- **结果**：成功 / 部分成功 / 失败
- **异常**：具体问题描述
- **规律**：数据层面的新发现
- **改进**：下次可尝试的调整
```

### 2026-05-06 执行记录

- **结果**：✅ 跳失率修复成功
- **异常**：倍力乐品销宝 session 再次过期（8次轮询超时）；MRCLEAN 跳失率修复前 0% → 修复后 56.82%
- **规律**：flow/monitor/overview 直接 `page.get()` 会触发 session 丢失（URL 重定向到 login），但通过左侧菜单导航可以保持 session
- **改进**：
  - 跳失率流程增加 session 检测：`"login" in page.url.lower()` → 走菜单导航 fallback
  - "日"按钮改用 JS click（`s.click()`）避免 `NoRectError`
  - **品销宝 session 问题仍是隐患**（每次采集都新建 ChromiumPage，session 只管 ~24h），待治本

### 2026-05-05 自进化：Skill-Script 一致性原则

- **问题**：Skill 记录了 `_apply_cvr_format(ws, row)` 的用法，但脚本里根本没这个函数 → 采集时转化率格式全乱，用户须手动修
- **根因**：Skill 作者更新了文档但没同步改脚本；或者反过来，脚本改了但 Skill 没同步
- **原则**：每次修改 Skill 时，同步检查 `collect.py` 是否已实现 Skill 描述的函数；每次修改脚本时，回查 Skill 是否需要更新
- **验证流程**：更新 Skill 前先 `grep -n "函数名" ~/tmall-collector/collect.py` 确认函数存在于脚本
- **触发**：用户说"固化到技能和脚本里" → 说明 Skill 和 Script 脱节了，必须双向同步

---

### 2026-05-05 自进化：转化率格式函数缺失（已修复）

- **问题**：`_apply_cvr_format` 在 Skill 有描述但脚本无实现
- **修复**：在 `write_all_to_excel()` 前插入函数，在 `wb.save()` 前调用
- **触发**：用户说"表格里所有转化率都用百分比%来表示"

---

## 核心变更（2026-04-26 v10）

- **v10（2026-04-26）**：品销宝 `collect_pinxiaobao()` 重写——废弃 `new_tab()` 方案（独立tab不共享cookies，永远未登录），改用主 tab 直接跳转品销宝 URL（共享千牛登录态），KPI 第1次轮询就加载成功
- **v7（2026-04-20）**：修复品销宝 SPA 导航后 KPI 加载失败；修复品销宝写入条件导致 Excel 旧数据残留
- **v6（2026-04-19）**：修复 DrissionPage 启动失败——`_get_dp()` 添加 `options.auto_port(True)` 避免被本机其他 Chrome 占用 9222 端口干扰；更新 `_get_dp()` 示例代码
- **v5（2026-04-19）**：修复写入逻辑——COL key 改为"退款金额（完结时间）"对正采集字段；移除 `0` 值跳过逻辑，真实 0 值正确写入 Excel
- **v4（2026-04-18）**：废弃 browser-use + Chrome CDP，改用 DrissionPage 独立 Chromium

## 架构
- **工具**：DrissionPage Python库（`ChromiumPage()`）
- **浏览器**：DrissionPage 自带独立 Chromium（不依赖用户真实 Chrome，不走 CDP）
- **采集脚本**：`~/tmall-collector/collect.py`
- **Excel**：`~/Downloads/天猫汇总数据.xlsx`
- **飞书通知**：采集完成/滑块验证时自动推送
- **发送 Excel 到飞书**：`send_message` 的 `MEDIA:` 前缀**不支持飞书**。必须用 REST API：tenant_access_token → `POST /im/v1/files` upload → `POST /im/v1/messages` send file。见 `feishu-send-file` skill。

## 快速启动

> ⚠️ DrissionPage 装在**系统 Python 3.9**（`/usr/bin/python3`），不在 hermes venv 里。
> ⚠️ 必须用 `-u` flag 禁用缓冲，否则后台运行时看不到日志。

```bash
# 1. 检查 DrissionPage（用系统 Python）
# /usr/bin/python3 -c "from DrissionPage import ChromiumPage; print('OK')"

# 2. 运行采集（必须用 /usr/bin/python3 -u，重定向到文件）
/usr/bin/python3 -u ~/tmall-collector/collect.py > /tmp/tmall_collect.log 2>&1 &
tail -f /tmp/tmall_collect.log
```

> 无需手动启动 Chrome，无需 9222 端口，脚本全自动。

---

## 采集流程

```
main()
├── load_credentials()              # 读取两个店铺账号
├── _get_dp()                       # 启动 DrissionPage 独立 Chromium
├── do_login(account, password)     # 登录千牛
├── collect_yesterday_new()         # 昨日上新
├── collect_syc()                   # 生意参谋
├── collect_wanxiangtai()           # 万相台
├── collect_pinxiaobao()            # 品销宝（仅倍力乐）
└── write_all_to_excel()            # 写入 Excel
```

### 店铺账号配置

`~/.openclaw-autoclaw/workspace/projects/tmall-collector/credentials.json`

```json
{
  "BeiLiLe": {
    "name": "倍力乐",
    "shop_name": "倍力乐旗舰店",
    "account": "倍力乐旗舰店:谢明豪",
    "password": "***"
  },
  "MRCLEAN": {
    "name": "MRCLEAN",
    "shop_name": "mrclean旗舰店",
    "account": "mrclean旗舰店:西瓜",
    "password": "***"
  }
}
```

---

## 数据源详情

### 昨日上新
- 路径：商品管理 → 创建时间降序 → 扫描昨日上架商品数量
- 入口：`https://myseller.taobao.com/home.htm/SellManage/all`

### 生意参谋
- **已验证不触发检测**（DrissionPage 独立 Chromium）
- 入口：`https://sycm.taobao.com/`
- 采集字段（E-O 列）：
  - 访客数、浏览量、支付金额、退款金额、跳失率、店铺排名、层级、支付子订单数、客单价、支付转化率、淘宝客佣金
- 层级/排名：首页直接可见，**进入全屏前提取**
- 跳失率：**首页点击"日"后从 `.alife-one-design-sycm-indexes-trend` 提取**（不用导航到子页面）
- 全部指标：首页 → 全部指标按钮 → 表格视图 → 等4秒

### 万相台无界版
- URL：`https://one.alimama.com/#!/report/account?rptType=account`
- 日期切换：**直接用 URL 参数跳转**（最可靠，完全绕过日历弹窗）：
  ```
  startTime={yesterday}&endTime={yesterday}
  ```
  示例：`?startTime=2026-04-17&endTime=2026-04-17`
  无需点击日历触发器，无需 JS click，避免 NoRectError
- **数据在 TABLE2（营销场景明细表）**，TABLE0=基础报表合计，TABLE2/TABLE3 内容相同
- **TABLE2 行结构**：每行第一个 td 是场景名，后续6个 td 是指标
  - 示例：`货品全站推广 | 11568 | 933 | 1473.46 | 8.47% | 3619.46 | 79`
  - 字段顺序：展现量、点击量、花费、点击转化率、总成交金额、总成交笔数
  - "分日详情"行是占位行（td0=分日详情），跳过；"合计数据"行也跳过
- **三组（可能有缺失，正常）**：关键词推广、货品全站推广、人群推广
  - 某组昨天没有投放 → 该行数据全0，不出现在表格 → 提取时按0处理
  - 拉新快不需要采集
- **JS 提取 TABLE2（已验证正确）**：
  ```javascript
  // 找含"货品全站推广"的table（即TABLE2）
  var targetTable = null;
  for (var i = 0; i < tables.length; i++) {
      if (tables[i].innerText.indexOf('货品全站推广') > -1) {
          targetTable = tables[i]; break;
      }
  }
  var rows = targetTable.querySelectorAll('tbody tr');
  // 每行：td0=场景名, td1-6=6个指标
  // 匹配场景名：关键词→kw_, 货品→item_, 人群→grp_
  // 跳过：分日详情、合计数据、未知模块
  ```
- 滚动到页面底部等7秒（动态渲染）后再提取
- **"昨日"按钮必须用 JS click**（`page.run_js("arguments[0].click()", ele)`），用 `ele().click()` 会报 NoRectError（元素存在但无可见rect）

### 品销宝（仅倍力乐）【2026-05-04 全面重写 — 新标签页导航流程】

**核心变更（2026-05-04）**：旧版 `page.get(hash_url)` 直接跳转方案在 KPI 加载轮询（20次×2秒=40秒）后始终失败。改用**新标签页 + 逐级导航**流程：
1. 新标签页打开登录入口 URL
2. 点击"进入后台"
3. 点击顶部导航"报表"（最多点两次，防广告遮挡）
4. 点击左侧"明星店铺报表"
5. 选昨日日期
6. 用 `page.html`（非 JS innerText）提取 KPI

#### 新版完整流程（collect.py 现行版）

```
collect_pinxiaobao()  # 仅 BeiLiLe
  步骤1：page.get(固定登录入口URL)  → 新标签页打开
  步骤2：page.tab_ids / page.tab(id)  → 切换到新标签
  步骤3：点击"进入后台"  → 等页面加载
  步骤4：点击顶部"报表"  → 等页面加载（最多两次，防广告遮挡）
  步骤5：点击左侧"明星店铺报表"  → 等报表刷新
  步骤6：选昨日日期
  步骤7：用 page.html + 正则提取 KPI
  步骤8：关闭新标签页，切回主标签
```

#### DrissionPage Tab API（已修正）

```python
page.tab_ids       # 属性，返回所有 tab ID 列表（无括号！）
page.tab_id        # 属性，当前 tab ID（无括号！）
page.tab(id)       # 方法，切换到指定 tab ID
page.close_tabs([id_list])  # 关闭指定 tab
```

**⚠️ 错误**：`page.tab_id()` 有括号 → `TypeError: 'str' object is not callable`
**✅ 正确**：`page.tab_id` 无括号（属性），`page.tab(tab_id)` 切换（方法）

#### KPI 提取：page.html 而非 JS innerText

**问题**：`page.run_js('return document.body.innerText')` 返回大量 `\u0000` null 字节（字符编码问题），导致标签匹配全部失败。

**解法**：用 DrissionPage 自带的 `page.html`（已处理编码）配合正则：
```python
html = page.html  # DrissionPage 处理了编码，比 JS innerText 干净
for label in ['展现量', '点击量', '消耗', '成交金额', '转化率']:
    idx = html.find(label)
    if idx >= 0:
        snippet = html[idx:idx+300]
        nums = re.findall(r'[\d,]+\.?\d*%?', snippet)
        # 取第一个合理数字
```

#### 步骤详解

| 步骤 | 操作 | 关键代码 |
|------|------|---------|
| 1 打开新标签 | `page.get(login_url)` | 固定URL: `https://branding.taobao.com/?spm=...#!/login/index` |
| 2 切换标签 | `tabs = page.tab_ids` + `page.tab(tabs[-1])` | 无括号！是属性不是方法 |
| 3 进入后台 | `page.ele("text:=进入后台").click()` + 等8次循环 | 多种方式尝试（直接click / JS click）|
| 4 顶部报表 | `page.ele("text:=报表").click()` + 等2秒 | 最多尝试2次（防广告遮挡）|
| 5 左侧导航 | `page.ele("text:=明星店铺报表").click()` | 等8次循环确认内容出现 |
| 6 选日期 | 找日期按钮 → 点"昨日" | 用 re 匹配 `\d{4}-\d{2}-\d{2}` 格式按钮 |
| 7 提取KPI | `html = page.html` + 正则附近数字 | 避免 JS innerText 的 `\u0000` 问题 |
| 8 切回主tab | `page.close_tabs([current])` + `page.tab(main_tab)` | main_tab 在步骤1前保存 |

#### ✅ 已解决（2026-05-05 验证）

新标签页导航流程 + `page.html` + 正则提取，**第1次轮询就成功**。

完整成功链路：
1. `page.get(login_url)` 新标签打开
2. `page.tab_ids` + `page.tab(tabs[-1])` 切换
3. 点"进入后台" → 点"报表" → 点"明星店铺报表" → 选昨日
4. `page.html` + 正则提取 KPI
5. `page.close_tabs([current])` + `page.tab(main_tab)` 切回

**关键**：`page.html` 由 DrissionPage 处理编码，比 `page.run_js('return document.body.innerText')` 干净，不会出现 `\u0000` null字节。品销宝 session 有效期内（~24小时），新标签页逐级导航完全可用。

#### 历史踩坑对照（延续）

| # | 错误做法 | 正确做法 | 根因 |
|---|---------|---------|------|
| 1 | `page.run_js('return document.body.innerText')` | `page.html` + 正则 | innerText 返回大量 `\u0000`，编码问题 |
| 2 | `page.tab_id()` 调用（有括号）| `page.tab_id` 属性（无括号）| API 理解错误 |
| 3 | `page.tab_ids()` 调用（有括号）| `page.tab_ids` 属性（无括号）| API 理解错误 |
| 4 | `page.get(hash_url)` 直接跳转 | 新标签页 + 逐级导航 | 直接跳转 KPI 加载超时 |

---

## Excel 结构

- Row 1：分组表头（六色区分）
- Row 2：指标名称
- Row 3+：店铺数据行
  - 倍力乐 → Row 3，column=16（P列）= 昨日上新
  - MRCLEAN → Row 4

### 列映射

| 字段 | 列号 |
|------|------|
| 访客数 | E (5) |
| 浏览量 | F (6) |
| 支付金额 | G (7) |
| **退款金额（完结时间）** | H (8) ← 注意 key 必须与采集回来的 name 完全一致 |
| 跳失率 | I (9) |
| 店铺排名 | J (10) |
| 层级 | K (11) |
| 支付子订单数 | L (12) |
| 客单价 | M (13) |
| 支付转化率 | N (14) |
| 淘宝客佣金 | O (15) ← 0 值也会写入，不要在写入条件里过滤掉 |
| 昨日上新 | P (16) |
| 万相台关键词（展现~成交笔数） | Q-V (17-22) |
| 万相台货品 | W-AB (23-28) |
| 万相台人群 | AC-AH (29-34) |
| 品销宝 | AI-AM (35-39) |

> 📌 Excel 写入模式（转化率格式/写入条件原则）见 `references/excel-writing-patterns.md`

### 转化率列百分比格式（v9 新增 2026-04-24）

所有转化率字段写入 Excel 前必须调用 `_apply_cvr_format(ws, row)`，统一设百分比格式：

- **生意参谋**：跳失率(I列)、支付转化率(N列) — 原始值是 `"44.38%"` 字符串，需提取数值后 `/100` 再设 `0.00%` 格式
- **万相台/品销宝**：kw_cvr、item_cvr、grp_cvr、pp_cvr — 原始值是纯数字如 `7.29`，需 `/100` 后设 `0.00%` 格式
- grp_cvr 为 `-`（人群无投放）时跳过，不设格式

```python
# collect.py 中 write_all_to_excel 末尾调用
# ⚠️ 必须在 save() 之前调用，否则格式改了但没保存，白改
_apply_cvr_format(ws, row)
wb.save(EXCEL_PATH)
```

**两个必须避免的坑：**

1. **`save() 在格式设置之前**：Excel 格式改了但没 save，所有修改丢失。必须 `先_apply_cvr_format() 再 wb.save()`。

2. **百分比字符串直接设格式无效**：Excel 里 `"12.97%"` 是文本，`'0.00%'` 格式对此无效——必须先 `float('12.97')/100` 转成 `0.1297` 再设格式。数值 `0.1297` + 格式 `0.00%` 才能正确显示 `12.97%`。

**品销宝 KPI 轮询次数（2026-04-24 修正）：**

- 次数从 `range(8)` 增至 `range(20)`（40秒），KPI 通常第1-2次就加载好，8次(16秒)偶尔不够
- 判断条件：`'店铺效果指标' in body_txt and '展现量' in body_txt`

---

## DrissionPage 封装函数（collect.py 内）

```python
_dp_page = None  # 全局单例

def _get_dp() -> ChromiumPage:
    """获取或创建 DrissionPage 实例（整个采集流程复用）。

    DrissionPage 独立 Chromium — 不走 CDP，不被天猫检测。
    user_data_path 持久化 cookies，同一店铺下次启动不用重新登录。
    auto_port=True 避免被本机其他 Chrome 占用 9222 端口干扰。
    """
    global _dp_page
    if _dp_page is None:
        from DrissionPage import ChromiumPage, ChromiumOptions
        options = ChromiumOptions()
        options.set_user_data_path(str(DP_PROFILE))
        options.set_argument("--disable-backgrounding-occluded-windows")
        options.set_argument("--no-first-run")
        options.auto_port(True)  # ← 关键！避免 9222 端口被占用导致 BrowserConnectError
        _dp_page = ChromiumPage(options)
        print(f"  [DrissionPage] 浏览器启动（profile: {DP_PROFILE}）")
        _dp_page.set.window.max()
    return _dp_page

def dp_close():
    """关闭浏览器"""
    global _dp_page
    if _dp_page:
        _dp_page.quit()
        _dp_page = None

def dp_get(url: str, wait: float = 5):
    """导航 + 等待"""
    _get_dp().get(url)
    time.sleep(wait)

def dp_click(label: str, timeout: float = 5):
    """按文本/属性模糊查找并点击"""
    page = _get_dp()
    try:
        ele = page.ele(f"@{label}", timeout=timeout)
        if ele:
            ele.click()
            time.sleep(1)
            return True
    except Exception:
        pass
    try:
        ele = page.ele(f"text:={label}", timeout=timeout)
        if ele:
            ele.click()
            time.sleep(1)
            return True
    except Exception:
        pass
    return False

def dp_input(label_or_selector: str, value: str, is_id: bool = False):
    """填入输入框"""
    page = _get_dp()
    if is_id:
        ele = page.ele(f"#{label_or_selector}", timeout=5)
    else:
        ele = page.ele(f"@{label_or_selector}", timeout=5)
    if ele:
        ele.input(value)
        time.sleep(0.5)

def dp_scroll(direction: str = "down", times: int = 1):
    """滚动页面"""
    page = _get_dp()
    for _ in range(times):
        if direction == "down":
            page.run_js("window.scrollBy(0, 600)")
        else:
            page.run_js("window.scrollBy(0, -600)")
        time.sleep(0.8)

def dp_wait(seconds: float = 3):
    time.sleep(seconds)

def dp_screenshot(path: str):
    _get_dp().get_screenshot(path=path)
```

---

## Gotchas（踩坑记录，直接查用）

> 每次踩坑后立即追加，不要只放记忆里。格式：「错误做法 → 正确做法 / 根因」

### 品销宝（branding.taobao.com）三大坑（2026-05-01 全面修正）

**核心认知更新**：branding.taobao.com 的登录 session 有效期约 24 小时，过期后 `page.get(base)` 会重定向到 `#!/login/index`，之前"两步走"依赖的 cookie 基础就不存在了——所以昨天能采今天不能。

#### 品销宝正确采集流程（2026-05-01 验证通过）

| 步骤 | 操作 | 说明 |
|------|------|------|
| 1 | `page.get("https://branding.taobao.com/")` | 访问 base URL |
| 2 | 检测 `page.url` 是否含 `login` | 判断是否需要登录 |
| 3 | 需要登录时：填账号密码 + 点登录按钮 + 等 15 秒 URL 变化 | 完整登录流程 |
| 4 | `page.get(report_url)` 直接跳转 | 登录成功后 URL 参数直接有效，无需 JS hash |
| 5 | CDP 轮询等 KPI（最多 20×2秒） | 等 "店铺效果指标" 出现 |
| 6 | 按行解析 `\n` 分割 | `标签\ue7aa` 在一行，下一行是数值 |
| 7 | `page.get(current_url)` 切回 | 切回万相台/商家后台 |

#### KPI 正文结构与解析

正文格式（经 2026-05-01 验证）：
```
店铺效果指标\n触达\n搜索访客数\ue7aa\n1,361\n消耗(元)\ue7aa\n518.12\n展现量\ue7aa\n783\n...
转化率\ue7aa\n7.79%\n成交金额\ue7aa\n2,401.92\n
```

- `\ue7aa`（U+E7AA）是**分隔符**，不是换行
- `标签\ue7aa` 在一行，**下一行**才是数值
- 数值可能含逗号 `"2,401.92"`、可能含百分号 `"7.79%"`

**错误正则**：`label\ue7aa\s*([\d,]+\.?\d*)` — `\ue7aa` 后是 `\n` 不是 `\s`
**正确做法**：按 `\n` 分割 lines，逐行匹配 `label.rstrip('\ue7aa') in TARGET_LABELS`，取下一行

```python
lines = section.split('\n')
for i, line in enumerate(lines):
    clean_label = line.rstrip('\ue7aa')
    if clean_label in TARGET_LABELS and i+1 < len(lines):
        raw_val = lines[i+1].strip()  # "7.79%" 或 "2,401.92"
        m = re.match(r'([\d,]+\.?\d*)(%)?', raw_val)
        if m:
            num = m.group(1).replace(',', '')
            pct = m.group(2)
            result[clean_label] = raw_val  # 含%保留，含逗号保留
```

#### 登录检测与执行

```python
if 'login' in page.url.lower():
    # 需要登录
    page.eles('#fm-login-id')[0].input(account)
    page.eles('#fm-login-password')[0].input(password)
    for b in page.eles('tag:button'):
        if b.text.strip() == '登录':
            b.click()
            break
    # 等 URL 变化（最多15秒）
    for _ in range(15):
        time.sleep(1)
        if 'login' not in page.url.lower():
            break
```

#### 旧版错误做法对照

| # | 错误做法 | 正确做法 | 根因 |
|---|---------|---------|------|
| 1 | `page.run_js("window.location.hash = '...'")` 导航 | `page.get(report_url)` 直接跳转 | 登录成功后直接有效，JS hash 反而可能失效 |
| 2 | 假设已登录，直接建 cookie | 先检测 URL 是否含 `login`，必要时执行完整登录 | session 24 小时过期，过期后 cookie 无效 |
| 3 | `re.search(label + r'\ue7aa\s*([\d,]+\.?\d*)')` | 按 `\n` 分割 lines，匹配 label.rstrip(`\ue7aa`) | `\ue7aa` 后是 `\n` 不是空白，跨行匹配会拿错值 |
| 4 | 只看 3000 字符 | 看完整 innerText 再截取 KPI 区块 | 区块位置不固定，截断可能漏掉 |

### 生意参谋 flow/monitor/overview 直接 page.get() 丢 session

- **触发特征**：日志显示"跳失率等待重试 1/5 ..."且所有5次都拿到 null，`page.url` 含 `login`（MRCLEAN profile 特别容易丢 session）
- **完整修复**（2026-05-06 验证通过）：见上方「跳失率（已修正 — 2026-05-06）」流程
  1. `page.get()` 跳转后检测 URL 是否含 `login`
  2. 含 `login` → 从左侧"流量"菜单导航（session 保持）
  3. "日"按钮用 JS click（`s.click()`），避免 `NoRectError`
  4. 5次轮询提取 `.alife-one-design-sycm-indexes-trend`
- **根因**：某些 session cookie 在跨页面 `page.get()` 时不跟随 referrer，但左侧菜单点击可以保持

### DrissionPage `ele()` 找第2个匹配的坑
- **错误**：`page.ele("#fm-login-id").input(account)` — DrissionPage `ele()` 默认 index=1（找第2个匹配），可能找到错误的元素
- **正确**：统一用 `page.eles("#fm-login-id")[0].input(account)`

### 登录按钮在填表后从 DOM 消失
- **错误**：填完密码后 `page.ele("tag:button", timeout=5).click()` → ElementNotFoundError
- **正确**：先保存按钮引用，再填表，最后用引用点击
```python
btns = page.eles("tag:button")
login_btn = None
for b in btns:
    if b.text.strip() == "登录":
        login_btn = b
        break
page.ele("#fm-login-id", timeout=5).input(account)
page.ele("#fm-login-password", timeout=5).input(password)
dp_wait(0.5)
login_btn.click()  # 用保存的引用
```

### 左侧菜单匹配到错误链接
- **错误**：`page.ele('text:=商品').click()` → 匹配到"商品速爆"而不是左侧菜单"商品"
- **正确**：遍历找第一个匹配的 a 标签
```python
for l in page.eles('tag:a'):
    if l.text.strip() == '商品':
        l.click()
        break
```

### 万相台日历弹窗 NoRectError
- **错误**：用 `ele.click()` 点击日历触发器 → NoRectError（元素存在但无可见 rect）
- **正确**：直接用 URL 参数跳转日期，`?startTime=2026-04-17&endTime=2026-04-17`，完全绕过日历

### Excel 百分比格式两坑
1. **`save()` 在格式设置之前**：改了格式但没 save，所有修改丢失 → 必须 `先 _apply_cvr_format() 再 wb.save()`
2. **百分比字符串直接设格式无效**：`"12.97%"` 是文本，`'0.00%'` 格式对其无效 → 必须 `float('12.97')/100` 转数值再设格式

### 生意参谋不能直接 URL 访问
必须从千牛左侧菜单"数据"进入（session 隔离），直接访问 `sycm.taobao.com` 可能触发检测。

### DrissionPage 脚本必须复用同一进程
每新建 `ChromiumPage()` 启动全新浏览器，session 全部丢失。整个采集在一个脚本内完成，不要拆成多个独立脚本。

---

## 已知坑点

### ⚠️ 绝对不要用 `addr=` 连接真实 Chrome
```python
# 错误！会触发检测
page = ChromiumPage(addr='127.0.0.1:9222')

# 正确：启动独立 Chromium
page = ChromiumPage()
```

### 登录和采集必须在同一实例
新建 `ChromiumPage()` 会创建全新浏览器，session 丢失。

### 页面等待时间
- 千牛登录页加载：等 **4 秒**后 `page.ele('#fm-login-id', timeout=10)` 自动等待元素出现（不需要固定6秒）
- 登录后跳转等待：轮询最多 15 轮（每轮 2 秒）
- 商品管理页加载：等 **5 秒**（`/SellManage/all` 动态表格）
- 生意参谋加载：等 8 秒
- 万相台动态渲染：等 7 秒
- 表格点击后渲染：等 4 秒

### 账号格式（credentials.json）
```json
"account": "倍力乐旗舰店:谢明豪"
```
**直接用完整字符串填入 `fm-login-id`，不要 split。** 冒号本身是账号的一部分（店铺名:账号）。

### 昨日上新：关闭弹窗 + 排序
- 入口：`https://myseller.taobao.com/home.htm/SellManage/all`（全部商品 tab）
- **页面加载等待 6 秒**（动态表格较慢）
- **关闭弹窗优先级**：确定 > 我知道了 > 去体验 > 关闭（用 `eles()` 找第一个匹配）
- **创建时间降序排序**（必须先排序再统计）：
  - HTML结构（Next.js表格）：
    ```html
    <th>
      <span class="l-title">创建时间</span>
      <span class="next-table-sort">
        <a><i class="next-icon next-icon-descending"></i></a>  ← 降序
        <a><i class="next-icon next-icon-ascending"></i></a>   ← 升序
      </span>
    </th>
    ```
  - **JS点击降序箭头**（CSS selector 失效，必须用JS）：
    ```python
    page.run_js('''
    var ths = document.querySelectorAll("th");
    for (var th of ths) {
        if (th.textContent.includes("创建时间")) {
            var links = th.querySelectorAll("a");
            for (var a of links) {
                var i = a.querySelector("i");
                if (i && i.className.includes("descending")) { a.click(); return "ok"; }
            }
        }
    }
    ''')
    dp_wait(2)
    ```
- **提取日期**：仅统计第一页（降序后最近上架的在最前面）
  - 日期格式：`YYYY-MM-DD HH:MM\n出售中`（包含状态标签，需 `split('\n')[0]` 取日期部分）
  - JS 提取：
    ```python
    yesterday = (date.today() - timedelta(days=1)).strftime("%Y-%m-%d")
    count = page.run_js(f"""
    var count = 0;
    var tds = document.querySelectorAll("td");
    for (var td of tds) {{
        var label = td.getAttribute("label");
        if (label === "创建时间") {{
            var text = td.innerText;
            var firstLine = text.split("\\n")[0];
            if (firstLine.startsWith("{yesterday}")) {{
                count++;
            }}
        }}
    }}
    return count;
    """)
    ```

### 生意参谋：层级 + 排名 + KPI 表格提取

**验证流程（2026-04-18）**：
1. 进入 `https://sycm.taobao.com/`（从千牛左侧菜单"数据"进入）
2. 点击"全部指标"按钮 → 进入全屏模式
3. 点击"表格"按钮（`<a>` 标签 text="表格"）→ 切换到表格视图
4. JS 解析 HTML 表格，提取昨日（2026-04-17）数据

**表格结构**：3个 `<table>`，第1个是指标数据表
- th表头：`指标名称 | 2026-04-17 | 较上一周期 | 2026-04-16 | ...`
- 每行：指标名 | 数值 | 较上期 | ...
- 日期列：找 th 包含 `YESTERDAY`（2026-04-17）的列索引

**JS提取表格数据**：
```python
def _collect_syc_table() -> dict:
    page = _get_dp()
    dp_wait(2)
    yd = YESTERDAY  # "2026-04-17"
    js_code = f"""
    var result = {{}};
    try {{
        var tables = document.querySelectorAll("table");
        if (!tables || tables.length === 0) return {{ error: "no tables" }};
        var table = tables[0];
        var headers = table.querySelectorAll("th");
        var dateColIndex = -1;
        headers.forEach(function(th, i) {{
            if (th.innerText.includes("{yd}")) {{ dateColIndex = i; }}
        }});
        if (dateColIndex < 0) return {{ error: "未找到日期列" }};
        var rows = table.querySelectorAll("tbody tr, tr");
        rows.forEach(function(row) {{
            var cells = row.querySelectorAll("td, th");
            if (cells.length <= dateColIndex) return;
            var indicatorCell = cells[0];
            if (!indicatorCell) return;
            var indicatorName = indicatorCell.innerText.trim().replace(/\\s+/g, "");
            if (!indicatorName || indicatorName === "指标名称") return;
            var valueCell = cells[dateColIndex];
            if (!valueCell) return;
            var value = valueCell.innerText.trim().split("\\n")[0].replace(/,/g, "");
            if (indicatorName && value && value !== "-") {{
                result[indicatorName] = value;
            }}
        }});
    }} catch(e) {{ result._error = e.message; }}
    return result;
    """
    result = page.run_js(js_code)
    return result if isinstance(result, dict) else {{}}
```

**点击"全部指标"按钮**：
```python
page.run_js('''
var btns = document.querySelectorAll("button");
for (var b of btns) {
    if (b.innerText.trim() === "全部指标") { b.click(); return "ok"; }
}
''')
dp_wait(3)
```

**点击"表格"按钮**（`<a>` 标签，不是 `<button>`）：
```python
page.run_js('''
var as = document.querySelectorAll("a");
for (var a of as) {
    if (a.innerText.trim() === "表格") { a.click(); return "ok"; }
}
''')
dp_wait(4)  # 等待表格渲染
```

**层级和排名提取（必须进入全屏前提取）**：

**验证流程（2026-04-18 单步调试确认）**：
1. 进入生意参谋首页 → 提取层级和排名（全屏前可见）
2. 点击"全部指标"按钮 → 进入全屏模式
3. 点击"表格"按钮（`<a>` 标签 text="表格"）→ 切换到表格视图
4. JS 解析 HTML 表格，提取昨日（2026-04-17）数据
5. 退出全屏
6. 进入流量看板 `https://sycm.taobao.com/flow/monitor/overview` → 点击"日" → 等数据加载 → 提取跳失率

**完整流程**：进入 → 层级/排名（全屏前）→ 全部指标（全屏）→ 表格视图 → JS提取表格 → 退出全屏 → 跳转流量看板 → 点击"日" → 等数据 → 跳失率

**退出全屏按钮**：
```python
page.run_js('''
var as = document.querySelectorAll("a");
for (var a of as) {
    var t = a.innerText.trim();
    if (t === "退出全屏") { a.click(); return "ok"; }
}
''')
dp_wait(2)
```

**层级提取**（"第六层级28名"在右上角，退出全屏后才能看到）：
```python
level_str = page.run_js('''
var spans = document.querySelectorAll("span");
for (var i = 0; i < spans.length; i++) {
    var t = spans[i].innerText || "";
    if (t.includes("层级") && t.length < 40) {
        return t.replace(/\\s+/g, "");
    }
}
return "";
''')
# level_str = "支付金额排行第六层级28名持平"
chinese_map = {"一":1,"二":2,"三":3,"四":4,"五":5,"六":6,"七":7,"八":8,"九":9,"十":10,"零":0,"〇":0}
m = re.search(r'([一二三四五六七八九十零〇]+)\s*层级', level_str)
level = chinese_map.get(m.group(1), 0)  # 6

# 排名
html = page.html
m2 = re.search(r"(\d+)\s*名", html)
rank = int(m2.group(1))  # 28
```

**"淘宝客佣金"不在首页**：在推广花费区域的"关键词推广花费"和"全站推广花费"中找，佣金数据需从万相台获取。

**跳失率（已修正 — 2026-05-06）**：从流量看板 `https://sycm.taobao.com/flow/monitor/overview` 获取，但 `page.get()` 直接跳转会丢 session（URL 重定向到 `custom/login.htm`），**必须用 session 检测 + 菜单导航 fallback**。

**完整流程（2026-05-06 验证通过）**：

```python
# 步骤1：直接跳转 flow 页面
page.get("https://sycm.taobao.com/flow/monitor/overview")
dp_wait(5)

# 步骤2：检测 session 是否丢失
if "login" in page.url.lower():
    # session丢了，从左侧菜单重新进入
    print("    → session失效，从菜单导航...")
    page.get("https://sycm.taobao.com/")
    dp_wait(6)
    _close_popups()
    # 点击"流量"左侧菜单
    for a in page.eles("tag:a"):
        t = a.text.strip()
        if t in ["流量", "流量看板"]:
            a.click()
            dp_wait(4)
            break
    # 如果还在首页，再点子菜单
    if "flow" not in page.url.lower():
        for a in page.eles("tag:a"):
            if "流量看板" in a.text.strip():
                a.click()
                dp_wait(4)
                break

# 步骤3：点击"日"切换到昨日（用 JS click 避免 NoRectError）
page.run_js('''
var spans = document.querySelectorAll("span");
for (var s of spans) { if (s.innerText.trim() === "日") { s.click(); return "ok"; } }
''')
dp_wait(3)

# 步骤4：轮询提取（最多5次，每次4秒）
for attempt in range(5):
    dp_wait(4)
    raw = page.run_js('''
    var el = document.querySelector(".alife-one-design-sycm-indexes-trend");
    if (!el) return null;
    var txt = el.innerText;
    var idx = txt.indexOf("跳失率");
    if (idx < 0) return null;
    var after = txt.substring(idx + 3);
    var m = after.match(/^\\s*([\\d.]+)/);
    return m ? m[1] + "%" : null;
    ''')
    if raw and raw != "0%" and raw != "%":
        bounce = raw
        print(f"    跳失率={bounce} (第{attempt+1}次)")
        break
    print(f"    跳失率等待重试 {attempt+1}/5 ...")
```

**关键细节**：
- `page.get()` 直接跳转 flow URL 时，某些 session cookie 不跟随（跟 referrer 或 cookie path 有关），导致重定向到 login
- 左侧菜单点击可以保持 session（MRCLEAN profile 特别容易丢 session）
- "日"按钮**必须用 JS click**（`s.click()`），用 `ele.click()` 会报 `NoRectError`（元素存在但无可见 rect）
- `.alife-one-design-sycm-indexes-trend` 是趋势数字专用容器，页面唯一，精准可靠

**登录按钮点击方式（重要！已在 v4 脚本中修复）**

千牛登录页填完密码后，`button[type=submit]` 会从 DOM 中消失，**必须先保存按钮引用再填表单**：

```python
# ✅ 正确：先找按钮保存引用，再填表单
btns = page.eles("tag:button")
login_btn = None
for b in btns:
    if b.text.strip() == "登录":
        login_btn = b
        break
page.ele("#fm-login-id", timeout=5).input(account)
page.ele("#fm-login-password", timeout=5).input(password)
dp_wait(0.5)
login_btn.click()  # 用之前保存的引用

# ❌ 错误：填完密码后再用 ele() 找按钮（此时按钮已从 DOM 消失）
page.ele("#fm-login-password").input(password)
page.ele("tag:button", timeout=5).click()  # → ElementNotFoundError
```

### DrissionPage `ele()` vs `eles()` 索引差异

DrissionPage `ele()` 是 1-indexed（`index=1` 找第2个），Playwright 是 0-indexed（`index=1` 找第1个）。**统一用 `eles()[0]` 避免歧义：**

```python
# DrissionPage: ele() 默认 index=1（找第2个），eles()[0] 才等于 Playwright 的 page.locator().first
page.eles("#fm-login-id")[0].input(account)  # ✅
page.ele("#fm-login-id").input(account)      # ⚠️ 可能找第2个匹配的坑
```

**DrissionPage 新开标签页**：用 `page.new_tab(url)`，不要用 `browser_console` 的 `window.open()`（后者会超时）

```python
# ✅ 正确
new_page = page.new_tab('https://branding.taobao.com/#!/login/index')
dp_wait(8)
print(new_page.url)

# ❌ 错误：browser_console window.open 会超时
page.run_js("window.open('https://...', '_blank')")  # → TimeoutError
```

**典型踩坑**：`page.ele('text:=商品')` 会匹配到页面第2个含"商品"的元素（如"商品速爆"链接），而不是左侧菜单栏的"商品"。**左侧菜单链接必须用 `eles()[0]`**：

```python
# ❌ 错误：匹配到"商品速爆"而不是左侧菜单"商品"
page.ele('text:=商品').click()

# ✅ 正确：找第一个含"商品"的a标签（左侧菜单）
for l in page.eles('tag:a'):
    if l.text.strip() == '商品':
        l.click()
        break
```

### 滑块验证
DrissionPage 独立 Chromium **通常不需要滑块验证**（浏览器指纹正常，阿里不触发检测）。如意外触发，处理方式：飞书通知用户手动滑动，等待滑块 DOM 消失后自动继续。

### 生意参谋不能直接 URL 访问
需从商家中心流程进入（session 隔离），直接访问可能触发检测。

### 操作节奏
每次 click/input 后等 1 秒，太快触发行为检测。

---

### ⚠️ DrissionPage 脚本必须复用同一进程（登录态不跨脚本保留）

DrissionPage 每新建一个 `ChromiumPage()` 就会启动一个全新浏览器，session/cookies 全部丢失，**之前脚本的登录状态不会保留到下一个脚本**。

**正确方式：整个采集流程在一个脚本进程内完成**，不要拆成多个独立脚本调用。

```bash
# ❌ 错误：每次调用都新建浏览器 → 都要重新登录
python3 -c "from DrissionPage import ChromiumPage; page = ChromiumPage()..."
python3 -c "from DrissionPage import ChromiumPage; page = ChromiumPage()..."

# ✅ 正确：单个脚本内复用同一个 ChromiumPage 实例
python3 << 'PYEOF'
from DrissionPage import ChromiumPage
page = ChromiumPage()
# 登录 → 昨日上新 → 生意参谋 → 万相台 → 品销宝 → 全部在一个脚本内
page.get("https://login.taobao.com/...")
# ...完整流程
page.quit()
PYEOF
```

如果需要分步执行（用户交互确认），用 **后台进程 + 进程间通信** 维持浏览器存活：

```bash
# 启动后台常驻浏览器进程
python3 ~/tmall-collector/browser_runner.py &
# 获取 PID，下次脚本 attach 到同一进程
```

### 已验证的千牛左侧菜单 → 生意参谋入口

- **"数据"菜单**（左侧栏底部）：
  - 位置：`top=651, left=17`
  - 元素：`<a class="navItem--uDJGIOeJ">` text="数据"
  - href：`https://sycm.taobao.com/` ✅ 直接是生意参谋
- **进入方式**：从千牛工作台 `https://myseller.taobao.com/home.htm/QnworkbenchHome/` 点击左侧"数据"即可，无需再直接 URL 跳转

### 频繁访问检测

同一 IP 短时间内多次访问生意参谋会被识别为爬虫。如遇检测，增加等待时间或暂停采集。

## 故障排除

| 问题 | 解法 |
|------|------|
| BrowserConnectError: port 9222 | 本机有其他 Chrome 占用 9222 端口（如 TeamCoherence、VS Code Chrome 调试等）。**解法**：在 `ChromiumOptions()` 后加 `options.auto_port(True)`，DrissionPage 会自动选用可用端口而非强制 9222 |
| 生意参谋弹安全提示 | 当前 DrissionPage 方案已验证无检测 |
| 采集数据为0 | 检查页面是否完全加载，增加 wait 时间 |
| 脚本卡住 | 检查是否有 `ipdb.set_trace()` 断点残留 |
| Excel 写入失败 | 检查文件是否被 Excel 占用 |
| 退款金额/淘宝客佣金为0或空 | 检查 COL dict 的 key 是否与 `name_map` 映射后的 field 名完全一致；检查写入条件是否排除了 0 值（应只排除 `\"\"` 和 `None`）|

### ⚠️ 写入 Excel 时「0 值」与「采集失败」的区别

写入条件要区分「真实 0 值」和「采集失败返回 0」：

- **真实 0 值**（如某平台没有投放，数据本身就是 0）→ 要写入 Excel，覆盖旧数据
- **采集失败**（px_data 返回全 "0" 字符串，或 px_data 为 None）→ 也要写入 Excel，清空旧数据残留

```python
# ❌ 错误：会跳过 "0" 字符串，导致采集失败时 Excel 旧数据残留
if px_data.get(key) and px_data[key] != "0":
    ws.cell(row=row, column=col).value = px_data[key]
# 用户看到"前天"数据，实际是昨天采集成功的旧值，条件跳过了本次全0

# ✅ 正确：区分 None 和 "0"，None 才跳过，"0" 照写
if px_data:
    for key, col in [...]:
        val = px_data.get(key)
        if val is not None:  # None = 采集过程出错，不动格子；"0" = 真实0或失败，均写入
            ws.cell(row=row, column=col).value = val
```

**症状**：只有品销宝数据显示"前天/昨天"，其他数据源正常 → 八成是写入条件跳过了全0。

## 自进化记录

### 2026-05-05 执行记录

- **结果**：部分成功 / 失败
- **异常**：
  1. **万相台 TABLE2 未渲染**：5次滚动重试全部失败，TABLE2 找不到，两个店铺万相台数据全0
  2. **品销宝 KPI 未加载**：新标签页导航后页面停留在 login，8次轮询全部超时
- **规律**：两个问题都是"之前没遇到过"的新坑。万相台可能是网络/页面加载变慢；品销宝可能是 session 在新标签页中未正确携带
- **改进**：
  - 万相台：未来可尝试增加重试次数（5→10次），或失败时 dump 诊断页面内容
  - 品销宝：在点击"进入后台"后需要检测 URL 是否含 login，如仍含 login 则需要完整登录流程后再继续导航

### 2026-05-05 v14 执行记录

- **结果**：✅ 全流程成功——倍力乐（生意参谋+万相台+品销宝）+ MRCLEAN（生意参谋+万相台），全部一次完成
- **异常**：无
- **规律**：品销宝新标签页流程稳定，第1次轮询即成功（非偶然）
- **改进**：v14 自进化记录标记为已解决，无需进一步调试
- **数据亮点**：
  - 倍力乐：访客5819/支付3.18万/转化11.02%/排名28（六层级）/品销宝成交2979元
  - MRCLEAN：访客1827/支付4787/转化8.59%/排名948（三层级）/万相台三组均有投放

### 2026-05-01 v12 执行记录

- **结果**：品销宝修复成功（v12），测试通过
- **异常**：无
- **规律**：branding.taobao.com 登录 session 有效期约 24 小时，昨天采完今天 session 过期，导致旧版"两步走"（只访问 base URL 不登录）失败
- **改进**：
  1. 访问 base URL 后必须检测 URL 是否含 `login`，必要时执行完整登录流程（账号+密码+点击+等15秒URL变化）
  2. 登录确认成功后 `page.get(report_url)` 直接有效（无需 JS hash）
  3. KPI 解析改用 `\n` 分割 lines，`标签\ue7aa` 在一行、下一行是数值，替代原来的跨行正则
- **根因**：04-28 的"两步走"在 session 有效时碰巧能用，但依赖了 session 没过期的假设；正确方案必须处理 session 过期的情况

### 2026-04-28 v11 执行记录

- **结果**：品销宝修复成功（v11）
- **异常**：品销宝 20 次轮询全部超时，页面内容始终是千牛/商家中心（不是品销宝）
- **规律**：branding.taobao.com 是**独立 cookie 系统**，和千牛/万相台不共享 session。直接 `page.get(hash_url)` 跳转，URL 变了但页面内容不变（SPAs don't rerender on same-page hash navigation without prior cookie establishment）
- **改进**：两步走——先 `page.get("https://branding.taobao.com/")` 建立 cookie，再 JS `window.location.hash` 触发 SPA 路由。KPI 第1次轮询就加载成功
- **根因**：v10 的判断"主tab直接跳转品销宝 URL，利用与千牛共享的登录态"是错的——品销宝 branding.taobao.com 和千牛/万相台（one.alimama.com）根本不在同一 cookie 系统
