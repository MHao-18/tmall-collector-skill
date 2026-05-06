#!/usr/bin/env python3
"""
天猫数据采集 v7.0 — playwright-cli 单 Profile 架构
一个 Profile 完成全部店铺：登录 → 采集 → 登出 → 切换店铺

浏览器：playwright-cli --headed --persistent（可见，方便调试）
数据提取：subprocess 调用 playwright-cli，解析 YAML 快照输出
"""

import subprocess, json, re, time, sys, os
from datetime import datetime, timedelta, date
from pathlib import Path
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HOME = os.path.expanduser("~")
PROFILE = f"{HOME}/pwc_workspace/tmall-auto"
CREDS_FILE = Path(__file__).parent / "credentials.json"
DEFAULT_EXCEL = f"{HOME}/Downloads/天猫汇总数据.xlsx"

SHOPS = {
    "MRCLEAN": {
        "name": "MRCLEAN",
        "display": "MRCLEAN旗舰店",
        "account": "mrclean旗舰店:西瓜",
        "password": "M20250909",
    },
    "BeiLiLe": {
        "name": "倍力乐",
        "display": "倍力乐旗舰店",
        "account": "倍力乐旗舰店:谢明豪",
        "password": "banmu888",
    },
}

YESTERDAY = (date.today() - timedelta(days=1)).strftime("%Y-%m-%d")

# ============================================================
# playwright-cli 包装
# ============================================================

PWC = "playwright-cli"

# playwright-cli daemon 会复用同一个浏览器进程
# 策略：先 `open --headed` 启动可见浏览器（后台），后续命令不用 headed

_daemon_running = False

def _run(*args, timeout=20, check=False):
    """执行 playwright-cli 命令，返回 stdout"""
    cmd = [PWC] + list(args)
    print(f"    [CMD] {' '.join(cmd[1:3])}...")
    result = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    if result.stdout:
        for line in result.stdout.split("\n")[:15]:
            if line.strip():
                print(f"      {line.strip()}")
    if result.returncode != 0:
        if result.stderr:
            for line in result.stderr.split("\n")[:5]:
                if line.strip():
                    print(f"      [ERR] {line.strip()}")
        if check:
            raise SystemExit(f"命令失败: {' '.join(cmd[1:4])}")
    return result.stdout


def browser_launch(headed=True):
    """
    启动 playwright-cli 浏览器 daemon（后台运行，不阻塞）
    headed=True  → 可见浏览器，方便调试
    只调用一次，后续导航统一用 goto()
    """
    global _daemon_running
    if _daemon_running:
        print("    [浏览器] 已启动，复用现有 daemon")
        return

    h_flag = "--headed" if headed else ""
    # 启动浏览器并立即返回（后台 daemon）
    subprocess.Popen(
        [PWC, "open", "https://loginmyseller.taobao.com",
         h_flag, "--persistent", f"--profile={PROFILE}"],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL
    )
    _daemon_running = True
    print("    [浏览器] 启动中（可见模式）...")
    time.sleep(5)  # 等 Chrome 完全启动
    print("    [浏览器] 就绪")


def pwc_goto(url):
    """
    用 goto 导航到 URL（连接现有 daemon，不开新进程）
    关键：同一 daemon 共享 cookie session
    """
    _run("goto", url, timeout=30)


def pwc_snapshot():
    """获取当前页面快照"""
    out = _run("snapshot", timeout=15)
    return out or ""


def pwc_click(ref):
    """点击元素"""
    _run("click", ref, timeout=10)


def pwc_fill(ref, text):
    """填写表单"""
    _run("fill", ref, text, timeout=10)


def pwc_type(text):
    """键盘输入"""
    _run("type", text, timeout=10)


def pwc_wait(seconds=3):
    """显式等待"""
    time.sleep(seconds)


def browser_close():
    """关闭 playwright-cli 浏览器"""
    global _daemon_running
    try:
        _run("close", timeout=10)
    except Exception:
        pass
    _daemon_running = False
    print("    [浏览器] 已关闭")

def parse_ref(text, label):
    """从快照文本中找元素的 ref（优先找 button/input/tab 等可交互元素）"""
    # 格式: button "label" [ref=e123] 或 generic "label" [ref=e123]
    # 精确匹配：element_type "label" [ref=XXX]
    patterns = [
        # button/input/link "label" [ref=XXX]
        rf'(?:button|input|link|textbox)\s+"{re.escape(label)}"\s+\[ref=([^\]]+)\]',
        # generic "label" [ref=XXX] — 兜底
        rf'generic\s+"{re.escape(label)}"\s+\[ref=([^\]]+)\]',
        # 行内格式: text: label ... [ref=XXX]
        rf'(?:^|\n)\s*-\s*[^\n]*{re.escape(label)}[^\n]*\[ref=([^\]]+)\]',
    ]
    for pattern in patterns:
        m = re.search(pattern, text, re.MULTILINE)
        if m:
            return m.group(1)
    return None

def parse_ref_by_type(text, role, name):
    """从快照中找指定 role+name 的元素的 ref"""
    # 格式: textbox "name" [ref=e123]
    pattern = rf'{role}\s+"{re.escape(name)}"\s+\[ref=([^\]]+)\]'
    m = re.search(pattern, text)
    return m.group(1) if m else None

def get_body_text(snapshot_text):
    """从快照提取纯文本内容"""
    lines = snapshot_text.split("\n")
    result = []
    for line in lines:
        # 去掉 ref 和格式标记，保留文字
        line = re.sub(r'\[ref=[^\]]+\]', '', line)
        line = re.sub(r'^\s*-\s*', '', line)
        line = line.strip()
        if line:
            result.append(line)
    return "\n".join(result)


# ============================================================
# 数据提取函数
# ============================================================

def _extract_num(text, label):
    """提取昨日数值（标签 → 昨日数字 模式）"""
    m = re.search(rf'{re.escape(label)}(?:[^昨日]*昨日)?\s*([0-9,]+(?:\.[0-9]+)?)', text, re.DOTALL)
    return m.group(1).replace(",", "") if m else ""

def _extract_pct(text, label):
    """提取百分比"""
    m = re.search(rf'{re.escape(label)}(?:[^0-9]*)([0-9.]+%)', text, re.DOTALL)
    return m.group(1) if m else ""

def collect_myseller_home():
    """
    从 myseller 首页（QnworkbenchHome）提取核心指标
    返回昨日数据
    """
    data = {}
    print("    [采集] myseller 首页...")
    snap = pwc_snapshot()
    if not snap:
        return data

    text = get_body_text(snap)

    # 找"访客数"字段段
    seg_start = text.find("访客数")
    if seg_start < 0:
        print("    [警告] 未找到访客数字段")
        return data

    # 取访客数字段附近 2500 字符（确保覆盖所有昨日值）
    segment = text[max(0, seg_start - 200):seg_start + 2500]

    data["访客数"] = _extract_num(segment, "访客数")
    data["浏览量"] = _extract_num(segment, "浏览量")
    data["支付金额"] = _extract_num(segment, "支付金额")
    data["支付子订单数"] = _extract_num(segment, "支付子订单数")
    data["支付买家数"] = _extract_num(segment, "支付买家数")
    data["支付转化率"] = _extract_pct(segment, "支付转化率")
    data["客单价"] = _extract_num(segment, "客单价")

    print(f"    [OK] 访客={data.get('访客数')} 金额={data.get('支付金额')} 订单={data.get('支付子订单数')} 转化率={data.get('支付转化率')}")
    return data


def collect_syc_rank():
    """
    从生意参谋（SYCM）采集：层级、排名、跳失率、核心指标
    """
    data = {}
    print("    [采集] 生意参谋...")

    snap = pwc_snapshot()
    body = get_body_text(snap)

    if "生意参谋" not in body:
        print("    [警告] 当前不在生意参谋页面")
        return data

    # ========== 先切换到昨日 ==========
    # 日期选择器在右上角，找到并修改日期
    # 先截图看看当前页面结构
    print("    [INFO] SYCM 当前页面 URL:")
    m = re.search(r'Page URL: ([^\s]+)', snap)
    if m:
        print(f"    {m.group(1)[:100]}")

    # 点击日期选择器（找"今天"或日期范围按钮）
    ref_date = parse_ref(snap, "今天")
    if not ref_date:
        ref_date = parse_ref(snap, "昨日")
    if not ref_date:
        # 找包含日期的按钮
        for line in snap.split("\n"):
            if "ref=" in line and ("今" in line or "昨" in line or "近7" in line):
                ref_date = re.search(r'\[ref=([^\]]+)\]', line)
                if ref_date:
                    ref_date = ref_date.group(1)
                    break

    if ref_date:
        print(f"    点击日期选择器 ref={ref_date}")
        pwc_click(ref_date)
        pwc_wait(2)
        snap = pwc_snapshot()

        # 找"昨日"选项
        ref_yesterday = parse_ref(snap, "昨日")
        if ref_yesterday:
            print(f"    选择「昨日」ref={ref_yesterday}")
            pwc_click(ref_yesterday)
            pwc_wait(3)
        else:
            print("    [警告] 未找到「昨日」选项")
    else:
        print("    [警告] 未找到日期选择器，尝试 URL 参数修改")
        # 通过 URL 参数切换日期
        current_url_m = re.search(r'Page URL: ([^\s]+)', snap)
        if current_url_m:
            import urllib.parse
            current_url = current_url_m.group(1)
            parsed = urllib.parse.urlparse(current_url)
            params = urllib.parse.parse_qs(parsed.query)
            params['dateType'] = ['yesterday']
            new_query = urllib.parse.urlencode(params, doseq=True)
            new_url = urllib.parse.urlunparse(parsed._replace(query=new_query))
            print(f"    通过 URL 修改日期: {new_url[:80]}")
            pwc_goto(new_url)
            pwc_wait(3)

    # ========== 采集层级和排名 ==========
    snap = pwc_snapshot()
    body = get_body_text(snap)

    # 找"首页"链接并点击（确保在首页，可以看到层级概览）
    ref_home = parse_ref(snap, "生意参谋")
    if ref_home:
        print(f"    点击「生意参谋」回到首页 ref={ref_home}")
        pwc_click(ref_home)
        pwc_wait(4)
        snap = pwc_snapshot()
        body = get_body_text(snap)

    # 提取层级（找 "第X层级 X名" 模式）
    m = re.search(r'第([一二三四五六七八九]+?)层级\s*(\d+)名', body)
    if m:
        cn_map = {'一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9}
        data["层级"] = str(cn_map.get(m.group(1), m.group(1)))
        data["店铺排名"] = m.group(2)
        print(f"    [OK] 层级={data['层级']} 排名={data['店铺排名']}")

    # 找跳失率
    m = re.search(r'跳失率[^0-9]*([0-9.]+%)', body)
    if m:
        data["跳失率"] = m.group(1)
        print(f"    [OK] 跳失率={data['跳失率']}")

    # ========== 流量看板 ==========
    # 点击"流量"菜单
    snap = pwc_snapshot()
    ref = parse_ref(snap, "流量")
    if ref:
        print(f"    点击「流量」菜单 ref={ref}")
        pwc_click(ref)
        pwc_wait(4)
        snap = pwc_snapshot()
        body = get_body_text(snap)

        # 提取表格数据
        tbl_idx = body.find("指标名称")
        if tbl_idx >= 0:
            tbl = body[tbl_idx:tbl_idx + 3000]
            def extract_tbl(label):
                pos = tbl.find(label)
                if pos < 0: return ""
                chunk = tbl[pos:pos + 300]
                m2 = re.search(r'^([0-9,]+(?:\.[0-9]+)?)', chunk.split("\n")[1] if "\n" in chunk else chunk)
                return m2.group(1).replace(",", "") if m2 else ""

            for k, v in {
                "访客数": extract_tbl("访客数"),
                "浏览量": extract_tbl("浏览量"),
                "支付金额": extract_tbl("支付金额"),
                "客单价": extract_tbl("客单价"),
                "跳失率": _extract_pct(tbl, "跳失率") or data.get("跳失率", ""),
            }.items():
                if v and k not in data:
                    data[k] = v

    # 关闭可能弹出的弹窗
    # 找"知道了"或关闭按钮
    snap = pwc_snapshot()
    ref_close = parse_ref(snap, "知道了") or parse_ref(snap, "关闭")
    if ref_close:
        print(f"    关闭弹窗 ref={ref_close}")
        pwc_click(ref_close)
        pwc_wait(1)

    return data


# ============================================================
# 登录/登出
# ============================================================

def wait_for_page_load(url_keyword=None, timeout=15):
    """等待页面 URL 包含指定关键字或跳离 login 页面"""
    deadline = time.time() + timeout
    while time.time() < deadline:
        snap = pwc_snapshot()
        if not snap:
            pwc_wait(1)
            continue
        if url_keyword:
            # 从快照中找 URL
            m = re.search(r'Page URL: ([^\s]+)', snap)
            if m and url_keyword in m.group(1):
                pwc_wait(2)  # 额外等一下渲染
                return True
        else:
            # 检查不再在登录页
            m = re.search(r'Page URL: ([^\s]+)', snap)
            if m and "login" not in m.group(1).lower():
                pwc_wait(2)
                return True
        pwc_wait(1)
    return False


def find_iframe_ref(snap, keyword):
    """在快照中找 iframe 内的元素 ref"""
    # 格式: iframe [ref=e14]: → generic [ref=f1e3]:
    # 找 iframe 内的元素
    m = re.search(rf'iframe\s+\[ref=([^\]]+)\].*?{re.escape(keyword)}\s+\[ref=([^\]]+)\]', snap, re.DOTALL)
    if m:
        return m.group(2)
    return None


def do_myseller_login(account, password):
    """
    在当前 myseller 登录页完成登录
    返回 True=成功
    """
    print(f"    [登录] {account}")
    snap = pwc_snapshot()
    body = get_body_text(snap)

    # 检查是否已有登录态
    if "QnworkbenchHome" in body or "myseller" in snap:
        m = re.search(r'Page URL: ([^\s]+)', snap)
        if m and "QnworkbenchHome" in m.group(1):
            print("    [OK] 已登录")
            return True

    # 找登录 iframe 内的 ref
    # 账号框
    ref_user = parse_ref_by_type(snap, "textbox", "账号名/邮箱/手机号")
    ref_pass = parse_ref_by_type(snap, "textbox", "请输入登录密码")
    ref_btn = parse_ref_by_type(snap, "button", "登录")

    # 如果找不到，尝试直接 click "密码登录" tab
    ref_tab = parse_ref(snap, "密码登录")
    if ref_tab:
        pwc_click(ref_tab)
        pwc_wait(1)
        snap = pwc_snapshot()
        ref_user = parse_ref_by_type(snap, "textbox", "账号名/邮箱/手机号")
        ref_pass = parse_ref_by_type(snap, "textbox", "请输入登录密码")
        ref_btn = parse_ref_by_type(snap, "button", "登录")

    if not ref_user or not ref_pass:
        print(f"    [错误] 未找到登录表单 ref_user={ref_user}")
        return False

    pwc_fill(ref_user, account)
    pwc_wait(0.5)
    pwc_fill(ref_pass, password)
    pwc_wait(0.5)

    if ref_btn:
        pwc_click(ref_btn)
    else:
        pwc_type("")  # 触发提交

    # 等待跳转
    ok = wait_for_page_load("QnworkbenchHome", timeout=20)
    if ok:
        print("    [OK] 登录成功")
    else:
        snap = pwc_snapshot()
        body = get_body_text(snap)
        if "账密错误" in body or "密码错误" in body:
            print("    [错误] 账密错误！")
        else:
            print("    [警告] 登录状态未知")

    return ok


def do_syc_login(account, password):
    """
    在 SYCM 登录页完成登录
    返回 True=成功
    """
    print(f"    [SYCM登录] {account}")
    snap = pwc_snapshot()
    body = get_body_text(snap)

    # 检查是否已有登录态（页面标题含店铺名）
    if "生意参谋" in body and ("旗舰店" in body or "主店" in body):
        print("    [OK] SYCM 已登录")
        return True

    ref_user = parse_ref_by_type(snap, "textbox", "账号名/邮箱/手机号")
    ref_pass = parse_ref_by_type(snap, "textbox", "请输入登录密码")
    ref_btn = parse_ref_by_type(snap, "button", "登录")

    if not ref_user:
        print(f"    [错误] 未找到 SYCM 登录表单")
        return False

    pwc_fill(ref_user, account)
    pwc_wait(0.5)
    pwc_fill(ref_pass, password)
    pwc_wait(0.5)
    pwc_click(ref_btn)

    ok = wait_for_page_load("sycm.taobao.com/portal", timeout=20)
    if ok:
        print("    [OK] SYCM 登录成功")
    else:
        print("    [警告] SYCM 登录状态未知")

    return ok


def logout():
    """登出当前账号：用 JS 直接调用退出 API"""
    print("    [登出]")
    # 尝试用 playwright-cli eval 执行 JS 登出
    result = subprocess.run(
        [PWC, "eval", "() => { const btns = document.querySelectorAll('button, a, [class*=\"logout\"], [class*=\"exit\"]'); for (const b of btns) { if (b.innerText.includes('退出')) { b.click(); return 'clicked: ' + b.innerText; } } return 'not found'; }"],
        capture_output=True, text=True, timeout=10
    )
    if result.stdout:
        print(f"    [JS logout] {result.stdout[:100]}")

    # 备选：导航到退出 URL
    pwc_goto("https://loginmyseller.taobao.com/?style=logout")
    pwc_wait(2)

    # 确认已到登录页
    snap = pwc_snapshot()
    if "欢迎登录" in snap or "login" in snap.lower():
        print("    [OK] 已退出，回到登录页")
    else:
        print("    [INFO] 登出后当前页面不确定，手动确认")
        pwc_wait(1)


def navigate_to_syc():
    """
    在当前 myseller 页面，点击左侧"数据"菜单
    会在新 tab 打开 SYCM（生意参谋）
    """
    print("    [导航] 生意参谋（点击「数据」菜单）")
    snap = pwc_snapshot()

    # 找"数据"按钮
    ref = parse_ref(snap, "数据")
    if not ref:
        print("    [警告] 未找到「数据」按钮，尝试直接打开 SYCM")
        pwc_goto("https://sycm.taobao.com/portal/home.htm")
        pwc_wait(5)
        return

    pwc_click(ref)
    print(f"    [OK] 点击了「数据」按钮 ref={ref}，等待 SYCM 加载...")
    pwc_wait(5)

    # 检查当前 URL 是否已是 SYCM
    snap = pwc_snapshot()
    m = re.search(r'Page URL: ([^\s]+)', snap)
    current_url = m.group(1) if m else ""
    if "sycm" in current_url:
        print(f"    [OK] 当前已是 SYCM: {current_url[:60]}")
    else:
        print(f"    [INFO] 当前页面: {current_url[:60]}，SYCM 可能在新 tab")


def open_syc_directly():
    """直接打开 SYCM（连接现有 daemon）"""
    pwc_goto("https://sycm.taobao.com/portal/home.htm")
    pwc_wait(5)


# ============================================================
# Excel
# ============================================================

COLUMNS = [
    "账号", "是否完成",
    "访客数", "浏览量", "支付金额", "退款金额", "跳失率", "店铺排名", "层级",
    "支付子订单数", "客单价", "支付转化率", "淘宝客佣金",
    "关键词展现量", "关键词点击量", "关键词花费", "关键词转化率", "关键词成交金额", "关键词成交笔数",
    "货品展现量", "货品点击量", "货品花费", "货品转化率", "货品成交金额", "货品成交笔数",
    "精准人群展现量", "精准人群点击量", "精准人群花费", "精准人群转化率", "精准人群成交金额", "精准人群成交笔数",
    "品销展现量", "品销点击量", "品销消耗", "品销成交金额", "品销转化率",
]


def ensure_excel(path):
    if Path(path).exists():
        return
    wb = openpyxl.Workbook()
    ws = wb.active
    for c_idx, name in enumerate(COLUMNS, 1):
        ws.cell(row=2, column=c_idx, value=name)
    for r_idx, (key, cfg) in enumerate(SHOPS.items(), 3):
        ws.cell(row=r_idx, column=1, value=cfg["display"])
        ws.cell(row=r_idx, column=2, value="")
    wb.save(path)


def write_row(excel_path, account, data):
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    target_row = None
    for r in range(3, ws.max_row + 1):
        if str(ws.cell(r, 1).value) == account:
            target_row = r
            break
    if target_row is None:
        target_row = ws.max_row + 1
        ws.cell(target_row, 1, account)

    col_map = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(2, c).value
        if v:
            col_map[str(v)] = c

    for col_name, val in data.items():
        if col_name in col_map:
            ws.cell(target_row, col_map[col_name], val if val is not None else "")

    wb.save(excel_path)


def apply_style(excel_path):
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    for mg in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(mg))
    for cell in ws[1]:
        cell.value = None

    groups = [
        ("店铺信息", 1, 2, "1F4E79"),
        ("店铺数据", 3, 14, "2E75B6"),
        ("关键词计划", 15, 20, "138A07"),
        ("全站推广", 21, 26, "E67E22"),
        ("精准人群", 27, 32, "7B2D8B"),
        ("明星店铺", 33, 37, "C0392B"),
    ]
    hdr_font = Font(bold=True, size=11, color="FFFFFF")
    hdr_align = Alignment(horizontal="center", vertical="center")
    for label, sc, ec, color in groups:
        ws.cell(row=1, column=sc).value = label
        ws.cell(row=1, column=sc).font = hdr_font
        ws.cell(row=1, column=sc).fill = PatternFill("solid", fgColor=color)
        ws.cell(row=1, column=sc).alignment = hdr_align
        if sc != ec:
            ws.merge_cells(start_row=1, start_column=sc, end_row=1, end_column=ec)
    ws.row_dimensions[1].height = 22

    for cell in ws[2]:
        if cell.value:
            cell.font = Font(bold=True, size=9)

    alt_fill = PatternFill("solid", fgColor="EEF2F8")
    for r in range(3, ws.max_row + 1):
        if (r - 3) % 2 == 1:
            for c in range(1, ws.max_column + 1):
                ws.cell(row=r, column=c).fill = alt_fill

    wb.save(excel_path)


# ============================================================
# 店铺采集主流程
# ============================================================

def collect_shop(shop_key, cfg, excel_path):
    """
    单店铺采集流程：
    1. 打开 myseller 登录页
    2. 登录 myseller
    3. 点击"数据"→SYCM在新tab打开
    4. 登录 SYCM
    5. 采集 SYCM 数据
    6. 切回 myseller tab，采集 myseller 数据
    7. 登出
    """
    print(f"\n{'='*50}")
    print(f"🏪 采集店铺: {cfg['display']}")
    print(f"{'='*50}")

    account = cfg["account"]
    password = cfg["password"]

    try:
        # Step 0: 启动浏览器（如未启动）
        browser_launch(headed=True)
        pwc_wait(3)

        # Step 1: 打开 myseller 登录页（goto 连接现有 daemon）
        print("\n[Step 1] 打开千牛登录页...")
        pwc_goto("https://loginmyseller.taobao.com")
        pwc_wait(4)

        # Step 2: 登录 myseller
        print("\n[Step 2] 登录 myseller...")
        ok = do_myseller_login(account, password)
        if not ok:
            raise Exception("myseller 登录失败")

        # Step 3: 点击"数据"→SYCM在新tab打开
        print("\n[Step 3] 打开生意参谋...")
        # 先点击"数据"按钮，等新tab打开
        snap = pwc_snapshot()
        ref_data = parse_ref(snap, "数据")
        if ref_data:
            print(f"    点击「数据」按钮 ref={ref_data}")
            pwc_click(ref_data)
            pwc_wait(5)  # 等新tab打开并加载

        # Step 4: SYCM 登录（如果需要）
        # 注意：SYCM 可能有独立登录页，需要单独处理
        print("\n[Step 4] 登录 SYCM（如需要）...")

        # 先检查当前页面URL
        snap = pwc_snapshot()
        m = re.search(r'Page URL: ([^\s]+)', snap)
        current_url = m.group(1) if m else ""
        print(f"    当前URL: {current_url[:80]}")

        if "sycm" in current_url and "login" in current_url.lower():
            ok = do_syc_login(account, password)
            if not ok:
                print("    [警告] SYCM 登录失败，继续尝试采集")
        elif "sycm" not in current_url:
            # 当前不在SYCM，SYCM可能在新tab —— 尝试直接打开
            print("    当前不在SYCM，尝试直接打开...")
            pwc_goto("https://sycm.taobao.com/portal/home.htm")
            pwc_wait(5)
            snap = pwc_snapshot()
            m2 = re.search(r'Page URL: ([^\s]+)', snap)
            url2 = m2.group(1) if m2 else ""
            if "login" in url2.lower():
                do_syc_login(account, password)
        else:
            print("    [OK] SYCM 无需重新登录")

        # Step 5: 采集 SYCM 数据
        print("\n[Step 5] 采集 SYCM 数据...")
        syc_data = collect_syc_rank()

        # Step 6: 切回 myseller tab，采集 myseller 数据
        print("\n[Step 6] 切回 myseller 采集...")
        snap = pwc_snapshot()
        m = re.search(r'Page URL: ([^\s]+)', snap)
        current_url = m.group(1) if m else ""
        if "sycm" in current_url:
            # 切回myseller
            pwc_goto("https://myseller.taobao.com/home.htm/QnworkbenchHome/")
            pwc_wait(4)

        myseller_data = collect_myseller_home()

        # Step 7: 登出
        print("\n[Step 7] 登出...")
        logout()

        # 合并数据
        result = {"账号": cfg["display"], "是否完成": "✅"}
        result.update(syc_data)
        result.update(myseller_data)

        write_row(excel_path, cfg["display"], result)
        print(f"\n✅ [{cfg['display']}] 数据采集完成！")
        for k, v in result.items():
            if v and k not in ("账号", "是否完成"):
                print(f"    {k}={v}")

        return True

    except Exception as e:
        print(f"\n❌ [{cfg['display']}] 异常: {e}")
        import traceback
        traceback.print_exc()
        err_msg = "❌" + str(e)[:30]
        write_row(excel_path, cfg["display"], {"是否完成": err_msg})
        return False


# ============================================================
# 主入口
# ============================================================

def main():
    excel = DEFAULT_EXCEL
    shop_filter = None

    # 简单参数解析
    args = sys.argv[1:]
    for i, arg in enumerate(args):
        if arg in ("--force", "-f"):
            pass  # v1 暂不支持 force
        elif arg in ("--shop", "-s") and i + 1 < len(args):
            shop_filter = args[i + 1]

    ensure_excel(excel)

    print("=" * 50)
    print("🏪 天猫数据采集 v7.0（playwright-cli 单 Profile）")
    print(f"   输出: {excel}")
    print(f"   Profile: {PROFILE}")
    print("=" * 50)

    # 先启动一次浏览器，所有店铺复用同一个 session
    browser_launch(headed=True)

    results = []
    try:
        for shop_key, cfg in SHOPS.items():
            if shop_filter and shop_filter.lower() not in shop_key.lower():
                print(f"\n⏭️  跳过 {cfg['display']}（--shop 过滤）")
                continue
            ok = collect_shop(shop_key, cfg, excel)
            results.append((cfg["display"], ok))
    finally:
        # 所有店铺采完，统一关闭浏览器
        browser_close()

    print("\n" + "=" * 50)
    print("📊 采集结果:")
    for name, ok in results:
        status = "✅" if ok else "❌"
        print(f"  {status} {name}")

    apply_style(excel)
    print(f"\n📁 已保存: {excel}")


if __name__ == "__main__":
    main()
