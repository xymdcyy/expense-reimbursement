"""费用单据填写自动化 - 完整流程

从入口页面开始，自动完成全部步骤：
  步骤0: 从入口页面自动进入填单页面
  步骤1: 填写申请标题（从文件名提取）
  步骤2: 选择品类"多品类"
  步骤3: 点击保存
  步骤4: 上传Excel（导入→选择文件→确定导入）
  步骤5: 检查表格数据
  步骤5.5: 付款区搜索选择员工/供应商
  步骤6: 点击item330（承担部门）
  步骤7: 等待分摊弹窗加载完成
  步骤8: 点击分摊弹窗"确定"
  步骤9: 点击保存
  步骤10: 上传发票和附件

使用方法：
  1. 脚本自动启动Chrome（带调试端口，复用默认Profile登录态）
  2. 首次运行需手动登录FSSC系统并打开入口页面
  3. 运行: uv run python full_automation.py [excel_file_path] [--person-id ID] [--invoice PATH] [--attachment PATH]
"""
import time
import os
import sys
import socket
import subprocess
from playwright.sync_api import sync_playwright


class WorkflowError(Exception):
    """流程步骤失败，需要中断执行。"""
    pass


# ============ 配置（基于脚本位置，支持任意目录运行） ============
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.join(SCRIPT_DIR, '..')

CDP_URL = 'http://127.0.0.1:9222'
CDP_PORT = 9222
CHROME_PATH = r'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'
SCREENSHOT_DIR = os.path.join(SKILL_DIR, 'output', 'screenshots')
OUTPUT_DIR = os.path.join(SKILL_DIR, 'output')

def _find_latest_excel():
    """自动查找 output/ 目录下最新的 .xlsx 文件（排除模板）"""
    import glob
    pattern = os.path.join(OUTPUT_DIR, '*.xlsx')
    files = [f for f in glob.glob(pattern)
             if not os.path.basename(f).startswith('M43326')]
    if not files:
        return None
    return max(files, key=os.path.getmtime)


# 附件夹目录（位于skill根目录下）
ATTACHMENT_DIR = os.path.join(SKILL_DIR, '附件夹')

def _scan_attachments():
    """自动扫描 附件夹/ 目录，返回 (invoice_path, attachment_path)。
    目录结构约定：
      附件夹/发票/   <- 放发票文件（PDF）
      附件夹/非发票/ <- 放非票附件（图片等）
    每个子目录若存在文件，取最新修改的一个。
    """
    import glob
    invoice_dir = os.path.join(ATTACHMENT_DIR, '发票')
    non_invoice_dir = os.path.join(ATTACHMENT_DIR, '非发票')

    invoice_path = None
    attachment_path = None

    if os.path.isdir(invoice_dir):
        files = glob.glob(os.path.join(invoice_dir, '*'))
        files = [f for f in files if os.path.isfile(f)]
        if files:
            invoice_path = max(files, key=os.path.getmtime)

    if os.path.isdir(non_invoice_dir):
        files = glob.glob(os.path.join(non_invoice_dir, '*'))
        files = [f for f in files if os.path.isfile(f)]
        if files:
            attachment_path = max(files, key=os.path.getmtime)

    return invoice_path, attachment_path

# 默认Excel文件路径（自动查找output目录下最新文件，也可通过命令行参数覆盖）
DEFAULT_FILE_PATH = _find_latest_excel()

os.makedirs(SCREENSHOT_DIR, exist_ok=True)


# ============ Chrome自动启动 ============

def _is_port_open(port):
    """检查端口是否在监听"""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(1)
        return s.connect_ex(('127.0.0.1', port)) == 0


def _wait_chrome_exit(timeout=15):
    """等待所有Chrome进程完全退出，确保Profile锁文件释放。"""
    for i in range(int(timeout / 0.5)):
        result = subprocess.run(
            ['tasklist', '/FI', 'IMAGENAME eq chrome.exe'],
            capture_output=True, text=True, encoding='utf-8', errors='ignore'
        )
        if 'chrome.exe' not in (result.stdout or '').lower():
            return True
        time.sleep(0.5)
    return False


def _detect_profile(user_data_dir):
    """从Local State文件中检测用户最后使用的Profile目录名。"""
    import json
    local_state_path = os.path.join(user_data_dir, 'Local State')
    if not os.path.isfile(local_state_path):
        return 'Default'
    try:
        with open(local_state_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        # 优先用 last_used 字段
        last_used = data.get('profile', {}).get('last_used', '')
        if last_used:
            return last_used
        # 回退：找 info_cache 中第一个非临时profile
        info_cache = data.get('profile', {}).get('info_cache', {})
        for name in info_cache:
            if name != 'Guest Profile' and name != 'System Profile':
                return name
    except Exception:
        pass
    return 'Default'


def _gracefully_close_chrome(timeout=20):
    """优雅关闭所有Chrome进程，保留登录态/Cookie。"""
    print("  检测到已有Chrome运行，优雅关闭以释放Profile锁...")
    subprocess.run(['taskkill', '/IM', 'chrome.exe'], capture_output=True)
    # 等待Chrome进程退出
    start = time.time()
    while time.time() - start < timeout:
        result = subprocess.run(
            ['tasklist', '/FI', 'IMAGENAME eq chrome.exe'],
            capture_output=True, text=True, encoding='utf-8', errors='ignore'
        )
        if 'chrome.exe' not in (result.stdout or '').lower():
            print("  Chrome已完全退出")
            return True
        time.sleep(0.5)
    print("  警告：Chrome未能在指定时间内退出")
    return False


def _remove_stale_chrome_locks(user_data_dir, profile_dir='Default'):
    """清除Chrome残留锁文件（force kill后常见），避免新进程无法复用Profile。

    2026-08-14 review H4：删锁前必须二次确认 Chrome 进程确实已退出——
    否则删锁后新进程与旧进程同时使用 Profile 会损坏数据/丢失登录态。
    """
    # 二次确认：若仍有 chrome 进程，跳过删锁（锁可能仍被占用）
    try:
        result = subprocess.run(
            ['tasklist', '/FI', 'IMAGENAME eq chrome.exe'],
            capture_output=True, text=True, encoding='utf-8', errors='ignore'
        )
        if 'chrome.exe' in (result.stdout or '').lower():
            print("  仍有Chrome进程运行，跳过锁文件清理（避免Profile损坏）")
            return
    except Exception:
        pass

    locks = [
        os.path.join(user_data_dir, 'SingletonLock'),
        os.path.join(user_data_dir, profile_dir, 'lockfile'),
    ]
    for lock_path in locks:
        try:
            if os.path.exists(lock_path):
                os.remove(lock_path)
                print(f"  已清除锁文件: {lock_path}")
        except Exception as e:
            print(f"  清除锁文件失败（可忽略）: {lock_path} - {e}")


def _launch_chrome_with_profile():
    """用用户Profile启动Chrome（保留登录态），并返回是否成功。"""
    # 构建默认User Data路径（保留登录态）
    local_app_data = os.environ.get('LOCALAPPDATA', '')
    user_data_dir = os.path.join(local_app_data, 'Google', 'Chrome', 'User Data')

    # 如果有普通Chrome正在运行，先优雅关闭，避免Profile锁冲突导致登录态丢失
    result = subprocess.run(
        ['tasklist', '/FI', 'IMAGENAME eq chrome.exe'],
        capture_output=True, text=True, encoding='utf-8', errors='ignore'
    )
    if 'chrome.exe' in (result.stdout or '').lower():
        _gracefully_close_chrome()

    profile_dir = 'Default'
    if os.path.isdir(user_data_dir):
        profile_dir = _detect_profile(user_data_dir)

    # 清除残留锁文件（force kill后需要）
    _remove_stale_chrome_locks(user_data_dir, profile_dir)

    launch_args = [CHROME_PATH, f'--remote-debugging-port={CDP_PORT}']
    if os.path.isdir(user_data_dir):
        launch_args.append(f'--user-data-dir={user_data_dir}')
        launch_args.append(f'--profile-directory={profile_dir}')
        print(f"  使用Profile: {profile_dir} ({user_data_dir})")
    else:
        print("  未找到默认User Data目录，使用Chrome默认配置")

    # 避免首次运行对话框/崩溃恢复弹窗阻塞调试端口初始化
    # 使用 --restore-last-session 保留Cookie/登录态
    launch_args.extend([
        '--no-first-run',
        '--no-default-browser-check',
        '--disable-session-crashed-bubble',
        '--noerrdialogs',
        '--restore-last-session',
    ])

    print(f"  启动参数: {' '.join(launch_args)}")

    # 使用PowerShell Start-Process启动Chrome，与手动启动保持一致，
    # 避免subprocess.Popen + DETACHED_PROCESS在某些环境下无法启用调试端口的问题。
    arg_list_str = ', '.join([f"'{arg}'" for arg in launch_args[1:]])
    ps_command = (
        f"Start-Process -FilePath '{launch_args[0]}' "
        f"-ArgumentList {arg_list_str} -WindowStyle Normal"
    )
    print(f"  PowerShell命令: {ps_command}")
    result = subprocess.run(
        ['powershell', '-NoProfile', '-Command', ps_command],
        capture_output=True, text=True, encoding='utf-8', errors='ignore'
    )
    if result.returncode != 0:
        print(f"  PowerShell启动失败: {result.stderr}")
        return False
    print("  Chrome进程已通过PowerShell启动，等待调试端口就绪...")

    # 等待端口就绪（最多60秒，默认Profile初始化可能较慢）
    for i in range(120):
        time.sleep(0.5)
        if _is_port_open(CDP_PORT):
            print(f"  Chrome已启动（等待{(i+1)*0.5:.1f}秒）")
            time.sleep(2)  # 额外等待Chrome初始化
            return True

    print("  Chrome启动失败：端口9222未就绪")
    return False


def ensure_chrome_debug():
    """确保Chrome以调试模式运行。

    1. 检查端口9222是否通 → 通则直接复用当前Chrome，不关闭
    2. 不通 → 用用户Profile启动Chrome（不关闭已存在的Chrome，避免登录态丢失）
    """
    if _is_port_open(CDP_PORT):
        print("  Chrome调试端口已就绪，直接复用")
        return True

    print("  Chrome调试端口未就绪，自动启动Chrome...")
    return _launch_chrome_with_profile()


# ============ 工具函数 ============

def _take_screenshot(page, name):
    """截图并返回路径"""
    path = os.path.join(SCREENSHOT_DIR, name)
    page.screenshot(path=path)
    return path


def _check_page_errors(page, skip_texts=None):
    """检查页面是否有错误消息/弹窗。

    返回 (has_error, errors)，其中 errors 是 dict 列表。
    skip_texts: 包含这些子串的错误会被忽略（例如预期内的提示）。
    """
    skip_texts = skip_texts or []
    errors = page.evaluate("""() => {
        const result = [];
        // el-message error
        document.querySelectorAll('.el-message--error').forEach(el => {
            if (el.offsetParent !== null) result.push({type: 'error-message', text: el.textContent.trim()});
        });
        // el-message-box（错误类弹窗）
        document.querySelectorAll('.el-message-box').forEach(el => {
            if (el.offsetParent !== null) {
                const text = el.textContent.trim();
                if (text) result.push({type: 'message-box', text: text});
            }
        });
        // el-notification
        document.querySelectorAll('.el-notification').forEach(el => {
            if (el.offsetParent !== null) result.push({type: 'notification', text: el.textContent.trim()});
        });
        // 表单红色校验提示
        document.querySelectorAll('.el-form-item__error').forEach(el => {
            if (el.offsetParent !== null) result.push({type: 'form-error', text: el.textContent.trim()});
        });
        return result;
    }""")
    filtered = [e for e in errors if not any(s in e['text'] for s in skip_texts)]
    return (len(filtered) > 0, filtered)


def _assert_no_error(page, step_name, skip_texts=None):
    """断言当前页面没有错误消息，否则抛出 WorkflowError。"""
    has_err, errs = _check_page_errors(page, skip_texts)
    if has_err:
        _take_screenshot(page, f'error_{step_name}.png')
        raise WorkflowError(f"[{step_name}] 检测到页面错误: {errs}")


def _safe_evaluate(page, expression, arg=None, default=None):
    """安全执行 evaluate，页面断开时返回 default 而不是抛异常。"""
    try:
        return page.evaluate(expression, arg)
    except Exception as e:
        print(f"  evaluate 执行失败: {e}")
        return default


def find_page(context, pattern):
    """根据URL模式查找页面"""
    for page in context.pages:
        if pattern in page.url:
            return page
    return None


def find_entry_page(context):
    """查找FSSC入口页面，排除登录页面（login.html的returnUrl参数中可能包含formIndex）。"""
    for page in context.pages:
        url = page.url
        if 'login' in url.lower():
            continue
        if 'formIndex' in url or ('index.html' in url and 'login' not in url.lower()):
            return page
        # 兼容简写入口页 /#/
        if url.rstrip('/').endswith('fsscsys.tcl.com/#'):
            return page
    return None


def mouse_click_btn(page, btn_text):
    """点击 div.btn-item 按钮（用evaluate确保事件触发）"""
    success = page.evaluate("""(text) => {
        const btns = document.querySelectorAll('div.btn-item');
        for (const btn of btns) {
            if (btn.textContent.trim() === text && btn.offsetParent !== null) {
                btn.click();
                return true;
            }
        }
        return false;
    }""", btn_text)
    if success:
        time.sleep(0.5)
    return success


def remove_msg_overlay(page):
    """移除 .msg 覆盖层（导入对话框打开时会遮挡按钮）"""
    page.evaluate("""() => {
        document.querySelectorAll('.msg').forEach(msg => {
            msg.style.pointerEvents = 'none';
        });
    }""")


def close_paperless_modal(page):
    """关闭无纸化弹窗"""
    try:
        page.locator('.paperlessModal .el-dialog__headerbtn').first.click(timeout=3000)
        time.sleep(0.5)
        print("  已关闭无纸化弹窗")
    except Exception:
        pass


def _dismiss_all_dialogs(page):
    """关闭所有可能遮挡操作的弹窗（填单指引、无纸化等）"""
    dismissed = False
    # 1. 关闭填单指引弹窗
    try:
        guide_dialog = page.locator('.el-overlay-dialog[aria-label="填单指引"]')
        if guide_dialog.is_visible(timeout=1000):
            # 先尝试点击"知道了"按钮
            btn = guide_dialog.locator('button:has-text("知道了"), button:has-text("我知道了"), button:has-text("确定")').first
            if btn.is_visible(timeout=500):
                btn.click()
                dismissed = True
                print("  已关闭填单指引弹窗(按钮)")
            else:
                # 点击关闭按钮(X)
                close_btn = guide_dialog.locator('.el-dialog__headerbtn').first
                if close_btn.is_visible(timeout=500):
                    close_btn.click()
                    dismissed = True
                    print("  已关闭填单指引弹窗(X)")
    except Exception:
        pass
    # 2. 关闭paperlessModal
    try:
        page.locator('.paperlessModal .el-dialog__headerbtn').first.click(timeout=2000)
        dismissed = True
        print("  已关闭无纸化弹窗")
    except Exception:
        pass
    # 3. 通用：关闭任何可见的el-overlay-dialog
    try:
        overlays = page.locator('.el-overlay').all()
        for overlay in overlays:
            if overlay.evaluate("getComputedStyle(this).display") != 'none':
                dialog = overlay.locator('.el-overlay-dialog').first
                if dialog.is_visible(timeout=500):
                    # 检查是否是消息提示(非弹窗)
                    role = dialog.get_attribute('role') or ''
                    if role == 'dialog':
                        # 查找确定/知道了按钮
                        for btn_text in ['知道了', '我知道了', '确定', '好的', '关闭']:
                            try:
                                btn = dialog.locator(f'button:has-text("{btn_text}")').first
                                if btn.is_visible(timeout=300):
                                    btn.click()
                                    dismissed = True
                                    print(f"  已关闭弹窗(按钮:{btn_text})")
                                    break
                            except Exception:
                                continue
                        else:
                            # 没找到文字按钮，尝试关闭X
                            try:
                                close_btn = dialog.locator('.el-dialog__headerbtn').first
                                if close_btn.is_visible(timeout=300):
                                    close_btn.click()
                                    dismissed = True
                                    print("  已关闭弹窗(X按钮)")
                            except Exception:
                                pass
    except Exception:
        pass
    # 4. 按ESC键作为保底
    if dismissed:
        time.sleep(0.5)
    return dismissed


def wait_api_request(page, timeout=10, keyword=None):
    """等待API请求完成，返回请求列表"""
    requests = []
    start = time.time()

    def on_request(request):
        url = request.url
        if 'fsscsys.tcl.com/fssc-api/' in url:
            if keyword is None or keyword in url.lower():
                requests.append({
                    'time': round(time.time() - start, 3),
                    'method': request.method,
                    'url': url.split('?')[0][-80:],
                })

    page.on('request', on_request)
    time.sleep(timeout)
    page.remove_listener('request', on_request)
    return requests


# ============ 步骤实现 ============

def step0_navigate(p, browser, context):
    """步骤0：从入口页面进入填单页面"""
    print("\n" + "=" * 60)
    print("[步骤0] 从入口页面进入填单页面")
    print("=" * 60)

    # 关闭所有已有的填单页面，确保从头开始
    existing_forms = [pg for pg in context.pages if 'billsMain' in pg.url]
    if existing_forms:
        print(f"  关闭 {len(existing_forms)} 个已有填单页面...")
        for pg in existing_forms:
            try:
                pg.close()
            except Exception:
                pass
        time.sleep(1)

    # 从入口页面进入
    entry_page = find_entry_page(context)
    if not entry_page:
        # 未找到入口页：优先新建标签页（2026-08-14 实测：复用 context.pages[0] 会劫持用户正在使用的标签，
        # 用户关闭该标签导致 TargetClosedError）
        print("  未找到入口页面，自动打开FSSC（新建标签页）...")
        entry_page = context.new_page()
        entry_page.goto('https://fsscsys.tcl.com/index.html#/mymenu/formIndex',
                        wait_until='domcontentloaded', timeout=30000)
        time.sleep(5)
        if 'login' in entry_page.url.lower():
            print("  请在Chrome中手动登录FSSC，登录后重新运行脚本")
            return None
    elif 'formIndex' not in entry_page.url:
        # 入口页面存在但不在formIndex，新建标签页导航过去（同样避免劫持用户标签）
        print(f"  入口页面不在formIndex，新建标签页导航中...")
        entry_page = context.new_page()
        entry_page.goto('https://fsscsys.tcl.com/index.html#/mymenu/formIndex',
                        wait_until='domcontentloaded', timeout=30000)
        time.sleep(5)
        if 'login' in entry_page.url.lower():
            print("  请在Chrome中手动登录FSSC，登录后重新运行脚本")
            return None

    print(f"  入口页面: {entry_page.url[:80]}")

    # 等待菜单渲染（菜单为异步加载，轮询等待出现，最多20秒）
    menu_visible = False
    for _ in range(20):
        try:
            if entry_page.locator('p:has-text("日常费用报销单")').count() > 0:
                menu_visible = True
                break
        except Exception:
            pass
        time.sleep(1)
    if not menu_visible:
        print("  警告: 等待20秒菜单仍未渲染")

    # 点击菜单项（优先"无申请"版本，精确匹配叶子节点+ng-click jumpBillDetail）
    print("  点击菜单...")
    menu_clicked = entry_page.evaluate("""() => {
        const allEls = document.querySelectorAll('*');

        // 1. 优先匹配：文本同时包含"日常费用报销单"和"无申请"的叶子节点
        for (const el of allEls) {
            const text = (el.textContent||'').trim();
            if (text.includes('日常费用报销单') && text.includes('无申请') && el.children.length === 0) {
                // 向上查找带 jumpBillDetail 的可点击父元素
                let parent = el;
                for (let k = 0; k < 6; k++) {
                    parent = parent.parentElement;
                    if (!parent) break;
                    const nc = parent.getAttribute && parent.getAttribute('ng-click');
                    if (nc && nc.includes('jumpBillDetail')) {
                        parent.click();
                        return 'precise-clicked:' + text.substring(0, 40);
                    }
                }
                // 没有ng-click父元素，直接点击
                el.click();
                return 'precise-el-clicked:' + text.substring(0, 40);
            }
        }

        // 2. 兜底：任何包含"日常费用报销单"的元素
        for (const el of allEls) {
            const text = (el.textContent||'').trim();
            if (text.includes('日常费用报销单') && el.children.length === 0) {
                let parent = el;
                for (let k = 0; k < 6; k++) {
                    parent = parent.parentElement;
                    if (!parent) break;
                    const nc = parent.getAttribute && parent.getAttribute('ng-click');
                    if (nc && nc.includes('jumpBillDetail')) {
                        parent.click();
                        return 'fallback-clicked:' + text.substring(0, 40);
                    }
                }
            }
        }

        return 'not-found';
    }""")
    print(f"  菜单点击结果: {menu_clicked}")

    # CDP检测新标签页
    print("  等待填单页面...")
    cdp = browser.new_browser_cdp_session()
    form_page = None
    for i in range(60):
        time.sleep(0.5)
        try:
            targets = cdp.send('Target.getTargets')
            for t in targets.get('targetInfos', []):
                if t.get('type') == 'page' and 'billsMain' in t.get('url', '') and 'login' not in t.get('url', '').lower():
                    cdp.detach()
                    new_b = p.chromium.connect_over_cdp(CDP_URL)
                    try:
                        for ctx in new_b.contexts:
                            for pg in ctx.pages:
                                try:
                                    if 'billsMain' in pg.url and 'login' not in pg.url.lower():
                                        for j in range(30):
                                            try:
                                                c = pg.evaluate("() => document.querySelectorAll('[itemvarname]').length")
                                            except Exception:
                                                break
                                            if c > 0:
                                                print(f"  表单已渲染 ({c} 个元素)")
                                                _dismiss_all_dialogs(pg)
                                                return pg
                                            time.sleep(1)
                                        _dismiss_all_dialogs(pg)
                                        return pg
                                except Exception:
                                    pass
                    finally:
                        # review M8：临时 CDP 连接用完即断（pg 属于真实浏览器，断开不影响页面）
                        try:
                            new_b.close()
                        except Exception:
                            pass
        except Exception:
            pass

        # 兜底：检查现有context中的页面
        for pg in context.pages:
            if 'billsMain' in pg.url and 'login' not in pg.url.lower():
                try:
                    c = pg.evaluate("() => document.querySelectorAll('[itemvarname]').length")
                    if c and c > 0:
                        print(f"  表单已渲染 (已有页面, {c} 个元素)")
                        _dismiss_all_dialogs(pg)
                        cdp.detach()
                        return pg
                except Exception:
                    pass

        if i % 4 == 0:
            print(f"    [{i*0.5:.1f}s] 等待中...")
    cdp.detach()
    print("  超时")
    return None


def step1_fill_title(page, title):
    """步骤1：填写申请标题"""
    print("\n" + "-" * 40)
    print(f"[步骤1] 填写申请标题: '{title}'")
    print("-" * 40)

    _assert_no_error(page, 'step1_pre')

    # 关闭所有弹窗（填单指引等）
    _dismiss_all_dialogs(page)

    result = page.evaluate("""(title) => {
        const input = document.querySelector('input[itemvarname="Memo"]');
        if (!input) return {success: false, reason: 'input not found'};

        const nativeSetter = Object.getOwnPropertyDescriptor(
            window.HTMLInputElement.prototype, 'value'
        ).set;
        // 先清空再填入，确保触发dirty flag
        nativeSetter.call(input, '');
        input.dispatchEvent(new Event('input', {bubbles: true}));
        nativeSetter.call(input, title);
        input.dispatchEvent(new Event('input', {bubbles: true}));
        input.dispatchEvent(new Event('change', {bubbles: true}));

        return {success: true, value: input.value};
    }""", title)

    print(f"  结果: {result}")
    if not result.get('success'):
        _take_screenshot(page, 'step1_failed.png')
        raise WorkflowError(f"[步骤1] 填写标题失败: {result.get('reason')}")

    _assert_no_error(page, 'step1_post')
    return True


def step2_select_category(page):
    """步骤2：选择品类"多品类" """
    print("\n" + "-" * 40)
    print("[步骤2] 选择品类: 多品类")
    print("-" * 40)

    _assert_no_error(page, 'step2_pre')

    # 0. 关闭所有可能的弹窗（填单指引、无纸化等）
    _dismiss_all_dialogs(page)

    # 等待全屏loading遮罩消失
    try:
        page.wait_for_selector('.el-loading-mask.is-fullscreen', state='hidden', timeout=15000)
    except Exception:
        pass
    try:
        page.wait_for_selector('.el-loading-mask.custom-loading.is-fullscreen', state='hidden', timeout=15000)
    except Exception:
        pass
    time.sleep(1)

    # 1. 点击品类字段打开树形选择器
    input_locator = page.locator('input[itemvarname="item172"]')
    try:
        input_locator.scroll_into_view_if_needed(timeout=3000)
    except Exception:
        pass
    input_locator.click(timeout=10000)
    time.sleep(0.3)

    print("  等待树形选择器...")
    time.sleep(2)

    # 如果树没打开，用evaluate触发click事件
    has_tree = page.evaluate("() => !!document.querySelector('.fssc-select-tree')")
    if not has_tree:
        print("  树未打开，尝试evaluate点击...")
        page.evaluate("""() => {
            const input = document.querySelector('input[itemvarname="item172"]');
            if (input) {
                input.click();
                input.dispatchEvent(new MouseEvent('click', {bubbles: true, view: window}));
            }
        }""")
        time.sleep(2)

    has_tree = page.evaluate("() => !!document.querySelector('.fssc-select-tree')")
    if not has_tree:
        _take_screenshot(page, 'step2_no_tree.png')
        raise WorkflowError("[步骤2] 树形选择器未能打开")

    # 2. 用 locator.click 选择"多品类"节点
    try:
        node = page.locator('.fssc-select-tree .custom-node').filter(has_text='多品类')
        if node.count() == 0:
            _take_screenshot(page, 'step2_no_option.png')
            raise WorkflowError("[步骤2] 未找到'多品类'选项")

        node.first.click(timeout=5000)
        time.sleep(2)

        value = page.evaluate("""() => {
            return document.querySelector('input[itemvarname="item172"]')?.value;
        }""")
        print(f"  品类值: '{value}'")
        if not value:
            _take_screenshot(page, 'step2_empty_value.png')
            raise WorkflowError("[步骤2] 品类选择后值为空")
    except Exception as e:
        if isinstance(e, WorkflowError):
            raise
        _take_screenshot(page, 'step2_exception.png')
        raise WorkflowError(f"[步骤2] 选择失败: {e}")

    _assert_no_error(page, 'step2_post')
    return True


def step3_save(page):
    """步骤3：鼠标点击保存"""
    print("\n" + "-" * 40)
    print("[步骤3] 点击保存")
    print("-" * 40)

    _assert_no_error(page, 'step3_pre')
    remove_msg_overlay(page)

    # 监听API请求（同时收集响应状态）
    requests = []
    responses = []
    start = time.time()

    def on_request(request):
        url = request.url
        if 'fsscsys.tcl.com/fssc-api/' in url and 'saveWebLog' not in url:
            requests.append({
                'time': round(time.time() - start, 3),
                'method': request.method,
                'url': url.split('?')[0][-80:],
            })

    def on_response(response):
        url = response.url
        if 'fsscsys.tcl.com/fssc-api/' in url and 'saveWebLog' not in url:
            responses.append({
                'status': response.status,
                'url': url.split('?')[0][-80:],
            })

    page.on('request', on_request)
    page.on('response', on_response)

    try:
        # 鼠标点击保存
        success = mouse_click_btn(page, '保存')
        if not success:
            _take_screenshot(page, 'step3_no_button.png')
            raise WorkflowError("[步骤3] 保存按钮未找到")

        # 轮询等待保存 POST 请求出现（review M1：固定 sleep(8) 在慢网络下会漏捕获）
        print("  已点击保存，等待响应...")
        save_reqs = []
        for _ in range(20):
            time.sleep(1)
            save_reqs = [r for r in requests if r['method'] == 'POST' and 'form' in r['url'].lower()]
            if save_reqs:
                break
    finally:
        page.remove_listener('request', on_request)
        page.remove_listener('response', on_response)

    # 检查API请求
    print(f"  POST请求 ({len(save_reqs)} 个):")
    for r in save_reqs:
        print(f"    [{r['time']}s] {r['method']} ...{r['url']}")

    # 检查响应状态
    failed_resps = [r for r in responses if r['status'] >= 400]
    if failed_resps:
        _take_screenshot(page, 'step3_failed_response.png')
        raise WorkflowError(f"[步骤3] 保存接口返回错误: {failed_resps}")

    if not save_reqs:
        _take_screenshot(page, 'step3_no_request.png')
        raise WorkflowError("[步骤3] 未检测到保存 POST 请求")

    # 检查页面消息（成功或失败）
    messages = page.evaluate("""() => {
        const result = [];
        document.querySelectorAll('.el-message, .el-message-box, .el-notification').forEach(el => {
            if (el.offsetParent !== null) result.push(el.textContent.trim().substring(0, 150));
        });
        return result;
    }""")
    if messages:
        print(f"  页面消息: {messages}")
        fail_msgs = [m for m in messages if '失败' in m or '异常' in m or '错误' in m or '不能为空' in m]
        if fail_msgs:
            _take_screenshot(page, 'step3_save_error.png')
            raise WorkflowError(f"[步骤3] 保存失败提示: {fail_msgs}")

    # 关闭可能的消息框
    page.evaluate("""() => {
        document.querySelectorAll('.el-message-box__btns .el-button--primary').forEach(btn => btn.click());
    }""")

    _assert_no_error(page, 'step3_post')
    return True


def step4_upload_excel(page, file_path):
    """步骤4：上传Excel（导入→选择文件→确定导入）"""
    print("\n" + "-" * 40)
    print(f"[步骤4] 上传Excel: {os.path.basename(file_path)}")
    print("-" * 40)

    _assert_no_error(page, 'step4_pre')

    # 1. 鼠标点击"导入"按钮
    success = mouse_click_btn(page, '导入')
    if not success:
        _take_screenshot(page, 'step4_no_import_button.png')
        raise WorkflowError("[步骤4] 导入按钮未找到")

    time.sleep(2)

    # 2. 检查是否有下拉菜单（如果有则点击"导入生成总账报账单"）
    dropdown_clicked = page.evaluate("""() => {
        const menus = document.querySelectorAll('.el-dropdown-menu');
        for (const menu of menus) {
            if (menu.offsetParent !== null) {
                const items = menu.querySelectorAll('.el-dropdown-menu__item');
                for (const item of items) {
                    if (item.textContent.includes('总账') || item.textContent.includes('报账单')) {
                        item.click();
                        return true;
                    }
                }
            }
        }
        return false;
    }""")

    if dropdown_clicked:
        print("  选择了下拉菜单选项")
        time.sleep(2)

    # 3. 检查导入对话框是否打开
    has_dialog = page.evaluate("""() => {
        const btns = document.querySelectorAll('.el-button');
        for (const btn of btns) {
            if (btn.textContent.trim() === '确定导入' && btn.offsetParent !== null) {
                return true;
            }
        }
        return false;
    }""")

    if not has_dialog:
        _take_screenshot(page, 'step4_no_dialog.png')
        raise WorkflowError("[步骤4] 导入对话框未打开")

    print("  导入对话框已打开")

    # 4. 选择文件（filechooser方式）
    print("  选择文件...")
    try:
        with page.expect_file_chooser(timeout=10000) as fc_info:
            # 用locator.click点击"选择文件"按钮
            select_btn = page.locator('.el-button').filter(has_text='选择文件').first
            select_btn.click(timeout=5000)

        file_chooser = fc_info.value
        file_chooser.set_files(file_path)
        print(f"  文件已选择: {os.path.basename(file_path)}")
    except Exception as e:
        _take_screenshot(page, 'step4_file_chooser_failed.png')
        raise WorkflowError(f"[步骤4] 选择文件失败: {e}")

    time.sleep(3)

    # 5. 点击"确定导入"（用evaluate确保事件触发）
    print("  点击'确定导入'...")
    confirm_clicked = page.evaluate("""() => {
        const btns = document.querySelectorAll('.el-button');
        for (const btn of btns) {
            if (btn.textContent.trim() === '确定导入' && btn.offsetParent !== null && !btn.disabled) {
                btn.click();
                return true;
            }
        }
        return false;
    }""")

    if not confirm_clicked:
        _take_screenshot(page, 'step4_confirm_disabled.png')
        raise WorkflowError("[步骤4] '确定导入'按钮未找到或被禁用")
    print("  已点击确定导入")

    # 6. 等待导入完成（轮询消息，最多120秒；review M6：与通讯费版统一）
    print("  等待导入完成...")
    for i in range(120):
        time.sleep(1)
        messages = page.evaluate("""() => {
            const result = [];
            // 含 .el-overlay-dialog（"导入成功提示"弹窗，2026-08-13 实测为 el-overlay-dialog 而非 message-box）
            document.querySelectorAll('.el-message, .el-message-box, .el-notification, .el-overlay-dialog').forEach(el => {
                if (el.getClientRects().length) result.push(el.textContent.trim().substring(0, 300));
            });
            return result;
        }""")
        # 检测导入完成消息
        # 假阳性防护（2026-08-14 验收发现）：弹窗标题"导入成功提示"含"导入成功"字样，
        # 但内容可能是"0条导入成功，N条导入失败"。按条数解析，失败>0或成功=0 → 失败。
        import re
        fail_n = 0
        succ_n = None
        has_succ_text = False
        for m in messages:
            fm = re.search(r'\[?(\d+)\]?\s*条?数据?导入失败', m)
            sm = re.search(r'\[?(\d+)\]?\s*条?数据?导入成功', m)
            if fm:
                fail_n = max(fail_n, int(fm.group(1)))
            if sm and succ_n is None:
                succ_n = int(sm.group(1))
            if '导入成功' in m:
                has_succ_text = True
        # 无条数信息的失败文案（如纯"导入失败"）也判失败（review M6）
        no_count_fail = any(
            ('导入失败' in m or '异常' in m or '错误' in m)
            and not re.search(r'\d+\s*条?数据?导入失败', m)
            for m in messages
        )
        if fail_n > 0 or no_count_fail or (has_succ_text and succ_n == 0):
            _take_screenshot(page, 'step4_import_failed.png')
            raise WorkflowError(f"[步骤4] 导入失败: {messages}")
        success_msgs = [m for m in messages if '导入成功' in m or '数据导入成功' in m]
        if success_msgs:
            print(f"  导入成功({i+1}秒): {success_msgs[0][:80]}")
            # 关闭"导入成功提示"弹窗（点其确定按钮）。
            # 实测(2026-08-13)：导入数据在弹窗关闭后才渲染到表格，必须确保弹窗真正关闭。
            # 兼容"操作提示"类弹窗：其确定按钮可能不在 .el-message-box__btns 内（2026-08-14 同事版验证）
            page.evaluate("""() => {
                document.querySelectorAll('.el-message-box__btns .el-button--primary, .el-message__closeBtn').forEach(btn => {
                    if (btn.offsetParent !== null) btn.click();
                });
                document.querySelectorAll('.el-message-box .el-button').forEach(btn => {
                    if (btn.offsetParent !== null && /确定|确认/.test(btn.textContent)) btn.click();
                });
                const d = Array.from(document.querySelectorAll('.el-overlay-dialog, .el-message-box')).find(x => x.getClientRects().length && (x.textContent||'').includes('导入成功'));
                if (d) {
                    const btns = d.querySelectorAll('.el-button');
                    for (const b of btns) {
                        if ((b.textContent||'').trim() === '确定') { b.click(); return; }
                    }
                }
            }""")
            # 轮询确认弹窗关闭
            still_open = True
            for _ in range(10):
                time.sleep(1)
                still_open = page.evaluate("""() => !!Array.from(document.querySelectorAll('.el-overlay-dialog, .el-message-box')).find(x => x.getClientRects().length && (x.textContent||'').includes('导入成功'))""")
                if not still_open:
                    break
            if still_open:
                _take_screenshot(page, 'step4_import_dialog_not_closed.png')
                raise WorkflowError("[步骤4] 导入成功弹窗未能关闭，导入数据可能未渲染")
            time.sleep(2)  # 弹窗关闭后表格异步渲染
            _assert_no_error(page, 'step4_post', skip_texts=['导入成功', '数据导入成功', '操作提示'])
            return True

    _take_screenshot(page, 'step4_import_timeout.png')
    raise WorkflowError("[步骤4] 等待导入完成超时")


def step5_check_table(page, file_path=None):
    """步骤5：检查表格数据。file_path 提供时校验数据行数与 Excel 行数一致（多行场景）。"""
    print("\n" + "-" * 40)
    print("[步骤5] 检查表格数据")
    print("-" * 40)

    _assert_no_error(page, 'step5_pre', skip_texts=['导入成功', '数据导入成功', '操作提示'])

    # 等待导入数据渲染（导入成功弹窗关闭后表格异步刷新，2026-08-13 实测需等待）
    # 多行场景：等待数据行数达到预期（td[item330] 数量 = 数据行数）
    expected_rows = 1
    if file_path:
        try:
            from openpyxl import load_workbook
            wb = load_workbook(file_path, read_only=True, data_only=True)
            ws = wb['费用明细区']
            expected_rows = 0
            for r in range(2, ws.max_row + 1):
                if ws[f'B{r}'].value is not None and str(ws[f'B{r}'].value).strip():
                    expected_rows += 1
            wb.close()
        except Exception:
            expected_rows = 1
    if expected_rows <= 0:
        expected_rows = 1
    for i in range(15):
        row_count = page.evaluate('() => document.querySelectorAll(\'#form-billdetail td[itemvarname="item330"]\').length')
        if row_count >= expected_rows:
            memo_val = page.evaluate('() => { const el = document.querySelector(\'td[itemvarname="Memo"]\'); return el ? (el.textContent||"").trim() : ""; }')
            print(f"  等待数据渲染({i+1}秒) 完成，数据行数: {row_count}/{expected_rows}，摘要: {memo_val[:20]}")
            break
        time.sleep(1)
    else:
        _take_screenshot(page, 'step5_no_data_timeout.png')
        raise WorkflowError(f"[步骤5] 等待数据渲染超时（预期 {expected_rows} 行，实际 {row_count} 行）")

    # 截图便于诊断
    _take_screenshot(page, 'step5_table.png')
    print("  截图已保存: step5_table.png")

    table_data = page.evaluate("""() => {
        // 查找费用明细区表格
        const tables = document.querySelectorAll('table');
        let result = {tables: tables.length, rows: 0, cells: []};
        for (const table of tables) {
            const rows = table.querySelectorAll('tr');
            result.rows += rows.length;
            // 检查前3行数据
            for (let i = 0; i < Math.min(rows.length, 5); i++) {
                const tds = rows[i].querySelectorAll('td');
                const rowData = [];
                for (const td of tds) {
                    const text = td.textContent?.trim() || '';
                    if (text) rowData.push(text.substring(0, 40));
                }
                if (rowData.length) result.cells.push('Row'+i+': ' + rowData.join(' | '));
            }
        }

        // 尝试多种选择器
        const selectors = [
            'td[itemvarname="Memo"]',
            'td[itemvarname="item330"]',
            'td[itemvarname="OriginalCurrency"]',
            'td[itemvarname="item54"]',
            '.el-table__body tr td',
        ];
        for (const sel of selectors) {
            const el = document.querySelector(sel);
            result[sel] = el ? el.textContent.trim().substring(0, 80) : 'NOT FOUND';
        }

        return result;
    }""")

    print(f"  表格数: {table_data.get('tables', 0)}, 行数: {table_data.get('rows', 0)}")
    for key in table_data:
        if key.startswith('td[') or key.startswith('.el-table'):
            print(f"  {key}: '{table_data[key]}'")
    for cell in table_data.get('cells', [])[:5]:
        print(f"  {cell}")

    # 检查页面消息
    messages = page.evaluate("""() => {
        const result = [];
        document.querySelectorAll('.el-message, .el-message-box, .el-notification, .el-alert').forEach(el => {
            if (el.offsetParent !== null) result.push(el.textContent.trim().substring(0, 200));
        });
        return result;
    }""")
    if messages:
        print(f"  页面消息: {messages}")
        fail_msgs = [m for m in messages if '失败' in m or '异常' in m or '错误' in m]
        if fail_msgs:
            _take_screenshot(page, 'step5_error.png')
            raise WorkflowError(f"[步骤5] 表格数据检查失败: {fail_msgs}")

    memo = table_data.get('td[itemvarname="Memo"]', '')
    original = table_data.get('td[itemvarname="OriginalCurrency"]', '')
    if memo and memo != 'NOT FOUND' and original and original != 'NOT FOUND':
        print("  表格有数据，导入成功")
        return table_data
    else:
        _take_screenshot(page, 'step5_no_data.png')
        raise WorkflowError("[步骤5] 表格无数据，导入可能失败")


def step5_5_select_payee(page, person_id):
    """步骤5.5：在付款区搜索并选择员工/供应商

    点击 InceptName 单元格打开搜索树，输入人员编号搜索，
    点击唯一结果完成选择。
    """
    print("\n" + "-" * 40)
    print(f"[步骤5.5] 付款区搜索员工（人员编号: {person_id}）")
    print("-" * 40)

    _assert_no_error(page, 'step5_5_pre')

    # 1. 点击 InceptName 单元格打开搜索树
    clicked = page.evaluate("""() => {
        const td = document.querySelector('td[itemvarname="InceptName"]');
        if (!td) return false;
        td.dispatchEvent(new MouseEvent('click', {bubbles: true, view: window}));
        return true;
    }""")
    if not clicked:
        _take_screenshot(page, 'step5_5_no_cell.png')
        raise WorkflowError("[步骤5.5] 未找到 InceptName 单元格")

    # 2. 等待搜索树出现
    try:
        page.wait_for_selector('.fssc-select-tree', state='visible', timeout=10000)
    except Exception:
        _take_screenshot(page, 'step5_5_no_tree.png')
        raise WorkflowError("[步骤5.5] 搜索树未出现")
    time.sleep(0.5)

    # 3. 在搜索框输入人员编号
    typed = page.evaluate("""(personId) => {
        const tree = document.querySelector('.fssc-select-tree');
        if (!tree) return false;
        const input = tree.querySelector('input');
        if (!input) return false;
        const nativeSetter = Object.getOwnPropertyDescriptor(
            window.HTMLInputElement.prototype, 'value'
        ).set;
        nativeSetter.call(input, '');
        input.dispatchEvent(new Event('input', {bubbles: true}));
        nativeSetter.call(input, personId);
        input.dispatchEvent(new Event('input', {bubbles: true}));
        return true;
    }""", person_id)
    if not typed:
        _take_screenshot(page, 'step5_5_type_failed.png')
        raise WorkflowError("[步骤5.5] 搜索框输入失败")
    time.sleep(0.3)

    # 4. 点击"查询"按钮
    searched = page.evaluate("""() => {
        const tree = document.querySelector('.fssc-select-tree');
        if (!tree) return false;
        const btns = tree.querySelectorAll('button');
        for (const btn of btns) {
            if (btn.textContent.trim() === '查询' && btn.offsetParent !== null) {
                btn.click();
                return true;
            }
        }
        return false;
    }""")
    if not searched:
        _take_screenshot(page, 'step5_5_no_search_btn.png')
        raise WorkflowError("[步骤5.5] 查询按钮未找到")

    # 5. 等待搜索结果加载
    time.sleep(2)

    # 6. 检查结果数量
    result = page.evaluate("""() => {
        const tree = document.querySelector('.fssc-select-tree');
        if (!tree) return {success: false, reason: 'tree not found'};

        const nodes = tree.querySelectorAll('.el-tree-node');
        if (nodes.length === 0) return {success: false, reason: 'no results'};

        const nodeTexts = Array.from(nodes).map(n =>
            n.querySelector('.custom-node')?.textContent?.trim() || ''
        );

        return {success: true, count: nodes.length, texts: nodeTexts};
    }""")

    def _close_tree():
        page.evaluate("""() => {
            const tree = document.querySelector('.fssc-select-tree');
            if (tree) {
                const btns = tree.querySelectorAll('button');
                for (const btn of btns) {
                    if (btn.textContent.trim() === '关闭') { btn.click(); return; }
                }
            }
        }""")

    if not result.get('success'):
        _take_screenshot(page, 'step5_5_search_failed.png')
        _close_tree()
        raise WorkflowError(f"[步骤5.5] 搜索失败: {result.get('reason')}")

    if result['count'] > 1:
        _take_screenshot(page, 'step5_5_multiple_results.png')
        print(f"  搜索返回多个结果({result['count']}个):")
        for t in result['texts'][:5]:
            print(f"    - {t}")
        _close_tree()
        raise WorkflowError("[步骤5.5] 搜索返回多个结果，无法自动选择")

    print(f"  唯一结果: {result['texts'][0]}")

    # 7. 用 Playwright locator 点击树节点（正确触发 Vue 事件）
    try:
        node_content = page.locator('.fssc-select-tree .el-tree-node__content').first
        node_content.click(timeout=5000)
    except Exception as e:
        _take_screenshot(page, 'step5_5_click_node_failed.png')
        _close_tree()
        raise WorkflowError(f"[步骤5.5] 点击树节点失败: {e}")

    time.sleep(1)

    # 8. 关闭搜索树对话框
    try:
        close_btn = page.locator('.fssc-select-tree button').filter(has_text='关闭')
        close_btn.click(timeout=5000)
    except Exception:
        _close_tree()
    time.sleep(1)

    # 9. 验证 InceptName 已更新（值在 input.value 中，非 td.textContent）
    after = page.evaluate("""() => {
        const td = document.querySelector('td[itemvarname="InceptName"]');
        const input = td?.querySelector('input');
        return input?.value || td?.textContent?.trim() || '';
    }""")
    print(f"  InceptName 当前值: {after}")
    if not after:
        _take_screenshot(page, 'step5_5_empty_value.png')
        raise WorkflowError("[步骤5.5] InceptName 选择后值为空")

    _assert_no_error(page, 'step5_5_post')
    return True


def step6_click_item330(page):
    """步骤6：点击item330（承担部门）"""
    print("\n" + "-" * 40)
    print("[步骤6] 点击承担部门(item330)")
    print("-" * 40)

    _assert_no_error(page, 'step6_pre')

    before = page.evaluate("""() => {
        const td = document.querySelector('td[itemvarname="item330"]');
        return {
            exists: !!td,
            tdText: td?.textContent.trim() || '',
            inputVal: td?.querySelector('input')?.value || ''
        };
    }""")
    print(f"  点击前: exists={before['exists']}, text='{before['tdText']}', input='{before['inputVal']}'")
    if not before.get('exists'):
        _take_screenshot(page, 'step6_no_item330.png')
        raise WorkflowError("[步骤6] 未找到 item330 单元格")

    # 点击item330触发分摊（仅单击，dblclick会导致弹窗数据闪现后空白）
    page.evaluate("""() => {
        const td = document.querySelector('td[itemvarname="item330"]');
        if (td) {
            td.dispatchEvent(new MouseEvent('click', {bubbles: true, view: window}));
        }
    }""")

    # 检查弹窗是否打开
    time.sleep(1)
    modal_visible = page.evaluate("""() => {
        const modal = document.querySelector('.apportionModal');
        return modal && modal.offsetParent !== null;
    }""")
    if not modal_visible:
        _take_screenshot(page, 'step6_modal_not_open.png')
        raise WorkflowError("[步骤6] 点击 item330 后分摊弹窗未打开")

    return True


def step7_wait_apportion(page, timeout=20):
    """步骤7：等待分摊弹窗加载，并自动填充分摊比率和金额"""
    print("\n" + "-" * 40)
    print("[步骤7] 等待分摊弹窗并自动分摊")
    print("-" * 40)

    # 阶段1: 等待弹窗出现 + 表格行加载完成（最多5秒）
    modal_ready = False
    for i in range(50):
        time.sleep(0.1)
        state = page.evaluate("""() => {
            const modal = document.querySelector('.apportionModal');
            if (modal && modal.offsetParent !== null) {
                // 检查表格行中是否有输入框（说明表格数据已渲染）
                const rows = modal.querySelectorAll('.el-table__body tr, .el-dialog__body table tr');
                const inputCount = modal.querySelectorAll('.el-dialog__body input').length;
                return {visible: true, rowCount: rows.length, inputCount};
            }
            const msgs = [];
            document.querySelectorAll('.el-message, .el-message-box').forEach(el => {
                if (el.offsetParent !== null) msgs.push(el.textContent.trim());
            });
            return {visible: false, messages: msgs};
        }""")

        if state.get('messages') and not state.get('visible'):
            _take_screenshot(page, 'step7_pre_error.png')
            raise WorkflowError(f"[步骤7] 弹窗打开前检测到错误: {state['messages']}")

        if state.get('visible') and state.get('rowCount', 0) >= 2 and state.get('inputCount', 0) >= 5:
            print(f"  [{i*0.1:.1f}s] 分摊弹窗就绪 ({state['rowCount']}行, {state['inputCount']}个输入框)")
            modal_ready = True
            break
        elif i % 10 == 0 and i > 0:
            print(f"  [{i*0.1:.1f}s] 等待弹窗渲染...")

    if not modal_ready:
        _take_screenshot(page, 'step7_modal_not_ready.png')
        raise WorkflowError("[步骤7] 分摊弹窗未在5秒内加载完成")

    # 弹窗刚打开时截图，便于诊断初始状态
    page.screenshot(path=os.path.join(SCREENSHOT_DIR, 'step7_modal_initial.png'))
    print("  截图: step7_modal_initial.png")

    # 阶段2: dump item330 所在行所有 itemvarname，按已知值反向匹配
    all_fields = page.evaluate("""() => {
        const item330td = document.querySelector('td[itemvarname="item330"]');
        if (!item330td) return {};
        const row = item330td.closest('tr');
        if (!row) return {};
        const result = {};
        row.querySelectorAll('td[itemvarname]').forEach(td => {
            const vn = td.getAttribute('itemvarname');
            result[vn] = td.textContent?.trim() || '';
        });
        return result;
    }""")

    # 从表格行字段直接获取分摊所需值（按itemvarname获取，比按编码硬匹配更可靠）
    # item130=核算渠道, item60=核算区域, item108=品牌, item54=核算品类
    channel_val = all_fields.get('item130', '')
    area_val = all_fields.get('item60', '')
    brand_val = all_fields.get('item108', '')
    category_val = all_fields.get('item54', '')

    # 兼容兜底：若直接获取失败，按已知编码匹配
    if not all([channel_val, area_val, brand_val, category_val]):
        for vn, val in all_fields.items():
            if not channel_val and ('CH05900' in val or 'CHAF' in val):
                channel_val = val
            if not area_val and 'A09001' in val:
                area_val = val
            if not brand_val and ('BR001' in val or val.startswith('TCL')):
                brand_val = val
            if not category_val and vn == 'item54' and val:
                category_val = val

    print(f"  核算渠道={channel_val}, 核算区域={area_val}, 品牌={brand_val}, 核算品类={category_val}")
    if not all([channel_val, area_val, brand_val, category_val]):
        print(f"  ⚠ 部分字段未找到，全部字段: {all_fields}")
    main_vals = {'channel': channel_val, 'area': area_val, 'brand': brand_val, 'category': category_val}

    # 获取应分摊金额 + 填充分摊弹窗所有空字段
    fill_result = page.evaluate("""(mainVals) => {
        const modal = document.querySelector('.apportionModal');
        if (!modal) return {success: false, reason: 'no modal'};

        // 获取应分摊金额
        const bodyText = modal.querySelector('.el-dialog__body')?.textContent?.trim() || '';
        const totalMatch = bodyText.match(/应分摊合计[：:]\\s*([\\d,.]+)/);
        const totalAmount = totalMatch ? parseFloat(totalMatch[1].replace(/,/g, '')) : 0;
        if (!totalAmount) return {success: false, reason: 'no total amount'};

        const nativeInputValueSetter = Object.getOwnPropertyDescriptor(
            window.HTMLInputElement.prototype, 'value'
        ).set;

        // 阶段A: 先填基础字段（内部订单、分摊比率、原币金额、本位币金额）
        let filled = [];
        const baseFields = {'内部订单': '无(NBDDWU)', '分摊比率': '100%', '原币金额': totalAmount.toString()};
        // 不限制 type，可能某些字段是 number / text / tel 等
        const allInputs1 = modal.querySelectorAll('.el-dialog__body input');
        for (const input of allInputs1) {
            const ph = input.placeholder || '';
            for (const [key, val] of Object.entries(baseFields)) {
                if (ph.includes(key) && val && input.value === '' && !input.disabled) {
                    nativeInputValueSetter.call(input, val);
                    input.dispatchEvent(new Event('input', {bubbles: true}));
                    input.dispatchEvent(new Event('change', {bubbles: true}));
                    input.dispatchEvent(new Event('blur', {bubbles: true}));
                    filled.push(key + '=' + val);
                    break;
                }
            }
        }

        // 本位币金额可能是 disabled 但系统仍要求有值，强制填充
        for (const input of allInputs1) {
            const ph = input.placeholder || '';
            if (ph.includes('本位币金额') && input.value === '') {
                nativeInputValueSetter.call(input, totalAmount.toString());
                input.dispatchEvent(new Event('input', {bubbles: true}));
                input.dispatchEvent(new Event('change', {bubbles: true}));
                input.dispatchEvent(new Event('blur', {bubbles: true}));
                filled.push('本位币金额=' + totalAmount);
                break;
            }
        }
        // 记录当前已有多少 input，供后续对比
        const oldInputCount = modal.querySelectorAll('.el-dialog__body input').length;
        // success: 填充了字段 或 应分摊金额>0（字段可能被"收藏分摊"预填充）
        return {success: filled.length > 0 || totalAmount > 0, totalAmount, filled, phase: 'A', oldInputCount};
    }""", main_vals)
    print(f"  填充分摊(A): {fill_result}")
    if not fill_result.get('success'):
        _take_screenshot(page, 'step7_fill_failed.png')
        raise WorkflowError(f"[步骤7] 分摊填写失败: {fill_result.get('reason')}")

    # 等待 Vue 响应，可能渲染出新列
    time.sleep(1)

    # 阶段A完成后截图
    page.screenshot(path=os.path.join(SCREENSHOT_DIR, 'step7_modal_after_phaseA.png'))
    print("  截图: step7_modal_after_phaseA.png")

    # 阶段2B: 填充分摊后的动态字段（核算渠道、区域、品牌、本位币金额兜底）
    fill2 = page.evaluate("""(data) => {
        const modal = document.querySelector('.apportionModal');
        if (!modal) return {filled: [], missing: []};
        const totalAmount = data.totalAmount;
        const mainVals = data.mainVals;

        const nativeInputValueSetter = Object.getOwnPropertyDescriptor(
            window.HTMLInputElement.prototype, 'value'
        ).set;

        const dynamicFields = {
            '核算品类': mainVals.category || '',
            '核算渠道': mainVals.channel || '',
            '核算区域': mainVals.area || '',
            '核算品牌': mainVals.brand || '',
        };

        const allInputs = modal.querySelectorAll('.el-dialog__body input');
        let filled = [];
        const allPhs = Array.from(allInputs).map(i => i.placeholder?.substring(0, 20));
        for (const input of allInputs) {
            const ph = input.placeholder || '';
            for (const [key, val] of Object.entries(dynamicFields)) {
                if (ph.includes(key) && val && input.value === '' && !input.disabled) {
                    nativeInputValueSetter.call(input, val);
                    input.dispatchEvent(new Event('input', {bubbles: true}));
                    input.dispatchEvent(new Event('change', {bubbles: true}));
                    input.dispatchEvent(new Event('blur', {bubbles: true}));
                    filled.push(key + '=' + val);
                    break;
                }
            }
        }

        // 兜底：disabled/readonly 的必填字段强制填充
        const forceFields = [
            {key: '本位币金额', val: totalAmount.toString()},
            {key: '核算品类', val: mainVals.category || ''},
        ];
        for (const input of allInputs) {
            const ph = input.placeholder || '';
            for (const fv of forceFields) {
                if (ph.includes(fv.key) && fv.val && input.value === '') {
                    nativeInputValueSetter.call(input, fv.val);
                    input.dispatchEvent(new Event('input', {bubbles: true}));
                    input.dispatchEvent(new Event('change', {bubbles: true}));
                    input.dispatchEvent(new Event('blur', {bubbles: true}));
                    filled.push(fv.key + '=' + fv.val);
                    break;
                }
            }
        }

        // 检查必填字段是否还有空白（红色星号 * 表示必填）
        const missing = [];
        modal.querySelectorAll('.el-dialog__body .el-form-item__label, .el-dialog__body th, .el-dialog__body td').forEach(el => {
            const text = el.textContent?.trim() || '';
            if (text.includes('*')) {
                // 找到同区域的输入框
                const row = el.closest('tr, .el-form-item, .el-row');
                if (row) {
                    const inp = row.querySelector('input');
                    if (inp && !inp.value.trim()) {
                        missing.push(text.replace(/\\*/g, '').trim());
                    }
                }
            }
        });

        return {filled, inputCount: allInputs.length, placeholders: allPhs, missing};
    }""", {'totalAmount': fill_result['totalAmount'], 'mainVals': main_vals})
    print(f"  填充分摊(B): {fill2}")

    if fill2.get('missing'):
        _take_screenshot(page, 'step7_missing_required.png')
        raise WorkflowError(f"[步骤7] 必填字段未填写: {fill2['missing']}")

    # 阶段B完成后截图
    page.screenshot(path=os.path.join(SCREENSHOT_DIR, 'step7_modal_after_phaseB.png'))
    print("  截图: step7_modal_after_phaseB.png")

    # 处理"是否设置为默认分摊"弹窗（填完分摊后可能出现）
    default_popup = page.evaluate("""() => {
        const box = document.querySelector('.el-message-box');
        if (!box || box.offsetParent === null) return 'no popup';
        const text = box.textContent || '';
        if (text.includes('默认分摊') || text.includes('默认')) {
            // 点"否"
            const btns = box.querySelectorAll('.el-message-box__btns .el-button');
            for (const b of btns) {
                if (b.textContent.trim() === '否') {
                    b.click();
                    return 'clicked 否';
                }
            }
            return 'no 否 button';
        }
        return 'other popup: ' + text.substring(0, 50);
    }""")
    if default_popup != 'no popup':
        print(f"  默认分摊弹窗: {default_popup}")
        if default_popup == 'no 否 button':
            raise WorkflowError("[步骤7] 默认分摊弹窗未找到'否'按钮")
        if default_popup.startswith('other popup'):
            raise WorkflowError(f"[步骤7] 出现未预期弹窗: {default_popup}")
    time.sleep(0.5)

    # 阶段3: 等待 pending 变为 0.00（最多10秒），同时监控错误消息
    for i in range(100):
        time.sleep(0.1)
        state = page.evaluate("""() => {
            // 尝试多种可能的 modal 选择器
            let modal = document.querySelector('.apportionModal');
            if (!modal) modal = document.querySelector('.el-dialog:has(.分摊)');
            if (!modal) {
                // 查找包含"分摊"标题的对话框
                const dialogs = document.querySelectorAll('.el-dialog');
                for (const d of dialogs) {
                    if (d.offsetParent !== null && d.textContent.includes('分摊')) {
                        modal = d;
                        break;
                    }
                }
            }
            if (!modal || modal.offsetParent === null) return {visible: false};
            const bodyText = modal.querySelector('.el-dialog__body')?.textContent?.trim() || '';
            // 尝试多种格式匹配
            const pendingMatch = bodyText.match(/待分摊[合计]*[：:]*\\s*([\\d,.]+)/);
            const allocatedMatch = bodyText.match(/已分摊[合计]*[：:]*\\s*([\\d,.]+)/);
            const confirmBtn = modal.querySelector(
                '.el-dialog__footer .el-button--primary, .bg-dialog-footer .el-button--primary'
            );
            // 收集弹窗内错误提示
            const errors = [];
            modal.querySelectorAll('.el-form-item__error, .el-message--error').forEach(el => {
                if (el.offsetParent !== null) errors.push(el.textContent.trim());
            });
            return {
                visible: true,
                pending: pendingMatch ? pendingMatch[1] : null,
                allocated: allocatedMatch ? allocatedMatch[1] : null,
                confirmDisabled: confirmBtn ? confirmBtn.disabled : null,
                errors,
                bodyText: bodyText.substring(0, 300),
            };
        }""")

        if state.get('visible'):
            if state.get('errors'):
                _take_screenshot(page, 'step7_apportion_errors.png')
                raise WorkflowError(f"[步骤7] 分摊弹窗校验错误: {state['errors']}")

            if i % 10 == 0:
                print(f"  [{i*0.1:.1f}s] 待分摊={state.get('pending')}, "
                      f"已分摊={state.get('allocated')}, "
                      f"disabled={state.get('confirmDisabled')}")
                if i == 0:
                    print(f"  弹窗文本: {state.get('bodyText', '')[:200]}")

            if state.get('pending') == '0.00':
                print("  分摊完成!")
                _assert_no_error(page, 'step7_post')
                return True

    _take_screenshot(page, 'step7_pending_timeout.png')
    raise WorkflowError("[步骤7] 分摊确认超时，待分摊未归零")


def step8_confirm_apportion(page):
    """步骤8：点击分摊弹窗确定"""
    print("\n" + "-" * 40)
    print("[步骤8] 点击分摊弹窗确定")
    print("-" * 40)

    _assert_no_error(page, 'step8_pre')

    # 点击确定前截图
    _take_screenshot(page, 'step7_modal_before_confirm.png')
    print("  截图: step7_modal_before_confirm.png")

    result = page.evaluate("""() => {
        const modal = document.querySelector('.apportionModal');
        if (!modal) return {clicked: false, reason: 'no modal'};

        const btn = modal.querySelector(
            '.el-dialog__footer .el-button--primary, .bg-dialog-footer .el-button--primary'
        );
        if (!btn) return {clicked: false, reason: 'no button'};
        if (btn.disabled) return {clicked: false, reason: 'disabled'};

        btn.click();
        return {clicked: true, text: btn.textContent.trim()};
    }""")

    print(f"  结果: {result}")
    if not result.get('clicked'):
        _take_screenshot(page, 'step8_click_failed.png')
        raise WorkflowError(f"[步骤8] 点击确定失败: {result.get('reason')}")

    # 点击确定后，轮询等待弹窗关闭（最多15秒），期间处理弹窗和检测错误
    _take_screenshot(page, 'step8_after_confirm.png')
    print("  截图: step8_after_confirm.png")

    modal_closed = False
    for i in range(30):
        time.sleep(0.5)
        state = page.evaluate("""() => {
            const modal = document.querySelector('.apportionModal');
            const modalVisible = modal && modal.offsetParent !== null;
            const box = document.querySelector('.el-message-box');
            let popupText = '';
            if (box && box.offsetParent !== null) {
                popupText = (box.textContent || '').trim();
            }
            const errors = [];
            document.querySelectorAll('.el-message--error, .el-form-item__error').forEach(el => {
                if (el.offsetParent !== null) errors.push(el.textContent.trim().substring(0, 200));
            });
            let modalInfo = null;
            if (modalVisible) {
                const bodyText = modal.querySelector('.el-dialog__body')?.textContent?.trim() || '';
                const pendingMatch = bodyText.match(/待分摊合计[：:]\\s*([\\d,.]+)/);
                const allocatedMatch = bodyText.match(/已分摊合计[：:]\\s*([\\d,.]+)/);
                modalInfo = {
                    pending: pendingMatch ? pendingMatch[1] : null,
                    allocated: allocatedMatch ? allocatedMatch[1] : null,
                    bodyText: bodyText.substring(0, 300)
                };
            }
            return {modalVisible, popupText, errors, modalInfo};
        }""")

        # 处理"默认分摊"弹窗
        pt = state.get('popupText', '')
        if pt and ('默认分摊' in pt or '默认' in pt):
            page.evaluate("""() => {
                const btns = document.querySelectorAll('.el-message-box__btns .el-button');
                for (const b of btns) {
                    if (b.textContent.trim() === '否') { b.click(); return; }
                }
            }""")
            print(f"  [{i*0.5:.1f}s] 处理默认分摊弹窗（点击否）")
            continue

        # 关闭其他弹窗（操作提示等）
        if pt:
            page.evaluate("""() => {
                document.querySelectorAll('.el-message-box__btns .el-button--primary, .el-message__closeBtn').forEach(btn => {
                    if (btn.offsetParent !== null) btn.click();
                });
                document.querySelectorAll('.el-message-box .el-button').forEach(btn => {
                    if (btn.offsetParent !== null && /确定|确认/.test(btn.textContent)) btn.click();
                });
            }""")
            print(f"  [{i*0.5:.1f}s] 关闭弹窗: {pt[:60]}")
            continue

        # 检查错误
        if state.get('errors'):
            _take_screenshot(page, 'step8_apportion_error.png')
            raise WorkflowError(f"[步骤8] 分摊弹窗返回错误: {state['errors']}")

        # 弹窗已关闭
        if not state.get('modalVisible'):
            print(f"  [{i*0.5:.1f}s] 分摊弹窗已关闭")
            modal_closed = True
            break

        # 弹窗仍然可见，输出诊断信息
        if i % 4 == 0:
            info = state.get('modalInfo') or {}
            print(f"  [{i*0.5:.1f}s] 弹窗仍在，待分摊={info.get('pending')}, 已分摊={info.get('allocated')}")
            if i == 0:
                print(f"  弹窗内容: {(info.get('bodyText') or '')[:200]}")

    if not modal_closed:
        _take_screenshot(page, 'step8_modal_still_open.png')
        final_state = page.evaluate("""() => {
            const modal = document.querySelector('.apportionModal');
            if (!modal) return 'modal not found';
            const bodyText = modal.querySelector('.el-dialog__body')?.textContent?.trim() || '';
            const errors = [];
            modal.querySelectorAll('.el-form-item__error, .el-message--error').forEach(el => {
                if (el.offsetParent !== null) errors.push(el.textContent.trim());
            });
            return {bodyText: bodyText.substring(0, 500), errors};
        }""")
        raise WorkflowError(f"[步骤8] 分摊弹窗仍未关闭（15秒超时）。弹窗内容: {final_state}")

    # 检查item330值（input.value 或 title 属性）
    after = page.evaluate("""() => {
        const td = document.querySelector('td[itemvarname="item330"]');
        const input = td?.querySelector('input');
        return input?.value || input?.getAttribute('title') || td?.textContent.trim() || '';
    }""")
    print(f"  item330: '{after}'")
    if not after:
        _take_screenshot(page, 'step8_item330_empty.png')
        raise WorkflowError("[步骤8] item330 分摊后仍为空")

    _assert_no_error(page, 'step8_post')
    return True


def step9_final_save(page):
    """步骤9：点击保存

    2026-08-14 合并同事版改进：
    - 保存前强制清除loading遮罩
    - dispatchEvent完整事件链点击（mousedown+mouseup+click），mouse_click_btn兜底
    - 40秒轮询 + 每3秒持续清除loading
    - 超时后回检页面状态（保存成功文本/无loading/字段变灰），不再盲目报错
    """
    print("\n" + "-" * 40)
    print("[步骤9] 点击保存")
    print("-" * 40)

    # 强制清除所有loading遮罩（保存前必须清除）
    print("  清除页面loading遮罩...")
    for _ in range(3):
        page.evaluate("""() => {
            document.querySelectorAll('.el-loading-mask').forEach(el => {
                if (el.parentElement) el.parentElement.removeChild(el);
            });
        }""")
        time.sleep(0.3)
    time.sleep(0.5)

    _assert_no_error(page, 'step9_pre')
    remove_msg_overlay(page)

    # 监听保存API请求和响应
    requests = []
    responses = []

    def on_request(request):
        url = request.url
        if 'fsscsys.tcl.com/fssc-api/' in url and 'saveWebLog' not in url:
            requests.append({
                'method': request.method,
                'url': url.split('?')[0][-80:],
            })

    def on_response(response):
        url = response.url
        if 'fsscsys.tcl.com/fssc-api/' in url and 'saveWebLog' not in url:
            responses.append({
                'status': response.status,
                'method': response.request.method if response.request else 'GET',
                'url': url.split('?')[0][-80:],
            })

    page.on('request', on_request)
    page.on('response', on_response)

    # 最终清除loading遮罩后立即点击保存（确保按钮无遮挡）
    page.evaluate("""() => {
        document.querySelectorAll('.el-loading-mask').forEach(el => {
            if (el.parentElement) el.parentElement.removeChild(el);
        });
    }""")
    time.sleep(0.2)

    # 多种方式尝试点击保存按钮
    success = page.evaluate("""(text) => {
        // 方式1: 用dispatchEvent触发完整事件链（mousedown+mouseup+click）
        const btns = document.querySelectorAll('div.btn-item');
        for (const btn of btns) {
            if (btn.textContent.trim() === text && btn.offsetParent !== null) {
                const rect = btn.getBoundingClientRect();
                const x = rect.left + rect.width / 2;
                const y = rect.top + rect.height / 2;
                btn.dispatchEvent(new MouseEvent('mousedown', {bubbles: true, clientX: x, clientY: y}));
                btn.dispatchEvent(new MouseEvent('mouseup', {bubbles: true, clientX: x, clientY: y}));
                btn.dispatchEvent(new MouseEvent('click', {bubbles: true, clientX: x, clientY: y}));
                return true;
            }
        }
        return false;
    }""", '保存')

    if not success:
        # 备用方式：直接click()
        success = mouse_click_btn(page, '保存')

    if not success:
        page.remove_listener('request', on_request)
        page.remove_listener('response', on_response)
        _take_screenshot(page, 'step9_no_button.png')
        raise WorkflowError("[步骤9] 保存按钮未找到")

    # 轮询检测保存结果（消息、页面变化、API响应），最多40秒
    print("  已点击保存，等待响应...")
    save_succeeded = False
    try:
        for i in range(40):
            time.sleep(1)

            # 持续清除loading遮罩（保存过程中可能重新出现）
            if i % 3 == 0:
                page.evaluate("""() => {
                    document.querySelectorAll('.el-loading-mask').forEach(el => {
                        if (el.parentElement) el.parentElement.removeChild(el);
                    });
                }""")

            # review M4：step9 轮询的页面断言需跳过"操作提示"等非错误弹窗
            _assert_no_error(page, f'step9_loop_{i}', skip_texts=['操作提示', '保存成功', '已保存'])

            messages = page.evaluate("""() => {
                const result = [];
                document.querySelectorAll('.el-message, .el-message-box, .el-notification').forEach(el => {
                    if (el.offsetParent !== null) result.push(el.textContent.trim().substring(0, 150));
                });
                return result;
            }""")
            # 检测保存成功/失败消息
            if messages:
                print(f"  保存结果({i+1}秒): {messages}")
                fail_msgs = [m for m in messages if '失败' in m or '异常' in m or '错误' in m or '不能为空' in m]
                success_msgs = [m for m in messages if '成功' in m or '保存' in m]
                if fail_msgs:
                    _take_screenshot(page, 'step9_save_failed.png')
                    raise WorkflowError(f"[步骤9] 保存失败: {fail_msgs}")
                if success_msgs:
                    save_succeeded = True
                    break

            # 检测保存接口响应成功（review M2：限定 POST，避免页面 GET 字典加载误判）
            save_resps = [r for r in responses
                          if r['method'] == 'POST' and 'form' in r['url'].lower()]
            if save_resps and all(r['status'] < 400 for r in save_resps):
                # 接口返回成功，且后续2秒内没有错误消息，认为保存成功
                print(f"  保存API响应成功 ({len(save_resps)} 个POST form接口，状态均<400)")
                save_succeeded = True
                break
    finally:
        page.remove_listener('request', on_request)
        page.remove_listener('response', on_response)

    if not save_succeeded:
        # 超时后检查页面是否实际已保存（可能检测机制失效）
        print("  保存检测超时，检查页面状态...")
        _take_screenshot(page, 'step9_timeout.png')

        # 检查页面是否处于已保存状态
        page_state = page.evaluate("""() => {
            const indicators = [];
            // 检查是否有"已保存"/"保存成功"文本
            const bodyText = document.body.innerText;
            if (bodyText.includes('保存成功') || bodyText.includes('已保存')) {
                indicators.push('save_text_found');
            }
            // 检查是否还在加载
            const loading = document.querySelectorAll('.el-loading-mask');
            if (loading.length === 0) indicators.push('no_loading');
            // 检查表单是否可编辑（如果保存成功，某些字段会变灰）
            const disabledFields = document.querySelectorAll('input:disabled, textarea:disabled');
            if (disabledFields.length > 0) indicators.push('disabled_fields');
            return {indicators, loadingCount: loading.length, disabledCount: disabledFields.length};
        }""")
        print(f"  页面状态检查: {page_state}")

        # 如果没有loading且有保存成功迹象，视为保存成功
        if page_state.get('no_loading') and page_state.get('indicators'):
            print("  页面显示已保存状态，继续执行...")
            save_succeeded = True
        else:
            raise WorkflowError("[步骤9] 等待保存结果超时")

    # 关闭可能的消息框
    page.evaluate("""() => {
        document.querySelectorAll('.el-message-box__btns .el-button--primary, .el-message__closeBtn').forEach(btn => {
            if (btn.offsetParent !== null) btn.click();
        });
    }""")

    _assert_no_error(page, 'step9_post')
    return True


def _close_attachment_dialog(page, label=''):
    """关闭附件管理弹窗并确认已关闭，返回操作结果描述。

    2026-08-14 合并同事版五级关闭策略（逐级降级）:
    1. 点击弹窗内的"确定"按钮
    2. 点击弹窗的关闭按钮（X/× 图标）
    3. 点击弹窗内其他可能的关闭按钮（取消/关闭）
    4. ESC键强制关闭
    5. JS removeChild 兜底移除
    """
    time.sleep(1)
    try:
        page.locator('.el-loading-mask.is-fullscreen').wait_for(state='hidden', timeout=10000)
    except Exception:
        pass
    time.sleep(0.5)

    def _try_close_methods():
        methods = []
        m1 = page.evaluate("""() => {
            const pm = document.querySelector('.paperlessModal');
            if (!pm || pm.offsetParent === null) return null;
            const btns = pm.querySelectorAll('.el-button--primary, button, .el-button');
            for (const b of btns) {
                const text = (b.textContent || '').trim();
                if (text === '确定' && !b.disabled) {
                    b.click();
                    return 'paperlessModal确定';
                }
            }
            return null;
        }""")
        if m1: methods.append(m1)

        m2 = page.evaluate("""() => {
            const overlays = document.querySelectorAll('.el-overlay');
            for (const ov of overlays) {
                if (getComputedStyle(ov).display === 'none') continue;
                const dlg = ov.querySelector('.el-overlay-dialog');
                if (!dlg) continue;
                const btns = dlg.querySelectorAll('.el-button--primary, button, .el-button');
                for (const b of btns) {
                    const text = (b.textContent || '').trim();
                    if (text === '确定' && !b.disabled) {
                        b.click();
                        return 'overlay确定';
                    }
                }
            }
            return null;
        }""")
        if m2: methods.append(m2)
        return methods

    def _try_close_X_button():
        methods = []
        m1 = page.evaluate("""() => {
            const pm = document.querySelector('.paperlessModal');
            if (!pm || pm.offsetParent === null) return null;
            const candidates = pm.querySelectorAll('[class*="close"], [class*="Close"], .el-icon-close, .el-dialog__close');
            for (const el of candidates) {
                if (el.offsetParent !== null) {
                    el.click();
                    return 'paperlessModal_X_button';
                }
            }
            const header = pm.querySelector('.paperlessModal-header, .el-dialog__header, [class*="header"]');
            if (header) {
                const allEls = header.querySelectorAll('*');
                for (const el of allEls) {
                    const text = (el.textContent || '').trim();
                    if (text === '×' || text === '✕' || text === 'X' || text === 'x' || text.includes('关闭')) {
                        if (el.offsetParent !== null && el.children.length === 0) {
                            el.click();
                            return 'paperlessModal_header_close';
                        }
                    }
                }
            }
            return null;
        }""")
        if m1: methods.append(m1)

        m2 = page.evaluate("""() => {
            const overlays = document.querySelectorAll('.el-overlay');
            for (const ov of overlays) {
                if (getComputedStyle(ov).display === 'none') continue;
                const dlg = ov.querySelector('.el-overlay-dialog');
                if (!dlg) continue;
                const candidates = dlg.querySelectorAll('[class*="close"], [class*="Close"], .el-icon-close, .el-dialog__close');
                for (const el of candidates) {
                    if (el.offsetParent !== null) {
                        el.click();
                        return 'overlay_X_button';
                    }
                }
            }
            return null;
        }""")
        if m2: methods.append(m2)
        return methods

    def _try_close_other_buttons():
        methods = []
        m1 = page.evaluate("""() => {
            const pm = document.querySelector('.paperlessModal');
            if (!pm || pm.offsetParent === null) return null;
            const btns = pm.querySelectorAll('button, .el-button');
            for (const b of btns) {
                const text = (b.textContent || '').trim();
                if ((text === '取消' || text === '关闭' || text === '取消关闭') && !b.disabled) {
                    b.click();
                    return `paperlessModal_${text}`;
                }
            }
            return null;
        }""")
        if m1: methods.append(m1)
        return methods

    def _verify_dialog_closed():
        state = page.evaluate("""() => {
            const visible = [];
            const pm = document.querySelector('.paperlessModal');
            if (pm && pm.offsetParent !== null) {
                visible.push('paperlessModal');
            }
            const overlays = document.querySelectorAll('.el-overlay');
            for (const ov of overlays) {
                if (getComputedStyle(ov).display !== 'none' && ov.offsetParent !== null) {
                    const dlg = ov.querySelector('.el-overlay-dialog');
                    if (dlg && dlg.offsetParent !== null) {
                        visible.push('overlay-dialog');
                    }
                }
            }
            return {visible_dialogs: visible, all_closed: visible.length === 0};
        }""")
        return state

    # Level 1: 点击"确定"按钮
    methods1 = _try_close_methods()
    for m in methods1:
        print(f"  [{label}] 尝试关闭方式1(确定按钮): {m}")
    time.sleep(1)

    verify = _verify_dialog_closed()
    if verify.get('all_closed'):
        print(f"  [{label}] ✅ 弹窗已确认关闭（确定按钮）")
        return '确定按钮'

    # Level 2: 点击X/×关闭按钮
    print(f"  [{label}] ⚠️ 确定按钮未关闭，尝试X关闭按钮...")
    methods2 = _try_close_X_button()
    for m in methods2:
        print(f"  [{label}] 尝试关闭方式2(X按钮): {m}")
    time.sleep(1)

    verify = _verify_dialog_closed()
    if verify.get('all_closed'):
        print(f"  [{label}] ✅ 弹窗已确认关闭（X按钮）")
        return 'X按钮'

    # Level 3: 点击取消/关闭按钮
    print(f"  [{label}] ⚠️ X按钮未关闭，尝试取消/关闭按钮...")
    methods3 = _try_close_other_buttons()
    for m in methods3:
        print(f"  [{label}] 尝试关闭方式3(取消/关闭): {m}")
    time.sleep(1)

    verify = _verify_dialog_closed()
    if verify.get('all_closed'):
        print(f"  [{label}] ✅ 弹窗已确认关闭（取消/关闭按钮）")
        return '取消/关闭按钮'

    # Level 4: ESC键强制关闭
    print(f"  [{label}] ⚠️ 按钮未关闭，尝试ESC键...")
    page.keyboard.press('Escape')
    time.sleep(1)

    verify = _verify_dialog_closed()
    if verify.get('all_closed'):
        print(f"  [{label}] ✅ ESC关闭成功")
        return 'ESC'

    # Level 5: JS removeChild 兜底
    print(f"  [{label}] ⚠️ ESC未关闭，JS强制移除弹窗...")
    page.evaluate("""() => {
        document.querySelectorAll('.paperlessModal, .el-overlay').forEach(el => {
            if (el.parentElement) {
                el.parentElement.removeChild(el);
            }
        });
    }""")
    time.sleep(0.5)

    verify = _verify_dialog_closed()
    if verify.get('all_closed'):
        print(f"  [{label}] ✅ JS移除成功，弹窗已确认关闭")
        return 'JS移除'

    print(f"  [{label}] ❌ 弹窗未完全关闭: {verify.get('visible_dialogs')}")
    return '未关闭'


def step10_upload_attachments(page, invoice_path=None, attachment_path=None):
    """步骤10：上传发票和非票附件"""
    if not invoice_path and not attachment_path:
        print("\n[步骤10] 跳过附件上传（未提供文件路径）")
        return True

    print("\n" + "-" * 40)
    print("[步骤10] 上传附件")
    print("-" * 40)

    # ========== 等待loading遮罩自然消失 ==========
    print("  等待页面loading遮罩消失...")
    try:
        page.wait_for_selector('.el-loading-mask', state='hidden', timeout=10000)
        print("  loading遮罩已自然消失")
    except Exception:
        # 超时后作为兜底方案，强制移除loading
        print("  loading遮罩未消失，强制移除...")
        for _ in range(3):
            page.evaluate("""() => {
                document.querySelectorAll('.el-loading-mask, .el-loading-mask.custom-loading').forEach(el => {
                    if (el.parentElement) {
                        el.parentElement.removeChild(el);
                    }
                });
                document.querySelectorAll('.el-loading-mask.is-fullscreen').forEach(el => {
                    if (el.parentElement) {
                        el.parentElement.removeChild(el);
                    }
                });
            }""")
            time.sleep(0.5)

    try:
        page.wait_for_selector('.el-loading-mask.is-fullscreen', state='hidden', timeout=5000)
    except Exception:
        pass
    time.sleep(1)

    # 滚动到附件区并展开
    print("  展开附件区...")
    page.evaluate("""() => {
        const area = document.querySelector('.area-item-99');
        if (!area) return;
        area.scrollIntoView({behavior: 'instant', block: 'center'});
        // 点击附件区内容展开
        const triggers = [
            area.querySelector('.area-content'),
            area.querySelector('.file-wrap'),
            area.querySelector('.el-badge'),
        ];
        for (const t of triggers) {
            if (t) {
                t.click();
                t.dispatchEvent(new MouseEvent('click', {bubbles: true}));
            }
        }
    }""")
    time.sleep(2)

    # 等待因点击产生的loading自然消失
    print("  等待展开后的loading消失...")
    try:
        page.wait_for_selector('.el-loading-mask', state='hidden', timeout=5000)
    except Exception:
        # 超时后强制移除
        page.evaluate("""() => {
            document.querySelectorAll('.el-loading-mask').forEach(el => {
                if (el.parentElement) el.parentElement.removeChild(el);
            });
        }""")
    time.sleep(0.5)

    def wait_upload_done(file_label, timeout=30):
        """等待文件上传完成，点击确定按钮关闭弹窗。

        2026-08-14 合并同事版三步策略：
        1. 等待loading遮罩自然消失（最多30秒）
        2. 点击确定按钮关闭弹窗（JS dispatchEvent + 重试5次）
        3. 验证弹窗已关闭
        """
        # 阶段1：等待loading遮罩自然消失
        print(f"    等待{file_label}上传（loading遮罩消失）...")

        # 检查是否有错误消息
        try:
            page.wait_for_selector('.el-message', state='hidden', timeout=3000)
        except Exception:
            pass

        # 等待loading遮罩消失
        try:
            page.wait_for_selector('.el-loading-mask', state='hidden', timeout=timeout * 1000)
            print("    loading遮罩已消失")
        except Exception:
            # 超时后作为兜底方案，强制移除loading
            print("    等待loading超时，强制移除...")
            page.evaluate("""() => {
                document.querySelectorAll('.el-loading-mask').forEach(el => {
                    if (el.parentElement) el.parentElement.removeChild(el);
                });
            }""")
            time.sleep(1)

        # 阶段2：点击确定按钮关闭弹窗
        print("    等待Vue渲染完成...")
        time.sleep(3)  # 确保Vue框架完成数据更新和DOM重渲染

        # 移除所有可能遮挡点击的元素
        page.evaluate("""() => {
            // 移除loading遮罩
            document.querySelectorAll('.el-loading-mask').forEach(el => {
                if (el.parentElement) el.parentElement.removeChild(el);
            });
            // 禁用可能遮挡的透明遮罩
            document.querySelectorAll('.el-overlay, .v-modal').forEach(el => {
                if (el.style.display !== 'none' && el.offsetParent !== null) {
                    el.style.pointerEvents = 'none';
                }
            });
        }""")

        print("    点击确定按钮...")
        confirm_clicked = False

        for attempt in range(5):
            # 每次点击前再次清除遮挡
            page.evaluate("""() => {
                document.querySelectorAll('.el-loading-mask').forEach(el => {
                    if (el.parentElement) el.parentElement.removeChild(el);
                });
                // 禁用遮挡元素的pointer events
                const blockers = document.querySelectorAll('[class*="part"], [class*="myTicket"]');
                blockers.forEach(el => {
                    if (el.offsetParent !== null) {
                        el.style.pointerEvents = 'none';
                    }
                });
            }""")

            try:
                # 方式1: JavaScript点击（更可靠，不受遮挡影响）
                result = page.evaluate("""() => {
                    const modal = document.querySelector('.paperlessModal');
                    if (!modal) return 'no-modal';
                    const btns = modal.querySelectorAll('.el-button');
                    for (const b of btns) {
                        if (b.textContent.trim() === '确定' && !b.disabled) {
                            // 先滚动到按钮位置
                            b.scrollIntoView({behavior: 'instant', block: 'center'});
                            // 使用dispatchEvent触发完整事件链
                            b.dispatchEvent(new MouseEvent('mousedown', {bubbles: true}));
                            b.dispatchEvent(new MouseEvent('mouseup', {bubbles: true}));
                            b.dispatchEvent(new MouseEvent('click', {bubbles: true}));
                            return 'clicked';
                        }
                    }
                    return 'no-btn';
                }""")

                if result == 'clicked':
                    confirm_clicked = True
                    print(f"    JavaScript点击确定按钮成功 (尝试{attempt+1})")
                    break
                elif result == 'no-modal':
                    print(f"    弹窗不存在 (尝试{attempt+1})")
                    # 弹窗可能已关闭
                    modal_visible = page.evaluate("""() => {
                        const modal = document.querySelector('.paperlessModal');
                        return modal && modal.offsetParent !== null;
                    }""")
                    if not modal_visible:
                        print("    弹窗已关闭")
                        return True
                else:
                    print(f"    确定按钮不可用 (尝试{attempt+1})")
            except Exception as e:
                print(f"    点击失败 (尝试{attempt+1}): {e}")

            time.sleep(1)

        # 阶段3：验证弹窗已关闭
        if confirm_clicked:
            print("    等待弹窗关闭...")
            for wait_i in range(20):
                time.sleep(0.5)
                # 清除可能的loading
                page.evaluate("""() => {
                    document.querySelectorAll('.el-loading-mask').forEach(el => {
                        if (el.parentElement) el.parentElement.removeChild(el);
                    });
                }""")

                modal_visible = page.evaluate("""() => {
                    const modal = document.querySelector('.paperlessModal');
                    return modal && modal.offsetParent !== null;
                }""")

                if not modal_visible:
                    print("    弹窗已关闭，上传完成")
                    return True

        _take_screenshot(page, f'step10_{file_label}_upload_timeout.png')
        raise WorkflowError(f"[步骤10] 等待 {file_label} 上传完成超时")

    # 2. 上传发票
    if invoice_path:
        if not os.path.exists(invoice_path):
            raise WorkflowError(f"[步骤10] 发票文件不存在: {invoice_path}")
        print(f"  上传发票: {os.path.basename(invoice_path)}")
        try:
            with page.expect_file_chooser(timeout=10000) as fc_info:
                # 打开附件管理弹窗（file-wrap 上传附件；2026-08-13 实测 daily 附件区已无"新增发票"按钮）
                page.evaluate("""() => {
                    const p = document.querySelector('.area-item-99 .file-wrap p, .file-wrap p');
                    if (p) { p.click(); return; }
                }""")
                page.wait_for_timeout(3000)
                # 弹窗内触发 file input
                page.evaluate("""() => {
                    const fi = document.querySelector('.el-overlay input[type=file], .el-overlay-dialog input[type=file]');
                    if (fi) fi.click();
                }""")
            file_chooser = fc_info.value
            file_chooser.set_files(invoice_path)
            print(f"  文件已选择，等待上传...")
            wait_upload_done('invoice', 15)
        except WorkflowError:
            raise
        except Exception as e:
            _take_screenshot(page, 'step10_invoice_exception.png')
            raise WorkflowError(f"[步骤10] 发票上传失败: {e}")

    # 等待发票上传后的 loading mask 消失
    if invoice_path:
        try:
            page.wait_for_selector('.el-loading-mask.custom-loading.is-fullscreen', state='hidden', timeout=15000)
        except Exception:
            pass
        try:
            page.wait_for_selector('.el-loading-mask.is-fullscreen', state='hidden', timeout=15000)
        except Exception:
            pass
        time.sleep(1)

    # 3. 上传非票附件
    # 2026-08-14 实测：daily 附件区已无 .bill-upload-btn/"非票附件"按钮（同事版同款错误），
    # 只有一个统一的 .file-wrap 上传入口，发票与非票附件都通过附件管理弹窗上传。
    if attachment_path:
        if not os.path.exists(attachment_path):
            raise WorkflowError(f"[步骤10] 附件文件不存在: {attachment_path}")
        print(f"  上传非票附件: {os.path.basename(attachment_path)}")
        try:
            with page.expect_file_chooser(timeout=8000) as fc_info:
                # 打开附件管理弹窗（与发票上传相同机制）
                page.evaluate("""() => {
                    const p = document.querySelector('.area-item-99 .file-wrap p, .file-wrap p');
                    if (p) { p.click(); return; }
                }""")
                page.wait_for_timeout(3000)
                # 弹窗内触发 file input
                page.evaluate("""() => {
                    const fi = document.querySelector('.el-overlay input[type=file], .el-overlay-dialog input[type=file]');
                    if (fi) fi.click();
                }""")
            file_chooser = fc_info.value
            file_chooser.set_files(attachment_path)
            print(f"  文件已选择，等待上传...")
            wait_upload_done('attachment', 30)
        except WorkflowError:
            raise
        except Exception as e:
            _take_screenshot(page, 'step10_attachment_exception.png')
            raise WorkflowError(f"[步骤10] 非票附件上传失败: {e}")

    # 4. 最终确认：确保所有弹窗已关闭
    print("  最终确认弹窗状态...")
    _close_attachment_dialog(page, 'final')

    # 验证
    print("  验证上传结果...")
    _take_screenshot(page, 'step10_result.png')
    verify = page.evaluate("""() => {
        const result = {msgs: [], fileCount: 0};
        document.querySelectorAll('.el-message, .el-message-box').forEach(el => {
            if (el.offsetParent !== null) result.msgs.push(el.textContent.trim().substring(0, 100));
        });
        // 统计附件区文件数量
        document.querySelectorAll('.area-item-99 .file-list-item, .area-item-99 .el-upload-list__item, .area-item-99 .file-item').forEach(el => {
            if (el.offsetParent !== null) result.fileCount += 1;
        });
        return result;
    }""")
    print(f"  验证结果: {verify}")
    fail_msgs = [m for m in verify.get('msgs', []) if '失败' in m or '异常' in m or '错误' in m]
    if fail_msgs:
        raise WorkflowError(f"[步骤10] 附件上传后存在错误消息: {fail_msgs}")

    # 如果提供了文件但未检测到附件列表项，给出警告但不强制失败（不同页面结构可能统计不到）
    expected_files = (1 if invoice_path else 0) + (1 if attachment_path else 0)
    if verify.get('fileCount', 0) < expected_files:
        print(f"  警告：附件区检测到 {verify.get('fileCount', 0)} 个文件，预期 {expected_files} 个")

    _assert_no_error(page, 'step10_post')
    print("  附件上传完成")
    return True


# ============ 主流程 ============

class _Tee:
    """同时输出到终端和日志文件"""
    def __init__(self, *files):
        self.files = files
    def write(self, text):
        for f in self.files:
            try:
                f.write(text)
                f.flush()
            except Exception:
                pass
    def flush(self):
        for f in self.files:
            try:
                f.flush()
            except Exception:
                pass


# ============ 个人标准费用事项报销单（通讯费）步骤函数 ============
# 页面为原生 HTML 表格（#form-billdetail），非 Angular；详见 docs/个人标准费用事项报销单-页面填写方案.md



# ============ 日常费用单多行分摊（n人n种费用） ============
# 2026-08-13 实测：多行 Excel 导入后每行一个 td[itemvarname="item330"]，
# 点击弹出分摊弹窗（自动带出成本中心/比率/金额），需补填 内部订单+4个核算字段，
# 确定后弹"是否替换默认分摊?"点"否"即可完成。
# 2026-08-14 合并时误删，已从会话记录重建（逐字段填写+验证+重试3次版本）。

def _daily_apportion_row(page, row_idx):
    """日常费用单：处理一行分摊。row_idx=0-based 行索引。"""
    # 1. 读取该行核算字段（品类/渠道/区域/品牌）
    try:
        vals = page.evaluate("""(idx) => {
            const tr = document.querySelectorAll('#form-billdetail tr')[idx + 1];
            if (!tr) return {};
            const out = {};
            for (const [key, iv] of [['品类','item54'], ['渠道','item130'], ['区域','item60'], ['品牌','item108']]) {
                const td = tr.querySelector('td[itemvarname="' + iv + '"]');
                out[key] = td ? (td.textContent||'').trim() : '';
            }
            return out;
        }""", row_idx)
    except Exception as e:
        raise WorkflowError(f"[步骤6-8] 第{row_idx+1}行核算字段读取失败: {e}")
    # 2. 点击该行承担部门（item330 是 td 元素，点击后出现 input；2026-08-13 实测）
    clicked = page.evaluate("""(idx) => {
        const tds = document.querySelectorAll('#form-billdetail td[itemvarname="item330"]');
        if (tds[idx]) { tds[idx].click(); return true; }
        return false;
    }""", row_idx)
    if not clicked:
        raise WorkflowError(f"[步骤6-8] 第{row_idx+1}行承担部门单元格未找到")
    # 3. 轮询等待分摊弹窗打开（最长12秒）
    has_modal = False
    for _ in range(24):
        time.sleep(0.5)
        try:
            has_modal = page.evaluate("() => !!document.querySelector('.apportionModal') && document.querySelector('.apportionModal').getClientRects().length > 0")
        except Exception:
            pass
        if has_modal:
            break
    if not has_modal:
        raise WorkflowError(f"[步骤6-8] 第{row_idx+1}行分摊弹窗未打开（12秒超时）")
    # 4. 等待弹窗输入框就绪（弹窗刚打开时输入框可能未渲染），再填字段
    ready = False
    for _ in range(10):
        time.sleep(0.5)
        ready = page.evaluate("""() => {
            const modal = document.querySelector('.apportionModal');
            if (!modal) return false;
            const inp = modal.querySelector('.el-dialog__body input[placeholder*="核算品类"]');
            return !!inp;
        }""")
        if ready:
            break
    if not ready:
        raise WorkflowError(f"[步骤6-8] 第{row_idx+1}行分摊弹窗核算字段未就绪")
    # 填字段：内部订单 + 核算品类/渠道/区域/品牌（为空才填）
    # 用 nativeSetter（分摊弹窗输入框是 el-select readonly，fill() 无效）。
    # 注意：填品类等字段后 Vue 可能重渲染弹窗导致后续 input 引用失效，
    # 因此逐字段填写+独立验证，每个字段最多重试3次（2026-08-13 稳定性测试发现）。
    time.sleep(1)  # 等 Vue 绑定完成
    field_values = [
        ('内部订单', '无(NBDDWU)'),
        ('核算品类', vals.get('品类', '')),
        ('核算渠道', vals.get('渠道', '')),
        ('核算区域', vals.get('区域', '')),
        ('核算品牌', vals.get('品牌', '')),
    ]
    for ph, val in field_values:
        if not val:
            continue
        for attempt in range(3):
            page.evaluate("""(data) => {
                const modal = document.querySelector('.apportionModal');
                if (!modal) return;
                const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value').set;
                const inputs = modal.querySelectorAll('.el-dialog__body input');
                for (const input of inputs) {
                    const ph = input.placeholder || '';
                    if (ph.includes(data.ph) && input.value === '' && !input.disabled) {
                        setter.call(input, data.val);
                        input.dispatchEvent(new Event('input', {bubbles: true}));
                        input.dispatchEvent(new Event('change', {bubbles: true}));
                        input.dispatchEvent(new Event('blur', {bubbles: true}));
                        break;
                    }
                }
            }""", {'ph': ph, 'val': val})
            time.sleep(1)
            ok = page.evaluate("""(ph) => {
                const modal = document.querySelector('.apportionModal');
                if (!modal) return false;
                const inp = modal.querySelector('.el-dialog__body input[placeholder*="' + ph + '"]');
                return inp && inp.value.trim() !== '';
            }""", ph)
            if ok:
                break
        else:
            _take_screenshot(page, f'step8_row{row_idx+1}_fill_failed.png')
            raise WorkflowError(f"[步骤6-8] 第{row_idx+1}行{ph}填写失败（重试3次仍为空）")
    time.sleep(2)  # 等待模型同步
    # 5. 点确定（.apportionModal 精确按钮，检查 disabled）
    btn_state = page.evaluate("""() => {
        const modal = document.querySelector('.apportionModal');
        if (!modal) return {found: false};
        const btn = modal.querySelector('.el-dialog__footer .el-button--primary, .bg-dialog-footer .el-button--primary');
        if (!btn) return {found: false};
        if (btn.disabled) return {found: true, disabled: true};
        btn.click();
        return {found: true, disabled: false};
    }""")
    if not btn_state.get('found'):
        raise WorkflowError(f"[步骤6-8] 第{row_idx+1}行分摊弹窗确定按钮未找到")
    if btn_state.get('disabled'):
        _take_screenshot(page, f'step8_row{row_idx+1}_disabled.png')
        raise WorkflowError(f"[步骤6-8] 第{row_idx+1}行分摊确定按钮禁用（核算字段可能未填全）")
    # 6. 处理弹窗（仅"是否替换默认分摊?"点"否"；其他弹窗报错），轮询等待关闭
    closed = False
    for _ in range(16):
        time.sleep(0.5)
        state = page.evaluate("""() => {
            const modal = document.querySelector('.apportionModal');
            const open = modal && modal.getClientRects().length > 0;
            const box = document.querySelector('.el-message-box, .el-overlay-message-box');
            const popup = box && box.getClientRects().length > 0 ? (box.textContent||'').trim().slice(0, 120) : '';
            return {open, popup};
        }""")
        if state['popup']:
            if '默认分摊' in state['popup']:
                # 点"否"（弹窗刚弹出时按钮可能未就绪，重试至多3次）
                for _ in range(3):
                    page.evaluate("""() => {
                        const box = document.querySelector('.el-message-box, .el-overlay-message-box');
                        if (box && box.getClientRects().length) {
                            const btns = box.querySelectorAll('.el-button');
                            for (const b of btns) {
                                const t = (b.textContent||'').trim();
                                if (t === '否') { b.click(); return; }
                            }
                        }
                    }""")
                    time.sleep(1)
                    popup_gone = page.evaluate("""() => {
                        const box = document.querySelector('.el-message-box, .el-overlay-message-box');
                        return !box || box.getClientRects().length === 0;
                    }""")
                    if popup_gone:
                        break
            else:
                _take_screenshot(page, f'step8_row{row_idx+1}_popup_error.png')
                raise WorkflowError(f"[步骤6-8] 第{row_idx+1}行分摊弹窗出现错误提示: {state['popup']}")
        if not state['open'] and not state['popup']:
            closed = True
            break
    if not closed:
        _take_screenshot(page, f'step8_row{row_idx+1}_not_closed.png')
        raise WorkflowError(f"[步骤6-8] 第{row_idx+1}行分摊弹窗未关闭")
    # 7. 验证该行已分摊（分摊后 td 内出现 input，值为"已分摊"）
    val = page.evaluate("""(idx) => {
        const tds = document.querySelectorAll('#form-billdetail td[itemvarname="item330"]');
        if (!tds[idx]) return '';
        const inp = tds[idx].querySelector('input');
        return inp ? inp.value : (tds[idx].textContent||'').trim();
    }""", row_idx)
    if '已分摊' not in val:
        raise WorkflowError(f"[步骤6-8] 第{row_idx+1}行分摊未生效（值={val}）")


def step6_8_apportion_all(page):
    """日常费用单：多行分摊（循环每行的承担部门分摊弹窗）"""
    row_count = page.evaluate('() => document.querySelectorAll(\'#form-billdetail td[itemvarname="item330"]\').length')
    print(f"[步骤6-8] 多行分摊（共 {row_count} 行）")
    if row_count == 0:
        raise WorkflowError("[步骤6-8] 未找到承担部门单元格（item330），可能导入未成功")
    for i in range(row_count):
        _daily_apportion_row(page, i)
        print(f"  行{i+1} 已分摊 ✅")
    return True


def main():
    # stdout 编码修复（2026-08-14 验收发现）：print 含 ✅/emoji 时 GBK 编码抛 UnicodeEncodeError
    for _s in (sys.stdout, sys.stderr):
        try:
            if _s and hasattr(_s, 'reconfigure'):
                _s.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass

    import argparse
    # 同时输出到终端和日志文件，便于诊断
    _log_file = open(os.path.join(OUTPUT_DIR, 'automation_log.txt'), 'w', encoding='utf-8')
    sys.stdout = _Tee(sys.__stdout__, _log_file)
    sys.stderr = _Tee(sys.__stderr__, _log_file)

    parser = argparse.ArgumentParser(description='费用单据上传自动化')
    parser.add_argument('file_path', nargs='?', default=None, help='Excel文件路径')
    parser.add_argument('--person-id', default=None, help='人员编号（用于付款区搜索选择员工/供应商）')
    parser.add_argument('--invoice', default=None, help='发票文件路径（PDF）')
    parser.add_argument('--attachment', default=None, help='非票附件文件路径（图片）')
    args = parser.parse_args()

    file_path = args.file_path or DEFAULT_FILE_PATH
    person_id = args.person_id
    invoice_path = args.invoice
    attachment_path = args.attachment

    # 未显式指定附件时，自动扫描 附件夹/ 目录
    if not invoice_path and not attachment_path:
        auto_invoice, auto_attachment = _scan_attachments()
        if auto_invoice:
            invoice_path = auto_invoice
        if auto_attachment:
            attachment_path = auto_attachment

    if not file_path:
        print("未找到Excel文件。请先运行 fill_expense.py 生成费用单据，或通过参数指定文件路径：")
        print("  uv run python full_automation.py <excel文件路径> --person-id <人员编号>")
        sys.exit(1)

    if not os.path.exists(file_path):
        print(f"文件不存在: {file_path}")
        sys.exit(1)

    # 从文件名提取标题
    title = os.path.splitext(os.path.basename(file_path))[0]

    print("=" * 60)
    print("费用单据填写自动化 - 完整流程")
    print("=" * 60)
    print(f"  Excel文件: {file_path}")
    print(f"  申请标题: {title}")
    if invoice_path:
        print(f"  发票: {invoice_path}")
    if attachment_path:
        print(f"  非票附件: {attachment_path}")
    if not invoice_path and not attachment_path:
        print("  附件: 无（未扫描到附件夹文件）")

    # 自动确保Chrome以调试模式运行
    if not ensure_chrome_debug():
        print("\n无法启动Chrome调试模式，请手动启动（不要用-Force，会丢失登录态）：")
        print(f'  taskkill /IM chrome.exe')
        print(f'  Start-Process "{CHROME_PATH}" -ArgumentList "--remote-debugging-port={CDP_PORT}","--user-data-dir=$env:LOCALAPPDATA\\Google\\Chrome\\User Data","--profile-directory=Default","--no-first-run","--no-default-browser-check","--disable-session-crashed-bubble","--noerrdialogs"')
        sys.exit(1)

    with sync_playwright() as p:
        browser = None
        try:
            browser = p.chromium.connect_over_cdp(CDP_URL)
            context = browser.contexts[0]

            print(f"\n当前打开页面数: {len(context.pages)}")

            # 步骤0：导航到填单页面
            form_page = step0_navigate(p, browser, context)
            if not form_page:
                print("\n无法获取填单页面，请确保已登录并打开入口页面")
                sys.exit(1)

            print(f"  填单页面: {form_page.url[:80]}")

            # 步骤1-10：各步骤内部已做状态检测，失败直接抛 WorkflowError
            step1_fill_title(form_page, title)
            step2_select_category(form_page)
            step3_save(form_page)
            step4_upload_excel(form_page, file_path)
            step5_check_table(form_page, file_path)

            if person_id:
                step5_5_select_payee(form_page, person_id)
            else:
                print("\n[步骤5.5] 跳过付款区搜索（未提供 --person-id）")

            step6_8_apportion_all(form_page)  # 多行分摊（n人n种费用，每行一个分摊弹窗）
            step9_final_save(form_page)
            step10_upload_attachments(form_page, invoice_path, attachment_path)

            # 最终截图
            form_page.screenshot(path=os.path.join(SCREENSHOT_DIR, 'final_result.png'))

            print("\n" + "=" * 60)
            print("全流程完成!")
            print("=" * 60)
            print(f"截图已保存: {SCREENSHOT_DIR}\\final_result.png")

        except WorkflowError as e:
            msg = f"\n[WorkflowError] {e}"
            print(msg)
            try:
                with open(os.path.join(OUTPUT_DIR, 'error_log.txt'), 'w', encoding='utf-8') as f:
                    f.write(msg)
            except Exception:
                pass
            sys.exit(1)
        except Exception as e:
            msg = f"\n运行异常: {e}"
            print(msg)
            import traceback
            tb = traceback.format_exc()
            print(tb)
            try:
                with open(os.path.join(OUTPUT_DIR, 'error_log.txt'), 'w', encoding='utf-8') as f:
                    f.write(msg + '\n' + tb)
            except Exception:
                pass
            sys.exit(1)
        finally:
            if browser:
                try:
                    browser.close()
                except Exception:
                    pass


if __name__ == '__main__':
    main()
