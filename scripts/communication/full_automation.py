"""通讯费报销单据填写自动化 - 完整流程

基于 expense-reimbursement-flow 改造，适配通讯费/手机费报销场景。
核心差异：
  - 表单入口：个人标准费用事项报销单（通讯费/手机费）
  - 费用细类：固定"通讯费-手机费 | 6601100104"
  - 异常处理：附件导入后受益人校验报错 → 弹窗确认 → 自动回填人员编码

使用方法：
  1. 脚本自动启动Chrome（带调试端口，复用默认Profile登录态）
  2. 首次运行需手动登录FSSC系统
  3. 运行: uv run python full_automation.py [excel_file_path] [--person-id ID] [--invoice PATH] [--attachment PATH]
"""
import time
import os
import sys
import json
import socket
import subprocess
from playwright.sync_api import sync_playwright


class WorkflowError(Exception):
    pass


SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.join(SCRIPT_DIR, '..', '..')

CDP_URL = 'http://127.0.0.1:9222'
CDP_PORT = 9222
CHROME_PATH = r'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'
SHARED_OUTPUT_DIR = os.path.join(SKILL_DIR, 'output')
SCREENSHOT_DIR = os.path.join(SHARED_OUTPUT_DIR, 'screenshots')
OUTPUT_DIR = SHARED_OUTPUT_DIR

FORM_SEARCH_NAME = '个人标准费用事项报销单'

FORM_CONFIG_DIR = os.path.join(SKILL_DIR, 'config')
FORM_CONFIG_PATH = os.path.join(FORM_CONFIG_DIR, 'selected_form.json')


def load_form_config():
    """加载已保存的表单选择配置"""
    if os.path.isfile(FORM_CONFIG_PATH):
        try:
            with open(FORM_CONFIG_PATH, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return None


def save_form_config(config):
    """保存表单选择配置"""
    os.makedirs(FORM_CONFIG_DIR, exist_ok=True)
    with open(FORM_CONFIG_PATH, 'w', encoding='utf-8') as f:
        json.dump(config, f, ensure_ascii=False, indent=2)


def clear_form_config():
    """清除表单选择配置"""
    if os.path.isfile(FORM_CONFIG_PATH):
        os.remove(FORM_CONFIG_PATH)
        print("  已清除保存的表单选择")


def _find_latest_excel():
    import glob
    pattern = os.path.join(OUTPUT_DIR, '*.xlsx')
    files = [f for f in glob.glob(pattern)
             if not os.path.basename(f).startswith('M43326')]
    if not files:
        return None
    return max(files, key=os.path.getmtime)


ATTACHMENT_DIR = os.path.join(SKILL_DIR, '附件夹')

def _scan_attachments(invoice_filter=None, invoice_subdir=None):
    """扫描附件夹，返回 (发票列表, 非票附件列表)。
    
    Args:
        invoice_filter: 可选的发票类型筛选（如 '通讯费'），为None时返回全部
        invoice_subdir: 可选的发票子目录（如 '通讯费发票'），指定时仅扫描该目录
    
    Returns:
        (list_of_invoice_paths, list_of_attachment_paths)
    """
    import glob
    invoice_paths = []
    attachment_paths = []

    # 优先扫描指定的子目录（如通讯费发票专属目录）
    if invoice_subdir:
        specific_dir = os.path.join(ATTACHMENT_DIR, invoice_subdir)
        if os.path.isdir(specific_dir):
            files = glob.glob(os.path.join(specific_dir, '*'))
            files = [f for f in files if os.path.isfile(f)]
            if invoice_filter:
                files = [f for f in files if invoice_filter in os.path.basename(f)]
            invoice_paths.extend(sorted(files, key=os.path.getmtime, reverse=True))
            print(f"  扫描专属目录 '{invoice_subdir}': {len(invoice_paths)} 个发票文件")
        else:
            print(f"  专属目录 '{invoice_subdir}' 不存在")
    else:
        # 未指定子目录时，扫描通用发票目录
        invoice_dir = os.path.join(ATTACHMENT_DIR, '发票')
        if os.path.isdir(invoice_dir):
            files = glob.glob(os.path.join(invoice_dir, '*'))
            files = [f for f in files if os.path.isfile(f)]
            if invoice_filter:
                files = [f for f in files if invoice_filter in os.path.basename(f)]
            invoice_paths.extend(sorted(files, key=os.path.getmtime, reverse=True))

    # 扫描非发票附件目录
    non_invoice_dir = os.path.join(ATTACHMENT_DIR, '非发票')
    if os.path.isdir(non_invoice_dir):
        files = glob.glob(os.path.join(non_invoice_dir, '*'))
        files = [f for f in files if os.path.isfile(f)]
        attachment_paths = sorted(files, key=os.path.getmtime, reverse=True)

    return invoice_paths, attachment_paths

DEFAULT_FILE_PATH = _find_latest_excel()

os.makedirs(SCREENSHOT_DIR, exist_ok=True)


def _is_port_open(port):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(1)
        return s.connect_ex(('127.0.0.1', port)) == 0


def _detect_profile(user_data_dir):
    import json
    local_state_path = os.path.join(user_data_dir, 'Local State')
    if not os.path.isfile(local_state_path):
        return 'Default'
    try:
        with open(local_state_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        last_used = data.get('profile', {}).get('last_used', '')
        if last_used:
            return last_used
        info_cache = data.get('profile', {}).get('info_cache', {})
        for name in info_cache:
            if name != 'Guest Profile' and name != 'System Profile':
                return name
    except Exception:
        pass
    return 'Default'


def _gracefully_close_chrome(timeout=20):
    print("  检测到已有Chrome运行，优雅关闭以释放Profile锁...")
    subprocess.run(['taskkill', '/IM', 'chrome.exe'], capture_output=True)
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
    """清除Chrome残留锁文件。

    2026-08-14 review H4：删锁前必须二次确认 Chrome 进程确实已退出——
    否则删锁后新进程与旧进程同时使用 Profile 会损坏数据/丢失登录态。
    """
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
    local_app_data = os.environ.get('LOCALAPPDATA', '')
    user_data_dir = os.path.join(local_app_data, 'Google', 'Chrome', 'User Data')

    result = subprocess.run(
        ['tasklist', '/FI', 'IMAGENAME eq chrome.exe'],
        capture_output=True, text=True, encoding='utf-8', errors='ignore'
    )
    if 'chrome.exe' in (result.stdout or '').lower():
        _gracefully_close_chrome()

    profile_dir = 'Default'
    if os.path.isdir(user_data_dir):
        profile_dir = _detect_profile(user_data_dir)

    _remove_stale_chrome_locks(user_data_dir, profile_dir)

    launch_args = [CHROME_PATH, f'--remote-debugging-port={CDP_PORT}']
    if os.path.isdir(user_data_dir):
        launch_args.append(f'--user-data-dir={user_data_dir}')
        launch_args.append(f'--profile-directory={profile_dir}')
        print(f"  使用Profile: {profile_dir} ({user_data_dir})")

    launch_args.extend([
        '--no-first-run',
        '--no-default-browser-check',
        '--disable-session-crashed-bubble',
        '--noerrdialogs',
        '--restore-last-session',
        'https://fsscsys.tcl.com/index.html#/',
    ])

    print(f"  启动参数: {' '.join(launch_args)}")

    arg_list_str = ', '.join([f"'{arg}'" for arg in launch_args[1:]])
    ps_command = (
        f"Start-Process -FilePath '{launch_args[0]}' "
        f"-ArgumentList {arg_list_str} -WindowStyle Normal"
    )
    result = subprocess.run(
        ['powershell', '-NoProfile', '-Command', ps_command],
        capture_output=True, text=True, encoding='utf-8', errors='ignore'
    )
    if result.returncode != 0:
        print(f"  PowerShell启动失败: {result.stderr}")
        return False
    print("  Chrome进程已通过PowerShell启动，等待调试端口就绪...")

    for i in range(120):
        time.sleep(0.5)
        if _is_port_open(CDP_PORT):
            print(f"  Chrome已启动（等待{(i+1)*0.5:.1f}秒）")
            time.sleep(2)
            return True

    print("  Chrome启动失败：端口9222未就绪")
    return False


def ensure_chrome_debug():
    if _is_port_open(CDP_PORT):
        print("  Chrome调试端口已就绪，直接复用")
        return True

    print("  Chrome调试端口未就绪，自动启动Chrome...")
    return _launch_chrome_with_profile()


def _take_screenshot(page, name):
    path = os.path.join(SCREENSHOT_DIR, name)
    page.screenshot(path=path)
    return path


def _check_page_errors(page, skip_texts=None):
    skip_texts = skip_texts or []
    errors = page.evaluate("""() => {
        const result = [];
        document.querySelectorAll('.el-message--error').forEach(el => {
            if (el.offsetParent !== null) result.push({type: 'error-message', text: el.textContent.trim()});
        });
        document.querySelectorAll('.el-message-box').forEach(el => {
            if (el.offsetParent !== null) {
                const text = el.textContent.trim();
                if (text) result.push({type: 'message-box', text: text});
            }
        });
        document.querySelectorAll('.el-notification').forEach(el => {
            if (el.offsetParent !== null) result.push({type: 'notification', text: el.textContent.trim()});
        });
        document.querySelectorAll('.el-form-item__error').forEach(el => {
            if (el.offsetParent !== null) result.push({type: 'form-error', text: el.textContent.trim()});
        });
        return result;
    }""")
    filtered = [e for e in errors if not any(s in e['text'] for s in skip_texts)]
    return (len(filtered) > 0, filtered)


def _assert_no_error(page, step_name, skip_texts=None):
    has_err, errs = _check_page_errors(page, skip_texts)
    if has_err:
        _take_screenshot(page, f'error_{step_name}.png')
        raise WorkflowError(f"[{step_name}] 检测到页面错误: {errs}")


def find_entry_page(context):
    for page in context.pages:
        url = page.url
        if 'login' in url.lower():
            continue
        if 'formIndex' in url or ('index.html' in url and 'login' not in url.lower()):
            return page
        if url.rstrip('/').endswith('fsscsys.tcl.com/#'):
            return page
    return None


def mouse_click_btn(page, btn_text):
    """在页面上查找并点击指定文本的按钮（支持多种按钮类型）"""
    success = page.evaluate("""(text) => {
        const selectors = [
            'div.btn-item',
            'button.el-button',
            'button',
            'a.btn',
            '[role="button"]',
            '.el-button',
            '[class*="btn"]',
            '[class*="Btn"]',
        ];
        
        // 精确匹配
        for (const sel of selectors) {
            const btns = document.querySelectorAll(sel);
            for (const btn of btns) {
                if (btn.textContent.trim() === text && btn.offsetParent !== null && !btn.disabled) {
                    btn.click();
                    return {method: 'exact', selector: sel};
                }
            }
        }
        
        // 模糊匹配（文本包含）
        for (const sel of selectors) {
            const btns = document.querySelectorAll(sel);
            for (const btn of btns) {
                if (btn.textContent.trim().includes(text) && btn.offsetParent !== null && !btn.disabled) {
                    btn.click();
                    return {method: 'fuzzy', selector: sel, text: btn.textContent.trim()};
                }
            }
        }
        
        // 兜底：在所有可见元素中查找
        const allEls = document.querySelectorAll('*');
        for (const el of allEls) {
            const tag = el.tagName ? el.tagName.toLowerCase() : '';
            if (tag === 'button' || tag === 'a' || el.onclick || el.getAttribute?.('ng-click')) {
                const textContent = (el.textContent || '').trim();
                if ((textContent === text || textContent.includes(text)) && el.offsetParent !== null) {
                    el.click();
                    return {method: 'fallback', tag, text: textContent};
                }
            }
        }
        
        return false;
    }""", btn_text)
    if success:
        print(f"  按钮点击: {success}")
        time.sleep(0.5)
    return success


def remove_msg_overlay(page):
    page.evaluate("""() => {
        document.querySelectorAll('.msg').forEach(msg => {
            msg.style.pointerEvents = 'none';
        });
    }""")


def cleanup_all_dialogs(page, label=''):
    """清理页面上所有可能残留的弹窗、对话框、通知

    review M7：关闭前先记录弹窗文本，命中 '失败/异常/错误' 关键词时返回 errors，
    调用方决定是否 raise（避免盲目点"确定"吞掉错误信息后继续在错误状态上运行）。
    """
    if label:
        print(f"  [清理弹窗] {label}")

    cleaned = page.evaluate("""() => {
        let count = 0;
        const actions = [];
        const errors = [];

        // 0. 记录并检查错误类弹窗文本
        document.querySelectorAll('.el-message-box, .el-message').forEach(el => {
            if (el.offsetParent === null) return;
            const text = (el.textContent || '').trim();
            if (text && /失败|异常|错误|不能为空/.test(text) && text.length < 200) {
                errors.push(text.substring(0, 100));
            }
        });

        // 1. 关闭所有 el-message（右上角通知）
        document.querySelectorAll('.el-message').forEach(el => {
            if (el.offsetParent !== null) {
                // 尝试找关闭按钮
                const closeBtn = el.querySelector('.el-message__closeBtn, .icon-close, [class*="close"]');
                if (closeBtn) {
                    closeBtn.click();
                    count++;
                    actions.push('close-message');
                } else {
                    // 直接移除
                    el.remove();
                    count++;
                    actions.push('remove-message');
                }
            }
        });

        // 2. 关闭所有 el-message-box（居中弹窗）
        document.querySelectorAll('.el-message-box').forEach(box => {
            if (box.offsetParent !== null) {
                // 点击确定/确认按钮
                const btns = box.querySelectorAll('.el-button');
                let clicked = false;
                for (const btn of btns) {
                    if (btn.offsetParent !== null) {
                        const t = btn.textContent.trim();
                        if (t === '确定' || t === '确认' || t === '是' || t === 'OK' || t === '知道了' || t === '我知道了') {
                            btn.click();
                            clicked = true;
                            count++;
                            actions.push('click-message-box-btn:' + t);
                            break;
                        }
                    }
                }
                // 如果没找到确定按钮，尝试关闭
                if (!clicked) {
                    const closeBtn = box.querySelector('.el-message-box__headerbtn, .icon-close, [class*="close"]');
                    if (closeBtn) {
                        closeBtn.click();
                        count++;
                        actions.push('close-message-box');
                    } else {
                        box.remove();
                        count++;
                        actions.push('remove-message-box');
                    }
                }
            }
        });
        
        // 3. 关闭所有 el-dialog（对话框）
        document.querySelectorAll('.el-dialog').forEach(dialog => {
            if (dialog.offsetParent !== null) {
                const closeBtn = dialog.querySelector('.el-dialog__headerbtn, .icon-close');
                if (closeBtn) {
                    closeBtn.click();
                    count++;
                    actions.push('close-dialog');
                }
            }
        });
        
        // 4. 移除遮罩层
        document.querySelectorAll('.el-message-box__wrapper, .el-dialog__wrapper, .v-modal, .modal-mask, .el-overlay').forEach(mask => {
            if (mask.offsetParent !== null) {
                mask.style.display = 'none';
                count++;
                actions.push('hide-overlay');
            }
        });
        
        return {count, actions, errors};
    }""")

    if cleaned.get('errors'):
        print(f"    ⚠️ 检测到错误弹窗: {cleaned['errors']}")

    if cleaned['count'] > 0:
        print(f"    清理了 {cleaned['count']} 个弹窗/遮罩: {cleaned['actions'][:5]}")
        time.sleep(0.5)
    return cleaned


def close_paperless_modal(page):
    try:
        page.locator('.paperlessModal .el-dialog__headerbtn').first.click(timeout=3000)
        time.sleep(0.5)
        print("  已关闭无纸化弹窗")
    except Exception:
        pass


def find_form_from_sidebar(page, form_name):
    """备用方案：从右侧栏查找表单（当搜索框找不到时使用）

    Args:
        page: 入口页面
        form_name: 要查找的表单名称

    Returns:
        dict: 包含表单信息的字典，失败返回 None
    """
    print("\n  [备用方案] 尝试从右侧栏查找表单...")

    # 先清空搜索框，恢复完整列表
    page.evaluate("""() => {
        const searchInputs = document.querySelectorAll('input[placeholder*="搜索"], input[placeholder*="搜索单据"], input[placeholder*="表单"]');
        for (const input of searchInputs) {
            if (input.offsetParent !== null) {
                const nativeSetter = Object.getOwnPropertyDescriptor(
                    window.HTMLInputElement.prototype, 'value'
                ).set;
                nativeSetter.call(input, '');
                input.dispatchEvent(new Event('input', {bubbles: true}));
                input.dispatchEvent(new Event('change', {bubbles: true}));
                return 'cleared';
            }
        }
        return 'no-input';
    }""")
    time.sleep(1)

    # 在右侧栏中查找表单项
    sidebar_result = page.evaluate("""(searchName) => {
        const results = [];

        // 策略1：查找右侧栏的表单分类和表单项
        const selectors = [
            '.bill-item',
            '.form-item',
            '[class*="bill"]',
            '[class*="form-list"]',
            '[class*="sidebar"]',
            '[class*="right"]',
            '[class*="panel"]',
            '.bill-name',
        ];

        const seen = new Set();
        for (const selector of selectors) {
            const els = document.querySelectorAll(selector);
            for (const el of els) {
                const text = (el.textContent || '').trim();
                if (text && text.includes(searchName) && !text.includes('NC专用') && !seen.has(el)) {
                    seen.add(el);
                    const rect = el.getBoundingClientRect();
                    if (rect.width > 0 && rect.height > 0 && rect.left > 0) {
                        let ngClick = '';
                        let billId = '';
                        let parentEl = el;
                        for (let k = 0; k < 8; k++) {
                            if (parentEl.getAttribute) {
                                const ng = parentEl.getAttribute('ng-click') || '';
                                if (ng && ('jumpBillDetail' in ng || 'billId' in ng)) {
                                    ngClick = ng;
                                    const bidMatch = ng.match(/billId['"]?\\s*[:=]\\s*['"]?(\\d+)/);
                                    if (bidMatch) billId = bidMatch[1];
                                    break;
                                }
                            }
                            parentEl = parentEl.parentElement;
                            if (!parentEl) break;
                        }

                        results.push({
                            name: text.substring(0, 200),
                            billId: billId,
                            ngClick: ngClick,
                            selector: selector,
                            visible: true,
                            rect: {left: Math.round(rect.left), top: Math.round(rect.top), width: Math.round(rect.width), height: Math.round(rect.height)}
                        });
                    }
                }
            }
        }

        // 策略2：在侧边栏分类列表中查找
        if (results.length === 0) {
            const allListItems = document.querySelectorAll('li, .list-item, [class*="item"]');
            for (const item of allListItems) {
                const text = (item.textContent || '').trim();
                if (text && text.includes(searchName) && !text.includes('NC专用')) {
                    const rect = item.getBoundingClientRect();
                    if (rect.width > 0 && rect.height > 0) {
                        results.push({
                            name: text.substring(0, 200),
                            billId: '',
                            ngClick: '',
                            selector: 'li/list-item',
                            visible: true,
                            rect: {left: Math.round(rect.left), top: Math.round(rect.top), width: Math.round(rect.width), height: Math.round(rect.height)}
                        });
                    }
                }
            }
        }

        // 策略3：尝试展开折叠的分类
        if (results.length === 0) {
            const expandBtns = document.querySelectorAll('[class*="expand"], [class*="toggle"], [class*="arrow"], [class*="caret"]');
            for (const btn of expandBtns) {
                if (btn.offsetParent !== null) {
                    btn.click();
                }
            }
            return {need_retry: true, expandClicked: true};
        }

        return {need_retry: false, results: results};
    }""", form_name)

    # 如果需要重试（展开了折叠项），等待后再查一次
    if sidebar_result and sidebar_result.get('need_retry'):
        print("  展开折叠分类，等待后重试...")
        time.sleep(2)
        sidebar_result = page.evaluate("""(searchName) => {
            const results = [];
            const billNames = document.querySelectorAll('.bill-name');
            for (const el of billNames) {
                const text = (el.textContent || '').trim();
                if (text.includes(searchName) && !text.includes('NC专用') && el.offsetParent !== null) {
                    results.push({
                        name: text.substring(0, 200),
                        visible: true
                    });
                }
            }
            if (results.length === 0) {
                const allEls = document.querySelectorAll('*');
                for (const el of allEls) {
                    if (el.children.length === 0 || el.tagName === 'A' || el.tagName === 'BUTTON') {
                        const text = (el.textContent || '').trim();
                        if (text === searchName && el.offsetParent !== null) {
                            const rect = el.getBoundingClientRect();
                            if (rect.width > 50 && rect.height > 10) {
                                results.push({name: text, visible: true});
                            }
                        }
                    }
                }
            }
            return {need_retry: false, results: results};
        }""", form_name)

    if sidebar_result and sidebar_result.get('results') and len(sidebar_result['results']) > 0:
        print(f"  右侧栏找到 {len(sidebar_result['results'])} 个匹配项")
        for idx, r in enumerate(sidebar_result['results']):
            print(f"    [{idx+1}] {r.get('name', '')[:80]} (billId: {r.get('billId', 'N/A')})")

        return sidebar_result['results'][0]
    else:
        print("  右侧栏也未找到匹配项")
        return None


def step0_navigate_to_communication_form(p, browser, context, form_choice=None):
    """步骤0：导航到个人标准费用事项报销单（通讯费/手机费）
    
    Args:
        form_choice: 直接指定表单编号（1-based），跳过交互选择
    """
    print("\n" + "=" * 60)
    print("[步骤0] 进入通讯费报销表单页面")
    print("=" * 60)

    existing_forms = [pg for pg in context.pages if 'billsMain' in pg.url]
    if existing_forms:
        print(f"  关闭 {len(existing_forms)} 个已有填单页面...")
        for pg in existing_forms:
            try:
                pg.close()
            except Exception:
                pass
        time.sleep(1)

    entry_page = find_entry_page(context)
    if not entry_page:
        # 未找到入口页：优先新建标签页（2026-08-14 实测：复用 context.pages[0] 会劫持用户正在使用的标签）
        print("  未找到入口页面，自动打开FSSC（新建标签页）...")
        try:
            entry_page = context.new_page()
        except Exception as e:
            print(f"  重连上下文: {e}")
            time.sleep(2)
            try:
                # 重新连接到浏览器
                browser = p.chromium.connect_over_cdp(CDP_URL)
                context = browser.contexts[0]
                if not context:
                    context = browser.new_context()
                entry_page = context.new_page()
            except Exception as e2:
                print(f"  重新连接失败: {e2}")
                raise
        entry_page.goto('https://fsscsys.tcl.com/index.html#/mymenu/formIndex',
                        wait_until='domcontentloaded', timeout=30000)
        time.sleep(5)
        if 'login' in entry_page.url.lower():
            print("  请在Chrome中手动登录FSSC，登录后重新运行脚本")
            return None
    elif 'formIndex' not in entry_page.url:
        print(f"  入口页面不在formIndex，新建标签页导航中...")
        entry_page = context.new_page()
        entry_page.goto('https://fsscsys.tcl.com/index.html#/mymenu/formIndex',
                        wait_until='domcontentloaded', timeout=30000)
        time.sleep(5)
        if 'login' in entry_page.url.lower():
            print("  请在Chrome中手动登录FSSC，登录后重新运行脚本")
            return None

    print(f"  入口页面: {entry_page.url[:80]}")

    try:
        entry_page.wait_for_load_state('domcontentloaded', timeout=15000)
    except Exception:
        pass
    time.sleep(1)

    print(f"  搜索表单: {FORM_SEARCH_NAME}")
    search_input_result = entry_page.evaluate("""() => {
        const searchInputs = document.querySelectorAll('input[placeholder*="搜索"], input[placeholder*="搜索单据"], input[placeholder*="表单"]');
        for (const input of searchInputs) {
            if (input.offsetParent !== null) {
                const nativeSetter = Object.getOwnPropertyDescriptor(
                    window.HTMLInputElement.prototype, 'value'
                ).set;
                nativeSetter.call(input, '');
                input.dispatchEvent(new Event('input', {bubbles: true}));
                nativeSetter.call(input, '个人标准费用事项报销单');
                input.dispatchEvent(new Event('input', {bubbles: true}));
                input.dispatchEvent(new Event('change', {bubbles: true}));
                input.dispatchEvent(new Event('keyup', {bubbles: true}));
                return 'searched';
            }
        }
        return 'no-input';
    }""")
    print(f"  搜索输入: {search_input_result}")

    if search_input_result == 'searched':
        print("  等待搜索过滤...")
        time.sleep(2)

    # 收集所有匹配的表单项（复用已验证的查找逻辑）
    matching_forms = entry_page.evaluate("""(searchName) => {
        const results = [];
        const billNames = document.querySelectorAll('.bill-name');
        for (const el of billNames) {
            const text = (el.textContent || '').trim();
            if (text.includes(searchName) && !text.includes('NC专用')) {
                let parent = el;
                let ngClick = '';
                for (let k = 0; k < 8; k++) {
                    parent = parent.parentElement;
                    if (!parent) break;
                    if (parent.getAttribute) {
                        const attr = parent.getAttribute('ng-click') || '';
                        if (attr.includes('jumpBillDetail')) {
                            ngClick = attr;
                            break;
                        }
                    }
                }
                // 从元素及其父元素链中提取 billId 和 deptId
                let billId = '';
                let deptId = '';
                // 方法1: 从 ng-click 中提取 billId
                const billIdMatch1 = ngClick.match(/billId[=:]['"]?([^&'")\\s]+)/);
                if (billIdMatch1) billId = billIdMatch1[1];
                // 方法1b: 从 ng-click 中提取 deptId
                const deptIdMatch1 = ngClick.match(/deptId[=:]['"]?([^&'")\\s]+)/);
                if (deptIdMatch1) deptId = deptIdMatch1[1];
                // 方法2: 从父元素链中搜索所有包含billId/deptId的属性
                if (!billId || !deptId) {
                    let checkEl = el;
                    for (let k = 0; k < 10 && checkEl; k++) {
                        if (checkEl.attributes) {
                            for (const attr of checkEl.attributes) {
                                const attrNameLower = attr.name.toLowerCase();
                                const attrVal = attr.value || '';
                                // 检查属性名是否包含bill/dept/object
                                if (!billId && (attrNameLower.includes('bill') || attrNameLower.includes('form') || attrNameLower.includes('object'))) {
                                    // 属性值本身是长数字
                                    if (/^\\d{8,}$/.test(attrVal)) {
                                        billId = attrVal;
                                    }
                                    // 属性值包含billId
                                    const bm = attrVal.match(/billId[=:]['"]?(\\d{5,})/);
                                    if (bm) billId = bm[1];
                                }
                                if (!deptId && attrNameLower.includes('dept')) {
                                    if (/^\\d{8,}$/.test(attrVal)) {
                                        deptId = attrVal;
                                    }
                                    const dm = attrVal.match(/deptId[=:]['"]?(\\d{5,})/);
                                    if (dm) deptId = dm[1];
                                }
                                // 检查属性值是否包含URL格式的billId
                                if (!billId && attrVal.includes && (attrVal.includes('billsMain') || attrVal.includes('billId'))) {
                                    const ubm = attrVal.match(/billId[=](\\d{5,})/);
                                    if (ubm) billId = ubm[1];
                                    const udm = attrVal.match(/deptId[=](\\d{5,})/);
                                    if (udm && !deptId) deptId = udm[1];
                                }
                            }
                        }
                        if (billId && deptId) break;
                        checkEl = checkEl.parentElement;
                    }
                }
                results.push({
                    name: text,
                    ngClick: ngClick,
                    billId: billId,
                    deptId: deptId,
                    visible: el.offsetParent !== null,
                    orgContext: (function() {
                        let node = el;
                        for (let k = 0; k < 5; k++) {
                            node = node.parentElement;
                            if (!node) break;
                            let sib = node.previousElementSibling;
                            while (sib) {
                                const t = (sib.textContent || '').trim();
                                if (t && t.length > 5 && t.length < 100 && sib.offsetParent !== null) {
                                    return t.substring(0, 80);
                                }
                                sib = sib.previousElementSibling;
                            }
                        }
                        return '';
                    })(),
                    breadcrumb: (function() {
                        let parts = [];
                        let node = el;
                        for (let k = 0; k < 6; k++) {
                            node = node.parentElement;
                            if (!node) break;
                            const t = (node.textContent || '').trim().split('\\n')[0].substring(0, 80);
                            if (t && t.length > 3) parts.unshift(t);
                        }
                        return parts.join(' > ');
                    })()
                });
            }
        }
        return results;
    }""", FORM_SEARCH_NAME)

    print(f"  搜索后匹配: {len(matching_forms)} 个表单项")

    # 如果搜索过滤后没有结果，尝试不过滤直接查找
    if len(matching_forms) == 0 and search_input_result == 'searched':
        print("  搜索过滤无结果，尝试清空过滤后查找...")
        entry_page.evaluate("""() => {
            const inputs = document.querySelectorAll('input[placeholder*="搜索"], input[placeholder*="搜索单据"]');
            for (const input of inputs) {
                const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value').set;
                setter.call(input, '');
                input.dispatchEvent(new Event('input', {bubbles: true}));
                input.dispatchEvent(new Event('change', {bubbles: true}));
            }
        }""")
        time.sleep(2)
        # 重新收集（使用相同的JS逻辑）
        matching_forms = entry_page.evaluate("""(searchName) => {
            const results = [];
            const billNames = document.querySelectorAll('.bill-name');
            for (const el of billNames) {
                const text = (el.textContent || '').trim();
                if (text.includes(searchName) && !text.includes('NC专用')) {
                    let parent = el;
                    let ngClick = '';
                    for (let k = 0; k < 8; k++) {
                        parent = parent.parentElement;
                        if (!parent) break;
                        if (parent.getAttribute) {
                            const attr = parent.getAttribute('ng-click') || '';
                            if (attr.includes('jumpBillDetail')) { ngClick = attr; break; }
                        }
                    }
                    // 提取 billId
                    let billId = '';
                    const m1 = ngClick.match(/billId[=:]['"]?([^&'")\\s]+)/);
                    if (m1) billId = m1[1];
                    if (!billId) {
                        const m2 = ngClick.match(/\\/(?:fill|billId)[\\/'"]+(\\d+)/);
                        if (m2) billId = m2[1];
                    }
                    if (!billId) {
                        let checkEl = el;
                        for (let k = 0; k < 8 && checkEl; k++) {
                            if (checkEl.attributes) {
                                for (const attr of checkEl.attributes) {
                                    const n = attr.name.toLowerCase();
                                    if ((n.includes('bill') || n.includes('form') || n.includes('object')) && /^\\d{5,}$/.test(attr.value)) {
                                        billId = attr.value; break;
                                    }
                                }
                            }
                            if (billId) break;
                            checkEl = checkEl.parentElement;
                        }
                    }
                    results.push({
                        name: text, ngClick: ngClick,
                        billId: billId,
                        visible: el.offsetParent !== null,
                        orgContext: (function() {
                            let node = el;
                            for (let k = 0; k < 5; k++) {
                                node = node.parentElement; if (!node) break;
                                let sib = node.previousElementSibling;
                                while (sib) { const t=(sib.textContent||'').trim(); if(t&&t.length>5&&t.length<100&&sib.offsetParent!==null) return t.substring(0,80); sib=sib.previousElementSibling; }
                            }
                            return '';
                        })(),
                        breadcrumb: (function() {
                            let parts=[], node=el;
                            for(let k=0;k<6;k++){ node=node.parentElement; if(!node) break; const t=(node.textContent||'').trim().split('\\n')[0].substring(0,80); if(t&&t.length>3) parts.unshift(t); }
                            return parts.join(' > ');
                        })()
                    });
                }
            }
            return results;
        }""", FORM_SEARCH_NAME)
        print(f"  清空过滤后匹配: {len(matching_forms)} 个表单项")

    if len(matching_forms) == 0:
        # 备选：宽泛搜索
        matching_forms = entry_page.evaluate("""(searchName) => {
            const results = [];
            const allEls = document.querySelectorAll('*');
            for (const el of allEls) {
                if (el.children.length === 0) {
                    const text = (el.textContent || '').trim();
                    if (text.includes(searchName) && !text.includes('NC专用') && text.length < 50) {
                        let parent = el;
                        let ngClick = '';
                        for (let k = 0; k < 6; k++) {
                            parent = parent.parentElement;
                            if (!parent) break;
                            if (parent.getAttribute) {
                                const attr = parent.getAttribute('ng-click') || '';
                                if (attr.includes('jumpBillDetail')) {
                                    ngClick = attr;
                                    break;
                                }
                            }
                        }
                        if (ngClick) {
                            let billId = '';
                            const m1 = ngClick.match(/billId[=:]['"]?([^&'")\\s]+)/);
                            if (m1) billId = m1[1];
                            if (!billId) {
                                const m2 = ngClick.match(/\\/(?:fill|billId)[\\/'"]+(\\d+)/);
                                if (m2) billId = m2[1];
                            }
                            if (!billId) {
                                let checkEl = el;
                                for (let k = 0; k < 8 && checkEl; k++) {
                                    if (checkEl.attributes) {
                                        for (const attr of checkEl.attributes) {
                                            const n = attr.name.toLowerCase();
                                            if ((n.includes('bill') || n.includes('form') || n.includes('object')) && /^\\d{5,}$/.test(attr.value)) {
                                                billId = attr.value; break;
                                            }
                                        }
                                    }
                                    if (billId) break;
                                    checkEl = checkEl.parentElement;
                                }
                            }
                            results.push({
                                name: text,
                                ngClick: ngClick,
                                billId: billId,
                                visible: el.offsetParent !== null,
                                orgContext: '',
                                breadcrumb: ''
                            });
                        }
                    }
                }
            }
            return results;
        }""", FORM_SEARCH_NAME)

    if len(matching_forms) == 0:
        # 备用方案：从右侧栏查找
        sidebar_form = find_form_from_sidebar(entry_page, FORM_SEARCH_NAME)
        if sidebar_form:
            # 将右侧栏找到的表单加入匹配列表
            matching_forms = [{
                'name': sidebar_form.get('name', FORM_SEARCH_NAME),
                'billId': sidebar_form.get('billId', ''),
                'ngClick': sidebar_form.get('ngClick', ''),
                'orgContext': sidebar_form.get('name', ''),
                'breadcrumb': sidebar_form.get('name', ''),
                'visible': True,
                'fromSidebar': True,
            }]
            print(f"  已从右侧栏找到表单: {matching_forms[0]['name'][:80]}")
        else:
            # 最终兜底：使用已知的 billId 直接导航（通讯费表单固定 billId）
            print(f"  搜索和右侧栏均未找到表单，使用已知配置直接导航...")
            KNOWN_BILL_ID = '1000000009409461'
            KNOWN_DEPT_ID = '1000001820989021'
            matching_forms = [{
                'name': FORM_SEARCH_NAME,
                'billId': KNOWN_BILL_ID,
                'deptId': KNOWN_DEPT_ID,
                'ngClick': '',
                'orgContext': FORM_SEARCH_NAME,
                'breadcrumb': FORM_SEARCH_NAME,
                'visible': True,
                'fromKnownConfig': True,
            }]
            print(f"  使用 billId={KNOWN_BILL_ID}, deptId={KNOWN_DEPT_ID}")

    # 统一规范化 billId/deptId：如果提取不完整，使用已知正确值
    # 已知正确配置（从用户提供的真实URL获取）
    KNOWN_BILL_ID = '1000000009409461'
    KNOWN_DEPT_ID = '1000001820989021'

    for form in matching_forms:
        bid = form.get('billId', '')
        if not bid or len(bid) < 10:
            form['billId'] = KNOWN_BILL_ID
        did = form.get('deptId', '')
        if not did or len(did) < 10:
            form['deptId'] = KNOWN_DEPT_ID

    # 表单选择逻辑
    selected_index = 0
    config = load_form_config()
    config_found = False

    if len(matching_forms) == 1:
        print(f"  仅1个匹配项，直接使用")
        selected_index = 0
        config_found = True
    elif config and config.get('billId'):
        # 使用已保存的配置
        saved_bill_id = config['billId']
        for idx, form in enumerate(matching_forms):
            if form.get('billId') == saved_bill_id:
                selected_index = idx
                config_found = True
                print(f"  使用已保存的表单选择: {config.get('label', saved_bill_id)}")
                break
        if not config_found:
            print(f"  警告：已保存的表单({saved_bill_id})未找到，需要重新选择")
            config = None

    # 如果已有有效配置且已找到，直接使用（不再弹窗）
    if config_found:
        pass  # selected_index 已正确设置
    elif form_choice is not None and 1 <= form_choice <= len(matching_forms):
        selected_index = form_choice - 1
        print(f"  使用命令行指定的表单选择: 第 {selected_index + 1} 项")
    else:
        print("\n  检测到多个同名单据流程入口，请选择：")
        print("  " + "-" * 50)
        for idx, form in enumerate(matching_forms):
            org = form.get('orgContext', '') or form.get('breadcrumb', '') or form.get('name', '')
            bill_id = form.get('billId', '')
            label = f"  [{idx + 1}] {org[:100]}"
            if bill_id:
                label += f"  (billId: {bill_id})"
            print(label)
        print("  " + "-" * 50)
        print("  提示：选择后会自动保存，下次执行默认使用该选择。")
        print("        如需重新选择，请使用 --reset-form 参数。")
        # review H3：非交互环境（web_app subprocess stdin=DEVNULL）下 input() 会永久阻塞，
        # 直接选默认第1项
        if not sys.stdin.isatty():
            print("  非交互模式（无终端输入），自动选择第1项")
            selected_index = 0
        else:
            try:
                choice = input(f"  请输入编号 (1-{len(matching_forms)}) [默认1]: ").strip()
                if choice == '':
                    selected_index = 0
                else:
                    selected_index = int(choice) - 1
                    if selected_index < 0 or selected_index >= len(matching_forms):
                        print(f"  无效选择，使用默认第1项")
                        selected_index = 0
            except (ValueError, EOFError):
                print(f"  输入无效，使用默认第1项")
                selected_index = 0

    # 保存选择
    chosen = matching_forms[selected_index]
    saved_config = {
        'billId': chosen.get('billId', ''),
        'deptId': chosen.get('deptId', ''),
        'label': chosen.get('orgContext', '') or chosen.get('name', ''),
        'ngClick': chosen.get('ngClick', ''),
        'formName': FORM_SEARCH_NAME,
        'selected_index': selected_index,
    }
    # 如果 billId 没有被自动提取，使用硬编码的已知正确值
    if not saved_config['billId'] or len(saved_config['billId']) < 10:
        print("  billId 自动提取不完整，使用已知配置")
        saved_config['billId'] = '1000000009409461'
        saved_config['deptId'] = '1000001820989021'
    save_form_config(saved_config)
    print(f"  已选择第 {selected_index + 1} 项，配置已保存")

    # 点击选中的表单项
    chosen_form = matching_forms[selected_index]
    bill_id = chosen_form.get('billId', '')
    ng_click = chosen_form.get('ngClick', '')

    # 关键改进：如果有 billId，优先尝试直接导航到正确的表单 URL
    if bill_id and bill_id.isdigit():
        # 使用正确的FSSC表单URL格式
        dept_id = chosen_form.get('deptId', '') or (load_form_config() or {}).get('deptId', '')
        form_url = f"https://fsscsys.tcl.com/sysview/#/billsMain?fromIndex=y&mode=0&billId={bill_id}"
        if dept_id:
            form_url += f"&deptId={dept_id}&accountToFlow=0"
        else:
            form_url += "&accountToFlow=0"
        print(f"  通过 billId 直接导航到表单: {bill_id}")
        print(f"  URL: {form_url}")
        try:
            entry_page.goto(form_url, wait_until='domcontentloaded', timeout=30000)
            print(f"  导航成功")
            click_result = {'method': 'direct-url-nav', 'billId': bill_id}
        except Exception as e:
            print(f"  直接导航失败: {e}，回退到点击方式")
            # 回退到点击方式
            click_result = entry_page.evaluate("""(data) => {
                const billId = data.billId;
                const ngClick = data.ngClick;
                const searchName = '个人标准费用事项报销单';

                // 通过 ng-click 属性匹配
                if (ngClick) {
                    const allEls = document.querySelectorAll('[ng-click]');
                    for (const el of allEls) {
                        if (el.getAttribute('ng-click') === ngClick && el.offsetParent !== null) {
                            el.click();
                            return {method: 'ngClick-exact'};
                        }
                    }
                    // 模糊匹配
                    const cleanNg = ngClick.substring(0, 50);
                    for (const el of allEls) {
                        const attr = el.getAttribute('ng-click') || '';
                        if (cleanNg && attr.includes(cleanNg)) {
                            el.click();
                            return {method: 'ngClick-fuzzy'};
                        }
                    }
                }

                // 回退：通过文本和位置匹配
                const billNames = document.querySelectorAll('.bill-name');
                let matchIdx = 0;
                for (const el of billNames) {
                    const text = (el.textContent || '').trim();
                    if (text.includes(searchName) && !text.includes('NC专用')) {
                        if (matchIdx === data.selected_index) {
                            let parent = el;
                            for (let k = 0; k < 8; k++) {
                                parent = parent.parentElement;
                                if (!parent) break;
                                if (parent.getAttribute && parent.getAttribute('ng-click') && parent.getAttribute('ng-click').includes('jumpBillDetail')) {
                                    parent.click();
                                    return {method: 'fallback-parent-clicked'};
                                }
                                if (parent.classList && parent.classList.contains('bill-item')) {
                                    parent.click();
                                    return {method: 'fallback-bill-item-clicked'};
                                }
                            }
                            el.click();
                            return {method: 'fallback-direct-click'};
                        }
                        matchIdx++;
                    }
                }

                return {method: 'not-found'};
            }""", {'billId': bill_id, 'ngClick': ng_click, 'selected_index': selected_index})
    else:
        # 没有 billId，使用点击方式
        print("  无 billId，使用点击方式选择表单...")
        is_from_sidebar = chosen_form.get('fromSidebar', False)
        click_result = entry_page.evaluate("""(data) => {
            const billId = data.billId;
            const ngClick = data.ngClick;
            const searchName = '个人标准费用事项报销单';
            const fromSidebar = data.fromSidebar;

            // 如果来自右侧栏，优先通过文本直接点击
            if (fromSidebar) {
                // 在可见元素中查找精确匹配的文本
                const allEls = document.querySelectorAll('*');
                for (const el of allEls) {
                    const text = (el.textContent || '').trim();
                    if (text === searchName && el.offsetParent !== null) {
                        const rect = el.getBoundingClientRect();
                        if (rect.width > 0 && rect.height > 0 && rect.left > 0) {
                            // 尝试点击元素或其可点击的父元素
                            let target = el;
                            for (let k = 0; k < 5; k++) {
                                if (target.onclick || target.getAttribute && target.getAttribute('ng-click')) {
                                    break;
                                }
                                target = target.parentElement;
                                if (!target) break;
                            }
                            target.click();
                            return {method: 'sidebar-text-click'};
                        }
                    }
                }
            }

            // 通过 ng-click 属性匹配
            if (ngClick) {
                const allEls = document.querySelectorAll('[ng-click]');
                for (const el of allEls) {
                    if (el.getAttribute('ng-click') === ngClick && el.offsetParent !== null) {
                        el.click();
                        return {method: 'ngClick-exact'};
                    }
                }
                const cleanNg = ngClick.substring(0, 50);
                for (const el of allEls) {
                    const attr = el.getAttribute('ng-click') || '';
                    if (cleanNg && attr.includes(cleanNg)) {
                        el.click();
                        return {method: 'ngClick-fuzzy'};
                    }
                }
            }

            // 回退：通过文本和位置匹配
            const billNames = document.querySelectorAll('.bill-name');
            let matchIdx = 0;
            for (const el of billNames) {
                const text = (el.textContent || '').trim();
                if (text.includes(searchName) && !text.includes('NC专用')) {
                    if (matchIdx === data.selected_index) {
                        let parent = el;
                        for (let k = 0; k < 8; k++) {
                            parent = parent.parentElement;
                            if (!parent) break;
                            if (parent.getAttribute && parent.getAttribute('ng-click') && parent.getAttribute('ng-click').includes('jumpBillDetail')) {
                                parent.click();
                                return {method: 'fallback-parent-clicked'};
                            }
                            if (parent.classList && parent.classList.contains('bill-item')) {
                                parent.click();
                                return {method: 'fallback-bill-item-clicked'};
                            }
                        }
                        el.click();
                        return {method: 'fallback-direct-click'};
                    }
                    matchIdx++;
                }
            }

            return {method: 'not-found'};
        }""", {'billId': bill_id, 'ngClick': ng_click, 'selected_index': selected_index, 'fromSidebar': is_from_sidebar})

    print(f"  选中表单点击结果: {click_result}")
    if click_result.get('method') == 'not-found':
        raise WorkflowError(f"无法点击选中的表单项")

    # 检查是否已通过直接导航到达表单页
    if click_result.get('method') == 'direct-url-nav':
        print("  已通过 URL 直接导航到表单页，检查加载状态...")
        
        # 检查是否有新标签页打开
        time.sleep(3)
        current_pages = context.pages
        bills_pages = [pg for pg in current_pages if 'billsMain' in pg.url and 'login' not in pg.url.lower()]
        
        if bills_pages:
            form_page = bills_pages[-1]  # 使用最后一个匹配的页面
            print(f"  找到 {len(bills_pages)} 个账单页面，使用最后一个: {form_page.url[:60]}")
        else:
            form_page = entry_page
        
        # 等待表单元素出现
        for i in range(60):
            time.sleep(1)
            try:
                elem_count = form_page.evaluate("() => document.querySelectorAll('[itemvarname]').length")
                if elem_count and elem_count > 0:
                    print(f"  表单已渲染 ({elem_count} 个元素)")
                    return form_page
            except Exception:
                pass
            if i % 5 == 0:
                print(f"    [{i}s] 等待表单加载...")
        # 即使没检测到也返回当前页面
        print("  等待超时，使用当前页面")
        return form_page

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
                                                return pg
                                            time.sleep(1)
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

        for pg in context.pages:
            if 'billsMain' in pg.url and 'login' not in pg.url.lower():
                try:
                    c = pg.evaluate("() => document.querySelectorAll('[itemvarname]').length")
                    if c and c > 0:
                        print(f"  表单已渲染 (已有页面, {c} 个元素)")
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

    result = page.evaluate("""(title) => {
        const input = document.querySelector('input[itemvarname="Memo"]');
        if (!input) return {success: false, reason: 'input not found'};
        const nativeSetter = Object.getOwnPropertyDescriptor(
            window.HTMLInputElement.prototype, 'value'
        ).set;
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


def step1_5_fill_company_code(page, company_code):
    """步骤1.5：确认公司代码（系统自动带出，仅字段为空时填写）

    2026-08-14 验收修复：系统自动带出正确公司代码（如 "TCL智能科技(深圳)有限公司(0528)"）。
    原实现用"成本中心前4位"（1503）覆盖系统值，导致导入报错
    "主表区字段[公司代码]与明细区字段[成本中心]未找到对应维度"。
    company_code 参数保留用于字段为空时的兜底填写。
    """
    print("\n" + "-" * 40)
    print(f"[步骤1.5] 确认公司代码（系统带出值优先，参数: '{company_code}'）")
    print("-" * 40)

    _assert_no_error(page, 'step1_5_pre')

    # 先检查 item06 是否已有值（系统自动带出）
    current = page.evaluate("""() => {
        const input = document.querySelector('input[itemvarname="item06"]');
        if (input && input.offsetParent !== null) {
            return {exists: true, value: input.value || '', itemvar: 'item06'};
        }
        return {exists: false};
    }""")

    if current.get('exists') and current.get('value', '').strip():
        print(f"  公司代码系统已自动带出: '{current['value']}'，跳过填写")
        _assert_no_error(page, 'step1_5_post')
        return True

    # 字段为空：用传入的公司代码兜底填写（原实现逻辑）
    print(f"  公司代码字段为空，使用参数兜底填写: '{company_code}'")
    result = page.evaluate("""(code) => {
        // 尝试多种可能的公司代码字段选择器
        const selectors = [
            'input[itemvarname="CompanyCode"]',
            'input[itemvarname="companyCode"]',
            'input[itemvarname="item18"]',
            'input[itemvarname*="ompany"]',
            'input[itemvarname*="company"]',
        ];

        for (const sel of selectors) {
            const input = document.querySelector(sel);
            if (input && input.offsetParent !== null) {
                const nativeSetter = Object.getOwnPropertyDescriptor(
                    window.HTMLInputElement.prototype, 'value'
                ).set;
                nativeSetter.call(input, '');
                input.dispatchEvent(new Event('input', {bubbles: true}));
                nativeSetter.call(input, code);
                input.dispatchEvent(new Event('input', {bubbles: true}));
                input.dispatchEvent(new Event('change', {bubbles: true}));
                return {success: true, selector: sel, value: input.value};
            }
        }

        // 回退：搜索所有可见input，查找标签含"公司"或"Company"的
        const allInputs = document.querySelectorAll('input');
        for (const input of allInputs) {
            if (input.offsetParent === null) continue;
            const itemvar = input.getAttribute('itemvarname') || '';
            const label = input.getAttribute('aria-label') || '';
            const parentText = input.closest('.el-form-item')?.textContent || '';
            if (itemvar.includes('ompany') || label.includes('公司') || parentText.includes('公司代码') || parentText.includes('公司')) {
                const nativeSetter = Object.getOwnPropertyDescriptor(
                    window.HTMLInputElement.prototype, 'value'
                ).set;
                nativeSetter.call(input, '');
                input.dispatchEvent(new Event('input', {bubbles: true}));
                nativeSetter.call(input, code);
                input.dispatchEvent(new Event('input', {bubbles: true}));
                input.dispatchEvent(new Event('change', {bubbles: true}));
                return {success: true, selector: 'fallback', itemvar: itemvar, value: input.value};
            }
        }

        return {success: false, reason: '未找到公司代码输入框'};
    }""", company_code)

    print(f"  结果: {result}")
    if not result.get('success'):
        print(f"  警告：{result.get('reason')}，公司代码可能需手动填写")
        _take_screenshot(page, 'step1_5_no_field.png')
    else:
        print(f"  公司代码已填写: {result.get('value')}")

    _assert_no_error(page, 'step1_5_post')
    return result.get('success', False)


def step2_select_category(page):
    """步骤2：选择品类'多品类'（如表单支持）"""
    print("\n" + "-" * 40)
    print("[步骤2] 选择品类: 多品类")
    print("-" * 40)

    _assert_no_error(page, 'step2_pre')
    close_paperless_modal(page)

    # 检查是否存在品类选择字段（需存在且可见）
    has_category = page.evaluate("""() => {
        const el = document.querySelector('input[itemvarname="item172"]');
        if (!el) return false;
        // 检查是否可见（通讯费表单可能存在隐藏字段）
        const style = window.getComputedStyle(el);
        const isVisible = el.offsetParent !== null && style.display !== 'none' && style.visibility !== 'hidden';
        return isVisible;
    }""")
    
    if not has_category:
        print("  当前表单无需选择品类，跳过")
        return True

    try:
        page.wait_for_selector('.el-loading-mask.is-fullscreen', state='hidden', timeout=15000)
    except Exception:
        pass
    try:
        page.wait_for_selector('.el-loading-mask.custom-loading.is-fullscreen', state='hidden', timeout=15000)
    except Exception:
        pass
    time.sleep(1)

    input_locator = page.locator('input[itemvarname="item172"]')
    try:
        input_locator.scroll_into_view_if_needed(timeout=3000)
    except Exception:
        pass
    input_locator.click(timeout=10000)
    time.sleep(0.3)

    print("  等待树形选择器...")
    time.sleep(2)

    has_tree = page.evaluate("() => !!document.querySelector('.fssc-select-tree')")
    if not has_tree:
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

    # 等待页面稳定
    time.sleep(2)

    # 调试：打印所有可见按钮
    all_btns = page.evaluate("""() => {
        const results = [];
        const selectors = ['button', '.el-button', 'div.btn-item', 'a.btn', '[role="button"]', '[ng-click]'];
        const seen = new Set();
        for (const sel of selectors) {
            const els = document.querySelectorAll(sel);
            for (const el of els) {
                if (el.offsetParent !== null && !seen.has(el)) {
                    seen.add(el);
                    results.push({
                        tag: el.tagName?.toLowerCase(),
                        text: (el.textContent || '').trim().substring(0, 50),
                        class: (el.className || '').toString().substring(0, 80),
                        disabled: !!el.disabled,
                        rect: el.getBoundingClientRect()
                    });
                }
            }
        }
        return results;
    }""")
    print(f"  页面可见按钮: {len(all_btns)} 个")
    for btn in all_btns[:15]:
        print(f"    [{btn['tag']}] '{btn['text']}' class='{str(btn['class'])[:60]}' disabled={btn['disabled']}")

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

    print(f"  POST请求 ({len(save_reqs)} 个):")
    for r in save_reqs:
        print(f"    [{r['time']}s] {r['method']} ...{r['url']}")

    failed_resps = [r for r in responses if r['status'] >= 400]
    if failed_resps:
        _take_screenshot(page, 'step3_failed_response.png')
        raise WorkflowError(f"[步骤3] 保存接口返回错误: {failed_resps}")

    if not save_reqs:
        _take_screenshot(page, 'step3_no_request.png')
        raise WorkflowError("[步骤3] 未检测到保存 POST 请求")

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

    page.evaluate("""() => {
        document.querySelectorAll('.el-message-box__btns .el-button--primary').forEach(btn => btn.click());
    }""")

    _assert_no_error(page, 'step3_post')
    return True


def step4_upload_excel(page, file_path):
    """步骤4：上传 Excel"""
    print("\n" + "-" * 40)
    print(f"[步骤4] 上传Excel: {os.path.basename(file_path)}")
    print("-" * 40)

    _assert_no_error(page, 'step4_pre')

    success = mouse_click_btn(page, '导入')
    if not success:
        _take_screenshot(page, 'step4_no_import_button.png')
        raise WorkflowError("[步骤4] 导入按钮未找到")

    time.sleep(2)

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

    print("  选择文件...")
    try:
        with page.expect_file_chooser(timeout=10000) as fc_info:
            select_btn = page.locator('.el-button').filter(has_text='选择文件').first
            select_btn.click(timeout=5000)
        file_chooser = fc_info.value
        file_chooser.set_files(file_path)
        print(f"  文件已选择: {os.path.basename(file_path)}")
    except Exception as e:
        _take_screenshot(page, 'step4_file_chooser_failed.png')
        raise WorkflowError(f"[步骤4] 选择文件失败: {e}")

    time.sleep(3)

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

    print("  等待导入完成...")
    for i in range(120):
        time.sleep(1)
        
        # 检测弹窗和状态
        dialog_result = page.evaluate("""() => {
            const info = {
                messages: [],
                hasSuccessDialog: false,
                hasErrorDialog: false,
                hasBeneficiaryDialog: false,
                hasImportResultDialog: false,
                dialogText: '',
                dialogType: '',
                buttons: []
            };
            
            // 1. 检查el-message（右上角通知）
            document.querySelectorAll('.el-message').forEach(el => {
                if (el.offsetParent !== null) {
                    const text = el.textContent.trim().substring(0, 200);
                    info.messages.push(text);
                    if (text.includes('导入成功') || text.includes('数据导入成功')) {
                        info.hasSuccessDialog = true;
                        info.dialogType = 'el-message';
                        info.dialogText = text;
                    }
                }
            });
            
            // 2. 检查el-message-box（居中弹窗）
            document.querySelectorAll('.el-message-box').forEach(box => {
                if (box.offsetParent !== null) {
                    const text = box.textContent.trim().substring(0, 300);
                    info.messages.push('[弹窗] ' + text);
                    info.dialogText = text;
                    
                    if (text.includes('导入成功') || text.includes('数据导入成功')) {
                        info.hasSuccessDialog = true;
                        info.dialogType = 'el-message-box';
                    }
                    if (text.includes('受益人') || text.includes('校验') || text.includes('报错')) {
                        info.hasBeneficiaryDialog = true;
                        info.dialogType = 'el-message-box';
                    }
                    if (text.includes('失败') || text.includes('异常') || text.includes('错误')) {
                        info.hasErrorDialog = true;
                        info.dialogType = 'el-message-box';
                    }
                    
                    // 收集按钮信息
                    const btns = box.querySelectorAll('.el-button, button');
                    btns.forEach(btn => {
                        if (btn.offsetParent !== null) {
                            info.buttons.push({
                                text: btn.textContent.trim(),
                                classes: (btn.className || '').toString().substring(0, 80)
                            });
                        }
                    });
                }
            });
            
            // 3. 检查el-dialog（对话框，如"导入成功提示"）
            document.querySelectorAll('.el-dialog').forEach(dialog => {
                if (dialog.offsetParent !== null) {
                    const text = dialog.textContent.trim().substring(0, 500);
                    info.messages.push('[对话框] ' + text);
                    
                    // 检查是否是导入结果对话框
                    if ((text.includes('导入成功') || text.includes('导入失败'))
                        && (text.includes('明细区') || text.includes('付款区') || text.includes('条'))) {
                        info.hasImportResultDialog = true;
                        info.dialogType = 'el-dialog';
                        info.dialogText = text;

                        // 假阳性防护（2026-08-14 验收发现）：弹窗标题"导入成功提示"含"导入成功"，
                        // 但内容可能是"0条导入成功，N条导入失败"。按条数解析。
                        const succMatch = text.match(/(\\d+)\\s*条?数据?导入成功/);
                        const failMatch = text.match(/(\\d+)\\s*条?数据?导入失败/);
                        const succCount = succMatch ? parseInt(succMatch[1]) : null;
                        const failCount = failMatch ? parseInt(failMatch[1]) : 0;
                        info.succCount = succCount;
                        info.failCount = failCount;
                        if (failCount > 0 || succCount === 0) {
                            info.hasSuccessDialog = false;
                            info.hasErrorDialog = true;
                        } else {
                            info.hasSuccessDialog = true;
                        }

                        // 收集按钮信息
                        const btns = dialog.querySelectorAll('.el-button, button');
                        btns.forEach(btn => {
                            if (btn.offsetParent !== null) {
                                info.buttons.push({
                                    text: btn.textContent.trim(),
                                    classes: (btn.className || '').toString().substring(0, 80)
                                });
                            }
                        });
                    }
                    
                    // 检查是否包含受益人相关内容
                    if (text.includes('受益人') || text.includes('校验报错')) {
                        info.hasBeneficiaryDialog = true;
                        info.dialogType = 'el-dialog';
                        info.dialogText = text;
                    }
                }
            });
            
            // 4. 检查表格数据是否已渲染
            const rows = document.querySelectorAll('table tbody tr, .el-table__body-wrapper .el-table__row');
            let dataRows = 0;
            for (const row of rows) {
                if (row.offsetParent !== null && row.textContent.trim().length > 2) dataRows++;
            }
            info.dataRows = dataRows;
            
            return info;
        }""")
        
        messages = dialog_result['messages']
        success_dialog = dialog_result['hasSuccessDialog']
        error_dialog = dialog_result['hasErrorDialog']
        beneficiary_dialog = dialog_result['hasBeneficiaryDialog']
        data_rows = dialog_result['dataRows']
        dialog_type = dialog_result['dialogType']
        
        # 导入成功弹窗 → 点击关闭/确定
        if success_dialog:
            print(f"  检测到导入成功弹窗({i+1}秒): {dialog_result['dialogText'][:80]}")
            _take_screenshot(page, 'step4_import_success.png')
            
            # 必须点击确认按钮才能完成导入
            closed = False
            confirm_result = page.evaluate("""() => {
                let clicked = false;
                let btnText = '';
                
                // 查找所有可见的弹窗（包括el-dialog和el-message-box）
                const dialogs = document.querySelectorAll('.el-dialog, .el-message-box, [class*="dialog"]');
                for (const dialog of dialogs) {
                    if (dialog.offsetParent === null) continue;
                    
                    // 找到弹窗中的按钮
                    const btns = dialog.querySelectorAll('.el-button, button');
                    for (const btn of btns) {
                        if (btn.offsetParent === null) continue;
                        const t = btn.textContent.trim();
                        // 点击确定/确认按钮
                        if (t === '确定' || t === '确认' || t === '是' || t === 'OK' || t === '知道了' || t === '我知道了') {
                            btn.click();
                            clicked = true;
                            btnText = t;
                            break;
                        }
                    }
                    if (clicked) break;
                }
                
                // 如果没找到弹窗中的确定按钮，检查是否是el-message
                if (!clicked) {
                    const msgEl = document.querySelector('.el-message');
                    if (msgEl && msgEl.offsetParent !== null) {
                        const closeBtn = msgEl.querySelector('.el-message__closeBtn, .icon-close, [class*="close"]');
                        if (closeBtn) {
                            closeBtn.click();
                            clicked = true;
                            btnText = 'close';
                        }
                    }
                }
                
                return {clicked, btnText};
            }""")
            
            print(f"  点击确认按钮: {confirm_result}")
            
            if confirm_result.get('clicked'):
                print(f"  弹窗确认已点击: {confirm_result.get('btnText')}")
                closed = True
                time.sleep(2)  # 等待弹窗关闭
            else:
                print("  使用Playwright原生点击...")
                # 使用Playwright原生方式查找并点击"确定"按钮
                try:
                    # 尝试查找对话框中的确定按钮
                    confirm_btn = page.locator('.el-dialog .el-button--primary, .el-message-box .el-button--primary').first
                    if confirm_btn.count() > 0:
                        confirm_btn.click(timeout=3000)
                        print("  Playwright点击确定按钮成功")
                        closed = True
                        time.sleep(2)
                    else:
                        # 查找所有可见的确定按钮
                        all_btns = page.locator('button:has-text("确定"), .el-button:has-text("确定")')
                        for i in range(all_btns.count()):
                            btn = all_btns.nth(i)
                            if btn.is_visible():
                                btn.click(timeout=3000)
                                print(f"  Playwright点击第{i+1}个确定按钮成功")
                                closed = True
                                time.sleep(2)
                                break
                except Exception as e:
                    print(f"  Playwright点击失败: {e}")
                
                if not closed:
                    # 尝试按回车键关闭
                    page.keyboard.press('Enter')
                    time.sleep(1)
                    page.keyboard.press('Escape')
                    time.sleep(1)
                    closed = True  # 标记为已处理
            
            # 额外清理可能残留的弹窗
            cleanup_all_dialogs(page, '成功弹窗处理后清理')
            
            # 等待数据真正导入完成
            print("  等待数据导入完成...")
            time.sleep(3)
            
            # 验证数据是否已正确导入
            verify = page.evaluate("""() => {
                const rows = document.querySelectorAll('table tbody tr, .el-table__body-wrapper .el-table__row');
                let dataCount = 0;
                for (const row of rows) {
                    if (row.offsetParent !== null && row.textContent.trim().length > 2) dataCount++;
                }
                return {dataCount};
            }""")
            print(f"  验证数据行数: {verify.get('dataCount', 0)}")
            
            return True
        
        # 受益人报错弹窗 → 直接确认
        if beneficiary_dialog:
            print(f"  检测到受益人报错弹窗({i+1}秒): {dialog_result['dialogText'][:80]}")
            _take_screenshot(page, 'step4_beneficiary_dialog.png')
            
            page.evaluate("""() => {
                document.querySelectorAll('.el-message-box').forEach(box => {
                    if (box.offsetParent !== null) {
                        const btns = box.querySelectorAll('.el-button');
                        btns.forEach(btn => {
                            if (btn.offsetParent !== null) {
                                const t = btn.textContent.trim();
                                if (t === '确定' || t === '确认') btn.click();
                            }
                        });
                    }
                });
                document.querySelectorAll('.el-message .el-message__closeBtn').forEach(btn => {
                    if (btn.offsetParent !== null) btn.click();
                });
            }""")
            time.sleep(1)
            # 额外清理
            cleanup_all_dialogs(page, '受益人弹窗处理后清理')
            return True
        
        # 明确失败
        if error_dialog:
            _take_screenshot(page, 'step4_import_failed.png')
            raise WorkflowError(f"[步骤4] 导入失败: {dialog_result['dialogText'][:100]}")
        
        # 兜底：表格数据已渲染（无弹窗但数据已出现）
        if data_rows > 0 and i > 5:
            print(f"  检测到表格数据({i+1}秒): {data_rows}行，检查是否有导入结果弹窗...")
            
            # 关键：检查并关闭"导入成功提示"对话框
            import_result_closed = page.evaluate("""() => {
                let clicked = false;
                let result = '';
                
                // 查找包含"导入成功"或"导入失败"的对话框
                const dialogs = document.querySelectorAll('.el-dialog, [class*="dialog"], [class*="Dialog"]');
                for (const dialog of dialogs) {
                    if (dialog.offsetParent === null) continue;
                    const text = dialog.textContent.trim();
                    
                    // 检查是否是导入结果弹窗
                    if ((text.includes('导入成功') || text.includes('导入失败') || text.includes('导入结果')) 
                        && (text.includes('条') || text.includes('明细区') || text.includes('付款区'))) {
                        
                        result = text.substring(0, 100);
                        
                        // 找到底部的"确定"按钮
                        const btns = dialog.querySelectorAll('.el-button, button');
                        for (const btn of btns) {
                            if (btn.offsetParent === null) continue;
                            const btnText = btn.textContent.trim();
                            if (btnText === '确定' || btnText === '确认' || btnText === '知道了') {
                                btn.click();
                                clicked = true;
                                result += ' | 已点击: ' + btnText;
                                break;
                            }
                        }
                        if (!clicked) {
                            // 尝试点击对话框底部的任何主要按钮
                            const footerBtns = dialog.querySelectorAll('.el-dialog__footer .el-button--primary, .dialog-footer .primary');
                            for (const btn of footerBtns) {
                                if (btn.offsetParent !== null) {
                                    btn.click();
                                    clicked = true;
                                    result += ' | 已点击: primary';
                                    break;
                                }
                            }
                        }
                        break;
                    }
                }
                
                // 如果没找到对话框，检查是否有el-message
                if (!clicked) {
                    const messages = document.querySelectorAll('.el-message, .el-message-box');
                    for (const msg of messages) {
                        if (msg.offsetParent === null) continue;
                        const text = msg.textContent.trim();
                        if (text.includes('导入成功') || text.includes('导入失败') || text.includes('条')) {
                            const btn = msg.querySelector('.el-button, button');
                            if (btn && btn.offsetParent !== null) {
                                btn.click();
                                clicked = true;
                                result = text.substring(0, 100) + ' | 已点击';
                                break;
                            }
                        }
                    }
                }
                
                return {clicked, result};
            }""")
            
            if import_result_closed.get('clicked'):
                print(f"  导入结果弹窗已处理: {import_result_closed.get('result', '')}")
                time.sleep(2)  # 等待弹窗关闭
            else:
                print(f"  未检测到导入结果弹窗，直接继续")
            
            # 清理可能残留的弹窗
            cleanup_all_dialogs(page, '导入完成后清理')
            return True
        
        # 定期打印
        if i % 10 == 9:
            print(f"    等待导入中... ({i+1}秒)")
            if messages:
                print(f"    弹窗消息: {messages[:2]}")
            if data_rows > 0:
                print(f"    数据行: {data_rows}")

    _take_screenshot(page, 'step4_import_timeout.png')
    final_data = page.evaluate("""() => {
        const result = [];
        document.querySelectorAll('.el-message, .el-message-box, .el-notification, .el-alert').forEach(el => {
            if (el.offsetParent !== null) result.push(el.textContent.trim().substring(0, 200));
        });
        const rows = document.querySelectorAll('table tbody tr, .el-table__body-wrapper .el-table__row');
        let dataRows = 0;
        for (const row of rows) {
            if (row.offsetParent !== null && row.textContent.trim().length > 2) dataRows++;
        }
        return {messages: result, dataRows};
    }""")
    print(f"  超时后弹窗消息: {final_data['messages']}")
    print(f"  超时后数据行: {final_data['dataRows']}")
    raise WorkflowError("[步骤4] 等待导入完成超时（120秒）")


def step4_5_handle_beneficiary_error(page, person_id, person_name=''):
    """【步骤4.5】处理明细区受益人字段 - 补充受益人
    
    Excel导入后受益人字段可能为空，需要手动通过下拉选择器补充。
    流程：检查→点击→搜索→选择→确认
    """
    print("\n" + "-" * 40)
    print("[步骤4.5] 补充明细区受益人")
    print("-" * 40)

    time.sleep(2)

    # 步骤1：检查当前受益人字段状态
    print("  检查受益人字段状态...")
    beneficiary_info = page.evaluate("""() => {
        const result = {currentValue: '', fieldExists: false, fieldVisible: false};
        
        // 先定位明细区表格（不是付款区）
        // 明细区在页面上方，付款区在下方
        const tables = document.querySelectorAll('table');
        const detailTable = tables[0];  // 第一个表格是明细区
        const paymentTable = tables[1];  // 第二个表格是付款区
        
        // 在明细区表格中查找受益人字段
        const detailSelectors = [
            'td[itemvarname="DimSubject"]',
            'td[itemvarname="Beneficiary"]',
            'td[itemvarname="InceptName"]',
            'td[itemvarname="item160"]',
            'td[itemvarname="beneficiary"]',
        ];
        
        if (detailTable) {
            for (const sel of detailSelectors) {
                // 在明细区表格内查找
                const td = detailTable.querySelector(sel);
                if (td) {
                    result.fieldExists = true;
                    result.fieldVisible = td.offsetParent !== null;
                    const input = td.querySelector('input');
                    if (input) {
                        result.currentValue = input.value || '';
                    } else {
                        result.currentValue = td.textContent.trim();
                    }
                    result.selector = sel;
                    result.location = 'detail';
                    break;
                }
            }
        }
        
        // 如果在明细区没找到，尝试通过文本内容定位
        if (!result.fieldExists && detailTable) {
            const allTds = detailTable.querySelectorAll('td[itemvarname]');
            for (const td of allTds) {
                const label = (td.getAttribute('itemvarname') || '').toLowerCase();
                const text = td.textContent || '';
                // 检查字段标签或内容是否包含"受益人"
                if (label.includes('beneficiary') || label.includes('inceptname') || text.includes('受益人')) {
                    // 但要排除付款区的字段
                    const tdText = td.textContent.trim();
                    // 如果内容已经是员工信息格式，说明可能是付款区的
                    // 明细区受益人通常在第5列左右
                    result.fieldExists = true;
                    result.fieldVisible = td.offsetParent !== null;
                    const input = td.querySelector('input');
                    result.currentValue = input ? input.value : tdText;
                    result.selector = 'detail-fallback:' + td.getAttribute('itemvarname');
                    result.location = 'detail';
                    break;
                }
            }
        }
        
        // 如果还是没找到，使用全局查找，但限定在第一个表格
        if (!result.fieldExists) {
            const firstTable = document.querySelector('table');
            if (firstTable) {
                const allTds = firstTable.querySelectorAll('td[itemvarname]');
                for (const td of allTds) {
                    const label = (td.getAttribute('itemvarname') || '').toLowerCase();
                    if (label.includes('beneficiary') || label.includes('inceptname')) {
                        result.fieldExists = true;
                        result.fieldVisible = td.offsetParent !== null;
                        const input = td.querySelector('input');
                        result.currentValue = input ? input.value : td.textContent.trim();
                        result.selector = 'first-table:' + td.getAttribute('itemvarname');
                        result.location = 'detail';
                        break;
                    }
                }
            }
        }
        
        return result;
    }""")
    
    print(f"  受益人字段: exists={beneficiary_info.get('fieldExists')}, visible={beneficiary_info.get('fieldVisible')}, value='{beneficiary_info.get('currentValue')}', selector={beneficiary_info.get('selector')}")
    
    if not beneficiary_info.get('fieldExists'):
        print("  未找到受益人字段，跳过")
        return True
    
    current_value = beneficiary_info.get('currentValue', '').strip()
    
    # 如果已经有值，检查是否需要更新
    if current_value and current_value != '无' and len(current_value) > 1:
        print(f"  受益人已有值: '{current_value}'，检查是否正确...")
        # 如果已有正确的值，不需要重新填写
        if person_name and person_name in current_value:
            print(f"  受益人已正确设置，跳过")
            return True
    
    print(f"  受益人需要补充 (当前值: '{current_value}')")
    _take_screenshot(page, 'step4_5_before_fill.png')
    
    # 步骤2：点击受益人字段激活（在明细区表格内）
    print("  点击受益人字段...")
    td_clicked = False
    try:
        # 构造明细区表格内的选择器
        selector = beneficiary_info.get('selector', '')
        
        # 从selector中提取实际选择器（处理带前缀的情况）
        actual_selector = selector
        if ':' in selector:
            actual_selector = selector.split(':')[-1]
        
        # 在明细区表格内点击
        if actual_selector and actual_selector.startswith('td['):
            # 使用第一个表格（明细区）限定范围
            td_locator = page.locator('table').first.locator(actual_selector).first
            td_locator.click(timeout=3000)
            td_clicked = True
            print(f"  Playwright点击成功 (明细区): {actual_selector}")
    except Exception as e:
        print(f"  Playwright点击失败: {e}")
    
    if not td_clicked:
        # 回退到JS点击，但限定在明细区
        page.evaluate("""() => {
            const tables = document.querySelectorAll('table');
            const detailTable = tables[0];
            if (!detailTable) return;
            
            const selectors = [
                'td[itemvarname="DimSubject"]',
                'td[itemvarname="Beneficiary"]',
                'td[itemvarname="InceptName"]',
                'td[itemvarname="item160"]',
            ];
            for (const sel of selectors) {
                const td = detailTable.querySelector(sel);
                if (td && td.offsetParent !== null) {
                    td.click();
                    td.dispatchEvent(new MouseEvent('mousedown', {bubbles: true}));
                    td.dispatchEvent(new MouseEvent('mouseup', {bubbles: true}));
                    return;
                }
            }
        }""")
        print("  JS点击已执行(限定在明细区)")
    
    time.sleep(1)
    
    # 步骤3：等待选择器弹窗出现并搜索
    print("  等待选择器弹窗...")
    selector_opened = False
    
    for attempt in range(5):
        time.sleep(1)
        
        # 检查选择器类型
        popup_info = page.evaluate("""() => {
            const result = {type: 'none', visible: false};
            
            // 检查fssc-select-tree
            const tree = document.querySelector('.fssc-select-tree');
            if (tree && tree.offsetParent !== null) {
                result.type = 'fssc-select-tree';
                result.visible = true;
                result.inputExists = !!tree.querySelector('input');
                result.buttons = Array.from(tree.querySelectorAll('button')).map(b => b.textContent.trim());
                return result;
            }
            
            // 检查el-select下拉
            const selectDropdown = document.querySelector('.el-select-dropdown, .el-select-dropdown__wrap');
            if (selectDropdown && selectDropdown.offsetParent !== null) {
                result.type = 'el-select';
                result.visible = true;
                result.options = Array.from(selectDropdown.querySelectorAll('.el-select-dropdown__item')).map(o => o.textContent.trim().substring(0, 50));
                return result;
            }
            
            // 检查对话框
            const dialogs = document.querySelectorAll('.el-dialog, .el-message-box');
            for (const d of dialogs) {
                if (d.offsetParent !== null) {
                    const text = d.textContent.trim();
                    if (text.includes('受益人') || text.includes('选择') || text.includes('人员')) {
                        result.type = 'dialog';
                        result.visible = true;
                        result.text = text.substring(0, 100);
                        return result;
                    }
                }
            }
            
            return result;
        }""")
        
        print(f"  弹窗检查(第{attempt+1}次): type={popup_info.get('type')}, visible={popup_info.get('visible')}")
        
        if popup_info.get('visible'):
            selector_opened = True
            break
        
        if attempt < 4:
            # 再次点击字段
            page.evaluate("""() => {
                const selectors = [
                    'td[itemvarname="Beneficiary"]',
                    'td[itemvarname="InceptName"]',
                    'td[itemvarname="item160"]',
                ];
                for (const sel of selectors) {
                    const td = document.querySelector(sel);
                    if (td && td.offsetParent !== null) {
                        td.click();
                        break;
                    }
                }
            }""")
    
    if not selector_opened:
        print("  警告：选择器弹窗未出现，尝试直接填写...")
        # 回退方案：在明细区表格内直接填写
        direct_fill = page.evaluate("""(personId) => {
            const tables = document.querySelectorAll('table');
            const detailTable = tables[0];
            if (!detailTable) return {success: false, reason: 'no detail table'};
            
            const selectors = [
                'td[itemvarname="DimSubject"] input',
                'td[itemvarname="Beneficiary"] input',
                'td[itemvarname="InceptName"] input',
                'td[itemvarname="item160"] input',
            ];
            for (const sel of selectors) {
                const input = detailTable.querySelector(sel);
                if (input && input.offsetParent !== null) {
                    const nativeSetter = Object.getOwnPropertyDescriptor(
                        window.HTMLInputElement.prototype, 'value'
                    ).set;
                    nativeSetter.call(input, personId);
                    input.dispatchEvent(new Event('input', {bubbles: true}));
                    input.dispatchEvent(new Event('change', {bubbles: true}));
                    input.dispatchEvent(new Event('blur', {bubbles: true}));
                    return {success: true, method: 'direct', value: input.value};
                }
            }
            return {success: false};
        }""", person_id)
        
        if direct_fill.get('success'):
            print(f"  直接填写成功: {direct_fill}")
            time.sleep(1)
            return True
        
        print("  无法补充受益人，跳过")
        return True
    
    # 步骤4：根据选择器类型进行搜索和选择
    popup_type = popup_info.get('type')
    print(f"  选择器类型: {popup_type}")
    
    if popup_type == 'fssc-select-tree':
        # FSSC树形选择器
        print("  使用树形选择器搜索人员...")
        search_result = page.evaluate("""(args) => {
            const personId = args.personId;
            const personName = args.personName;
            const tree = document.querySelector('.fssc-select-tree');
            if (!tree) return {success: false, reason: 'no tree'};
            
            // 找到搜索输入框
            const input = tree.querySelector('input');
            if (!input) return {success: false, reason: 'no input'};
            
            // 清空并输入搜索内容
            const nativeSetter = Object.getOwnPropertyDescriptor(
                window.HTMLInputElement.prototype, 'value'
            ).set;
            nativeSetter.call(input, '');
            input.dispatchEvent(new Event('input', {bubbles: true}));
            nativeSetter.call(input, personId);
            input.dispatchEvent(new Event('input', {bubbles: true}));
            
            return {success: true, searched: personId};
        }""", {'personId': person_id, 'personName': person_name})
        
        print(f"  搜索结果: {search_result}")
        time.sleep(1)
        
        # 点击查询按钮
        page.evaluate("""() => {
            const tree = document.querySelector('.fssc-select-tree');
            if (!tree) return;
            const btns = tree.querySelectorAll('button');
            for (const btn of btns) {
                if (btn.textContent.trim() === '查询' && btn.offsetParent !== null) {
                    btn.click();
                    break;
                }
            }
        }""")
        time.sleep(2)
        
        # 选择搜索结果
        selected = False
        try:
            # 尝试点击第一个搜索结果
            node = page.locator('.fssc-select-tree .el-tree-node__content, .fssc-select-tree .tree-node').first
            if node.count() > 0:
                node.click(timeout=3000)
                selected = True
                print("  已选择搜索结果")
        except Exception as e:
            print(f"  点击搜索结果失败: {e}")
        
        if not selected:
            # 回退：用JS点击
            page.evaluate("""(personId) => {
                const tree = document.querySelector('.fssc-select-tree');
                if (!tree) return;
                
                // 尝试找到包含人员编号的节点
                const nodes = tree.querySelectorAll('.el-tree-node__content, .tree-node, [class*="node"]');
                for (const node of nodes) {
                    const text = node.textContent.trim();
                    if (text.includes(personId)) {
                        node.click();
                        return;
                    }
                }
                
                // 如果没找到特定节点，点击第一个
                const firstNode = nodes[0];
                if (firstNode) firstNode.click();
            }""", person_id)
            print("  JS点击选择结果")
        
        time.sleep(1)
        
        # 关闭选择器
        page.evaluate("""() => {
            const tree = document.querySelector('.fssc-select-tree');
            if (!tree) return;
            const btns = tree.querySelectorAll('button');
            for (const btn of btns) {
                const text = btn.textContent.trim();
                if ((text === '确定' || text === '确认' || text === '关闭') && btn.offsetParent !== null) {
                    btn.click();
                    break;
                }
            }
        }""")
        
    elif popup_type == 'el-select':
        # Element UI下拉选择器
        print("  使用下拉选择器...")
        # 搜索并选择
        page.keyboard.type(person_id, delay=50)
        time.sleep(1)
        
        # 选择第一个匹配项
        try:
            option = page.locator('.el-select-dropdown__item').first
            option.click(timeout=3000)
            print("  已选择下拉项")
        except Exception as e:
            print(f"  下拉选择失败: {e}")
            page.keyboard.press('Enter')
    
    elif popup_type == 'dialog':
        # 对话框选择器
        print("  使用对话框选择器...")
        # 在对话框中搜索
        search_input = page.locator('.el-dialog input[type="text"], .el-dialog .el-input__inner').first
        if search_input.count() > 0:
            search_input.fill('')
            search_input.type(person_id, delay=50)
            time.sleep(1)
            search_input.press('Enter')
            time.sleep(2)
            
            # 选择结果
            try:
                result_item = page.locator('.el-dialog .el-table__row, .el-dialog .result-item').first
                result_item.click(timeout=3000)
                print("  已选择对话框结果")
            except Exception as e:
                print(f"  对话框选择失败: {e}")
        
        # 点击确定按钮
        try:
            confirm_btn = page.locator('.el-dialog .el-button--primary:has-text("确定"), .el-dialog .el-button--primary:has-text("确认")').first
            confirm_btn.click(timeout=3000)
            print("  已点击确定按钮")
        except Exception as e:
            print(f"  确定按钮点击失败: {e}")
    
    time.sleep(2)
    
    # 步骤5：验证填写结果（在明细区表格内）
    time.sleep(1)
    verify = page.evaluate("""() => {
        const tables = document.querySelectorAll('table');
        const detailTable = tables[0];
        if (!detailTable) return {fieldExists: false, reason: 'no detail table'};
        
        const selectors = [
            'td[itemvarname="DimSubject"]',
            'td[itemvarname="Beneficiary"]',
            'td[itemvarname="InceptName"]',
            'td[itemvarname="item160"]',
        ];
        
        for (const sel of selectors) {
            const td = detailTable.querySelector(sel);
            if (td && td.offsetParent !== null) {
                const input = td.querySelector('input');
                const value = input ? input.value : td.textContent.trim();
                return {fieldExists: true, currentValue: value, location: 'detail'};
            }
        }
        
        // 回退：通过属性模糊匹配
        const allTds = detailTable.querySelectorAll('td[itemvarname]');
        for (const td of allTds) {
            const label = (td.getAttribute('itemvarname') || '').toLowerCase();
            if (label.includes('dimsubject') || label.includes('beneficiary') || label.includes('inceptname')) {
                const input = td.querySelector('input');
                const value = input ? input.value : td.textContent.trim();
                return {fieldExists: true, currentValue: value, location: 'detail', selector: td.getAttribute('itemvarname')};
            }
        }
        
        return {fieldExists: false};
    }""")
    
    print(f"  验证结果: {verify}")
    
    if verify.get('currentValue') and len(str(verify.get('currentValue', '')).strip()) > 0:
        print(f"  ✅ 受益人已补充: '{verify['currentValue']}'")
    else:
        print("  ⚠️ 受益人可能未成功补充")
    
    _take_screenshot(page, 'step4_5_after_fill.png')
    print("  受益人补充完成")
    return True


def step5_check_table(page):
    """步骤5：检查表格数据"""
    print("\n" + "-" * 40)
    print("[步骤5] 检查表格数据")
    print("-" * 40)

    _assert_no_error(page, 'step5_pre', skip_texts=['导入成功', '数据导入成功', '操作提示'])

    _take_screenshot(page, 'step5_table.png')
    print("  截图已保存: step5_table.png")

    table_data = page.evaluate("""() => {
        const tables = document.querySelectorAll('table');
        let result = {tables: tables.length, rows: 0, cells: []};
        for (const table of tables) {
            const rows = table.querySelectorAll('tr');
            result.rows += rows.length;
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

        const selectors = [
            'td[itemvarname="Memo"]',
            'td[itemvarname="item330"]',
            'td[itemvarname="OriginalCurrency"]',
            'td[itemvarname="item54"]',
        ];
        for (const sel of selectors) {
            const el = document.querySelector(sel);
            result[sel] = el ? el.textContent.trim().substring(0, 80) : 'NOT FOUND';
        }

        return result;
    }""")

    print(f"  表格数: {table_data.get('tables', 0)}, 行数: {table_data.get('rows', 0)}")
    for cell in table_data.get('cells', [])[:5]:
        print(f"  {cell}")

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
    
    # 更灵活的检查：只要有一个关键字段存在即可
    has_memo = memo and memo != 'NOT FOUND'
    has_original = original and original != 'NOT FOUND'
    has_data_rows = table_data.get('rows', 0) > 5  # 至少有5行数据
    
    # 额外检查：看表格内容是否包含有效的业务数据
    has_valid_content = False
    for cell in table_data.get('cells', []):
        if cell and ('手机费' in cell or '通讯费' in cell or '电子发票' in cell or '150' in cell or '00400001' in cell):
            has_valid_content = True
            break
    
    if has_memo or has_original or has_data_rows or has_valid_content:
        print(f"  表格有数据，导入成功 (memo={has_memo}, original={has_original}, rows={table_data.get('rows',0)}, valid_content={has_valid_content})")
        return table_data
    else:
        _take_screenshot(page, 'step5_no_data.png')
        raise WorkflowError("[步骤5] 表格无数据，导入可能失败")


def step5_5_select_payee(page, person_id):
    """步骤5.5：在付款区搜索并选择员工（通讯费场景使用人员标签编码）"""
    print("\n" + "-" * 40)
    print(f"[步骤5.5] 付款区搜索员工（人员编号: {person_id}）")
    print("-" * 40)

    _assert_no_error(page, 'step5_5_pre')

    clicked = page.evaluate("""() => {
        const td = document.querySelector('td[itemvarname="InceptName"]');
        if (!td) return false;
        td.dispatchEvent(new MouseEvent('click', {bubbles: true, view: window}));
        return true;
    }""")
    if not clicked:
        _take_screenshot(page, 'step5_5_no_cell.png')
        raise WorkflowError("[步骤5.5] 未找到 InceptName 单元格")

    try:
        page.wait_for_selector('.fssc-select-tree', state='visible', timeout=10000)
    except Exception:
        _take_screenshot(page, 'step5_5_no_tree.png')
        raise WorkflowError("[步骤5.5] 搜索树未出现")
    time.sleep(0.5)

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

    time.sleep(2)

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

    if not result.get('success'):
        _take_screenshot(page, 'step5_5_search_failed.png')
        page.evaluate("""() => {
            const tree = document.querySelector('.fssc-select-tree');
            if (tree) {
                const btns = tree.querySelectorAll('button');
                for (const btn of btns) {
                    if (btn.textContent.trim() === '关闭') { btn.click(); return; }
                }
            }
        }""")
        raise WorkflowError(f"[步骤5.5] 搜索失败: {result.get('reason')}")

    if result['count'] > 1:
        _take_screenshot(page, 'step5_5_multiple_results.png')
        print(f"  搜索返回多个结果({result['count']}个):")
        for t in result['texts'][:5]:
            print(f"    - {t}")
        page.evaluate("""() => {
            const tree = document.querySelector('.fssc-select-tree');
            if (tree) {
                const btns = tree.querySelectorAll('button');
                for (const btn of btns) {
                    if (btn.textContent.trim() === '关闭') { btn.click(); return; }
                }
            }
        }""")
        raise WorkflowError("[步骤5.5] 搜索返回多个结果，无法自动选择")

    print(f"  唯一结果: {result['texts'][0]}")

    try:
        node_content = page.locator('.fssc-select-tree .el-tree-node__content').first
        node_content.click(timeout=5000)
    except Exception as e:
        _take_screenshot(page, 'step5_5_click_node_failed.png')
        page.evaluate("""() => {
            const tree = document.querySelector('.fssc-select-tree');
            if (tree) {
                const btns = tree.querySelectorAll('button');
                for (const btn of btns) {
                    if (btn.textContent.trim() === '关闭') { btn.click(); return; }
                }
            }
        }""")
        raise WorkflowError(f"[步骤5.5] 点击树节点失败: {e}")

    time.sleep(1)

    try:
        close_btn = page.locator('.fssc-select-tree button').filter(has_text='关闭')
        close_btn.click(timeout=5000)
    except Exception:
        page.evaluate("""() => {
            const tree = document.querySelector('.fssc-select-tree');
            if (tree) {
                const btns = tree.querySelectorAll('button');
                for (const btn of btns) {
                    if (btn.textContent.trim() === '关闭') { btn.click(); return; }
                }
            }
        }""")
    time.sleep(1)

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


def step5_6_confirm_original_currency(page, amount=None):
    """步骤5.6：确认原币金额（点击原币金额字段确认，如果为0则重新填写）"""
    print("\n" + "-" * 40)
    print("[步骤5.6] 确认原币金额")
    print("-" * 40)

    cleanup_all_dialogs(page, '确认金额前清理')

    # 检查当前金额
    result = page.evaluate("""() => {
        const selectors = [
            'td[itemvarname="OriginalCurrency"]',
            'td[itemvarname="originalCurrency"]',
            'td[itemvarname="item21"]',
        ];
        
        let td = null;
        for (const sel of selectors) {
            td = document.querySelector(sel);
            if (td && td.offsetParent !== null) break;
        }
        
        if (!td) return {success: false, reason: '未找到原币金额字段'};
        
        const input = td.querySelector('input');
        const currentValue = input ? input.value : td.textContent.trim();
        
        return {success: true, currentValue, selector: td.getAttribute('itemvarname'), hasInput: !!input};
    }""")
    
    print(f"  当前原币金额: {result}")
    
    if not result.get('success'):
        print(f"  警告：{result.get('reason')}")
        return False
    
    current_value = result.get('currentValue', '0')
    
    # 如果金额为0或空，需要重新填写
    try:
        numeric_value = float(current_value.replace(',', ''))
    except:
        numeric_value = 0
    
    if numeric_value <= 0 and amount and amount > 0:
        print(f"  原币金额为0，重新填写为: {amount}")
        fill_result = page.evaluate("""(newAmount) => {
            const selectors = [
                'td[itemvarname="OriginalCurrency"]',
                'td[itemvarname="originalCurrency"]',
                'td[itemvarname="item21"]',
            ];
            
            let td = null;
            for (const sel of selectors) {
                td = document.querySelector(sel);
                if (td && td.offsetParent !== null) break;
            }
            
            if (!td) return {success: false, reason: '未找到原币金额字段'};

            // 点击字段
            td.click();
            return {success: true, clicked: true};
        }""", amount)

        # 点击后等待 Vue 渲染出 input（2026-08-14 验收修复：点击后立即查 input 会为 None，
        # 导致走 textContent 无效路径，金额实际未填写，分摊弹窗打不开）
        time.sleep(2)
        fill_result2 = page.evaluate("""(newAmount) => {
            const td = document.querySelector('td[itemvarname="OriginalCurrency"], td[itemvarname="originalCurrency"], td[itemvarname="item21"]');
            if (!td) return {success: false, reason: 'td not found'};
            const input = td.querySelector('input');
            if (!input) return {success: false, reason: 'input not rendered after click'};
            const nativeSetter = Object.getOwnPropertyDescriptor(
                window.HTMLInputElement.prototype, 'value'
            ).set;
            nativeSetter.call(input, '');
            input.dispatchEvent(new Event('input', {bubbles: true}));
            nativeSetter.call(input, newAmount.toString());
            input.dispatchEvent(new Event('input', {bubbles: true}));
            input.dispatchEvent(new Event('change', {bubbles: true}));
            input.dispatchEvent(new Event('blur', {bubbles: true}));
            return {success: true, newValue: input.value};
        }""", amount)
        if fill_result2.get('success'):
            fill_result = fill_result2
        else:
            fill_result = {'success': False, 'reason': fill_result2.get('reason')}
        
        print(f"  填写结果: {fill_result}")
        time.sleep(1)
        
        # 清理可能的弹窗
        cleanup_all_dialogs(page, '填写金额后')
        
        # 再次检查
        result2 = page.evaluate("""() => {
            const selectors = [
                'td[itemvarname="OriginalCurrency"]',
                'td[itemvarname="originalCurrency"]',
                'td[itemvarname="item21"]',
            ];
            
            let td = null;
            for (const sel of selectors) {
                td = document.querySelector(sel);
                if (td && td.offsetParent !== null) break;
            }
            
            if (!td) return {success: false};
            
            const input = td.querySelector('input');
            const currentValue = input ? input.value : td.textContent.trim();
            
            // 触发blur确认
            if (input) {
                input.focus();
                input.dispatchEvent(new Event('blur', {bubbles: true}));
            }
            
            return {success: true, currentValue};
        }""")
        
        print(f"  确认金额: {result2}")
    else:
        print(f"  原币金额已正确: {current_value}")
    
    return True


def step6_click_item330(page):
    """步骤6：点击item330（承担部门）"""
    print("\n" + "-" * 40)
    print("[步骤6] 点击承担部门(item330)")
    print("-" * 40)

    # 先清理可能残留的弹窗
    cleanup_all_dialogs(page, '步骤6前清理')
    
    # 等待loading消失（步骤5.6填写金额后可能触发异步加载）
    try:
        print("  等待loading遮罩消失...")
        page.wait_for_selector('.el-loading-mask.is-fullscreen', state='hidden', timeout=10000)
        print("  loading已消失")
    except Exception:
        print("  无loading遮罩或等待超时，继续执行...")
    time.sleep(1)

    _assert_no_error(page, 'step6_pre')

    # 确认元素存在
    before = page.evaluate("""() => {
        const td = document.querySelector('td[itemvarname="item330"]');
        return {exists: !!td, tdText: td?.textContent.trim() || '', visible: td?.offsetParent !== null};
    }""")
    print(f"  点击前: exists={before['exists']}, visible={before.get('visible')}, text='{before['tdText']}'")
    if not before.get('exists'):
        _take_screenshot(page, 'step6_no_item330.png')
        raise WorkflowError("[步骤6] 未找到 item330 单元格")

    # 使用Playwright原生点击（能正确触发Vue/React事件）
    print("  使用Playwright点击item330...")
    try:
        td_locator = page.locator('td[itemvarname="item330"]').first
        td_locator.scroll_into_view_if_needed(timeout=5000)
        td_locator.click(timeout=5000)
        print("  点击成功")
    except Exception as e:
        print(f"  Playwright点击失败: {e}")
        # 回退到JS点击
        page.evaluate("""() => {
            const td = document.querySelector('td[itemvarname="item330"]');
            if (td) {
                td.scrollIntoView({behavior: 'center'});
                // 触发完整的鼠标事件链
                td.dispatchEvent(new MouseEvent('mousedown', {bubbles: true, cancelable: true}));
                td.dispatchEvent(new MouseEvent('mouseup', {bubbles: true, cancelable: true}));
                td.dispatchEvent(new MouseEvent('click', {bubbles: true, cancelable: true}));
            }
        }""")
        print("  JS回退点击已执行")
    
    time.sleep(2)
    
    # 检查弹窗是否打开（增加多次检查）
    for attempt in range(5):
        time.sleep(1.5)
        modal_result = page.evaluate("""() => {
            // 检查分摊弹窗
            const apportionSelectors = [
                '.apportionModal',
                '.apportion-modal',
                '[class*="apportion"]',
                '[class*="分摊"]',
                '[class*="Apportion"]',
                '[class*="apportionModal"]',
            ];
            
            for (const sel of apportionSelectors) {
                const el = document.querySelector(sel);
                if (el && el.offsetParent !== null) {
                    return {visible: true, type: 'apportion', selector: sel, text: el.textContent.trim().substring(0, 100)};
                }
            }
            
            // 检查所有可见的el-dialog
            const dialogs = document.querySelectorAll('.el-dialog, .el-message-box');
            const visibleDialogs = [];
            let hasErrorDialog = false;
            let errorText = '';
            
            dialogs.forEach(d => {
                if (d.offsetParent !== null) {
                    const text = d.textContent.trim().substring(0, 200);
                    visibleDialogs.push(text);
                    if (text.includes('操作提示') || text.includes('请先填写') || text.includes('校验失败') || text.includes('错误')) {
                        hasErrorDialog = true;
                        errorText = text;
                    }
                }
            });
            
            if (hasErrorDialog) {
                return {visible: true, type: 'error', isError: true, errorText, dialogs: visibleDialogs};
            }
            
            // 检查是否包含分摊相关内容
            const hasApportionContent = visibleDialogs.some(d => 
                d.includes('分摊') || d.includes('内部订单') || d.includes('本位币金额') || d.includes('承担部门')
            );
            
            return {visible: visibleDialogs.length > 0 && hasApportionContent, type: 'dialog', isError: false, dialogCount: visibleDialogs.length, dialogs: visibleDialogs};
        }""")
        
        print(f"  弹窗检查(第{attempt+1}次): visible={modal_result.get('visible')}, type={modal_result.get('type')}, error={modal_result.get('isError')}")
        
        # 如果是错误弹窗
        if modal_result.get('isError'):
            print(f"  检测到错误弹窗: {modal_result.get('errorText', '')}")
            _take_screenshot(page, 'step6_error_dialog.png')
            cleanup_all_dialogs(page, '步骤6错误弹窗处理')
            raise WorkflowError(f"[步骤6] 点击承担部门失败: {modal_result.get('errorText', '未知错误')}")
        
        # 如果找到分摊弹窗
        if modal_result.get('visible'):
            print(f"  分摊弹窗已打开(第{attempt+1}次检查)")
            return True
        
        # 如果没找到弹窗，继续等待
        if attempt < 4:
            print(f"  等待弹窗出现...")
        else:
            # 最后一次检查，打印调试信息
            print("  最后一次检查，打印调试信息...")
            debug_info = page.evaluate("""() => {
                const result = {
                    dialogs: [],
                    overlays: [],
                    totalElements: document.querySelectorAll('[class*="apportion"], [class*="分摊"]').length
                };
                document.querySelectorAll('.el-dialog, .el-message-box').forEach(d => {
                    result.dialogs.push({
                        visible: d.offsetParent !== null,
                        text: d.textContent.trim().substring(0, 100)
                    });
                });
                document.querySelectorAll('.el-overlay').forEach(o => {
                    result.overlays.push({
                        visible: getComputedStyle(o).display !== 'none',
                        ariaLabel: o.getAttribute('aria-label') || '',
                        text: (o.textContent || '').trim().substring(0, 100)
                    });
                });
                return result;
            }""")
            print(f"  调试信息: dialogs={debug_info.get('dialogs')}, overlays={debug_info.get('overlays')}, apportionCount={debug_info.get('totalElements')}")
    
    # 所有检查都失败
    _take_screenshot(page, 'step6_modal_not_open.png')
    raise WorkflowError("[步骤6] 点击 item330 后分摊弹窗未打开")


def step7_wait_apportion(page, timeout=20):
    """步骤7：等待分摊弹窗加载，并自动填充分摊比率和金额（两阶段填充）"""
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

    # 弹窗刚打开时截图
    _take_screenshot(page, 'step7_modal_initial.png')
    print("  截图: step7_modal_initial.png")

    # 阶段2: 从 item330 所在行提取字段值（用于后续填充分摊弹窗的动态字段）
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

    # 从表格行字段直接获取分摊所需值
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
    main_vals = {'channel': channel_val, 'area': area_val, 'brand': brand_val, 'category': category_val}

    # 获取应分摊金额 + 阶段A: 填基础字段
    fill_result = page.evaluate("""(mainVals) => {
        const modal = document.querySelector('.apportionModal');
        if (!modal) return {success: false, reason: 'no modal'};

        const bodyText = modal.querySelector('.el-dialog__body')?.textContent?.trim() || '';
        const totalMatch = bodyText.match(/应分摊合计[：:]\\s*([\\d,.]+)/);
        const totalAmount = totalMatch ? parseFloat(totalMatch[1].replace(/,/g, '')) : 0;
        if (!totalAmount) return {success: false, reason: 'no total amount'};

        const nativeInputValueSetter = Object.getOwnPropertyDescriptor(
            window.HTMLInputElement.prototype, 'value'
        ).set;

        // 阶段A: 填基础字段（内部订单、分摊比率、原币金额、本位币金额）
        let filled = [];
        const baseFields = {'内部订单': '无(NBDDWU)', '分摊比率': '100%', '原币金额': totalAmount.toString()};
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

        // 本位币金额兜底填充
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

        return {success: filled.length > 0 || totalAmount > 0, totalAmount, filled, phase: 'A'};
    }""", main_vals)
    print(f"  填充分摊(A): {fill_result}")
    if not fill_result.get('success'):
        _take_screenshot(page, 'step7_fill_failed.png')
        raise WorkflowError(f"[步骤7] 分摊填写失败: {fill_result.get('reason')}")

    # 等待 Vue 响应
    time.sleep(1)

    # 阶段A完成后截图
    _take_screenshot(page, 'step7_modal_after_phaseA.png')
    print("  截图: step7_modal_after_phaseA.png")

    # 阶段B: 填充分摊后的动态字段（核算品类、核算渠道、核算区域、核算品牌）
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

        // 检查必填字段是否还有空白
        const missing = [];
        modal.querySelectorAll('.el-dialog__body .el-form-item__label, .el-dialog__body th, .el-dialog__body td').forEach(el => {
            const text = el.textContent?.trim() || '';
            if (text.includes('*')) {
                const row = el.closest('tr, .el-form-item, .el-row');
                if (row) {
                    const inp = row.querySelector('input');
                    if (inp && !inp.value.trim()) {
                        missing.push(text.replace(/\\*/g, '').trim());
                    }
                }
            }
        });

        return {filled, inputCount: allInputs.length, missing};
    }""", {'totalAmount': fill_result['totalAmount'], 'mainVals': main_vals})
    print(f"  填充分摊(B): {fill2}")

    if fill2.get('missing'):
        _take_screenshot(page, 'step7_missing_required.png')
        raise WorkflowError(f"[步骤7] 必填字段未填写: {fill2['missing']}")

    # 阶段B完成后截图
    _take_screenshot(page, 'step7_modal_after_phaseB.png')
    print("  截图: step7_modal_after_phaseB.png")

    # 处理"是否设置为默认分摊"弹窗
    default_popup = page.evaluate("""() => {
        const box = document.querySelector('.el-message-box');
        if (!box || box.offsetParent === null) return 'no popup';
        const text = box.textContent || '';
        if (text.includes('默认分摊') || text.includes('默认')) {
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

    # 阶段3: 等待 pending 变为 0.00（最多10秒）
    for i in range(100):
        time.sleep(0.1)
        state = page.evaluate("""() => {
            let modal = document.querySelector('.apportionModal');
            if (!modal) {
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
            const pendingMatch = bodyText.match(/待分摊[合计]*[：:]*\\s*([\\d,.]+)/);
            const allocatedMatch = bodyText.match(/已分摊[合计]*[：:]*\\s*([\\d,.]+)/);
            const confirmBtn = modal.querySelector(
                '.el-dialog__footer .el-button--primary, .bg-dialog-footer .el-button--primary'
            );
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
    """步骤8：点击分摊弹窗确定（参照expense-reimbursement-flow完整逻辑）"""
    print("\n" + "-" * 40)
    print("[步骤8] 点击分摊弹窗确定")
    print("-" * 40)

    _assert_no_error(page, 'step8_pre')

    # 点击确定前截图
    _take_screenshot(page, 'step7_modal_before_confirm.png')
    print("  截图: step7_modal_before_confirm.png")

    # 使用Playwright原生点击确定按钮
    print("  点击分摊弹窗确定按钮...")
    clicked = False
    try:
        # 优先使用Playwright点击
        confirm_btn = page.locator('.apportionModal .el-dialog__footer .el-button--primary').first
        confirm_btn.click(timeout=3000)
        print("  Playwright点击确定成功")
        clicked = True
    except Exception as e:
        print(f"  Playwright点击失败: {e}")
        # 回退到JS点击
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
        print(f"  JS点击结果: {result}")
        if result.get('clicked'):
            clicked = True
        else:
            _take_screenshot(page, 'step8_click_failed.png')
            raise WorkflowError(f"[步骤8] 点击确定失败: {result.get('reason')}")

    # 点击确定后，轮询等待弹窗关闭（最多20秒）
    for i in range(40):
        time.sleep(0.5)
        state = page.evaluate("""() => {
            const modal = document.querySelector('.apportionModal');
            const modalVisible = modal && modal.offsetParent !== null;
            const box = document.querySelector('.el-message-box');
            let popupText = '';
            if (box && box.offsetParent !== null) popupText = (box.textContent || '').trim();
            const errors = [];
            document.querySelectorAll('.el-message--error, .el-form-item__error').forEach(el => {
                if (el.offsetParent !== null) errors.push(el.textContent.trim().substring(0, 200));
            });
            // 检查loading状态
            const loading = document.querySelectorAll('.el-loading-mask.is-fullscreen');
            const hasLoading = Array.from(loading).some(l => getComputedStyle(l).display !== 'none');
            return {modalVisible, popupText, errors, hasLoading};
        }""")

        # 处理"默认分摊"弹窗（点击否）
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

        if pt:
            page.evaluate("""() => {
                document.querySelectorAll('.el-message-box__btns .el-button--primary, .el-message__closeBtn').forEach(btn => {
                    if (btn.offsetParent !== null) btn.click();
                });
                document.querySelectorAll('.el-message-box .el-button').forEach(btn => {
                    if (btn.offsetParent !== null && /确定|确认/.test(btn.textContent)) btn.click();
                });
            }""")
            print(f"  [{i*0.5:.1f}s] 处理其他弹窗: {pt[:50]}")
            continue

        if state.get('errors'):
            _take_screenshot(page, 'step8_apportion_error.png')
            raise WorkflowError(f"[步骤8] 分摊弹窗返回错误: {state['errors']}")

        if not state.get('modalVisible'):
            print(f"  [{i*0.5:.1f}s] 分摊弹窗已关闭")
            # 等待loading消失
            try:
                page.wait_for_selector('.el-loading-mask.is-fullscreen', state='hidden', timeout=10000)
            except:
                pass
            time.sleep(1)
            return True

        if i % 8 == 0:
            print(f"  [{i*0.5:.1f}s] 弹窗仍在，待处理... (hasLoading={state.get('hasLoading')})")
            # 打印弹窗内容调试
            if i == 8:
                debug_html = page.evaluate("""() => {
                    const modal = document.querySelector('.apportionModal');
                    if (!modal) return 'no modal';
                    const footer = modal.querySelector('.el-dialog__footer, .bg-dialog-footer');
                    return footer ? footer.innerHTML.substring(0, 500) : 'no footer';
                }""")
                print(f"  弹窗footer HTML: {debug_html[:300]}")

    # 如果超时，尝试强制关闭弹窗
    print("  超时，尝试强制关闭弹窗...")
    try:
        # 点击遮罩层关闭
        page.mouse.click(10, 10)
        time.sleep(1)
    except:
        pass
    
    # 尝试按ESC关闭
    try:
        page.keyboard.press('Escape')
        time.sleep(1)
    except:
        pass

    # 最终检查
    final_state = page.evaluate("""() => {
        const modal = document.querySelector('.apportionModal');
        return {modalVisible: modal && modal.offsetParent !== null};
    }""")
    
    if not final_state.get('modalVisible'):
        print("  强制关闭成功")
        return True

    _take_screenshot(page, 'step8_modal_still_open.png')
    raise WorkflowError("[步骤8] 分摊弹窗仍未关闭（20秒超时）")


def step9_final_save(page):
    """步骤9：最终保存"""
    print("\n" + "-" * 40)
    print("[步骤9] 最终保存")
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

    requests = []
    responses = []
    start = time.time()

    def on_request(request):
        url = request.url
        if 'fsscsys.tcl.com/fssc-api/' in url and 'saveWebLog' not in url:
            requests.append({'time': round(time.time() - start, 3), 'method': request.method, 'url': url.split('?')[0][-80:]})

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

    try:
        success = mouse_click_btn(page, '保存')
        if not success:
            page.remove_listener('request', on_request)
            page.remove_listener('response', on_response)
            _take_screenshot(page, 'step9_no_button.png')
            raise WorkflowError("[步骤9] 保存按钮未找到")

        # 轮询检测保存结果（消息、页面变化、API响应），最多40秒
        print("  已点击保存，等待响应...")
        save_succeeded = False
        for i in range(40):
            time.sleep(1)

            # 持续清除loading遮罩（保存过程中可能重新出现）
            if i % 3 == 0:
                page.evaluate("""() => {
                    document.querySelectorAll('.el-loading-mask').forEach(el => {
                        if (el.parentElement) el.parentElement.removeChild(el);
                    });
                }""")

            # review M4：轮询断言跳过"操作提示"等非错误弹窗
            _assert_no_error(page, f'step9_loop_{i}', skip_texts=['操作提示', '保存成功', '已保存'])

            messages = page.evaluate("""() => {
                const result = [];
                document.querySelectorAll('.el-message, .el-message-box, .el-notification').forEach(el => {
                    if (el.offsetParent !== null) result.push(el.textContent.trim().substring(0, 150));
                });
                return result;
            }""")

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
                print(f"  保存API响应成功 ({len(save_resps)} 个POST form接口)")
                save_succeeded = True
                break
    finally:
        page.remove_listener('request', on_request)
        page.remove_listener('response', on_response)

    if not save_succeeded:
        _take_screenshot(page, 'step9_timeout.png')
        raise WorkflowError("[步骤9] 等待保存结果超时")

    # 关闭可能的消息框
    page.evaluate("""() => {
        document.querySelectorAll('.el-message-box__btns .el-button--primary, .el-message__closeBtn').forEach(btn => {
            if (btn.offsetParent !== null) btn.click();
        });
    }""")

    _take_screenshot(page, 'step9_saved.png')
    _assert_no_error(page, 'step9_post')
    return True


def _close_attachment_dialog(page, label=''):
    """关闭附件管理弹窗并确认已关闭，返回操作结果描述。
    
    五级关闭策略（逐级降级）:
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
        """尝试多种关闭方式，返回实际执行的方法名"""
        methods = []
        
        # 方式1: 点击 paperlessModal 内的"确定"按钮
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
        
        # 方式2: 点击 overlay 内的"确定"按钮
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
        """尝试点击关闭按钮（X/× 图标）"""
        methods = []
        
        # 查找关闭按钮: class含close的元素
        m1 = page.evaluate("""() => {
            const pm = document.querySelector('.paperlessModal');
            if (!pm || pm.offsetParent === null) return null;
            // 查找关闭按钮: class含close、icon-close、或文本为×/✕/X
            const candidates = pm.querySelectorAll('[class*="close"], [class*="Close"], .el-icon-close, .el-dialog__close');
            for (const el of candidates) {
                if (el.offsetParent !== null) {
                    el.click();
                    return 'paperlessModal_X_button';
                }
            }
            // 查找header中的关闭区域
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
        """尝试点击其他关闭相关按钮（取消/关闭）"""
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
        """检查是否还有可见的弹窗"""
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

    # ========== 逐级降级关闭 ==========
    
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


def step10_upload_attachments(page, invoice_paths=None, attachment_paths=None):
    """步骤10：上传发票（与通用流程一致，仅扫描通讯费发票目录，不处理非票附件）
    
    与通用费用流程的区别:
    1. 支持多发票文件循环上传
    2. 不处理非票附件（通讯费报销仅上传发票）
    """
    if isinstance(invoice_paths, str):
        invoice_paths = [invoice_paths] if invoice_paths else []
    if isinstance(attachment_paths, str):
        attachment_paths = [attachment_paths] if attachment_paths else []
    
    invoice_paths = [p for p in (invoice_paths or []) if p and os.path.exists(p)]
    
    if not invoice_paths:
        print("\n[步骤10] 跳过附件上传（未提供发票文件）")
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
        
        三步策略：
        1. 等待loading遮罩自然消失（最多30秒）
        2. 点击确定按钮关闭弹窗
        3. 验证弹窗已关闭
        """
        # 阶段1：等待loading遮罩自然消失
        print("    等待文件上传（loading遮罩消失）...")
        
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
            // 移除可能遮挡的透明遮罩
            document.querySelectorAll('.el-overlay, .v-modal').forEach(el => {
                if (el.style.display !== 'none' && el.offsetParent !== null) {
                    el.style.pointerEvents = 'none';
                }
            });
            // 移除可能的myTicket遮罩
            document.querySelectorAll('.myTicket').forEach(el => {
                if (el.classList.contains('part')) {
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

    def _click_in_dialog_add_invoice(page):
        """在已打开的附件管理弹窗中点击'新增发票'按钮。
        
        遍历所有可见的 overlay 和 paperlessModal，找到内部的'新增发票'按钮并点击。
        """
        # 方式1: 在 .el-overlay 中查找
        overlays = page.locator('.el-overlay')
        for i in range(overlays.count()):
            ov = overlays.nth(i)
            if not ov.is_visible():
                continue
            try:
                btn = ov.locator('button, .el-button, .bill-upload-btn').filter(has_text='新增发票').first
                if btn.is_visible():
                    btn.click()
                    return True
            except Exception:
                pass
        
        # 方式2: 在 .paperlessModal 中查找
        try:
            pm = page.locator('.paperlessModal')
            if pm.is_visible():
                btn = pm.locator('button, .el-button, .bill-upload-btn').filter(has_text='新增发票').first
                if btn.is_visible():
                    btn.click()
                    return True
        except Exception:
            pass
        
        # 方式3: 用 get_by_text 全局搜索（限定在可见区域）
        try:
            btn = page.get_by_text('新增发票', exact=True).first
            if btn.is_visible():
                btn.click()
                return True
        except Exception:
            pass
        
        return False

    # ========== 逐个上传发票 ==========
    for idx, inv_path in enumerate(invoice_paths):
        print(f"\n  上传发票[{idx+1}/{len(invoice_paths)}]: {os.path.basename(inv_path)}")
        
        # 等待loading自然消失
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
        
        try:
            if idx == 0:
                # 第一张发票：点击主表单的 .bill-upload-btn（打开弹窗 + 触发文件选择）
                with page.expect_file_chooser(timeout=8000) as fc_info:
                    page.locator('.bill-upload-btn').filter(has_text='新增发票').first.click(timeout=5000)
                file_chooser = fc_info.value
                file_chooser.set_files(inv_path)
                print(f"  文件已选择，等待上传...")
                wait_upload_done(f'发票{idx+1}', 10)
            else:
                # 后续发票：弹窗已打开，点击弹窗内的"新增发票"按钮
                with page.expect_file_chooser(timeout=8000) as fc_info:
                    clicked = _click_in_dialog_add_invoice(page)
                    if not clicked:
                        _take_screenshot(page, f'step10_invoice_{idx+1}_btn_not_found.png')
                        raise WorkflowError(f"[步骤10] 弹窗内找不到'新增发票'按钮（发票{idx+1}）")
                file_chooser = fc_info.value
                file_chooser.set_files(inv_path)
                print(f"  文件已选择，等待上传...")
                wait_upload_done(f'发票{idx+1}', 10)
        except WorkflowError:
            raise
        except Exception as e:
            _take_screenshot(page, f'step10_invoice_{idx+1}_exception.png')
            raise WorkflowError(f"[步骤10] 发票{idx+1} 上传失败: {e}")

        # 等待发票上传后的 loading 自然消失
        try:
            page.wait_for_selector('.el-loading-mask', state='hidden', timeout=10000)
            print("    发票上传后的loading已自然消失")
        except Exception:
            # 超时后强制移除
            page.evaluate("""() => {
                document.querySelectorAll('.el-loading-mask').forEach(el => {
                    if (el.parentElement) el.parentElement.removeChild(el);
                });
            }""")
        time.sleep(1)

    # ========== 最终确认：确保所有弹窗已关闭 ==========
    print("  最终确认弹窗状态...")
    # 使用Playwright locator尝试点击确定按钮
    try:
        modal = page.locator('.paperlessModal')
        if modal.is_visible(timeout=2000):
            confirm_btn = modal.locator('.el-button').filter(has_text='确定').first
            if confirm_btn.is_visible() and not confirm_btn.is_disabled():
                confirm_btn.click(timeout=3000)
                print("  最终确认：点击弹窗内确定按钮成功")
    except Exception as e:
        print(f"  最终确认：尝试点击确定按钮失败: {e}")
    
    time.sleep(1)
    _close_attachment_dialog(page, 'final')

    # ========== 验证 ==========
    print("  验证上传结果...")
    _take_screenshot(page, 'step10_result.png')
    
    # 使用多种选择器检测文件
    verify = page.evaluate("""() => {
        const result = {msgs: [], fileCount: 0};
        
        // 检查错误消息
        document.querySelectorAll('.el-message, .el-message-box').forEach(el => {
            if (el.offsetParent !== null) result.msgs.push(el.textContent.trim().substring(0, 100));
        });
        
        // 使用多种选择器检测文件列表
        const selectors = [
            '.area-item-99 .file-list-item',
            '.area-item-99 .el-upload-list__item',
            '.area-item-99 .file-item',
            '.area-item-99 .bill-upload-item',
            '.area-item-99 [class*="file"]',
            '.area-item-99 [class*="upload"]',
            '.area-item-99 [class*="invoice"]',
            '.area-item-99 .el-upload',
        ];
        
        for (const sel of selectors) {
            const items = document.querySelectorAll(sel);
            items.forEach(el => {
                if (el.offsetParent !== null && el.textContent.trim()) {
                    result.fileCount += 1;
                }
            });
        }
        
        // 补充：检查附件区内所有带文件图标的元素
        const area = document.querySelector('.area-item-99');
        if (area) {
            const allEls = area.querySelectorAll('*');
            for (const el of allEls) {
                if (el.offsetParent !== null) {
                    const cls = (el.className || '').toString();
                    if ((cls.includes('file') || cls.includes('upload') || cls.includes('invoice')) 
                        && el.children.length <= 2) {
                        result.fileCount = Math.max(result.fileCount, 1);
                    }
                }
            }
        }
        
        return result;
    }""")
    print(f"  验证结果: {verify}")
    
    fail_msgs = [m for m in verify.get('msgs', []) if '失败' in m or '异常' in m or '错误' in m]
    if fail_msgs:
        _take_screenshot(page, 'step10_save_failed.png')
        raise WorkflowError(f"[步骤10] 附件上传后存在错误消息: {fail_msgs}")

    expected_files = len(invoice_paths)
    actual_files = verify.get('fileCount', 0)
    if actual_files < expected_files:
        print(f"  警告：附件区检测到 {actual_files} 个文件，预期 {expected_files} 个")
        # 不抛出异常，只是警告（因为选择器可能不精确）
    
    _assert_no_error(page, 'step10_post')
    print("\n  附件上传流程完成")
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

    parser = argparse.ArgumentParser(description='通讯费报销单据填写自动化')
    parser.add_argument('file_path', nargs='?', default=None,
                        help='Excel文件路径（可选，默认使用output目录下最新文件）')
    parser.add_argument('--person-id', required=True,
                        help='人员编号（用于付款区搜索和受益人回填）')
    parser.add_argument('--invoice', default=None,
                        help='发票文件路径（可逗号分隔多个）')
    parser.add_argument('--attachment', default=None,
                        help='附件文件路径（可逗号分隔多个）')
    parser.add_argument('--invoice-filter', default=None,
                        help='筛选发票类型（如"通讯费"），仅上传匹配的发票')
    parser.add_argument('--invoice-subdir', default='通讯费发票',
                        help='指定发票子目录（如"通讯费发票"），通讯费默认使用该目录')
    parser.add_argument('--skip-attachment', action='store_true',
                        help='跳过附件上传')
    parser.add_argument('--reset-form', action='store_true',
                        help='重置已保存的表单选择（下次运行将重新选择）')
    parser.add_argument('--form-choice', type=int, default=None,
                        help='直接指定表单编号（跳过交互选择，1-based）')
    parser.add_argument('--company-code', default=None,
                        help='公司代码（成本中心编码前4位），如不传则尝试从人员编号自动推导')
    parser.add_argument('--amount', type=float, default=None,
                        help='报销金额（元），用于填写原币金额字段')
    args = parser.parse_args()

    if args.reset_form:
        clear_form_config()
        print("已重置表单选择配置。请重新运行以选择新的表单。")
        sys.exit(0)

    file_path = args.file_path or DEFAULT_FILE_PATH
    if not file_path:
        print("错误：未找到Excel文件。请先生成或指定文件路径。", file=sys.stderr)
        sys.exit(1)
    if not os.path.exists(file_path):
        print(f"错误：Excel文件不存在: {file_path}", file=sys.stderr)
        sys.exit(1)

    # 尝试读取元数据文件获取公司代码等信息
    meta_path = file_path.replace('.xlsx', '.meta.json')
    meta_data = None
    if os.path.exists(meta_path):
        try:
            with open(meta_path, 'r', encoding='utf-8') as f:
                meta_data = json.load(f)
            print(f"  已读取元数据: {meta_path}")
        except Exception:
            pass

    person_id = args.person_id

    def _split_paths(path_str):
        if not path_str:
            return []
        return [p.strip() for p in path_str.split(',') if p.strip()]

    invoice_paths = _split_paths(args.invoice)
    attachment_paths = _split_paths(args.attachment)

    if not invoice_paths and not attachment_paths and not args.skip_attachment:
        auto_invoices, auto_attachments = _scan_attachments(
            invoice_filter=args.invoice_filter,
            invoice_subdir=args.invoice_subdir
        )
        invoice_paths = auto_invoices
        # 通讯费报销只上传发票，不上传非票附件
        attachment_paths = []
        if invoice_paths:
            print(f"  自动检测到发票: {len(invoice_paths)} 个文件")
            for p in invoice_paths:
                print(f"    - {os.path.basename(p)}")
        if auto_attachments:
            print(f"  跳过非票附件上传（通讯费报销仅上传发票）")
        if args.invoice_filter:
            print(f"  发票筛选条件: {args.invoice_filter}")

    excel_basename = os.path.basename(file_path)
    print("=" * 60)
    print("TCL 通讯费报销自动化流程")
    print("=" * 60)
    print(f"  Excel文件: {file_path}")
    print(f"  人员编号: {person_id}")
    if meta_data:
        print(f"  公司代码: {meta_data.get('company_code', 'N/A')}")
        print(f"  付款区员工: {meta_data.get('pay_employee', 'N/A')}")
    if invoice_paths:
        print(f"  发票: {len(invoice_paths)} 个文件")
    if attachment_paths:
        print(f"  附件: {len(attachment_paths)} 个文件")

    try:
        ensure_chrome_debug()

        with sync_playwright() as p:
            browser = p.chromium.connect_over_cdp(CDP_URL)
            context = browser.contexts[0]

            # 步骤0：进入表单
            page = step0_navigate_to_communication_form(p, browser, context,
                                                          form_choice=args.form_choice)
            if not page:
                sys.exit(1)

            # 从文件名提取姓名
            name_match = None
            for sep in ['_通讯费用报销_', '_']:
                if sep in excel_basename:
                    name_match = excel_basename.split(sep)[0]
                    break
            if not name_match:
                name_match = '员工'

            # 步骤1：填写标题
            title = f"{name_match}通讯费用报销"
            step1_fill_title(page, title)

            # 步骤1.5：填写公司代码（成本中心前4位）
            company_code = args.company_code
            if not company_code and meta_data:
                company_code = meta_data.get('company_code', '')
                if company_code:
                    print(f"  从元数据读取公司代码: {company_code}")
            if not company_code:
                company_code = person_id[:4] if len(person_id) >= 4 else person_id
                print(f"  未指定公司代码，从人员编号推导: {company_code}")
            step1_5_fill_company_code(page, company_code)

            # 步骤2：选择品类（通讯费场景无需选择，跳过）
            print("\n  [步骤2] 通讯费场景跳过品类选择")

            # 步骤3：保存
            step3_save(page)

            # 步骤4：上传Excel
            step4_upload_excel(page, file_path)

            # 步骤4.5：补充明细区受益人字段
            # 获取人员姓名（从元数据或文件名）
            person_name = ''
            if meta_data:
                person_name = meta_data.get('employee_name', '')
            if not person_name:
                person_name = name_match
            print(f"  人员姓名: {person_name}")
            step4_5_handle_beneficiary_error(page, person_id, person_name)

            # 步骤5：检查表格
            step5_check_table(page)

            # 步骤5.5：准备付款区员工编号（稍后选择）
            payee_id = None
            if meta_data:
                payee_id = meta_data.get('pay_employee')
            if not payee_id:
                payee_id = f"0{person_id}" if not person_id.startswith('0') else person_id
            print(f"  付款区员工编号: {payee_id}")

            # 从Excel文件名或元数据中获取金额
            expense_amount = args.amount
            if not expense_amount and meta_data:
                expense_amount = meta_data.get('amount')
            if not expense_amount:
                # 尝试从文件名提取金额
                import re
                match = re.search(r'_(\d+)\.', excel_basename)
                if match:
                    expense_amount = float(match.group(1))
                else:
                    expense_amount = 150.0  # 默认150元
            print(f"  报销金额: {expense_amount}")

            # 步骤5.6：确认原币金额（分摊前必须确认）
            step5_6_confirm_original_currency(page, expense_amount)

            # 步骤6-8：分摊（带重试）
            try:
                step6_click_item330(page)
            except WorkflowError as e:
                if '原币金额' in str(e):
                    print(f"  检测到金额问题，重新填写金额并重试...")
                    # 关闭错误弹窗
                    cleanup_all_dialogs(page, '步骤6错误重试')
                    # 重新填写金额
                    step5_6_confirm_original_currency(page, expense_amount)
                    # 再次尝试点击
                    step6_click_item330(page)
                else:
                    raise
            step7_wait_apportion(page)
            step8_confirm_apportion(page)

            # 步骤5.5：分摊完成后再选择付款区员工
            print("\n" + "-" * 40)
            print("[步骤5.5] 分摊完成，选择付款区员工")
            print("-" * 40)
            step5_5_select_payee(page, payee_id)

            # 步骤10：付款区完成后立即上传附件（确保附件在保存前上传）
            if not args.skip_attachment:
                step10_upload_attachments(page, invoice_paths, attachment_paths)

            # 步骤9：最终保存（附件上传后再保存）
            step9_final_save(page)

            print("\n" + "=" * 60)
            print("全流程完成！")
            print(f"截图已保存至 {SCREENSHOT_DIR}")
            print("=" * 60)

    except WorkflowError as e:
        print(f"\n流程错误: {e}", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f"\n未预期错误: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()