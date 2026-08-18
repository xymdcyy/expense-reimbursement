"""
费用报销交互平台 - Flask后端
"""
import os
import sys
import json
import time
import uuid
import queue
import threading
import subprocess
import signal
from flask import Flask, request, jsonify, Response, render_template, stream_with_context

app = Flask(__name__)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SCRIPTS_DIR = os.path.join(BASE_DIR, 'scripts')
VENV_PYTHON = os.path.join(BASE_DIR, '..', '..', '..', '.venv', 'Scripts', 'python.exe')

# 任务队列管理
tasks = {}

# 2026-08-14 review H5：任务全局串行化锁（Chrome/CDP端口/output目录均为共享资源，并发会互杀）
_task_lock = threading.Lock()
# 任务超时看门狗：超过该秒数的任务将被强制终止（防止 input() 阻塞等卡死）
TASK_TIMEOUT = 600
# 当前正在运行的子进程（串行化后最多一个，供看门狗终止）
_current_process = None
_current_task_id = None

def get_python():
    if os.path.exists(VENV_PYTHON):
        return VENV_PYTHON
    # 回退：web_app 自身由 uv run 启动时，sys.executable 就是带依赖的解释器
    exe = sys.executable
    if exe and os.path.basename(exe).lower().startswith('python'):
        return exe
    return 'python'


def run_script_with_logging(script_path, args, log_queue, task_id, capture_output=False):
    """运行脚本并捕获输出到日志队列
    如果 capture_output=True，会返回 (success, extracted_output)
    """
    cmd = [get_python(), script_path] + args
    
    log_queue.put(f"[系统] 执行: {' '.join(cmd)}\n")
    
    captured_output = []
    
    global _current_process, _current_task_id
    try:
        process = subprocess.Popen(
            cmd,
            cwd=BASE_DIR,
            stdin=subprocess.DEVNULL,  # review H3：否则子进程 input() 阻塞时挂死任务
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding='utf-8',
            errors='replace',
            bufsize=1,
            creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == 'win32' else 0
        )
        _current_process = process
        _current_task_id = task_id

        for line in iter(process.stdout.readline, ''):
            if line:
                if capture_output:
                    captured_output.append(line)
                log_queue.put(line)

        process.wait()
        if process.returncode is None:
            process.terminate()
            try:
                process.wait(timeout=5)
            except Exception:
                process.kill()
        
        if process.returncode == 0:
            log_queue.put("[系统] ✅ 执行成功\n")
        else:
            log_queue.put(f"[系统] ❌ 执行失败 (exit code: {process.returncode})\n")
        
        if capture_output:
            return (process.returncode == 0, ''.join(captured_output))
        return process.returncode == 0
    
    except Exception as e:
        log_queue.put(f"[系统] ❌ 异常: {str(e)}\n")
        if capture_output:
            return (False, '')
        return False
    finally:
        _current_process = None
        _current_task_id = None


def run_fill_expense(params, log_queue, task_id):
    """运行Excel生成脚本"""
    script_path = os.path.join(SCRIPTS_DIR, 'communication', 'fill_expense.py')
    if params.get('type') not in ('通讯费', '手机费', '电话费'):
        script_path = os.path.join(SCRIPTS_DIR, 'fill_expense.py')
    
    args = [
        '--name', params['name'],
        '--type', params['type'],
        '--amount', str(params['amount'])
    ]
    if params.get('summary'):
        args.extend(['--summary', params['summary']])
    if params.get('dept_code'):
        args.extend(['--dept-code', params['dept_code']])
    
    return run_script_with_logging(script_path, args, log_queue, task_id, capture_output=False)


def run_automation(file_path, params, log_queue, task_id):
    """运行自动化提交脚本"""
    is_comm = params.get('type') in ('通讯费', '手机费', '电话费')
    script_path = os.path.join(SCRIPTS_DIR, 'communication' if is_comm else '', 'full_automation.py')
    
    # 注意: subprocess传list不需要额外加引号
    args = [file_path, '--person-id', params.get('person_id', params['name'])]
    if is_comm:
        args.extend(['--amount', str(params['amount'])])
    
    return run_script_with_logging(script_path, args, log_queue, task_id)


def background_task(task_id, params, log_queue):
    """后台执行完整流程"""
    # review H5：串行化——Chrome/CDP端口/output目录均为共享资源，并发任务会互杀
    acquired = _task_lock.acquire(timeout=5)
    if not acquired:
        log_queue.put("[系统] ❌ 已有任务在运行，请等待其完成后再提交新任务\n")
        tasks[task_id]['status'] = 'failed'
        log_queue.put(None)
        return
    try:
        return _background_task_inner(task_id, params, log_queue)
    finally:
        _task_lock.release()


def _background_task_inner(task_id, params, log_queue):
    """后台执行完整流程（受 _task_lock 保护）"""
    try:
        # Phase 1: 生成Excel
        log_queue.put("[阶段] 📋 Phase 1: 生成Excel\n")
        log_queue.put("━" * 40 + "\n")
        
        # 以capture_output模式运行，可以获取脚本输出中的文件路径
        script_path = os.path.join(SCRIPTS_DIR, 'communication', 'fill_expense.py')
        if params.get('type') not in ('通讯费', '手机费', '电话费'):
            script_path = os.path.join(SCRIPTS_DIR, 'fill_expense.py')
        
        args = [
            '--name', params['name'],
            '--type', params['type'],
            '--amount', str(params['amount'])
        ]
        if params.get('summary'):
            args.extend(['--summary', params['summary']])
        if params.get('dept_code'):
            args.extend(['--dept-code', params['dept_code']])
        
        log_queue.put(f"[系统] 执行: {get_python()} {script_path} {' '.join(args)}\n")
        
        success, output = run_script_with_logging(script_path, args, log_queue, task_id, capture_output=True)
        
        if not success:
            log_queue.put("\n[系统] ❌ Excel生成失败，流程终止\n")
            tasks[task_id]['status'] = 'failed'
            return
        
        log_queue.put("\n" + "━" * 40 + "\n")
        log_queue.put("[阶段] ✅ Excel生成完成\n")
        
        # 从脚本输出中提取文件路径
        output_path = None
        person_id = None
        for line in output.split('\n'):
            if '单据已生成' in line:
                # 提取冒号/：后的路径
                for sep in '：:':
                    if sep in line:
                        output_path = line.split(sep, 1)[1].strip()
                        break
            elif line.startswith('人员编号') and not person_id:
                for sep in '：:':
                    if sep in line:
                        person_id = line.split(sep, 1)[1].strip()
                        break
        
        # 如果没找到，搜索output目录（2026-08-14 review H2：必须校验本次请求的姓名+日期，
        # 禁止拿"最新文件"兜底——可能提交错误单据到FSSC）
        if not output_path or not os.path.exists(output_path):
            log_queue.put(f"[系统] 尝试从output目录查找本次生成的Excel文件（校验姓名+日期）...\n")
            output_dir = os.path.join(BASE_DIR, 'output')
            if not os.path.exists(output_dir):
                os.makedirs(output_dir, exist_ok=True)

            from datetime import datetime
            today = datetime.now().strftime('%Y%m%d')
            name = str(params.get('name', '')).strip()
            matched = None
            for f in os.listdir(output_dir):
                if not f.endswith('.xlsx') or f.startswith('~'):
                    continue
                # 文件名须包含本次姓名 + 今天的日期（如 徐一鸣_招待费用_20260814.xlsx）
                if name and name in f and today in f:
                    matched = os.path.join(output_dir, f)
                    break

            if matched:
                output_path = matched
                log_queue.put(f"[系统] 找到匹配Excel文件: {os.path.basename(matched)}\n")
            else:
                log_queue.put(f"[系统] ❌ 未找到与本次请求匹配的Excel文件（姓名='{name}'，日期={today}），流程终止\n")
                tasks[task_id]['status'] = 'failed'
                return
        else:
            log_queue.put(f"[系统] 📄 使用Excel文件: {os.path.basename(output_path)}\n")
        
        # Phase 2: 自动化提交
        log_queue.put("\n" + "━" * 40 + "\n")
        log_queue.put("[阶段] 🤖 Phase 2: FSSC自动化提交\n")
        log_queue.put("━" * 40 + "\n")
        
        # 检查文件是否存在
        if not os.path.exists(output_path):
            log_queue.put(f"[系统] ❌ Excel文件不存在: {output_path}\n")
            tasks[task_id]['status'] = 'failed'
            return

        # 用解析到的工号覆盖姓名（付款区搜索/受益人回填需要工号）
        if person_id:
            params['person_id'] = person_id
            log_queue.put(f"[系统] 👤 人员编号: {person_id}\n")

        success = run_automation(output_path, params, log_queue, task_id)
        
        if success:
            log_queue.put("\n" + "━" * 40 + "\n")
            log_queue.put("[系统] 🎉 全流程完成！\n")
            tasks[task_id]['status'] = 'completed'
        else:
            tasks[task_id]['status'] = 'failed'
    
    except Exception as e:
        log_queue.put(f"[系统] ❌ 流程异常: {str(e)}\n")
        tasks[task_id]['status'] = 'failed'
    
    finally:
        log_queue.put(None)  # 结束信号


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/api/invoices')
def list_invoices():
    """列出可用的发票文件"""
    invoice_dirs = {
        '通讯费发票': os.path.join(BASE_DIR, '附件夹', '通讯费发票'),
        '发票': os.path.join(BASE_DIR, '附件夹', '发票'),
        '非发票': os.path.join(BASE_DIR, '附件夹', '非发票'),
    }
    
    result = {}
    for label, path in invoice_dirs.items():
        if os.path.exists(path):
            files = [f for f in os.listdir(path) if os.path.isfile(os.path.join(path, f))]
            result[label] = files
        else:
            result[label] = []
    
    return jsonify(result)


@app.route('/api/start', methods=['POST'])
def start_reimbursement():
    """启动报销流程"""
    data = request.json
    
    # 验证参数
    required = ['name', 'type', 'amount']
    for field in required:
        if field not in data:
            return jsonify({'error': f'缺少必填字段: {field}'}), 400
    
    if not data.get('name') or not data.get('type'):
        return jsonify({'error': '姓名和费用类型不能为空'}), 400
    
    try:
        amount = float(data.get('amount', 0))
        if amount <= 0:
            return jsonify({'error': '金额必须大于0'}), 400
    except ValueError:
        return jsonify({'error': '金额格式错误'}), 400

    # review H5：并发任务直接拒绝（Chrome/CDP/output 为共享资源，一次只跑一个）
    running = [t for t in tasks.values() if t.get('status') == 'running']
    if running:
        return jsonify({'error': f'已有任务在运行（{running[0]["id"]}），请等待完成后再提交'}), 409

    # 创建任务（review H5：uuid 避免秒级碰撞覆盖 tasks 字典）
    task_id = f"task_{uuid.uuid4().hex[:8]}"
    log_queue = queue.Queue()

    tasks[task_id] = {
        'id': task_id,
        'status': 'running',
        'params': data,
        'log_queue': log_queue,
        'start_time': time.strftime('%H:%M:%S'),
        'created_ts': time.time()
    }

    # 启动后台线程（内部持 _task_lock 串行执行；review H5：Chrome/output 为共享资源）
    thread = threading.Thread(target=background_task, args=(task_id, data, log_queue), daemon=True)
    thread.start()

    return jsonify({'task_id': task_id})


@app.route('/api/stream/<task_id>')
def stream_logs(task_id):
    """SSE日志流"""
    task = tasks.get(task_id)
    if not task:
        return jsonify({'error': '任务不存在'}), 404
    
    def generate():
        log_queue = task['log_queue']
        while True:
            try:
                line = log_queue.get(timeout=1)
                if line is None:
                    yield f"data: {json.dumps({'type': 'done', 'status': task['status']})}\n\n"
                    break
                yield f"data: {json.dumps({'type': 'log', 'text': line})}\n\n"
            except queue.Empty:
                # 发送心跳
                yield f"data: {json.dumps({'type': 'heartbeat', 'status': task['status']})}\n\n"
    
    return Response(
        stream_with_context(generate()),
        mimetype='text/event-stream',
        headers={
            'Cache-Control': 'no-cache',
            'Connection': 'keep-alive',
            'X-Accel-Buffering': 'no',
        }
    )


@app.route('/api/tasks')
def list_tasks():
    """列出最近的任务"""
    recent = {}
    for tid, t in list(tasks.items())[-10:]:
        recent[tid] = {
            'id': tid,
            'status': t['status'],
            'params': t['params'],
            'start_time': t['start_time']
        }
    return jsonify(recent)


@app.route('/api/cleanup', methods=['POST'])
def cleanup_output():
    """清理output目录中的Excel文件"""
    output_dir = os.path.join(BASE_DIR, 'output')
    count = 0
    for f in os.listdir(output_dir):
        if f.endswith('.xlsx') and not f.startswith('~'):
            try:
                os.remove(os.path.join(output_dir, f))
                count += 1
            except:
                pass
    return jsonify({'cleaned': count})


def watchdog_loop():
    """任务超时看门狗：超过 TASK_TIMEOUT 的任务强制终止（review H3：防 input() 阻塞卡死）"""
    while True:
        time.sleep(10)
        try:
            now = time.time()
            for tid, t in list(tasks.items()):
                if t.get('status') != 'running':
                    continue
                created = t.get('created_ts', now)
                if now - created > TASK_TIMEOUT:
                    log_queue = t.get('log_queue')
                    log_queue.put(f"[系统] ⏰ 任务超过 {TASK_TIMEOUT}s 未完成，强制终止\n")
                    # 终止当前子进程（串行化下即本任务的进程）
                    proc = _current_process
                    if proc and proc.poll() is None:
                        try:
                            proc.terminate()
                        except Exception:
                            pass
                    t['status'] = 'failed'
                    log_queue.put(None)  # 结束 SSE
        except Exception:
            pass


if __name__ == '__main__':
    print(f"启动费用报销交互平台...")
    print(f"Python: {get_python()}")
    print(f"工作目录: {BASE_DIR}")
    print(f"访问地址: http://127.0.0.1:5000")
    # 启动看门狗线程
    threading.Thread(target=watchdog_loop, daemon=True).start()
    app.run(host='127.0.0.1', port=5000, debug=False, threaded=True)