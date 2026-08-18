// ========== 状态管理 ==========
let currentTaskId = null;
let eventSource = null;
let isRunning = false;

// ========== 初始化 ==========
document.addEventListener('DOMContentLoaded', () => {
    checkChromeStatus();
    refreshInvoices();
    loadFormDefaults();
});

// 从URL参数加载默认值
function loadFormDefaults() {
    const params = new URLSearchParams(window.location.search);
    if (params.get('name')) document.getElementById('name').value = params.get('name');
    if (params.get('type')) document.getElementById('type').value = params.get('type');
    if (params.get('amount')) document.getElementById('amount').value = params.get('amount');
}

// ========== Chrome状态检测 ==========
async function checkChromeStatus() {
    const badge = document.getElementById('chromeStatus');
    try {
        const resp = await fetch('/api/invoices');
        if (resp.ok) {
            badge.textContent = 'Chrome: 已连接 ✅';
            badge.className = 'status-badge online';
        } else {
            throw new Error('API不可用');
        }
    } catch (e) {
        badge.textContent = 'Chrome: 未连接 ❌';
        badge.className = 'status-badge offline';
    }
    setTimeout(checkChromeStatus, 10000);
}

// ========== 发票列表 ==========
async function refreshInvoices() {
    const container = document.getElementById('invoiceList');
    try {
        const resp = await fetch('/api/invoices');
        const data = await resp.json();
        
        let html = '';
        let hasAny = false;
        
        for (const [category, files] of Object.entries(data)) {
            if (files.length > 0) {
                hasAny = true;
                html += `<div style="margin-bottom: 10px;"><strong>${category}</strong> (${files.length}个文件)</div>`;
                for (const file of files) {
                    html += `<div class="invoice-item">${file}</div>`;
                }
            }
        }
        
        if (!hasAny) {
            html = '<div class="invoice-empty">暂无发票文件</div>';
        }
        
        container.innerHTML = html;
    } catch (e) {
        container.innerHTML = '<div class="invoice-empty">加载失败</div>';
    }
}

// ========== 快捷填充 ==========
function quickFill(name, type, amount) {
    if (isRunning) {
        addLog('[系统] 请等待当前任务完成', 'error');
        return;
    }
    document.getElementById('name').value = name;
    document.getElementById('type').value = type;
    document.getElementById('amount').value = amount;
    document.getElementById('summary').value = '';
    addLog(`[系统] 已填充: ${name} ${type} ¥${amount}`, 'system');
}

// ========== 日志管理 ==========
function addLog(text, type = '') {
    const container = document.getElementById('logContainer');
    const placeholder = container.querySelector('.log-placeholder');
    if (placeholder) placeholder.remove();
    
    // 根据内容自动识别类型
    let cls = 'log-line';
    if (!type) {
        if (text.includes('[系统]') || text.includes('[阶段]')) type = 'system';
        else if (text.includes('✅') || text.includes('成功')) type = 'success';
        else if (text.includes('❌') || text.includes('失败') || text.includes('错误')) type = 'error';
        else if (text.includes('[Step') || text.includes('step')) type = 'step';
        else if (text.includes('[阶段]')) type = 'phase';
    }
    
    if (type) cls += ' ' + type;
    
    const div = document.createElement('div');
    div.className = cls;
    div.textContent = text;
    container.appendChild(div);
    container.scrollTop = container.scrollHeight;
}

function clearLog() {
    const container = document.getElementById('logContainer');
    container.innerHTML = '<div class="log-placeholder">等待操作...</div>';
    document.getElementById('progressFill').style.width = '0%';
    document.getElementById('taskStatus').textContent = '就绪';
    document.getElementById('taskStatus').className = 'task-status';
}

// ========== 进度管理 ==========
function updateProgress(text) {
    const fill = document.getElementById('progressFill');
    const status = document.getElementById('taskStatus');
    
    if (text.includes('Phase 1') || text.includes('生成Excel')) {
        fill.style.width = '20%';
        status.textContent = '生成Excel...';
    } else if (text.includes('Phase 2') || text.includes('自动化提交')) {
        fill.style.width = '50%';
        status.textContent = '提交FSSC...';
    } else if (text.includes('上传附件')) {
        fill.style.width = '75%';
        status.textContent = '上传附件...';
    } else if (text.includes('全流程完成') || text.includes('流程完成')) {
        fill.style.width = '100%';
        status.textContent = '已完成 ✅';
        status.className = 'task-status completed';
    } else if (text.includes('失败') || text.includes('❌ 执行失败')) {
        status.textContent = '失败 ❌';
        status.className = 'task-status failed';
    }
}

// ========== 表单提交 ==========
document.getElementById('reimburseForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    
    if (isRunning) {
        addLog('[系统] 当前有任务正在运行，请等待完成', 'error');
        return;
    }
    
    const name = document.getElementById('name').value.trim();
    const type = document.getElementById('type').value;
    const amount = parseFloat(document.getElementById('amount').value);
    const summary = document.getElementById('summary').value.trim();
    
    if (!name) {
        addLog('[系统] 请输入报销人姓名', 'error');
        return;
    }
    if (isNaN(amount) || amount <= 0) {
        addLog('[系统] 请输入有效金额', 'error');
        return;
    }
    
    // 更新UI状态
    isRunning = true;
    const btn = document.getElementById('submitBtn');
    btn.disabled = true;
    btn.classList.add('running');
    btn.querySelector('.btn-text').textContent = '执行中...';
    btn.querySelector('.btn-icon').textContent = '⏳';
    document.getElementById('taskStatus').textContent = '运行中...';
    document.getElementById('taskStatus').className = 'task-status running';
    
    clearLog();
    addLog(`[系统] 🚀 开始报销流程`, 'system');
    addLog(`[系统] 报销人: ${name}`, 'system');
    addLog(`[系统] 费用类型: ${type}`, 'system');
    addLog(`[系统] 金额: ¥${amount.toFixed(2)}`, 'system');
    addLog('', '');
    
    try {
        const resp = await fetch('/api/start', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ name, type, amount, summary })
        });
        
        const data = await resp.json();
        
        if (data.error) {
            addLog(`[系统] ❌ ${data.error}`, 'error');
            resetUI();
            return;
        }
        
        currentTaskId = data.task_id;
        addLog(`[系统] 任务ID: ${currentTaskId}`, 'system');
        addLog('', '');
        
        // 连接SSE日志流
        connectSSE(currentTaskId);
        
    } catch (e) {
        addLog(`[系统] ❌ 启动失败: ${e.message}`, 'error');
        resetUI();
    }
});

// ========== SSE日志流 ==========
function connectSSE(taskId) {
    if (eventSource) {
        eventSource.close();
    }
    
    eventSource = new EventSource(`/api/stream/${taskId}`);
    
    eventSource.onmessage = (event) => {
        try {
            const data = JSON.parse(event.data);
            
            if (data.type === 'log') {
                addLog(data.text);
                updateProgress(data.text);
            } else if (data.type === 'done') {
                addLog(`[系统] 任务状态: ${data.status}`, data.status === 'completed' ? 'success' : 'error');
                if (data.status === 'completed') {
                    document.getElementById('progressFill').style.width = '100%';
                    document.getElementById('taskStatus').textContent = '已完成 ✅';
                    document.getElementById('taskStatus').className = 'task-status completed';
                } else {
                    document.getElementById('taskStatus').textContent = '失败 ❌';
                    document.getElementById('taskStatus').className = 'task-status failed';
                }
                resetUI();
                eventSource.close();
                eventSource = null;
            } else if (data.type === 'heartbeat') {
                // 心跳，不做处理
            }
        } catch (e) {
            // 忽略解析错误
        }
    };
    
    eventSource.onerror = () => {
        addLog('[系统] ⚠️ 日志流连接断开', 'error');
        resetUI();
        eventSource.close();
        eventSource = null;
    };
}

// ========== UI重置 ==========
function resetUI() {
    isRunning = false;
    const btn = document.getElementById('submitBtn');
    btn.disabled = false;
    btn.classList.remove('running');
    btn.querySelector('.btn-text').textContent = '开始报销';
    btn.querySelector('.btn-icon').textContent = '▶';
    
    const status = document.getElementById('taskStatus');
    if (status.textContent === '运行中...') {
        status.textContent = '已停止';
        status.className = 'task-status';
    }
}

// ========== 键盘快捷键 ==========
document.addEventListener('keydown', (e) => {
    // Ctrl+Enter 提交
    if (e.ctrlKey && e.key === 'Enter') {
        document.getElementById('reimburseForm').dispatchEvent(new Event('submit'));
    }
});