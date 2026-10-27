# Setup Guide

首次使用本技能前请按以下步骤完成环境配置。已配置过可跳过。

---

## 1. Python 环境

工作区统一由 uv 管理（Python 3.12，`D:\代码\.venv`）。本技能**不需要**单独建 venv，依赖已在工作区 `pyproject.toml` 中。

### 1.1 快速检测

```powershell
$env:Path = "C:\Users\yiming7.xu\.local\bin;$env:Path"
uv --version
uv run python -c "import msoffcrypto, pandas, openpyxl, playwright; print('env OK')"
```

### 1.2 安装/更新依赖

```powershell
# 在工作区根目录 D:\代码 执行；缺包用 uv add，不要用 pip
uv sync
uv run python -m playwright install chromium   # 浏览器二进制（跨项目共用）
```

> 本机裸 `python` 不在 PATH，任何 `python xxx.py` 都会失败，统一用 `uv run python xxx.py`。

## 2. Chrome 浏览器

脚本自动启动Chrome（带调试端口9222，复用用户Profile登录态）。

**启动机制**：
1. 检查端口9222是否就绪 → 就绪则直接连接
2. 未就绪 → 优雅关闭Chrome → 用用户Profile重新启动
3. 自动检测用户最后使用的Profile

**手动启动（自动失败时）**：

```powershell
taskkill /IM chrome.exe
Start-Sleep -Seconds 5

Start-Process "C:\Program Files\Google\Chrome\Application\chrome.exe" -ArgumentList `
  "--remote-debugging-port=9222",
  "--user-data-dir=$env:LOCALAPPDATA\Google\Chrome\User Data",
  "--profile-directory=Default",
  "--no-first-run",
  "--no-default-browser-check",
  "--disable-session-crashed-bubble",
  "--noerrdialogs"
```

## 3. FSSC 登录

首次使用需在Chrome中手动登录：
1. 脚本会自动打开 `https://fsscsys.tcl.com`
2. 在Chrome中手动登录系统
3. 登录成功后重新运行脚本

## 4. 数据文件

`data/` 目录下需要的文件：

| 文件 | 说明 | 适用流程 |
|------|------|---------|
| `EXPORT_YYYYMM.xlsx` | 加密人员主数据（密码=年月） | 两个流程共用 |
| `M43326070900QS.xlsx` | 通用费用模板 | 仅通用流程 |
| `个人标准费用事项报销单-填写模板.xlsx` | 通讯费模板 | 仅通讯费流程 |

**更换月份**: 将新的 `EXPORT_YYYYMM.xlsx` 放入 `data/` 目录，删除旧文件。

## 5. 飞书CLI配置（可选）

如需将报销结果推送到飞书通知：

```powershell
lark-cli config init
lark-cli auth login --recommend
```
