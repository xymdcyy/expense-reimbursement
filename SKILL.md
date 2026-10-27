---
name: "expense-reimbursement-flow"
description: "费用报销自动化流程：生成Excel单据并自动提交FSSC系统。触发词：费用报销/报销填单/招待费/通讯费/差旅费/办公费"
---

# Expense Reimbursement Flow

## 快速路由决策树

```
用户请求 → 识别费用类型 → 路由到对应流程
                                    │
              ┌─────────────────────┴─────────────────────┐
              │                                           │
    招待/差旅/办公费用                              通讯费/手机费/电话费
              │                                           │
    ┌─────────┴─────────┐                      ┌─────────┴─────────┐
    │ 脚本目录           │                      │ 脚本目录           │
    │ scripts/           │                      │ scripts/communication/ │
    │                    │                      │                    │
    │ 单据类型           │                      │ 单据类型           │
    │ 日常费用报销单     │                      │ 个人标准费用事项报销单 │
    │                    │                      │                    │
    │ 模板文件           │                      │ 模板文件           │
    │ M43326070900QS.xlsx│                      │ 个人标准费用事项报销单-填写模板.xlsx │
    │                    │                      │                    │
    │ 附件扫描目录       │                      │ 附件扫描目录       │
    │ 附件夹/发票/       │                      │ 附件夹/通讯费发票/  │
    │ 附件夹/非发票/     │                      │ (仅发票，无非票)    │
    │                    │                      │                    │
    │ 多行支持           │                      │ 多行支持           │
    │ ✅ n人×n费用       │                      │ ❌ 单行（每人一单） │
    │                    │                      │                    │
    │ 步骤顺序           │                      │ 步骤顺序           │
    │ 5.5付款→5.6金额    │                      │ 5.6金额→6-8分摊    │
    │ →6-8分摊→10附件    │                      │ →5.5付款→10附件    │
    │ →9保存             │                      │ →9保存             │
    └────────────────────┘                      └────────────────────┘
```

## 流程对比总览

| 维度 | 通用费用（招待/差旅/办公） | 通讯费 |
|------|--------------------------|--------|
| 单据类型 | 日常费用报销单 | 个人标准费用事项报销单 (billId: 1000000009409461) |
| Excel模板 | M43326070900QS.xlsx | 个人标准费用事项报销单-填写模板.xlsx |
| fill脚本 | `scripts/fill_expense.py` | `scripts/communication/fill_expense.py` |
| automation脚本 | `scripts/full_automation.py` | `scripts/communication/full_automation.py` |
| 附件扫描 | `附件夹/发票/` + `附件夹/非发票/` | **仅** `附件夹/通讯费发票/` |
| 非票附件 | ✅ 上传 | ❌ 不上传 |
| **多行报销** | ✅ **n人×n种费用，一张单** | ❌ 单行（批量需逐个跑） |
| 费用细类 | 动态(FEE_TYPE_MAP) | 固定：手机费-个人报销\|00400001 |
| 摘要 | 部门-费用类型 | 姓名+通讯费用报销 |
| Step 1.5 | 无 | 填写公司代码（成本中心前4位） |
| Step 4.5 | 无 | 受益人容错(DimSubject字段) |
| 步骤顺序 | 付款→分摊→附件→保存 | 分摊→付款→附件→保存 |

## 项目结构

```
expense-reimbursement-flow/
├── SKILL.md / SETUP.md / web_app.py      ← 演示模式Web界面（可选）
├── scripts/
│   ├── fill_expense.py          ← 通用费用（多行支持）
│   ├── full_automation.py       ← 通用费用（多行分摊）
│   └── communication/
│       ├── fill_expense.py      ← 通讯费专属
│       └── full_automation.py   ← 通讯费专属
├── config/
│   └── selected_form.json       ← 表单选择持久化（通讯费流程自动维护）
├── data/                        ← 共享
├── templates/ + static/         ← Web界面资源
├── 附件夹/
│   ├── 通讯费发票/              ← 通讯费专属
│   ├── 发票/                    ← 通用
│   └── 非发票/
└── output/                      ← 共享（Excel + 截图 + meta.json）
```

**CRITICAL — 脚本路径唯一性**：本skill的所有脚本和命令**只在skill目录下执行**。项目中有多处同名副本（如 `d:\代码\expense-reimbursement-flow\scripts\fill_expense.py`、`d:\代码\.trae\skills\expense-reimbursement-flow\scripts\fill_expense.py`），**绝对不要读取或执行skill目录之外的脚本**。所有 `cd`、`python` 命令的目标路径必须以skill文件夹路径为根。

**附件夹自动扫描**：`full_automation.py` 启动时会自动扫描附件目录（通用取 `发票/`+`非发票/` 最新文件；通讯费只取 `通讯费发票/`，可通过 `--invoice-subdir` 覆盖）。将文件放入对应子目录即可，无需修改命令。

---

## 通用费用流程（日常费用报销单）

### 固定字段映射

| 费用类型 | 费用细类 | 摘要默认值 |
|---------|---------|-----------|
| 招待费用 | 按FEE_TYPE_MAP动态 | 部门-招待费用 |
| 差旅费用 | 按FEE_TYPE_MAP动态 | 部门-差旅费用 |
| 办公费用 | 按FEE_TYPE_MAP动态 | 部门-办公费用 |

### 步骤流程

| Step | 功能 | 说明 | 耗时参考 |
|------|------|------|---------|
| 0 | 进入表单 | 搜索"日常费用报销单"→导航（菜单竞态轮询+精确点击） | ~3s |
| 1 | 填写标题 | 部门-费用类型 | ~1s |
| 2 | 选择品类 | 从人员表读取 | ~5s |
| 3 | 初次保存 | 等待API响应 | ~3s |
| 4 | 上传Excel | 确定导入（"操作提示"弹窗兼容） | ~3s |
| 5 | 数据验证 | 检查摘要/金额/**行数vs Excel（多行）** | ~1s |
| 5.5 | 付款区选员工 | 搜索并点击付款人 | ~3s |
| 6-8 | **多行分摊** | 每行一个分摊弹窗，逐行处理（逐字段填写+验证+重试） | n×5s |
| 9 | 最终保存 | dispatchEvent点击+40s轮询+页面状态回检 | ~5-40s |
| 10 | 上传附件 | 发票+非票+五级弹窗关闭降级 | ~10s |

### 多行报销（n人×n种费用）

`--name/--type/--amount/--summary` 可重复传入，每行一组：

```powershell
uv run python scripts/fill_expense.py --name "徐一鸣" --type "招待费用" --amount 500 --name "李继达" --type "差旅费用" --amount 300
```

- 输出 `多人报销_YYYYMMDD.xlsx`（费用明细区每行一条）
- 导入后自动循环分摊每行（日志显示"多行分摊（共 N 行）"逐行"已分摊"）
- 分摊弹窗**逐字段填写+独立验证+重试3次**（Vue重渲染会导致后续字段引用失效，2026-08-13稳定性测试修复）
- **个人标准费用事项报销单不支持多行**，通讯费走 `scripts/communication/` 单行流程

### 附件上传（Step 10）

```
1. 付款区完成 → 等待loading自然消失 → 展开附件区
2. 点击 .file-wrap p + 弹窗内 file input → 打开文件选择
3. 每上传1个文件：
   - 等待loading自然消失（最多30秒）
   - 等待Vue渲染完成（3秒）
   - JavaScript点击"确定"按钮（dispatchEvent，重试5次）
   - 验证弹窗已关闭
4. 最终确认：五级降级关闭弹窗（确定→X→取消→ESC→JS移除）
```

---

## 通讯费流程（个人标准费用事项报销单）

### 固定字段映射（自动填入）

- 摘要 = 姓名 + "通讯费用报销"
- 费用细类 = 手机费-个人报销 | 00400001
- 核算科目 = 通讯费-手机费 | 6601100104
- 发票类型 = 电子发票（普票）| PTFP
- 项目 = 无 | 无
- 内部订单 = 无 | NBDDWU
- 结算方式 = 电汇
- 开户行 = 中国建设银行
- 公司代码 = **系统自动带出**（如 TCL智能科技(深圳)有限公司(0528)，2026-08-14 实测：手动覆盖会导致导入校验失败）

### 步骤流程

| Step | 功能 | 说明 | 耗时参考 |
|------|------|------|---------|
| 0 | 进入表单 | 侧边栏搜索+**表单配置持久化**（config/selected_form.json） | ~3s |
| 1 | 填写标题 | 姓名+通讯费用报销 | ~1s |
| 1.5 | 确认公司代码 | **系统自动带出，仅字段为空时兜底填写** | ~1s |
| 2 | 跳过品类 | 通讯费场景跳过 | 0s |
| 3 | 初次保存 | 等待API响应 | ~3s |
| 4 | 上传Excel | 确定导入→处理弹窗 | ~3s |
| 4.5 | 受益人容错 | 检测报错→回填DimSubject | ~5s |
| 5 | 数据验证 | 检查摘要/金额/行数 | ~1s |
| 5.6 | 确认原币金额 | 分摊前验证，为0自动重填 | ~1s |
| 6 | 点击item330 | 触发分摊弹窗（金额错误自动重试） | ~1s |
| 7 | 自动分摊 | 两阶段填充 | ~2s |
| 8 | 点击确定 | 处理默认分摊弹窗（点"否"） | ~2s |
| 5.5 | 付款区选员工 | 分摊完成后再选付款人 | ~3s |
| 10 | 上传附件 | **仅发票，无非票** | ~10s |
| 9 | 最终保存 | 附件上传后保存 | ~5-40s |

### meta.json 侧车文件

`fill_expense.py` 生成 Excel 时会同时输出 `<文件名>.meta.json`，包含 `company_code`、`employee_id/employee_name`、`pay_employee`（付款区员工编号）、`amount`。`full_automation.py` 自动读取，无需手动传参。

### 已知限制（2026-08-14 验收实测）

- **付款区只能选历史收款方**：fssc-select-tree 收款方主数据树中搜不到未付款过的员工（如李继达 00359760 无结果，徐一鸣 00660865 可搜到）。新收款人需先在 FSSC 建立收款方主数据
- **通讯费表单导入功能不可用**（importAccountBill 对所有格式失败，与我们 2026-08-12 结论一致）。流程依赖明细区模板预填行 + 页面容错（step4.5 受益人/step5.6 金额重填/step6 分摊）走通，导入弹窗为"通用错误提示"（标题含"导入成功"字样，需按条数解析判断真实结果）
- **公司代码不要手动覆盖**：系统自动带出正确值

### 表单配置持久化

首次运行自动从侧边栏搜索表单并提取 billId/deptId，保存到 `config/selected_form.json`；下次直接复用。`--reset-form` 重置、`--form-choice N` 直接指定表单。

### Step 4.5 受益人异常容错

```
Step 4 上传Excel → Step 4.5 自动执行:
  ├─ 检测 td[itemvarname="DimSubject"]（限定明细区第一个table）
  ├─ 点击字段 → fssc-select-tree 树形选择器
  ├─ 输入工号搜索 → 点击结果 → 验证填写
```

---

## 演示模式（Web界面，可选）

领导要求"展示界面"（2026-08-14）。`web_app.py` 是独立 Flask 应用，**与 skill 主流程解耦**，仅用于演示：

```powershell
uv run python web_app.py        # 启动后访问 http://127.0.0.1:5000
```

- 表单：报销人/费用类型/金额/摘要 + 快捷金额按钮
- 一键触发完整流程（生成Excel → 自动化提交），SSE实时日志流
- `/api/invoices` 查看附件夹可用发票，`/api/tasks` 任务列表，`/api/cleanup` 清理output
- 依赖 flask（已加入 requirements.txt）

**定位**：演示给领导/同事看流程效果，不是 skill 的正式交互入口。日常使用仍走 Claude 自然语言交互。

---

## 共享机制

### Loading遮罩处理

FSSC在保存/上传时出现loading遮罩。**优先等待自然消失，超时后强制移除**。

**处理时机**：
- Step 9 保存前：等待loading自然消失（10秒）+ 点击前最终清除
- Step 9 保存过程中：每3秒自动清除（轮询40秒）
- Step 10 附件上传前：等待loading自然消失（10秒）+ 每上传1个文件后等待消失

**处理策略**：
```
优先：page.wait_for_selector('.el-loading-mask', state='hidden', timeout=10000)
兜底：document.querySelectorAll('.el-loading-mask').forEach(el => el.parentElement.removeChild(el))
```

### 保存按钮点击机制（V2）

```javascript
// 使用dispatchEvent触发完整事件链
btn.dispatchEvent(new MouseEvent('mousedown', {bubbles: true}));
btn.dispatchEvent(new MouseEvent('mouseup', {bubbles: true}));
btn.dispatchEvent(new MouseEvent('click', {bubbles: true}));
```

**超时回检**：40秒超时后检查页面实际状态（保存成功文本、loading状态、disabled字段），已保存则不报错。

### 弹窗关闭五级降级策略

| Level | 方式 | 可靠性 |
|-------|------|--------|
| 1 | JavaScript点击"确定"按钮 | ✅ 首选（dispatchEvent） |
| 2 | Playwright locator点击"确定" | ⚠️ 受遮挡影响 |
| 3 | 点击"取消"/"关闭"按钮 | ⚠️ 通常无效 |
| 4 | ESC 键强制关闭 | 备用 |
| 5 | JS removeChild 兜底移除 | 最终兜底 |

### 错误处理

| 错误 | 处理 |
|------|------|
| 人员未找到 | 提示检查姓名/工号 |
| 受益人报错 | 通讯费Step 4.5自动容错 |
| 原币金额错误 | 自动重试：重新填写→重触分摊 |
| 默认分摊弹窗 | 自动点击"否" |
| 保存超时 | 回检页面状态后决定是否继续 |
| 附件导入失败 | 截图+报告 |
| loading遮罩 | **优先等待自然消失**，超时后强制移除 |
| 弹窗无法关闭 | JavaScript点击→五级降级策略 |
| 菜单未渲染 | 轮询等待20秒（日常）/精确匹配（无申请版本） |

---

## Interactive Workflow

### Phase 1: 收集信息

> 请提供：
> 1. **姓名/工号** — 报销人
> 2. **费用类型** — 招待/差旅/办公/通讯
> 3. **金额** — 报销金额
> 4. **摘要** — 可留空用默认值（如"财务部招待费用报销"）
> 5. **附件位置** — 通讯费发票放 `附件夹/通讯费发票/`，其他发票放 `附件夹/发票/`
>
> 多行场景（n人n种费用）：提供多组"姓名+费用类型+金额"。

### Phase 2: 生成Excel

```powershell
# 通用费用（单行）
uv run python scripts/fill_expense.py --name "姓名" --type "招待费用" --amount 522 --summary "财务部招待费用报销"
# 通用费用（多行，n人n种费用）
uv run python scripts/fill_expense.py --name "徐一鸣" --type "招待费用" --amount 500 --name "李继达" --type "差旅费用" --amount 300
# 通讯费
uv run python scripts/communication/fill_expense.py --name "姓名" --type "通讯费" --amount 100
```

**fill_expense.py 参数**：
| 参数 | 说明 | 适用流程 |
|------|------|---------|
| `--name` | 姓名或工号（可重复） | 两个流程 |
| `--type` | 费用类型（可重复） | 两个流程 |
| `--amount` | 报销金额（可重复） | 两个流程 |
| `--summary` | 自定义摘要（可重复） | 两个流程 |
| `--dept-code` | 预算部门编码 | 两个流程 |
| `--category` | 品类覆盖 | 仅通用流程 |
| `--channel` | 渠道覆盖 | 仅通用流程 |
| `--area` | 区域覆盖 | 仅通用流程 |

输出人员信息供确认，用户确认后进入Phase 3。

### Phase 3: 自动化提交

```powershell
# 通用费用
uv run python scripts/full_automation.py "output\{文件名}.xlsx" --person-id {工号}

# 通讯费
uv run python scripts/communication/full_automation.py "output\{文件名}.xlsx" --person-id {工号} --amount {金额}
```

**full_automation.py 参数**：
| 参数 | 说明 | 适用流程 |
|------|------|---------|
| `file_path` | Excel文件路径（位置参数） | 两个流程 |
| `--person-id` | 人员编号（付款区搜索） | 两个流程 |
| `--invoice` | 指定发票文件路径（可逗号分隔） | 两个流程 |
| `--attachment` | 指定非票附件路径 | 仅通用流程 |
| `--invoice-filter` | 按类型筛选发票（如"通讯费"） | 两个流程 |
| `--invoice-subdir` | 发票子目录（默认"通讯费发票"） | 仅通讯费 |
| `--skip-attachment` | 跳过附件上传 | 两个流程 |
| `--company-code` | 公司代码（默认从meta.json读取） | 仅通讯费 |
| `--amount` | 报销金额（原币金额回填） | 仅通讯费 |
| `--reset-form` / `--form-choice` | 表单配置重置/指定 | 仅通讯费 |

**监控里程碑**：

| Step | 通用费用日志 | 通讯费日志 |
|------|-------------|-----------|
| 0-1 | 页面已就绪 / 标题已填写 | 页面已就绪 / 标题已填写 |
| 1.5 | — | 公司代码已填写 |
| 3 | 表单已保存 | 表单已保存 |
| 4 | Excel已导入 | Excel已导入 |
| 4.5 | — | 受益人已补充 |
| 5 | 数据验证通过 | 数据验证通过 |
| 5.5 | 付款人已选择 | 付款人已选择 |
| 6-8 | 分摊已完成（多行逐行） | 分摊已完成 |
| 9 | 保存成功 | 保存成功 |
| 10 | 附件上传完成 | 附件上传完成 |

**成功**：`全流程完成！截图已保存至 final_result.png`
**失败**：报告具体步骤和错误信息

### Phase 4: 结果通知（可选）

使用飞书CLI发送报销结果通知。

---

## 注意事项

1. **多行只支持通用费用**：个人标准费用事项报销单（通讯费）单行，批量需逐个跑
2. **PowerShell编码**：用CLI参数模式，不用here-string传中文
3. **承担部门显示"已分摊"**：系统正常行为
4. **附件数量检测**：可能返回0，仅警告
5. **ChromeProfile复用**：两个流程共用登录态
6. **通讯费**：仅上传发票，无非票附件，仅扫描专属目录
7. **弹窗关闭**：JavaScript点击"确定"按钮为首选方式（dispatchEvent）
8. **首次使用**：需阅读 [SETUP.md](./SETUP.md) 完成环境配置
9. **Loading处理**：优先等待自然消失（最多30秒），超时后强制移除
10. **办公费用（00020006）导入已知问题**：费用细类"办公费-其他"导入后为空（单行同样失败，既有问题），建议改用其他办公费用细类
11. **演示模式**：web_app.py 仅用于展示，非正式交互入口
