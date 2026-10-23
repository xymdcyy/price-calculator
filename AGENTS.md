# AGENTS.md — 项目上下文（维护者 / AI agent 必读）

> 本文件是给接手维护的开发者或 AI agent 看的项目上下文。**改代码前先读完全文**，
> 特别是「踩坑记录」一节——本项目的多数"诡异 bug"都源于这些已知机制。

---

## 一、项目定位

TCL 国补业务 **区域法人价格测算** 桌面应用：输入 4 个文件，输出 33 个法人的
智屏/空调逐型号毛利率与调整系数。替代原始手工 Excel 表
（`区域法人价格测算/1-区域法人价格测算7.21预测.XLSX`，14 sheets 的手工工作簿）。

**核心资产**：计算口径与手工表完全一致（已验证），任何人不得随意改动计算公式。

## 二、技术栈

- **界面**：pywebview 6.2.1（WinForms 宿主 + WebView2/Chromium 内核）+ 原生 HTML/CSS/JS
- **业务**：Python 3.10（uv 管理，`pyproject.toml` 锁依赖），pandas / openpyxl
- **打包**：PyInstaller onefile（`法人价格测算.spec`），产出 `dist/法人价格测算.exe`
- **对话框**：ctypes 直接调 Win32 `GetOpenFileNameW/GetSaveFileNameW`（`dialog.py`），**不**用 pywebview 的 create_file_dialog

## 三、模块结构与数据流

```
web/ (前端)  ──js_api 桥接──▶  main.py (Api 类)
                                  │
                                  ▼
                              controller.py (状态)
                                  │ 调用
                                  ▼
                    engine/calc.py   ← 计算核心（纯 pandas）
                    engine/params.py ← 参数读写
                    engine/writer.py ← 导出 Excel
                    dialog.py        ← 文件对话框
```

**数据流**：
```
4 个输入文件（SAP明细/智屏净供价/空调净供价/法人参数）
  → engine.calc.compute() → detail_df（逐型号明细）+ summary_df（汇总）
  → 前端渲染看板 / writer.export_excel() 导出 7-sheet Excel
```

**计算口径**（与手工表一致，勿改）：
```
净供价成本 = 净供价(含税) ÷ 1.13 × 数量          [智屏取净供价表 F列，空调取 C列]
目标成本   = 销售收入 × (1 − 目标毛利率)
调整系数   = (目标成本 − 净供价成本) ÷ 净供价成本
账面毛利率 = (销售收入 − 净供价成本) ÷ 销售收入
非智屏空调 = SAP 中 名称=法人名称 且 内部渠道="非智屏空调" 的毛利/收入合计
```

## 四、关键机制与踩坑记录（重要！）

### 1. pywebview 注入竞态（本项目最大的坑）
pywebview 6.2.1 的 js_api 桥接注入是**独立线程 + evaluate_js 异步执行**的，
与页面脚本竞争——**exe 冷启动时注入晚到，页面脚本先执行会拿到 `window.pywebview = undefined`**，
导致整个 app.js 崩溃、所有按钮无反应（症状：诊断条红色 + 点击无任何反馈）。

**已修的防护**（不要删）：
- `web/app.js`：**不在模块加载时抓取 api**，`safeApi()` 每次调用实时取
  `window.pywebview.api[name]`；启动时 `waitForBridge()` 轮询等待注入（最多 8 秒）
- `web/diagnose.js`：延迟 2.5s 显示桥接状态诊断条（绿色 OK / 红色 FAILED+原因）

### 2. pywebview 的 create_file_dialog 不可用
- edgechromium 后端：**没有实现该方法**（AttributeError）
- winforms 后端：对线程敏感、实测行为不稳定
→ 所以有 `dialog.py`（ctypes Win32 原生对话框）。**新功能需要弹窗时用 dialog.py，不要用 pywebview 的**。

### 3. dialog.py 的 ctypes 陷阱
- `OPENFILENAMEW.lpstrFile` 字段类型必须用 `ctypes.POINTER(ctypes.c_wchar)`，
  直接赋 `create_unicode_buffer`（数组可隐式转指针）
- 若声明为 `LPWSTR` 并赋 c_wchar_p：ctypes 会把指针**转成 str（指针丢失）**，
  对话框无法写回路径（已踩过）
- 过滤器字符串必须**双 null 结尾**（`'描述\0*.xlsx\0\0'`）

### 4. js_api 线程模型
js_api 方法在 **pywebview 本地 HTTP server 的请求线程**执行（非 UI 线程、非主线程）。
阻塞操作（弹窗、长计算）会占住该线程，期间其他 js_api 调用排队——正常现象。

### 5. js_api 公有属性会被 pywebview 递归枚举（桥接 FAILED 第二来源）
pywebview 生成 JS API 时会**递归遍历 js_api 的所有公有属性**（下划线开头跳过，
见 `webview/util.py` 的 `get_functions`）。若 `Api` 挂了公有对象属性会踩坑：
曾用 `self.ctrl` → `Controller.params_df` 是 pandas DataFrame，`.T` 每次返回
新对象、`id()` 去重失效 → 无限递归 RecursionError（日志可见
`Error while processing ctrl.params_df.T.T.T...`）→ `_createApi` 被阻塞 →
`window.pywebview.api` 恒为空 → 诊断条红 + 按钮全无反应。

**规则**：`Api` 类的非方法成员一律下划线开头（`_ctrl`/`_window`），且不要往
Api 上挂 DataFrame 或深层嵌套对象。症状与第 1 条竞态相似——先查
`app.log` 有无 `T.T.T` 递归错误，再判断是不是本条。

### 6. 持久化位置
`controller.py` 的 `DATA_DIR = ~\.tcl_price_calc\`（**用户目录**）。
**不要**用 `__file__` 推导——PyInstaller onefile 解压目录是临时的，写那里退出即丢。

### 7. 计算边界（设计决策，勿"修复"）
| 场景 | 行为 | 原因 |
|------|------|------|
| 物料编码为空的 SAP 行 | groupby dropna 丢弃 | 与手工表一致（人工列表无空编码），异常数据应上游修正 |
| 净供价表查不到的物料 | 行级留空；若整产品线全缺 → 汇总毛利率留空（**不显示 0% 或 100%**） | 全 NaN 时 sum=0 会伪造 100% 毛利率（已修过） |
| 数量=0 但收入≠0 的行（退货/调整） | **保留**并计入聚合 | 手工表 SUM 行为如此；行级调整系数留空（手工表显示 #DIV/0!） |
| 目标毛利率为空的法人 | 明细不输出该产品线，汇总对应列留空 | 与手工表"不调整"法人一致 |
| 86A1 沈阳 | 汇总表调整系数固定 0.3（参数表覆盖列） | 业务约定；明细表仍是计算值 |
| 参数变更后 | `self.result = None`（旧结果失效） | 防止导出新旧混用（已修过） |

### 8. 诊断手段
- **日志**：`~\.tcl_price_calc\app.log`（main.py `setup_logging()` 记录后端类型、
  js_api 调用、异常）。exe 无控制台，排查问题先看这个文件
- **诊断条**：页面底部绿/红小字（桥接状态）
- **WebView2 CDP 调试**（不需要重打包）：
  ```powershell
  $env:WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS="--remote-debugging-port=9223"
  .\dist\法人价格测算.exe
  # 然后可用 Playwright connect_over_cdp('http://127.0.0.1:9223') 检查页面状态
  ```

## 五、验证方法

改动计算/导出逻辑后，与原始手工表对比验证（`示例数据\` 即为从手工表拆出的输入）：

1. 用 `engine.calc.compute()` 计算（输入 = 示例数据 4 文件）
2. 对比原始手工表（data_only 读缓存值）：
   - 4 个法人（76B3/86B1/86A1/86A2）明细 sheet 的 **N2/K2/N152/K152**（账面毛利率/调整系数）
   - 汇总表 **L/M/N 列**（非智屏空调毛利/收入/毛利率）
   - 明细 sheet **逐行全列**（数量/收入/目标成本/净供价/调整系数/账面毛利/毛利率）
     ——注意：#DIV/0! 或空值与应用 None/NaN **语义等价**（两边都"无有效值"）
3. 容差 1e-6

验证已固化为 golden 回归测试：`tests/test_golden.py` 对比 `tests/golden.json` 快照
（v1.0.0 输出，口径已与手工表逐格验证；1194 行明细 + 33 法人汇总，容差 1e-6，
None/NaN 语义等价）。`uv run pytest` 约 10 秒完成全量回归。
**有意变更计算口径时**：改完 calc.py 后运行 `uv run python -m tests.gen_golden`
重建快照，并人工核对 golden.json 的 diff 是否与预期一致。

## 六、常见修改任务

| 任务 | 改哪里 |
|------|--------|
| 改计算口径/公式 | `engine/calc.py`（改后必须按第五节验证） |
| 加输出列 | `engine/calc.py` 的 DETAIL_COLUMNS/SUMMARY_COLUMNS + `web/app.js` 渲染 + `engine/writer.py` |
| 加输入文件类型 | `controller.py` 的 FILE_KINDS + main.py 的对话框 + calc.compute 参数 |
| 改界面样式 | `web/style.css`（TCL 品牌：主色 #E4002B，无阴影无渐变） |
| 加界面功能 | `web/app.js` + `main.py` 的 Api 类（新增方法自动暴露为 js_api） |
| 改打包配置 | `法人价格测算.spec`（datas 含 web/；pythonnet 由 hook 自动收集，勿删） |
| 改持久化格式 | `controller.py`（settings.json/params.json）+ `engine/params.py` |

## 七、命令速查

```powershell
uv run python main.py                                        # 开发运行
uv run python -m PyInstaller 法人价格测算.spec --clean --noconfirm   # 打包
uv run python -c "import dialog; print('ok')"                # 冒烟
uv run pytest -q                                             # golden 回归（约 10s）
uv run python -m tests.gen_golden                            # 重建 golden 快照（仅改口径时）
```

依赖管理一律用 uv（`uv add/remove/sync`），**禁止 pip**（项目约定）。
