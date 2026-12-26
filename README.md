# 金蝶云星空收入及采购循环提取 SOP（Kingdee K/3 Cloud AR & AP Extraction SOP）

一套面向 **IPO 财务核查、审计穿行测试与尽调底稿调取** 的《金蝶云星空收入及采购循环数据与单证提取 SOP》，以及配套的可直接运行的 **WebAPI 只读客户端**（`tools/kingdee_client.py`）。

它不依赖逐张手工点单据或逐张 `View` 拼字段，而是把实战验证过的**批查 + 链路追踪 + 核销去重 + 附件分片下载**流程封装成一行可调用的流水线，覆盖：

- **收入循环**：CRM 销售合同 → 销售订单 → 销售出库 → 应收单（标准/转销）→ 收款核销记录 → 收款单与红字/对冲应收 → 发票与记账凭证支路 → 多来源附件原件。
- **采购循环**：采购申请 / 委外申请 / 上游分销订单 → 采购订单 → 收料单（可选）→ 采购入库 → 应付单 → 付款核销记录 → 付款单 / 付款申请 / 负数应付对冲 → 多来源附件原件。

> 本仓库由真实项目 SOP **深度脱敏与通用化**后开源：不含任何特定企业的名称、内网地址、账套 ID、人员姓名、真实单据编号、客户/供应商名称、交易金额或账号密码/Cookie。原始脱敏前所需的登录配置改为本地私有配置与环境变量读取。

---

## 1. 仓库内容

```text
kingdee-revenue-procurement-sop/
├─ docs/
│  └─ kingdee-ar-ap-sop.md               # 完整 SOP：链路图、字段表、流水线调用、勾稽口径、20+ 踩坑指南
├─ tools/
│  ├─ kingdee_client.py                  # 纯标准库只读客户端（多账号会话池 + trace_ar_batch / trace_ap_batch）
│  └─ kingdee_accounts.example.json      # 示例配置模板（密码支持 ${环境变量} 引用，无真实凭据）
├─ .gitignore                            # 自动屏蔽真实账号配置、Cookie 会话缓存、下载缓存
├─ README.md
└─ LICENSE                               # MIT License
```

### 核心 SOP 看点

- **安全三条底线**：默认非顶人登录（遇 `LoginConflictError` 必须人工确认后才可踢人）、默认只读查询不碰写接口、默认不自动切换 WiFi（防止打断正常办公网络）。
- **单号验真防错列**：本地收入成本表“应收单号”列常混入销售订单号、日期或 `'总账录入'`，先去金蝶 `AR_receivable` 批实验真并核对审核状态、期初标志与单据类型，再进入链路抓取。
- **字段元数据清洗**：内置 `clean_field_keys` 自动按目标账套元数据修正字段大小写（解决 `FDOCUMENTSTATUS` 全大写被静默剔除导致状态为空的坑）；`query_dicts` 直接返回 `dict` 避免手工错位。
- **核销勾稽去伪存真**：销售核销双向两行去重、区分现金收款单与红字对冲应收；采购合并付款按“应付单号 + 订单号 + 本次核销额”归属，强调“已核销 ≠ 已银行付款”。
- **跨客户数据串号防护**：专门处理 ERP 中 `FBillNo=' '` 空白占位单 + SQL Server 忽略尾部空格导致的误匹配风险（入参 `.strip()` 清洗 + Python 侧二次白名单校验）。
- **发票与凭证实务结论**：`IV_SALESIC` 查不到不等于未开票（数电票 PDF 常直接挂在出库附件），给出规范核查表述；凭证定位避免纯数字 `like` 跨期误查。
- **面向 AI Agent 的输出优化**：流水线自动生成紧凑摘要 CSV（每样本一行），Agent 优先读 CSV、按需按单号局部提取 JSON，避免把几百 KB 附件明细 JSON 一次塞进上下文。

---

## 2. 快速上手

### 2.1 准备运行环境

`tools/kingdee_client.py` **只使用 Python 标准库**，安装 Python 3 即可运行，无需安装第三方包。

### 2.2 配置连接与账号（不要提交到 Git）

方式一：本地配置文件（支持 `${环境变量}` 密码引用）

```bash
cp tools/kingdee_accounts.example.json tools/kingdee_accounts.json
```

编辑 `tools/kingdee_accounts.json`：

- 填入你的金蝶 `base_url`（形如 `http://<服务器>:<端口>/k3cloud/`）和 `acct_id`（账套 ID）。
- `accounts` 下的键名就是后续调用的“账号键名”。默认示例提供 `ar_default`（收入/应收）和 `ap_default`（采购/应付），可按需改或合并为一个账号。
- 将密码设为 `${KINGDEE_AR_PASSWORD}` 形式后，在运行前设置同名系统环境变量（这样 JSON 文件里不出现明文密码）；也可填入本地明文密码——该文件已被 `.gitignore` 忽略，但请勿外发。

方式二：纯环境变量（无需配置文件，使用账号键名 `default`）

```powershell
# PowerShell 示例（macOS/Linux 用 export 设置同名变量）
$env:KINGDEE_BASE_URL = "http://<你的金蝶服务器>/k3cloud/"
$env:KINGDEE_ACCT_ID = "<你的账套ID>"
$env:KINGDEE_USERNAME = "<只读查询账号>"
$env:KINGDEE_PASSWORD = "<密码>"
```

### 2.3 三步跑通提取

```powershell
# 1. 检查网络端口与 WLAN 状态（默认不自动切 WiFi）
python tools/kingdee_client.py wifi

# 2. 查看目标账套真实附件字段（强烈建议接入新账套先做这步，替换 SOP 中的示例二开字段名）
python tools/kingdee_client.py ar_default fields AR_receivable --grep 附件

# 3. 抓应收全链路（默认加 --no-download 先看链路与摘要，确认后再去掉下载原件）
python tools/kingdee_client.py trace ar_default "./output/ar" <应收单号1> <应收单号2> --no-download

# 4. 抓采购全链路
python tools/kingdee_client.py trace-ap ap_default "./output/ap" <采购入库单号1> <采购入库单号2> --no-download
```

Python 代码中直接调用：

```python
import sys
sys.path.insert(0, "tools")
from kingdee_client import get_account_client

cli = get_account_client("ar_default")  # 或按你配置文件里 accounts 的实际键名
res = cli.trace_ar_batch(["<应收单号>"], out_dir="./output/ar", download=False)
print(len(res), res[0]["found_in_ar"], res[0]["wo_status"])
```

---

## 3. 二开字段可移植性说明（重要）

不同企业使用金蝶云星空时的**标准表单与标准字段基本一致**，但附件挂载位置和自定义文本字段往往是**实施商二次开发字段**（本工具流水线里保留了 `F_ora_*`、`F_RDDX_*`、`F_PUB_Attachments` 作为示例字段名）。

- 客户端在组装 `ExecuteBillQuery` 前会调用 `clean_field_keys` 查询目标表单元数据：目标账套不存在的示例二开字段会被自动剔除，不会导致查询报错；但如果你的账套附件挂在别的字段标识下，这部分附件就需要把字段名补进流水线查询列表才能抓到。
- 推荐先用 `fields <FormId> --grep 附件`（或元数据 `name` 含“附件”且不含“附件数”的字段）找出本企业真实的附件字段，然后在 `kingdee_client.py` 的 `trace_ar_batch` / `trace_ap_batch` 对应 `*_KEYS` 字段列表中替换或补充。
- 客户端同时提供 `list_attachments` / `BOS_Attachment` 标准附件面板补查作为兜底（采购流水线已内置 `include_standard_attachments=True` 选项）。

---

## 4. CLI 子命令一览

| 子命令 | 用途 | 备注 |
| --- | --- | --- |
| `wifi` | 检测金蝶 TCP 端口与当前 WLAN 状态 | 只有显式配置 `auto_switch_wifi=true` 才可能切 WiFi |
| `login` | 非顶人登录并缓存独立会话 Cookie | 加 `--fresh` 强制重新登录（仍非顶人） |
| `query` | `ExecuteBillQuery` 列表查询 | 支持 `--filter`、`--order`、`--limit`、`--all`（分页上限 5 万行） |
| `fields` | 查询表单元数据字段列表 | 支持 `--grep` 按关键字过滤，如 `--grep 附件` |
| `view` | `View` 查询单据详情 | 通过 `--id` 或 `--number` 定位 |
| `attachments` | 列出单据附件信息 | 返回 `file_id` / 文件名等 |
| `download` | 下载附件原件到本地 | 自动处理分片 Base64 拼接 |
| `trace` | 应收单全链路抓取 | 默认下载附件，加 `--no-download` 只出链路及清单 |
| `trace-ap` | 采购入库全链路抓取 | 支持 `--no-download`、`--no-standard-attachments` |

运行 `python tools/kingdee_client.py <子命令> --help` 查看完整参数。

---

## 5. 安全、保密与免责声明

1. **保护生产账套**：请优先使用专门开设的只读账号，并确认权限符合最小必要原则。默认非顶人登录；是否允许在特定情况下强制登录（`allow_kick=True`）应由企业 IT/财务负责人决定。
2. **保密纪律**：收入、采购、客户、供应商、发票与合同信息均属于企业敏感经营数据，部分还涉及未公开的 IPO 项目底稿。**严禁**把 `kingdee_accounts.json`、`kingdee_sessions/`、下载的合同/发票原件或包含客户名称的明细 JSON 上传到公开仓库、公共网盘或未经授权的外部云服务。对账套截图和底稿对外展示前请再次脱敏。
3. **本地数据隔离**：本工具默认在工作目录下生成输出和会话缓存，请妥善保管，任务结束后按项目保密制度归档或清理。
4. **专业判断责任**：SOP 提供的是系统取数、链路追踪和勾稽核对方法，不替代会计师/保荐机构的专业核查意见。对“未检索到附件”“未检索到发票关联”等结果，请结合企业实际业务流程（如是否线下保管、是否走其他模块）审慎表述。

---

## 6. 许可证

本项目采用 [MIT License](LICENSE) 开源，可自由用于内部工作流改造与二次开发（请遵守原企业保密及软件使用规范）。
