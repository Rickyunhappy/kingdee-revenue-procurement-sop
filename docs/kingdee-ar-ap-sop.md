# 金蝶云星空收入及采购循环数据与单证提取 SOP（通用版）

> **适用对象**：投行、审计、IPO 财务核查人员，以及需要通过金蝶云星空（Kingdee K/3 Cloud）WebAPI 做收入/采购循环单据穿透、核销勾稽、附件原件调取的 AI Agent。
> **配套客户端**：`tools/kingdee_client.py`（纯 Python 标准库实现，内置 `trace_ar_batch` 应收全链路、`trace_ap_batch` 采购全链路流水线与多账号会话池）。
> **版本说明**：本 SOP 由真实项目实战流程去标识化整理而成。文中所有 FormId、标准字段和接口参数包装方式均为通用金蝶云星空机制；带 `F_ora_*`、`F_RDDX_*`、`F_PUB_*` 的字段属于**示例企业的二次开发附件字段**，接入其他账套前须按第 1.5 节方法核对替换。全文不含任何特定企业的真实单号、客户供应商名称、交易金额、账号密码或内网地址。

---

## 1. 安全铁律与运行环境（违反任何一条都可能造成生产事故或合规风险）

### 1.1 绝不默认顶人下线

- 默认登录调用金蝶 `ValidateUser`（不带踢人参数），不使用带 `isKickOff=True` 的强制登录。
- 每个账号的会话 Cookie 独立缓存在本地 `kingdee_sessions/<账号>.json`，优先复用缓存会话，通常不会与网页端已登录会话冲突。
- 若登录返回“他人在线 / 重复登录 / 许可占用”等提示，客户端会抛出 `LoginConflictError`。**必须先向用户说明情况并获得明确同意后**，才能调用 `cli.login(allow_kick=True)`。严禁为了省事自动重试顶人。

### 1.2 只读核查，严禁默认调用写接口

- 允许的只读接口：`ExecuteBillQuery`（列表批查）、`View`（单据详情）、`QueryBusinessInfo`（元数据字段查询）、`AR_MatchRecord` / `AP_MatchRecord`（核销记录查询）、`AttachmentDownLoad`（附件分片下载）等。
- **严禁调用 `Save` / `Submit` / `Audit` / `Delete` / `UnAudit` 等新增、修改、审核或删除接口**，除非用户针对具体操作单独明确授权。
- 核查原则是**在源系统只读、在本地落盘产出**：不要为“整理目录”去改动金蝶里的单据或附件。

### 1.3 网络连通性与 WiFi 策略

- 金蝶 WebAPI 服务地址通常为 `http(s)://<服务器地址>:<端口>/k3cloud/`。部分企业内网服务仅在公司内网 WiFi 下可达。
- 连不上时先检查目标端口 TCP 可达性（运行 `python tools/kingdee_client.py wifi` 查看诊断结果）。
- **通用版客户端默认不自动切换 WiFi**（`network.auto_switch_wifi=false`），避免打断用户正在进行的会议或其他网络连接。只有用户在本地私有配置中显式设置 `network.auto_switch_wifi=true` 并填写 `primary_ssid`，且检测到金蝶端口不可达时，客户端才会尝试切回指定 WiFi（仅支持 Windows `netsh`，非 Windows 系统自动跳过切换）。
- 若准备切换到备用 WiFi 不属于已配置的默认规则，先询问用户。

### 1.4 凭据、密码与会话缓存保护

- 本地配置文件为 `tools/kingdee_accounts.json`（从 `kingdee_accounts.example.json` 复制生成），**明文密码和 Cookie 会话文件均不得提交 Git、上传网盘或粘贴到对话/外部服务**。
- 推荐在配置文件中使用 `${环境变量名}` 引用密码（客户端加载时会自动展开为环境变量值），避免密码明文落盘；也可用纯环境变量方式（`KINGDEE_BASE_URL`、`KINGDEE_ACCT_ID`、`KINGDEE_USERNAME`、`KINGDEE_PASSWORD`）完全免配置文件运行。
- 仓库 `.gitignore` 已默认屏蔽 `kingdee_accounts.json`、`kingdee_sessions/` 与 `_ar_view_cache/`。

### 1.5 Python 环境、元数据与二开字段核对

- **`kingdee_client.py` 本身仅用 Python 标准库**，任意 Python 3 均可直接运行，无需 `pip install`。
- 若需要同时读取本地 DuckDB 收入成本明细表辅助选样或勾稽，注意 DuckDB 存储版本兼容性：版本较旧的内置 Python 读取高版本库可能报 `version number 999`，应使用安装有匹配 `duckdb` 版本的环境运行该部分脚本。
- **接入新账套第一步是查元数据，不要盲猜字段标识**：

  ```powershell
  python tools/kingdee_client.py <账号键名> fields AR_receivable --grep 附件
  ```

  该命令调用 `QueryBusinessInfo` 返回字段标识 `key`、中文名 `name` 和物理表名，可快速找到本账套真实的附件字段。客户端内置流水线里的示例二开附件字段若目标账套不存在，会被 `clean_field_keys` 自动从查询列表中剔除（不会导致查询报错，但该字段内容也就不会返回）；要抓全附件，建议先跑 `list_fields` 确认真实二开字段名。

---

## 2. 提取前准备：候选单号验真与分层抽样原则

很多项目的起点是一张导出的收入成本明细表或采购明细表，再把表里的单号拿去金蝶穿透。**直接拿表里的“应收单号列”去查金蝶，往往是第一大坑。**

### 2.1 本地明细表单号列的常见错位与清洗规则

在从本地 Excel / DuckDB 明细表提取单号时，常见以下数据质量问题：

- **列复用/错列**：标为“应收单单号”的列里实际存的是销售订单号（常以订单前缀出现），或混入数字、客户简称、送货日期、Albaran 号等其他单号；旁边“来源单据号”或“销售订单编号”列也可能错位存了单号或数字编码。
- **非单据文本**：混有 `'总账录入'`、`'/'`、纯空格、空字符串，或 Excel 手工备注。
- **一号多行跨主体复用**：同一单号在表中关联到多个销售主体，选样时不剔除会造成样本归属与金蝶结算组织不一致。
- **类型名称口径不同**：本地明细表里的单据类型标签（如“销售应收单”）与金蝶 `FBillTypeID.FName`（如“标准应收单”“转销应收单”“费用应收单”）命名口径可能不一致，**以金蝶返回的单据类型名称为准**。

**标准处理流程**：

1. 对候选列值统一 `.strip()`，去重，剔除空白、`'/'`、`'None'`、`'总账录入'` 等非单据值。
2. 每批取 **80～100 个**候选号，在金蝶 `AR_receivable` 中按 `FBillNo in (...)` 批查验证，并顺带查询：
   - `FDocumentStatus`（单据状态，已审核通常为 `'C'`）
   - `FISINIT`（是否期初单据）
   - `FBillTypeID.FName`（单据类型，区分标准应收、转销应收、费用应收、退货折让等）
   - `FSETTLEORGID.FName`（结算组织）与 `FALLAMOUNTFOR`（原币价税合计）
3. 只把**金蝶真实存在且经核验状态符合核查目的**的单号放入正式抓取清单；本地有、金蝶查不到的号单独列成“待企业解释清单”（可能是历史迁移单、纯总账凭证号或订单号误填）。

### 2.2 日常抽样的分层原则（实务建议）

不需要复杂的数学选样模型，日常 IPO / 审计穿行核查按“**覆盖主要业务形态 + 覆盖特殊链路形态**”做分层抽样即可：

**收入端建议覆盖的层次**：

- 内外销、不同结算主体、主要业务模式（按企业实际分类，如买断/寄售/经销等）。
- 单据类型：标准应收单为主，兼顾转销应收单（无出库源单）、费用应收单或红字应收单（视项目是否存在）。
- 收款核销状态：`A` 未核销、`B` 部分核销、`C` 已全额核销三种都要有代表性样本。
- 链路与附件形态：一应收对应多出库/多订单、单出库多行分录、非现金红字/折让对冲核销、附件丰富与附件较少的样本。
- 纯总账手工录入（无业务链路单据）的行**单独归类**走总账凭证核查，不要混进业务单据链路追踪样本。

**采购端建议覆盖的层次**：标准采购（带采购申请）、委外采购（上游为委外申请）、有/无收料单过渡、一入库拆多张应付或多入库合并一张应付、合并预付款核销、正/负应付对冲核销、部分付款核销。

---

## 3. 收入（应收）循环全链路提取 SOP

### 3.1 业务链路与金蝶 FormId 对照

```text
CRM_Contract (销售合同；主键 FID，单据号字段 FBillNo)
      ▲ 关联路径：SAL_SaleOrder.FContractId (= CRM_Contract.FID，注意 CRM 主键叫 FID 不是 FContractId)
SAL_SaleOrder (销售订单，FBillNo；应收分录行级 FORDERNUMBER 记录订单号)
      ▲
SAL_OUTSTOCK (销售出库单，主键 FID，单号 FBillNo)  ←—— 链路附件的主要载体（多挂在外销/物流类附件字段）
      │ 下推：应收 View 的 FEntityDetail_Link.SBillId 存出库单头 FID（按 SBillId 去重得到出库头）
AR_receivable (应收单：标准/转销/费用/红字，主键 FID)
      │ 源单类型 FSOURCETYPE：通常为 'SAL_OUTSTOCK'；若为 'AR_receivable'（转销或应收互冲）则无出库单
      │
      └─→ AR_MatchRecord (核销分摊记录，注意：该表无 FDocumentStatus，生效状态看 FIsActivation)
                └─→ 核销对手单号分两类，必须同时去两张表批查核实：
                     ├─ AR_RECEIVEBILL (收款单)：现金/银行收款
                     └─ AR_receivable (应收单表中的红字、折让、转销对冲单)：金额常为负数，并非收款单

补充核查支路：
  IV_SALESIC  (销售增值税专用发票；部分企业开票模块表单不同或数电票未挂接此处，见第 5.6 节)
  GL_VOUCHER  (记账凭证；主键 FVOUCHERID，单号字段 FBillNo 或 FVOUCHERGROUPNO)
```

### 3.2 关键表单与字段速查表

> 下表分录字段在 `ExecuteBillQuery` 中写**裸字段标识**（如 `FORDERNUMBER`），不要加实体前缀。

| 对象 / FormId | 核心标准字段（`FieldKeys`） | 说明与易错点 |
| --- | --- | --- |
| `AR_receivable` | `FBillNo,FID,FDATE,FDocumentStatus,FCURRENCYID.FName,FCUSTOMERID.FName,FWRITTENOFFSTATUS,FOPENSTATUS,FSourceBillNo,FORDERNUMBER,FSOURCETYPE,FPriceQty,FStockQty,FTaxPrice,FALLAMOUNTFOR_D,FNoTaxAmountFor_D,FMATERIALID.FNumber,FSETTLEORGID.FName` | `FWRITTENOFFSTATUS`：A未核销 / B部分核销 / C已核销；`FOPENSTATUS`：开票核销状态；`FALLAMOUNTFOR_D`：分录原币价税合计；可追加本账套应收附件字段 |
| `AR_receivable` View 链接 | `View` 返回分录实体下的 `FEntityDetail_Link[].SBillId`、`STableName` | 出库下推时 `SBillId` 是出库**单头 FID**，按 `SBillId` 去重得到出库单列表 |
| `SAL_OUTSTOCK` | `FID,FBillNo,FDate,FDocumentStatus,FCarriageNO,FNote` + 出库附件字段 | **注意：部分账套该表查询币别字段写 `FCurrencyID` 会被清洗/报错**，币别从应收或出库详情核对；出库附件是物流单、签收凭证、报关单、提单等的主要来源 |
| `SAL_SaleOrder` | `FID,FBillNo,FDate,FDocumentStatus,FContractId` + 合同编号文本字段 + 订单附件字段 | `FContractId` 是 CRM 合同内码（未关联时为 `0`），部分企业另有文本型合同编号字段；订单附件新旧字段可能并存，需合并 |
| `CRM_Contract` | `FID,FBillNo,FDate,FDocumentStatus` + 合同附件字段 | **主键是 `FID`**；CRM 单据号与企业外部合同编号文本通常不是同一个值，不要拿外部合同号去精确匹配 `CRM_Contract.FBillNo`（详见踩坑 8） |
| `AR_MatchRecord` | `FVERIFYSEQ,FVERIFYDATE,FIsActivation,FSOURCETYPE,FSRCBILLNO,FSRCBILLID,FTargetBillNO,FTargetBillID,FCURWRITTENOFFAMOUNTFOR,FPLANAMOUNTFOR,FCURRENCYID.FName` | 无 `FDocumentStatus`；生效看 `FIsActivation`；双向成对存两行必须去重（见踩坑 14） |
| `AR_RECEIVEBILL` | `FID,FBillNo,FDATE,FREALRECAMOUNTFOR,FDOCUMENTSTATUS,FWRITTENOFFSTATUS` + 收款附件字段 | 注意日期、单据状态为**全大写** `FDATE` / `FDOCUMENTSTATUS`；收款单模块附件有时较少，银行回单可能挂在出库附件里 |
| `IV_SALESIC` | `FBillNo,FDATE,FDOCUMENTSTATUS,FCUSTOMERID.FName,FSRCBILLTYPEID,FSRCBILLNO,FSALESORDERNO,FINVOICENO,FIVNUMBER,FAFTERTOTALTAXFOR` | 日期/状态同样全大写；`FINVOICENO` 常带前导空格；数电发票号码还可能存在 `FIVNUMBER` 字段 |
| `GL_VOUCHER` | `FVOUCHERID,FBillNo,FDate,FPeriod,FEXPLANATION,FAccountID.FNumber,FDebit,FCredit` | 没有 `FVoucherNo` 字段，用 `FBillNo` 或 `FVOUCHERGROUPNO`；凭证附件数是计数字段，原件查 `BOS_Attachment` |
| `BOS_Attachment` | `FFileId,FAttachmentName,FAttachmentSize,FInterID,FBillType,FBillNo` | 标准附件面板（表名以 `BOS_` 开头，不是 `BAS_`）；过滤条件用法见踩坑 12 |

### 3.3 一键流水线调用（内置在 `kingdee_client.py`，不要临时重拼长脚本）

抓应收单全链路的高效方式是**批查 + 缓存 View 取 Link 内码**，而不是逐张单据 `View` 拼字段：
应收 `ExecuteBillQuery` 批查 → 缓存 View 取出库 `SBillId` → 出库/订单/CRM 合同批查 → 核销记录批查去重 → 对手单号同时批查收款单和应收单 → 二开附件 JSON 直接批查 → 分片下载附件。

**方式一：Python 类方法（推荐）**

```python
import sys
sys.path.insert(0, "tools")  # 按脚本实际运行目录调整，指向 kingdee_client.py 所在目录
from kingdee_client import get_account_client, LoginConflictError

cli = get_account_client("ar_default")   # 读取 tools/kingdee_accounts.json；默认非顶人登录

ar_list = ["<应收单号1>", "<应收单号2>"]

# 轻量模式：只抓链路、核销、合同/发票查询结果与附件清单，不下载原件（适合先核对结构）
res = cli.trace_ar_batch(ar_list, out_dir="./output/ar_check", download=False)

# 完整模式：同时下载全部链路附件原件到 out_dir/<应收单号>/ 下
res = cli.trace_ar_batch(ar_list, out_dir="./output/ar_check", download=True)

# 转销单或非出库源单的二次穿透：直接追上游原应收单
for r in res:
    if r["upstream_ar_nos"]:
        upstream = cli.trace_ar_batch(r["upstream_ar_nos"], out_dir="./output/ar_upstream", download=True)
```

也可使用模块级快捷函数：

```python
from kingdee_client import trace_ar_batch
res = trace_ar_batch(ar_list, account_key="ar_default", out_dir="./output/ar_check", download=True)
```

**方式二：命令行调用**

```powershell
$KD = "tools\kingdee_client.py"
# 抓全链路并下载附件
python $KD trace ar_default "./output/ar_check" <应收单号1> <应收单号2>
# 只抓链路与附件清单、不下载原件
python $KD trace ar_default "./output/ar_check" <应收单号1> <应收单号2> --no-download
```

### 3.4 返回结果、落盘文件与“上下文保护”规则

**每个应收样本返回 dict 的关键字段**：

| 字段 | 含义 |
| --- | --- |
| `ar_no` / `found_in_ar` / `ar_fid` | 应收单号 / 是否在金蝶查到 / 应收单内码 FID |
| `bill_status` / `wo_status` / `open_status` | 单据审核状态 / 收款核销状态（A/B/C）/ 开票核销状态 |
| `currency` / `customer` / `ar_date` / `entry_count` / `qty_sum` / `ar_amt_sum` | 币别 / 客户 / 日期 / 分录行数 / 数量合计 / 原币价税合计合计 |
| `src_types` / `outstock_nos` / `order_nos` | 源单类型列表 / 去重出库单号列表 / 分录 `FORDERNUMBER` 非空去重订单号列表 |
| `upstream_ar_nos` / `upstream_ar_info` | 非出库源单（如转销应收）的上游原应收单号及金额/客户摘要 |
| `crm_contract_nos` | 通过订单 `FContractId` 关联到的 CRM 合同单号 |
| `wo_alloc_sum_active` / `allocations` | 生效核销分摊绝对值合计 / 去重后的核销分摊明细（日期、对手单号、金额） |
| `receipts` / `offset_ar_bills` / `unmatched_partners` | 现金收款单列表 / 红字或转销等对冲应收单列表 / 两张表都没查到的对手单号（需人工核查） |
| `iv_invoices` | 在 `IV_SALESIC` 查到的专用发票列表（可能为空，为空不等于未开票，见第 5.6 节） |
| `attachment_count` / `attachments` | 按 `file_id` 去重后的附件列表，每项含 `file_id`、`file_name`、`field`、`source` |
| `download_ok` / `download_fail` | `download=True` 时的附件下载成功与失败计数 |

**输出文件与 AI 阅读纪律（防止撑爆上下文）**：

- 指定 `out_dir` 后，目录下会生成：
  - `trace_summary.csv`：每个样本一行（约十余至 17 个核心核查字段，单行约 0.1 KB）。**AI Agent 优先只读这个 CSV 做核对与汇总。**
  - `trace_result.json`：完整明细（含全部附件列表、核销分摊和合同信息，几十上百个样本可达数百 KB）。**不要整文件读入对话上下文**；需要单一样本细节时用代码按 `ar_no` 过滤后只提取所需字段。
  - `<应收单号>/` 子目录：按单号分文件夹保存下载附件。文件夹名只由单号决定，后续只跑其中几个样本也不会造成编号错位。
  - `_ar_view_cache/`：本地 `View` 结果缓存，重复跑同一批单号时直接读缓存提速；如源单已更新或需强制刷新，可清理该缓存目录。
- 金蝶有、本地清单写错或没查到的单号，看顶层 `missing_ar_nos` 汇总。

### 3.5 附件来源规律与分拣、OCR 衔接

**典型附件分布规律（具体企业会有差异，但方向高度稳定）**：

1. **销售出库单是业务单证附件的主产地**：物流单、签收/验收凭证、报关单、海运提单 B/L、商业发票 CI、装箱单 PL、运费/保费单据，以及部分企业直接上传的数电发票 PDF，常集中挂在外销/物流相关附件字段中。
2. **订单与 CRM 合同附件是双签合同的主产地**：正式双签销售合同、销售确认书（SC）、客户进仓单等多挂在订单附件或合同附件里。同一份双签合同可能被重复上传到多张订单或出库单上——下载后按**文件内容 MD5** 再合并去重一次，底稿更清晰。
3. **收款单模块里不一定有银行回单**：收款单本身附件数可能很少或为 0，而银行电子回单/水单 PDF 被财务人员顺手传在出库或订单附件里。**不要因为“收款单无附件”就直接认定缺少回款凭证**，先在已下载链路附件中检索并 OCR 核对银行回单字样（回单、水单、电子回单、借方/贷方、汇款人）。
4. **混合挂载很常见**：同一附件字段里可能混进物流公司的运费发票、供应商开给企业的费用发票，或国内段物流发票。**不能只看文件名含“发票”就归为本产品销售收入发票**，必须 OCR 或目视核对购销方名称与税号。

按文件名关键词做第一轮粗分（关键词互有重叠，只做初筛）：

| 目标单证 | 常见文件名关键词（不区分大小写） | 常见出处与复核重点 |
| --- | --- | --- |
| 正式销售合同（双签） | `合同`、`contract`、`双签`、`SC-` | 订单附件、出库附件、CRM 合同附件；注意同名文件重复挂载 |
| 报关单 / 报关委托书 | `报关单`、`报关委托`、`报关` | 出库物流类附件字段 |
| 提单 B/L / 海运单 | `Bill Of Lading`、`B/L`、`BL-`、`HBL`、`提单` | 出库物流类附件字段 |
| 商业发票 CI / 装箱单 PL | `CI-`、`INVOICE`、`PL-` | 外销商业发票不等于国内增值税专用发票，注意区分 |
| 国内增值税发票（数电票） | `dzfp`、`发票pdf`、`发票` | 常直接在附件字段；文件名数字串与 `IV_SALESIC` 号码互核，并核对购销方抬头 |
| 签收单 / 验收报告 | `签收`、`验收`、`签收凭证` | 出库签收类附件字段 |
| 物流运单 / 面单 / 进仓单 | `物流面单`、`运单`、`进仓`、`提货` | 出库物流/送货附件字段 |
| 银行回单 / 水单 | `回单`、`水单`、`电子回单`、`汇款`（也可能文件名无特征） | 常混在出库或订单附件里，建议结合 OCR 全文识别 |

扫描件或 PDF 建议**在本地离线做 OCR**（如本地 RapidOCR / PaddleOCR 或企业批准的本地工具），提取文本后只把核对后的结构化结果交给模型分析；未公开项目底稿未经客户授权不要上传云端 OCR 服务。

---

## 4. 采购（应付）循环全链路提取 SOP

### 4.1 采购链路与金蝶 FormId 对照

采购循环推荐以 **采购入库单 `STK_InStock.FBillNo`** 为统一入口（它连接实物流转与上游订单/收料、下游应付，单据边界清晰）。已封装为 `cli.trace_ap_batch()`，链路批查无需逐张 `View`（入库和应付分录上的源单号、订单号足以批查关联）。

```text
PUR_Requisition（采购申请） 或 SUB_SUBREQORDER（委外申请） 或 SAL_SaleOrder（分销上游销售订单）
       ▲ PUR_PurchaseOrder.FSrcBillTypeId + FSrcBillNo（必须按源单类型分别路由，不能全塞去查采购申请）
PUR_PurchaseOrder（采购订单；正确 FormId 是 PUR_PurchaseOrder，不是物理表名里的 PUR_POOrder）
       ▲ STK_InStock.FPOOrderNo；若经收料过渡：STK_InStock.FSRCBILLTYPEID='PUR_ReceiveBill' + FSRCBillNo
PUR_ReceiveBill（收料单，可有可没有，按源单类型判断是否需要查）
       ▲
STK_InStock（采购入库单：全链路抓取入口；一张入库可拆分对应多张应付）
       ▲ AP_PAYABLE.FSourceBillNo = STK_InStock.FBillNo（分录源单号批查，防止漏掉“一入多应付”）
AP_PAYABLE（应付单：一张应付也可能合并多张入库或多个订单）
       ▲ AP_MatchRecord.FSRCBILLNO / FTargetBillNO
       ├─ AP_PAYBILL（现金/银行付款单；可继续沿 FSOURCETYPE='CN_PAYAPPLY' + FSRCBILLNO 反查付款申请）
       ├─ AP_PAYABLE（负数应付 / 红字对冲单）
       └─ 其他非现金核销对手（如费用/折让/互冲类单号，单独归入 other_writeoff_nos）

CN_PAYAPPLY（付款申请单）：从付款单源单反查；预付款等业务可能没有付款申请，属于正常现象。
```

### 4.2 采购关键表单与字段速查表

| FormId | 关键标准字段 | 用途与注意点 |
| --- | --- | --- |
| `STK_InStock` | `FID,FBillNo,FDate,FDocumentStatus,FSupplierId.FName,FBillTypeID.FName,FAllAmount,FRealQty,FPOOrderNo,FSRCBILLTYPEID,FSRCBillNo` | 采购链路入口；表上应付单号辅助字段只能作旁证，正式追应付用 `AP_PAYABLE` 分录 `FSourceBillNo` 批查 |
| `PUR_PurchaseOrder` | `FID,FBillNo,FDate,FDocumentStatus,FBillTypeID.FName,FSupplierId.FName,FSrcBillTypeId,FSrcBillNo,FAllAmount` | 采购合同、商业发票/装箱单、运单常挂在订单附件；同一订单头多行分录会重复返回附件，需按 FID+file_id 去重 |
| `PUR_Requisition` | `FID,FBillNo,FApplicationDate,FDocumentStatus` + 申请附件字段 | 标准采购申请；不能拿委外申请单号来查这张表 |
| `SUB_SUBREQORDER` | `FID,FBillNo,FDATE,FDocumentStatus` | 委外上游申请；注意日期字段是全大写 `FDATE` |
| `PUR_ReceiveBill` | `FID,FBillNo,FDate,FDocumentStatus,FOrderBillNo,FSrcFormId,FSrcBillNo` | 只有当入库 `FSRCBILLTYPEID='PUR_ReceiveBill'` 时才补查收料单，不必对所有样本强行查收料 |
| `AP_PAYABLE` | `FID,FBillNo,FDATE,FDOCUMENTSTATUS,FALLAMOUNTFOR,FALLAMOUNTFOR_D,FNOTWRITTENOFFAMOUNTFOR,FWRITTENOFFSTATUS,FSourceBillNo,FORDERNUMBER` + 应付附件字段 | 采购发票 PDF 常直接挂在应付单附件上；日期与单据状态字段为全大写 `FDATE`/`FDOCUMENTSTATUS` |
| `AP_MatchRecord` | `FVERIFYSEQ,FVERIFYDATE,FSRCBILLNO,FTargetBillNO,FCURWRITTENOFFAMOUNTFOR,FBILLNUMBER` | **没有 `FIsActivation` 字段**，不要套用销售 `AR_MatchRecord` 的过滤写法；`FBILLNUMBER` 存放的是采购订单号，是归属合并核销的关键 |
| `AP_PAYBILL` | `FID,FBillNo,FDATE,FDOCUMENTSTATUS,FPAYAMOUNTFOR,FSRCBILLNO,FSOURCETYPE` + 付款附件字段 | 付款单头金额可能覆盖多张应付，**不能直接拿单头金额与本入库样本勾稽** |
| `CN_PAYAPPLY` | `FBillNo,FDATE,FDOCUMENTSTATUS,FAPPLYAMOUNTFOR_H,FSRCBILLNO,FSOURCETYPE` | 付款申请；由付款单源单反查，不用手工猜申请单号 |

### 4.3 一键流水线调用

**Python 调用**：

```python
import sys
sys.path.insert(0, "tools")
from kingdee_client import get_account_client, trace_ap_batch

cli = get_account_client("ap_default")  # 对应本地配置 accounts.ap_default
stock_nos = ["<采购入库单号1>", "<采购入库单号2>"]

# 完整模式：抓链路 + 查标准附件面板补充 + 下载附件原件
res = cli.trace_ap_batch(stock_nos, out_dir="./output/ap_check", download=True)

# 模块级轻量调用：只列链路与二开附件清单、不下载原件、不补查标准附件面板
res_light = trace_ap_batch(
    ["<采购入库单号1>"], account_key="ap_default", out_dir="./output/ap_light",
    download=False, include_standard_attachments=False,
)
```

**CLI 调用**：

```powershell
$KD = "tools\kingdee_client.py"
python $KD trace-ap ap_default "./output/ap_check" <采购入库单号1> <采购入库单号2>
# 只抓链路及附件清单：加 --no-download；不补查标准附件面板：加 --no-standard-attachments
```

**输出与阅读纪律**：

- `ap_trace_summary.csv`：每个入库样本一行（约 20 个核查字段）。**AI 优先只读这个 CSV**，几行样本通常只有 1 KB 左右。
- `ap_trace_result.json`：申请、订单、收料、应付、核销、付款和附件完整明细。查单个样本时按 `stock_no` 过滤后局部提取。
- `<入库单号>/` 子目录：存放下载原件。同一批次内遇到重复 `file_id`，客户端直接复用已下载文件复制，不重复请求服务器。
- 顶层汇总字段：`missing_stock_nos`（未在入库表查到的输入单号）、`elapsed_s`（耗时）、`api_calls`（接口调用计数）。

### 4.4 采购勾稽的核心口径（务必按“样本归属口径”计算）

1. **入库与应付金额勾稽看分录归属，不看应付单头**：
   - 本样本关联应付金额 = 属于该 `STK_InStock` 源单分录的价税合计（如 `FALLAMOUNTFOR_D` 对应行）加总 `payable_linked_amount_sum`。
   - 基本闭合校验：`stock_amount - payable_linked_amount_sum ≈ 0`（考虑分录尾差或汇率折算规则，差异需单列说明）。
   - **禁止**直接把应付单头 `FALLAMOUNTFOR` 加总当本入库金额——一张应付可能合并了多张入库。
2. **合并付款按“应付单号 + 采购订单号 + 本次核销金额”归属**：
   - `AP_MatchRecord.FBILLNUMBER` 记录采购订单号，是把跨订单合并付款拆回本样本的关键字段。
   - 核销记录的正反两行中可能只有一侧带订单号，去重时应**优先保留订单号非空的行**，不能简单用“后行覆盖前行”。
   - 应付源行中 `FTargetBillNO` 为空的汇总性质行不要重复计入分摊。
3. **核销闭合 ≠ 已付现金**：
   - `wo_alloc_sum`（本样本归属核销额合计）与应付金额相等，只说明应付已被冲销完毕。
   - 冲销对手可能是现金付款单（`AP_PAYBILL`），也可能是负数应付对冲或其他非现金往来单（见返回字段 `payments`、`offset_payables`、`other_writeoff_nos`）。撰写结论时写明“通过银行付款结清”还是“通过应付互抵/非现金方式核销”。
4. **部分核销与未核销余额**：
   - 本样本未付余额：`payable_linked_amount_sum - wo_alloc_sum`。
   - 它与应付单头字段 `FNOTWRITTENOFFAMOUNTFOR` 分开保留展示，因为应付单头字段可能包含同一张应付上其他入库分录的未付余额。
5. **未核销与未付款**：`FWRITTENOFFSTATUS='C'` 表示已核销而非必然已银行付款；币别字段若入库列表未返回，可用关联应付单的 `FCURRENCYID.FName` 兜底，不要把空白默认当成人民币。

---

## 5. 高频踩坑清单（现象 → 原因 → 正确做法）

### 5.1 接口参数、字段名与元数据类

1. **参数包装层级不同**：`ExecuteBillQuery`、`QueryBusinessInfo` 传 `{"data": {"FormId": ..., "FieldKeys": ...}}`；而 `View`、`GetSysReportData` 传 `{"FormId": ..., "data": {...}}`（`FormId` 在最外层）。包装错会报“表单标识为空”或“参数FieldKeys的值不能为空”。统一走客户端封装方法即可避开。
2. **字段标识大小写敏感，写错会被静默剔除（极隐蔽）**：如 `AR_RECEIVEBILL`、`IV_SALESIC`、`AP_PAYABLE` 的单据状态/日期常是全大写 `FDOCUMENTSTATUS` / `FDATE`，而 `AR_receivable` 是 `FDocumentStatus`、`SAL_OUTSTOCK` 是 `FDate`。若查询清洗逻辑只做精确大小写匹配，传错大小写的字段会被悄悄删掉，结果里该列全是 `None`。客户端的 `clean_field_keys` 会自动修正大小写为元数据规范写法；配合 `cli.query_dicts(form_id, keys, filter_string=...)` 直接返回 `dict` 列表，不要手工 `zip` 行位置导致列错位。注意 `clean_field_keys` 返回的是**逗号分隔字符串 `str`**，不是元组。
3. **字段清洗只作用于 `FieldKeys`，不清洗 `FilterString` / `OrderString`**：例如对 `CRM_Contract` 在 `FilterString` 里写 `FContractId in (...)` 会直接报 SQL 错“列名无效”（因为 `FContractId` 在 `SAL_SaleOrder` 表上，CRM 主键是 `FID`）；把 `FCurrencyID` 写进不存在该字段的表的 `FilterString` 同样报 SQL 错。
4. **分录字段不要加实体前缀**：`FieldKeys` 和 `FilterString` 里写裸字段名（如 `FSRCBILLNO`、`FORDERNUMBER`），写 `XXXENTRY.FSRCBILLNO` 容易报“无法绑定由多个部分组成的标识符”。
5. **`View` 返回 JSON 的键名不规则**：单据编号键名可能是 `BillNo` 或 `BILLNO` 而非 `FBillNo`；`AR_receivable` 的分录列表键名在部分版本中是 `AP_PAYABLEENTRY` 而非 `FEntity`。精确过滤和批量取数优先用 `ExecuteBillQuery`，`View` 主要用于读取 `Link` 内码和补充详情。

### 5.2 链接、订单与合同关联类

6. **空白单号 `' '` 与 SQL Server 忽略尾部空格导致“跨客户误匹配”（高危！）**：ERP 订单表中可能存在 `FBillNo=' '`（一个空格）的异常占位单，而这些占位单的附件字段里可能挂着毫不相干客户上传的合同 PDF；同时 SQL Server 字符串比较忽略尾部空格，用 `FBillNo in (' ')` 或 `FBillNo in ('  ')` 可能把这些空号占位单全部查出来！
   - **正确做法**：进入 `IN` 列表前统一 `.strip()` 并剔除空串、`'/'`、`'None'`；查询返回后在 Python 侧再次校验 `str(row['FBillNo']).strip()` 非空且严格属于目标单号集合（双重防护），发现混入了非目标客户的单据或附件立即隔离，绝不混入底稿。
7. **多订单合并应收不能只取表头一个订单号**：从应收分录行级 `FORDERNUMBER` 收集去重后再批量查 `SAL_SaleOrder.FBillNo`。若遇 `FORDERNUMBER` 为空但应收来自出库下推，可对对应出库单 `View` 读取上游链接（`FEntity_Link` 的 `SBillId` 为订单内码）兜底补查。一张应收单可能对应多张出库、几十张订单，**切勿默认一对一**。
8. **外部合同编号 ≠ CRM 单据编号**：CRM 合同主键是 `FID`，`FBillNo` 多为系统单据流水号，而业务人员口头说的“合同号”常是外部文本编号或销售订单上的文本合同号字段（且该文本字段可能为空格或 `'/'`）。主用 `SAL_SaleOrder.FContractId`（>0 时）→ `CRM_Contract.FID` 关联；即使 CRM 查到合同记录，其附件字段也可能为空，而合同扫描件已挂在订单或出库附件里，**多来源合并去重最稳妥**。
9. **转销应收单没有出库单，上游仍是应收单**：当 `FSOURCETYPE='AR_receivable'` 时出库数为 0，分录 `FSourceBillNo` 指向**上游原应收单号**。另外注意区分：**分录源单号 `FSourceBillNo`（业务上下游来源）与核销记录对手单号（财务核销对象）是两个概念**——一笔债权转移类转销单，其上游源单和用来对冲它的负数应收单号可能不同。要看转销单背后的合同/出库/发票原件，应把 `upstream_ar_nos` 再次传给 `trace_ar_batch` 向上追一层原应收链路。

### 5.3 附件查询与下载类

10. **二开附件字段在列表接口可直接批查**：自定义附件字段（如示例的 `F_ora_*`）在 `list_fields` 元数据里，且 `ExecuteBillQuery` 可以直接返回完整 JSON 字符串，无需逐张 `View` 解析。解析 JSON 数组后按 `file_id`（或下载 ID）去重；客户端的解析器已兼容字段不存在或空值的情况。
11. **附件字段命名多套并存 + 别把计数器当附件**：不同模块的二开附件前缀可能不同（如部分表单 `F_ora_*`、部分表单 `F_RDDX_*`、采购申请常见 `F_PUB_*`）。换账套时用以下列表推导快速找出真正的附件字段：

    ```python
    att_fields = [
        f["key"] for f in cli.list_fields(form_id)
        if f.get("name") and "附件" in f["name"] and "附件数" not in f["name"]
    ]
    ```

    自动排除名字像 `...AttachmentCount`（附件数量整数）和凭证上的 `FATTACHMENTS` 这类**计数字段**。

12. **标准附件面板 `BOS_Attachment` 的四个坑**：
    - 表单标识是 `BOS_Attachment`（`BOS_` 开头，不是 `BAS_`）。
    - `FInterID` 在数据库中是字符串类型，过滤值**必须加单引号**：`FInterID in ('12345','67890')`，不加引号会报数据类型转换错误。
    - 不同业务表的主键 FID 会撞号，`FBillType='<FormId>'` **必须写进过滤条件**（如 `FBillType='AR_receivable' and FInterID in (...)`）。
    - 表中可能混有 `FFileId` 为空的日志/动作行（如操作类型记录），Python 侧务必加 `if d.get("FFileId")` 过滤。
13. **下载附件不要直接调 `.ashx` 链接**：`FileUpLoadServices/DownloadFile.ashx` 需要加密的 UserToken，直接抓会失败。应调用官方 WebAPI `AttachmentDownLoad`（客户端 `cli.download_attachment(file_id, save_path=...)` 已封装循环拼接分片 Base64 直到 `IsLast=True`）。另外注意：自定义附件 JSON 里用于下载的标识通常是 `ServerFileName`（一串 32 位十六进制串），而标准面板 `BOS_Attachment` 用的是 `FFileId`，客户端已分别处理。

### 5.4 核销与收款勾稽类

14. **`AR_MatchRecord` 双向成对存两行**：同一笔核销会同时存 `(源单A → 目标B)` 和 `(源单B → 目标A)` 两行。不按 `(FVERIFYSEQ, 对方单号, round(abs(金额), 2))` 去重会把分摊额算翻倍。金额本身带正负方向，汇总绝对值时用 `abs`；该表没有 `FDocumentStatus`，是否生效看 `FIsActivation`（注意：采购的 `AP_MatchRecord` 没有 `FIsActivation`，不要跨循环照搬）。
15. **已核销 ≠ 有现金收款单（警惕红字单号前缀）**：`wo_status='C'`（全额核销）的应收单，可能没有任何 `AR_RECEIVEBILL` 收款单，而是被红字应收单、折让单、费用应收单或转销对冲单全额冲销。红字应收单也在 `AR_receivable` 表里（只是单据类型为红字/退货/费用或金额为负），不要把特定字母前缀的红字单误当成收款单，也不要完全靠猜单号前缀分类。
    - **正确做法**：把所有核销对手单号同时批量 `IN` 查 `AR_RECEIVEBILL` 和 `AR_receivable`（后者顺带取 `FBillTypeID.FName` 和金额看类型与正负），两边都查不到的才列入 `unmatched_partners` 交人工核查。
16. **三种典型核销勾稽关系**（按去重后的生效分摊绝对值 `S` 与应收价税合计 `A` 核对）：
    - 全额核销（C）：`S ≈ A`（可以全部由现金收款构成，也可以由现金收款 + 红字对冲共同构成）。
    - 部分核销（B）：`S + 未核销余额 ≈ A`（未核销余额可对照单据字段或接口返回余额复核）。
    - 未核销（A）：`S = 0`（此时即便业务单证附件已齐，款项也尚未核销；做核查结论时把“单证齐备”与“货款已收”分开表述）。

### 5.5 本地明细表（Excel/DuckDB）与金蝶对账类

17. **金额口径不同，绝不能直接相减比大小**：
    - 金蝶应收分录 `FALLAMOUNTFOR_D` 是**原币价税合计**，而本地收入成本明细表里的“收入/合并收入”通常是**人民币不含税确认收入**。
    - 人民币内销且无特殊税率差异时，可作近似参考：`价税合计 ÷ (1 + 适用增值税税率) ≈ 不含税收入`（注意不同商品或服务税率可能不同，不要所有样本机械地套同一个税率，也不能忽略尾差、0 元配件行或审计调整行带来的差异）。
    - 外币外销的本地人民币收入受**记账汇率与折算时点**影响，更不能直接与金蝶原币含税金额相减。正式勾稽前先写明两边金额口径（币种、含税/不含税、汇率来源）。

18. **本地表行数/数量多于金蝶时，排查“重分类调整分录污染数量”**：有时本地收入明细库按单号汇总行数和数量会比金蝶应收分录多，收入金额却恰好互抵不变——典型原因是明细表并入了一正一负的凭证重分类调整行（负数调整行数量为空或负数、正数行带了一笔很大的数量）。**正确做法**：发现本地数量显著大于金蝶 `FPriceQty` 合计时，按凭证号分组检查是否存在“收入正负互抵但数量非零”的调整分录；实物数量核查以金蝶应收分录与销售出库数量互核为准。

### 5.6 发票与记账凭证核查类

19. **`IV_SALESIC` 查 0 不等于“未开票”**：
    - 部分企业的数电发票 PDF 由业务或财务人员直接上传到出库单或订单附件里，而**没有在金蝶专用发票模块建立开票核销关联**——结果可能是 `IV_SALESIC` 查不到该单，应收单 `FOPENSTATUS='A'`（未开票核销）、分录未开票金额仍是全额，**但附件里实实在在有数电发票 PDF**！
    - **正确做法**：① 先在已下载附件中检索 `dzfp`、20 位发票号码或发票关键词 PDF；② 若找到发票号码，用 `FINVOICENO` / `FIVNUMBER` 配合 `like '%发票号码%'` 反查 `IV_SALESIC`（用 `like` 兼容字段值前导空格）；③ 规范底稿表述为：“未在金蝶专用发票核销模块检索到与应收单的关联记录，发票原件 PDF 见于出库/订单附件（发票号码：XXX）”，不要笼统写“企业未开票”；④ 核对发票上的购销方名称，防止把物流或供应商费用发票误当销售发票。

20. **凭证定位与凭证附件**：`GL_VOUCHER` 没有 `FVoucherNo` 字段，用 `FBillNo` 或 `FVOUCHERGROUPNO`。本地明细表里的“凭证号”列常只是数字（如 `'146'`、`'14'`），直接 `FBillNo='14'` 或 `FBillNo like '%146'` 会跨年度、跨期间查出一大堆凭证（例如同时命中 2146、8146、11146 等）。**必须叠加业务日期年份 `FDATE`、会计期间 `FPeriod`、账簿或核算组织，再结合凭证摘要或借贷金额定位**。另外部分版本 `AR_receivable` 元数据里没有 `FVOUCHERID` 字段，不要硬查。凭证附件数量在 `View` 的 `ATTACHMENTS` 或列表 `FATTACHMENTS` 字段（是整数计数），凭证扫描件原件通过 `BOS_Attachment` 并加 `FBillType='GL_VOUCHER'` 查询下载。

### 5.7 采购循环额外注意点速查

- **采购订单 FormId 是 `PUR_PurchaseOrder`**：物理表名虽叫 `t_PUR_POOrder`，但 `PUR_POOrder` 作为 FormId 查询元数据会返回空，切勿把物理表名当 FormId 传。
- **上游单据按 `FSrcBillTypeId` 路由**：采购申请 `PUR_Requisition`、委外申请 `SUB_SUBREQORDER`、分销上游销售订单 `SAL_SaleOrder` 分别查对应表。手工直接录入的采购订单可能没有上游申请，链路为空是真实情况，如实记录、不补造上游单据。
- **附件为空的规范表述**：采购链路某环节附件为空时，区分“未检索到上传附件”与“企业未提供/未签署单证”，表述为“本次通过金蝶接口在该单据对应附件字段及标准附件面板未检索到附件文件”，不要直接下“无合同/无发票”的结论。

---

## 6. 标准作业顺序速查与底稿交付建议

### 6.1 一次标准核查任务的固定动作

1. **确认环境与权限**：确认本地私有配置文件已就位、ERP 端口可达；确认使用只读账号且默认非顶人登录。
2. **确认输入基准**：明确用户给的是收入控制表、穿行清单还是单号列表；先从清单提取单号并按第 2.1 节去金蝶验真，记录未查到的单号。
3. **轻量跑链路（先不下载）**：先跑 `download=False`（采购可设 `include_standard_attachments=True` 但暂不下载原件），读 `trace_summary.csv` / `ap_trace_summary.csv` 核对单据是否齐全、链路形态是否符合预期、有无 `unmatched_partners` 或跨单号错配。
4. **确认后下载原件**：结构核对无误后再跑 `download=True` 下载附件；对同一文件按 MD5 去重、按单号归档。转销类无出库样本追加追一层上游原应收。
5. **附件分拣与关键字段复核**：用文件名初分 + 本地 OCR/目视复核，重点核对合同双方、发票购销方抬头与号码、签收日期、验收日期、金额与数量勾稽。
6. **写入底稿与分级披露**：
   - **实质差异**：链路与金额勾稽不平、时间顺序倒置（如验收早于发货）、发票抬头或金额与入账不一致、跨客户附件串挂等——给出明确事实和建议核查动作。
   - **提示事项**：附件未上传在标准模块而是散见于出库附件、同一份合同重复挂载、合并付款需按订单拆分说明、核销含非现金对冲等——单独说明，不与实质问题混为一谈。
7. **保护原始数据与清理临时产物**：不改动金蝶源数据、不修改下载原件；核查中间缓存（`_ar_view_cache` 等）和临时副本可在任务完成后按用户保密要求清理或留在指定工作目录归档。

### 6.2 推荐输出目录结构

```text
<任务输出目录>/
├─ trace_summary.csv            # 收入样本核查摘要（优先阅读）
├─ ap_trace_summary.csv         # 采购样本核查摘要（如含采购循环）
├─ trace_result.json            # 收入完整链路明细（代码局部查询用）
├─ <应收单号>/                  # 该应收单全链路下载原件（合同、出库单证、发票等）
├─ <采购入库单号>/              # 该入库单全链路下载原件（采购订单、合同、发票等）
└─ 核查问题清单.md               # 实质差异、提示事项、待企业补充说明事项汇总
```
