# -*- coding: utf-8 -*-
"""
金蝶云星空 (K/3 Cloud) WebAPI 只读核查与全链路追踪客户端（通用脱敏版）。

功能：多账号会话隔离、非顶人登录、元数据字段清洗、ExecuteBillQuery 批查封装、
应收（销售）全链路 trace_ar_batch、采购全链路 trace_ap_batch、附件批量下载。

配置方式（二选一）：
1. 复制 tools/kingdee_accounts.example.json 为 tools/kingdee_accounts.json 并填写；
   密码支持 "${环境变量名}" 引用，避免明文落盘。
2. 纯环境变量：KINGDEE_BASE_URL、KINGDEE_ACCT_ID、KINGDEE_USERNAME、KINGDEE_PASSWORD。

安全铁律：
1. 绝不主动顶人下线：默认调用 ValidateUser（不带踢人参数）。只有获得账号持有人明确同意后，
   才可显式传 allow_kick=True 调用 ValidateUser2(isKickOff=True)。
2. 绝不擅自切换网络：默认只检测 TCP 端口连通性，不自动切 WiFi；仅在本地配置中显式开启
   network.auto_switch_wifi=true 且配置了 primary_ssid 时才可能切回指定 WiFi。
3. 只读核查：封装查询与附件下载接口，不应调用 Save / Submit / Audit / Delete / UnAudit 写接口。

字段可移植性说明：
trace_ar_batch / trace_ap_batch 中保留了示例企业的二开附件字段名（如 F_ora_*、F_RDDX_*、
F_PUB_Attachments）。客户端通过 clean_field_keys 按目标账套元数据自动清洗字段，不存在的字段
不会带入查询；接入新账套时请先用 `python tools/kingdee_client.py <账号> fields <FormId> --grep 附件`
核对真实附件字段名，再按 SOP 说明调整示例字段列表。
"""
import argparse
import base64
import csv
import http.cookiejar
import json
import os
import re
import socket
import shutil
import subprocess
import sys
import time
import urllib.parse
import urllib.request

DEFAULT_BASE_URL = os.environ.get("KINGDEE_BASE_URL", "")
DEFAULT_ACCT_ID = os.environ.get("KINGDEE_ACCT_ID", "")

TOOLS_DIR = os.path.dirname(os.path.abspath(__file__))
ACCOUNTS_PATH = os.environ.get("KINGDEE_ACCOUNTS_PATH", os.path.join(TOOLS_DIR, "kingdee_accounts.json"))
SESSIONS_DIR = os.environ.get("KINGDEE_SESSIONS_DIR", os.path.join(TOOLS_DIR, "kingdee_sessions"))


class LoginConflictError(RuntimeError):
    """登录遇到他人在线/许可冲突等提示；未经用户明确同意绝不强制顶人。"""


# ======================= 配置与网络检查 =======================

def _expand_env_vars(value):
    """Recursively expand ${ENV_NAME} placeholders in config strings."""
    if isinstance(value, str):
        return re.sub(r"\$\{([A-Za-z_][A-Za-z0-9_]*)\}",
                      lambda m: os.environ.get(m.group(1), ""), value)
    if isinstance(value, dict):
        return {k: _expand_env_vars(v) for k, v in value.items()}
    if isinstance(value, list):
        return [_expand_env_vars(v) for v in value]
    return value


def load_accounts_config(path=None):
    path = path or ACCOUNTS_PATH
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return _expand_env_vars(json.load(f))
    # Fallback to pure environment variables (no config file required)
    if all(os.environ.get(k) for k in ("KINGDEE_BASE_URL", "KINGDEE_ACCT_ID", "KINGDEE_USERNAME", "KINGDEE_PASSWORD")):
        key = os.environ.get("KINGDEE_ACCOUNT_KEY", "default")
        return {
            "base_url": os.environ["KINGDEE_BASE_URL"],
            "acct_id": os.environ["KINGDEE_ACCT_ID"],
            "accounts": {key: {"username": os.environ["KINGDEE_USERNAME"],
                               "password": os.environ["KINGDEE_PASSWORD"]}},
        }
    raise FileNotFoundError(
        f"未找到配置文件 {path}，且环境变量不完整。请复制 tools/kingdee_accounts.example.json "
        f"为 {path} 并配置，或设置 KINGDEE_BASE_URL / KINGDEE_ACCT_ID / KINGDEE_USERNAME / KINGDEE_PASSWORD。"
    )


def get_wifi_info():
    """Read Windows WLAN status; safely no-op on non-Windows systems."""
    if sys.platform != "win32" or shutil.which("netsh") is None:
        return {"ssid": "", "state": "unsupported_platform"}
    raw = subprocess.run(["netsh", "wlan", "show", "interfaces"], capture_output=True).stdout
    out = ""
    for enc in ("utf-8", "gbk"):
        try:
            out = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        out = raw.decode("utf-8", "ignore")
    ssid, state = "", ""
    for line in out.splitlines():
        line = line.strip()
        if re.match(r"^SSID\s*[:：]", line) and "BSSID" not in line:
            ssid = re.split(r"[:：]", line, 1)[1].strip()
        elif re.match(r"^(状态|State)\s*[:：]", line):
            state = re.split(r"[:：]", line, 1)[1].strip()
    return {"ssid": ssid, "state": state}


def tcp_reachable(host, port, timeout=4):
    try:
        s = socket.create_connection((host, int(port)), timeout=timeout)
        s.close()
        return True
    except OSError:
        return False


def switch_wifi(ssid):
    if not ssid or sys.platform != "win32" or shutil.which("netsh") is None:
        return "skipped: non-Windows platform or empty SSID"
    r = subprocess.run(["netsh", "wlan", "connect", f"name={ssid}"], capture_output=True)
    return r.stdout.decode("utf-8", "ignore") + r.stderr.decode("utf-8", "ignore")


def ensure_kingdee_network(cfg=None, switch_if_needed=None):
    """
    Check Kingdee TCP port reachability. By default NEVER switches WiFi unless
    network.auto_switch_wifi=true (or switch_if_needed=True) AND primary_ssid is set.
    """
    if cfg is None:
        try:
            cfg = load_accounts_config()
        except FileNotFoundError:
            cfg = {}
    net = cfg.get("network", {})
    base_url = cfg.get("base_url") or os.environ.get("KINGDEE_BASE_URL") or ""
    parsed = urllib.parse.urlparse(base_url) if base_url else None
    host = net.get("target_host") or (parsed.hostname if parsed else "")
    default_port = parsed.port if (parsed and parsed.port) else 80
    port = int(net.get("target_port") or default_port)
    if switch_if_needed is None:
        switch_if_needed = bool(net.get("auto_switch_wifi", False))
    primary = net.get("primary_ssid") or ""

    info = get_wifi_info()
    res = {"initial_ssid": info["ssid"], "state": info["state"],
           "switched_wifi": False, "target_ssid": primary, "host": host, "port": port}
    if not host:
        res["reachable"] = False
        res["hint"] = "未配置金蝶服务地址（KINGDEE_BASE_URL 或配置文件 base_url）。"
        return res
    if tcp_reachable(host, port):
        res["reachable"] = True
        return res

    if not switch_if_needed or not primary:
        res["reachable"] = False
        res["hint"] = "金蝶端口不可达（默认未切换 WiFi；如需自动切换请在本地配置 network.auto_switch_wifi=true 与 primary_ssid）。"
        return res

    res["switch_msg"] = switch_wifi(primary)
    res["switched_wifi"] = True
    for _ in range(10):
        time.sleep(1.5)
        if tcp_reachable(host, port):
            break
    res["final_ssid"] = get_wifi_info()["ssid"]
    res["reachable"] = tcp_reachable(host, port)
    return res


# ======================= 客户端主体 =======================

class KingdeeClient:
    def __init__(self, base_url=None, acct_id=None,
                 cookies=None, username=None, password=None, lcid=2052):
        base_url = base_url or os.environ.get("KINGDEE_BASE_URL", "")
        acct_id = acct_id or os.environ.get("KINGDEE_ACCT_ID", "")
        if not base_url or not acct_id:
            raise ValueError("base_url 或 acct_id 未提供：请传入参数、在配置文件中配置或设置环境变量 KINGDEE_BASE_URL / KINGDEE_ACCT_ID")
        self.base_url = base_url.rstrip("/") + "/"
        self.host = urllib.parse.urlparse(self.base_url).hostname or ""
        self.acct_id = acct_id
        self.username = username
        self.password = password
        self.lcid = lcid
        self.cj = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(self.cj))
        self.cookies = {}
        self.account_key = None
        self.last_login_response = None
        if cookies:
            self.set_cookies(cookies)

    def set_cookies(self, cookies):
        if isinstance(cookies, str):
            cookies = dict(p.strip().split("=", 1) for p in cookies.split(";") if "=" in p)
        self.cookies.update(cookies)
        self._sync_cj()

    def _sync_cj(self):
        self.cj.clear()
        for k, v in self.cookies.items():
            c = http.cookiejar.Cookie(
                version=0, name=k, value=str(v), port=None, port_specified=False,
                domain=self.host, domain_specified=False, domain_initial_dot=False,
                path="/", path_specified=True, secure=False, expires=None,
                discard=True, comment=None, comment_url=None, rest={}, rfc2109=False,
            )
            self.cj.set_cookie(c)

    def _raw_post(self, svc_path, payload):
        url = self.base_url + svc_path + ".common.kdsvc"
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(url, data=data, headers={
            "Content-Type": "application/json; charset=utf-8",
            "Accept": "application/json",
        })
        with self.opener.open(req, timeout=60) as resp:
            body = resp.read()
            for c in self.cj:
                self.cookies[c.name] = c.value
            text = body.decode("utf-8", "ignore")
            try:
                return json.loads(text)
            except ValueError:
                return {"_raw": text[:1000]}

    def login(self, allow_kick=False):
        """
        非顶人登录。allow_kick 默认为 False。
        只有用户明确同意后，调用方才可传 allow_kick=True。
        """
        if not self.username or not self.password:
            raise RuntimeError("未配置 username/password")
        ensure_kingdee_network()
        if allow_kick:
            res = self._raw_post("Kingdee.BOS.WebApi.ServicesStub.AuthService.ValidateUser2", {
                "acctID": self.acct_id, "username": self.username,
                "password": self.password, "isKickOff": True, "lcid": self.lcid,
            })
        else:
            res = self._raw_post("Kingdee.BOS.WebApi.ServicesStub.AuthService.ValidateUser", {
                "acctID": self.acct_id, "username": self.username,
                "password": self.password, "lcid": self.lcid,
            })
        self.last_login_response = res
        res_dict = res if isinstance(res, dict) else {}
        ctx = res_dict.get("Context") or {}
        if ctx.get("SessionId"):
            self._sync_cj()
            return res

        msg = json.dumps(res_dict, ensure_ascii=False)
        conflict_words = ["在线", "登录人数", "重复登录", "踢", "正在使用", "同时登录",
                          "许可", "license", "License", "冲突", "被占用"]
        if any(w in msg for w in conflict_words):
            raise LoginConflictError("登录提示账号/许可冲突（未顶人，需用户确认）：" + msg[:500])
        raise RuntimeError("登录失败: " + msg[:500])

    def save_session(self, path):
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump({"base_url": self.base_url, "acct_id": self.acct_id,
                       "cookies": self.cookies}, f, ensure_ascii=False, indent=2)

    # ---------------- 查询与详情 ----------------
    def clean_field_keys(self, form_id, field_keys):
        """
        按表单元数据清洗字段标识（支持逗号分隔字符串或列表）：
        1. 剔除表单不存在的字段（避免 ExecuteBillQuery 整批报错）；
        2. 大小写不一致时自动修正为元数据规范大小写（如 AR_RECEIVEBILL 的 FDOCUMENTSTATUS/FDATE，
           若传 FDocumentStatus/FDate 会被旧版静默剔除导致结果 dict 缺列）；
        3. 支持 'FAccountID.FNumber' 关联属性写法（只校验点号前主字段）。
        注意：返回值是单个逗号分隔字符串 str（不是元组），顺序与传入有效字段一致。
        """
        if not hasattr(self, "_field_key_cache"):
            self._field_key_cache = {}
        if form_id not in self._field_key_cache:
            md = self.metadata(form_id)
            keys = set(f.get("key") for f in self.list_fields(form_id) if f.get("key"))
            # Metadata Fields 列表不含单据头/分录主键，需额外保留 PkFieldName 与常见主键名
            keys.add("FID")
            keys.add("FEntryID")
            keys.add("FVOUCHERID")
            pk = md.get("PkFieldName")
            if pk: keys.add(pk)
            for e in md.get("Entrys", []) or []:
                if e.get("PkFieldName"):
                    keys.add(e["PkFieldName"])
                if e.get("EntryPkFieldName"):
                    keys.add(e["EntryPkFieldName"])
            self._field_key_cache[form_id] = keys
        valid_set = self._field_key_cache[form_id]
        lower_map = {k.lower(): k for k in valid_set}
        keys = [k.strip() for k in field_keys.split(",")] if isinstance(field_keys, str) else list(field_keys)
        valid_keys = []
        for k in keys:
            parts = k.split(".")
            base = parts[0]
            canon = base if base in valid_set else lower_map.get(base.lower())
            if canon:
                valid_keys.append(".".join([canon] + parts[1:]))
        return ",".join(valid_keys)

    def query_dicts(self, form_id, field_keys, filter_string="", order_string="", limit=200, start_row=0):
        """ExecuteBillQuery 便捷封装：先 clean_field_keys，再返回按字段名索引的 dict 列表。"""
        clean = self.clean_field_keys(form_id, field_keys)
        cols = clean.split(",") if clean else []
        rows = self.query(form_id, clean, filter_string=filter_string,
                          order_string=order_string, limit=limit, start_row=start_row)
        return [dict(zip(cols, r)) for r in (rows or [])]

    def query(self, form_id, field_keys, filter_string="", order_string="",
              limit=200, start_row=0, top_row_count=0):
        res = self._raw_post("Kingdee.BOS.WebApi.ServicesStub.DynamicFormService.ExecuteBillQuery", {
            "data": {
                "FormId": form_id, "FieldKeys": field_keys,
                "FilterString": filter_string or "", "OrderString": order_string or "",
                "TopRowCount": top_row_count, "StartRow": start_row, "Limit": limit,
            }
        })
        if isinstance(res, list) and res and isinstance(res[0], list) and res[0] and isinstance(res[0][0], dict):
            raise RuntimeError("查询失败(%s): %s" % (form_id, json.dumps(res[0][0], ensure_ascii=False)[:300]))
        return res

    def query_all(self, form_id, field_keys, filter_string="", order_string="",
                  page_size=1000, max_rows=50000):
        """自动分页拉取列表数据，返回合并后的行列表"""
        rows, start = [], 0
        while len(rows) < max_rows:
            page = self.query(form_id, field_keys, filter_string, order_string,
                              limit=page_size, start_row=start)
            if not isinstance(page, list) or not page:
                break
            rows.extend(page)
            start += len(page)
            if len(page) < page_size:
                break
        return rows[:max_rows]

    def view(self, form_id, id=None, number=None):
        data = {}
        if id is not None:
            data["Id"] = str(id)
        elif number is not None:
            data["Number"] = str(number)
        else:
            raise ValueError("view 需要 id 或 number")
        res = self._raw_post("Kingdee.BOS.WebApi.ServicesStub.DynamicFormService.View",
                             {"FormId": form_id, "data": data})
        status = ((res or {}).get("Result") or {}).get("ResponseStatus") or {}
        if status.get("IsSuccess") is False:
            raise RuntimeError("View 失败(%s): %s" % (form_id, json.dumps(status, ensure_ascii=False)[:300]))
        return ((res or {}).get("Result") or {}).get("Result") or {}

    def metadata(self, form_id):
        res = self._raw_post("Kingdee.BOS.WebApi.ServicesStub.DynamicFormService.QueryBusinessInfo",
                             {"data": {"FormId": form_id}})
        return ((res or {}).get("Result") or {}).get("NeedReturnData") or {}

    def list_fields(self, form_id):
        """
        返回字段信息列表（用于拼 FieldKeys 和找表名）：
        [{key, name, field_name, entity_key, table_name, look_up_form, must_input}]
        关联基础资料字段（如 FAccountID）在 query 里可用 'FAccountID.FNumber' 取值。
        """
        md = self.metadata(form_id)
        out = []
        for e in md.get("Entrys", []):
            for f in e.get("Fields", []):
                fn = f.get("Name")
                name = ""
                if isinstance(fn, list) and fn:
                    for item in fn:
                        if item.get("Key") == 2052:
                            name = item.get("Value")
                            break
                    name = name or fn[0].get("Value", "")
                elif isinstance(fn, str):
                    name = fn
                out.append({
                    "key": f.get("Key"), "name": name,
                    "field_name": f.get("FieldName"),
                    "entity_key": f.get("EntityKey") or e.get("Key"),
                    "table_name": f.get("TableName") or e.get("TableName"),
                    "look_up_form": f.get("LookUpObjectFormId"),
                    "must_input": f.get("MustInput"),
                })
        return out

    # ---------------- 附件 ----------------
    @staticmethod
    def extract_attachments(view_model):
        """
        从 View 返回模型提取附件列表，返回 [{file_id, file_name, size, field, raw}]。
        已实测本账套二次开发附件字段如 F_ora_Attachments 存 JSON 字符串，元素含 ServerFileName。
        """
        found, seen = [], set()

        def add(item, field):
            if not isinstance(item, dict):
                return
            fid = item.get("ServerFileName") or item.get("FFileID") or item.get("FileId") or item.get("fileId")
            fname = item.get("FileName") or item.get("FFileName") or item.get("AliasFileName") or ""
            if fid and fid not in seen:
                seen.add(fid)
                found.append({"file_id": fid, "file_name": fname,
                              "size": item.get("FileBytesLength") or item.get("FileLength"),
                              "field": field, "raw": item})

        for k, v in view_model.items():
            if isinstance(v, str) and ("ServerFileName" in v or "FFileID" in v):
                try:
                    arr = json.loads(v)
                    if isinstance(arr, dict):
                        arr = arr.get("FileInfos") or arr.get("Files") or [arr]
                    for it in arr:
                        add(it, k)
                except Exception:
                    pass
            elif isinstance(v, list):
                for it in v:
                    if isinstance(it, dict) and (it.get("ServerFileName") or it.get("FFileID")):
                        add(it, k)
        return found

    def list_attachments(self, form_id, id=None, number=None):
        return self.extract_attachments(self.view(form_id, id=id, number=number))

    def download_attachment(self, file_id, save_path=None, file_name=None):
        """
        AttachmentDownLoad 分片下载。返回完整 bytes。
        传 save_path（文件全路径或目录）时同时写盘。
        """
        start, chunks, fname = 0, [], file_name
        while True:
            res = self._raw_post("Kingdee.BOS.WebApi.ServicesStub.DynamicFormService.AttachmentDownLoad", {
                "data": {"FileId": file_id, "StartIndex": start}
            })
            r = (res or {}).get("Result") or {}
            status = r.get("ResponseStatus") or {}
            if status.get("IsSuccess") is False:
                raise RuntimeError("附件下载失败: " + json.dumps(status, ensure_ascii=False)[:300])
            fname = fname or r.get("FileName")
            part = r.get("FilePart")
            if part:
                chunks.append(base64.b64decode(part))
            if r.get("IsLast") is True or not part:
                break
            start = r.get("StartIndex", start + len(chunks[-1]))
        content = b"".join(chunks)
        if save_path:
            if os.path.isdir(save_path) or not os.path.splitext(save_path)[1]:
                os.makedirs(save_path, exist_ok=True)
                save_path = os.path.join(save_path, fname or (file_id + ".bin"))
            else:
                os.makedirs(os.path.dirname(os.path.abspath(save_path)), exist_ok=True)
            with open(save_path, "wb") as f:
                f.write(content)
            self.last_saved_path = save_path
        return content

    def report(self, form_id, field_keys, model=None, filter_string="", order_string="",
               limit=200, start_row=0):
        """简单账表查询（FormId 放外层，过滤条件传 Model）"""
        return self._raw_post("Kingdee.BOS.WebApi.ServicesStub.DynamicFormService.GetSysReportData", {
            "FormId": form_id,
            "data": {
                "FieldKeys": field_keys, "FilterString": filter_string or "",
                "OrderString": order_string or "", "StartRow": start_row,
                "Limit": limit, "Model": model or {},
            }
        })


    def trace_ar_batch(self, ar_nos, out_dir=None, download=False):
        """
            应收单全链路批量只读抓取（合同/订单/出库/上游转销/核销对手/发票查询/全部二开与标准面板附件）。

            参数：
                ar_nos   : 应收单号列表（保持传入顺序去重；自动跳过空白、'/'、'总账录入'）
                out_dir  : 输出目录（可选）。指定时写 trace_result.json（含 missing_ar_nos/elapsed_s/api_calls/样本结果），
                           download=True 时附件下载到 out_dir/<应收单号>/ 下；View 缓存写 out_dir/_ar_view_cache/
                download : 是否下载附件原件（默认 False 只抓链路与附件清单，速度最快）
            返回：
                list[dict]，每个样本字段含 ar_no, found_in_ar, ar_fid, bill_status, wo_status, open_status,
                currency, customer, entry_count, qty_sum, ar_amt_sum, src_types, outstock_nos, order_nos,
                upstream_ar_nos（转销等非出库上游原应收单号，可将其再次传入本方法向上追一层）,
                crm_contract_nos, wo_alloc_sum_active, allocations, receipts（现金收款单）,
                offset_ar_bills（红字/折让/转销对冲应收单）, unmatched_partners（两边都未查到的对手，应人工核查）,
                iv_invoices, attachment_count, attachments（含来源说明）；download=True 时另含 download_ok/download_fail。
            说明：
                只读接口，绝不写单据、绝不顶人登录。详细流程与踩坑见 .shared\金蝶云星空全链路抓取SOP.md。
            """
        t0 = time.time()
        api_cnt = [0]
        orig_post = self._raw_post
        def _count_post(svc, payload):
            api_cnt[0] += 1
            return orig_post(svc, payload)
        self._raw_post = _count_post

        try:

            ar_nos_list, seen_in = [], set()
            for x in ar_nos or []:
                s = _kd_clean_s(x)
                if s and s != "总账录入" and s not in seen_in:
                    seen_in.add(s)
                    ar_nos_list.append(s)
            ar_nos = ar_nos_list
            if not ar_nos:
                return []

            def qd(form_id, keys, values, build_filt, limit=2000, chunk=60):
                vals = sorted(set(_kd_clean_s(v) for v in values if _kd_clean_s(v)))
                rows = []
                for i in range(0, len(vals), chunk):
                    rows.extend(self.query_dicts(form_id, keys, filter_string=build_filt(vals[i:i + chunk]), limit=limit))
                return rows

            # Step 1: 批量拉应收分录 + 头字段 + 应收自定义附件（分录字段裸写，不加实体前缀）
            AR_KEYS = ("FBillNo,FID,FDATE,FDocumentStatus,FCURRENCYID.FName,FCUSTOMERID.FName,"
                       "FWRITTENOFFSTATUS,FOPENSTATUS,FSourceBillNo,FORDERNUMBER,FSOURCETYPE,"
                       "FPriceQty,FStockQty,FTaxPrice,FALLAMOUNTFOR_D,FNoTaxAmountFor_D,"
                       "FMATERIALID.FNumber,F_ora_Attachments")
            ar_rows = qd("AR_receivable", AR_KEYS, ar_nos,
                         lambda c: f"FBillNo in {_kd_in_clause(c)}", chunk=15)
            ar_map = {n: [] for n in ar_nos}
            for r in ar_rows:
                bno = _kd_clean_s(r.get("FBillNo"))
                if bno in ar_map:
                    ar_map[bno].append(r)
            # 未在应收单找到的输入单号（例如误传销售订单号/总账录入），显式标记不静默丢弃
            missing_ar_nos = [n for n in ar_nos if not ar_map[n]]

            # Step 2: View 应收单取 FEntityDetail_Link 精确上游出库 FID（带本地缓存，减少重复请求）
            cache_dir = os.path.join(out_dir, "_ar_view_cache") if out_dir else None
            if cache_dir:
                os.makedirs(cache_dir, exist_ok=True)
            ar_fids = {}
            linked_os_by_ar, non_os_table_by_ar = {}, {}
            for n in ar_nos:
                ents = ar_map[n]
                fid = _kd_clean_s(ents[0].get("FID")) if ents else ""
                ar_fids[n] = fid
                v = None
                vp = os.path.join(cache_dir, f"AR_{n}.json") if (cache_dir and fid) else None
                if vp and os.path.exists(vp):
                    with open(vp, encoding="utf-8") as _f:
                        v = json.load(_f)
                elif fid:
                    v = self.view("AR_receivable", id=fid)
                    if vp:
                        with open(vp, "w", encoding="utf-8") as _f:
                            json.dump(v, _f, ensure_ascii=False, indent=2)
                os_ids, non_os_tabs = set(), set()
                for e in (v or {}).get("AP_PAYABLEENTRY", []) or []:
                    for lk in (e.get("FEntityDetail_Link") or []):
                        if not lk.get("SBillId"):
                            continue
                        tb = _kd_clean_s(lk.get("STableName")).upper()
                        if "OUTSTOCK" in tb:
                            os_ids.add(_kd_clean_s(lk["SBillId"]))
                        else:
                            non_os_tabs.add(tb)
                linked_os_by_ar[n] = sorted(os_ids)
                non_os_table_by_ar[n] = sorted(non_os_tabs)

            # 非出库源单（如转销单 FSOURCETYPE='AR_receivable'，FSourceBillNo 指向原应收单号）
            non_os_src_nos = set()
            for n in ar_nos:
                for e in ar_map[n]:
                    if _kd_clean_s(e.get("FSOURCETYPE")) != "SAL_OUTSTOCK":
                        src = _kd_clean_s(e.get("FSourceBillNo"))
                        if src:
                            non_os_src_nos.add(src)
            up_ar_rows = qd("AR_receivable", "FBillNo,FDATE,FALLAMOUNTFOR,FCUSTOMERID.FName,FWRITTENOFFSTATUS",
                            non_os_src_nos, lambda c: f"FBillNo in {_kd_in_clause(c)}")
            up_ar_by_no = {}
            for r in up_ar_rows:
                up_ar_by_no.setdefault(_kd_clean_s(r.get("FBillNo")), r)

            # Step 3: 出库单批量查（按 FID 精确批查，重点拿 3 个二开附件字段）
            all_os_ids = sorted(set(x for ids in linked_os_by_ar.values() for x in ids))
            OS_KEYS = ("FID,FBillNo,FDate,FDocumentStatus,FCarriageNO,FNote,"
                       "F_ora_Attachments,F_ora_Attachments1,F_ora_Attachments2")
            os_rows = qd("SAL_OUTSTOCK", OS_KEYS, all_os_ids,
                         lambda c: f"FID in {_kd_in_clause(c)}", chunk=80)
            os_by_id = {_kd_clean_s(r["FID"]): r for r in os_rows}

            # Step 4: 销售订单批量查（FORDERNUMBER 非空值 50/50 命中 SAL_SaleOrder.FBillNo）
            order_nos = sorted(set(s for n in ar_nos for s in
                                  (_kd_clean_s(e.get("FORDERNUMBER")) for e in ar_map[n]) if s))
            SO_KEYS = ("FID,FBillNo,FDate,FDocumentStatus,FContractId,F_ora_Text51,"
                       "F_ora_Attachments,F_ora_Attachment")
            so_rows = qd("SAL_SaleOrder", SO_KEYS, order_nos,
                         lambda c: f"FBillNo in {_kd_in_clause(c)}")
            so_by_no = {}
            for r in so_rows:
                bno = _kd_clean_s(r.get("FBillNo"))
                if bno:  # 双保险：SQL 忽略尾部空格可能带回空号占位行，Python 二次过滤
                    so_by_no.setdefault(bno, r)

            # Step 5: CRM 合同（SAL_SaleOrder.FContractId -> CRM_Contract.FID；合同附件在 F_RDDX_XSHTHGFJ）
            cids = sorted(set(_kd_clean_s(r["FContractId"]) for r in so_by_no.values()
                              if _kd_clean_s(r.get("FContractId")) not in ("", "0", "None")))
            crm_rows = qd("CRM_Contract", "FID,FBillNo,FDate,FDocumentStatus,F_RDDX_XSHTHGFJ",
                          cids, lambda c: f"FID in {_kd_in_clause(c)}")
            crm_by_id = {_kd_clean_s(r["FID"]): r for r in crm_rows}

            # Step 6: 核销记录 AR_MatchRecord 批查 + 双向成对行去重
            MR_KEYS = ("FVERIFYSEQ,FVERIFYDATE,FIsActivation,FSOURCETYPE,FSRCBILLNO,FSRCBILLID,"
                       "FTargetBillNO,FTargetBillID,FCURWRITTENOFFAMOUNTFOR,FPLANAMOUNTFOR,FCURRENCYID.FName")
            mr_rows = qd("AR_MatchRecord", MR_KEYS, ar_nos,
                         lambda c: f"(FSRCBILLNO in {_kd_in_clause(c)} or FTargetBillNO in {_kd_in_clause(c)}) and FCURWRITTENOFFAMOUNTFOR<>0",
                         limit=5000, chunk=15)
            alloc_by_ar = {n: {} for n in ar_nos}
            partners_all = set()
            for r in mr_rows:
                sb, tb = _kd_clean_s(r.get("FSRCBILLNO")), _kd_clean_s(r.get("FTargetBillNO"))
                seq = _kd_clean_s(r.get("FVERIFYSEQ"))
                amt = float(r.get("FCURWRITTENOFFAMOUNTFOR") or 0)
                for target in (sb, tb):
                    if target in alloc_by_ar and target != (tb if target == sb else sb):
                        other = tb if target == sb else sb
                        k = (seq, other, round(abs(amt), 2))
                        alloc_by_ar[target][k] = {
                            "vseq": r.get("FVERIFYSEQ"), "vdate": r.get("FVERIFYDATE"),
                            "active": r.get("FIsActivation"), "other_bill": other,
                            "src_bill": sb, "target_bill": tb, "amt": amt,
                        }
            for d in alloc_by_ar.values():
                for info in d.values():
                    if _kd_clean_s(info["other_bill"]):
                        partners_all.add(_kd_clean_s(info["other_bill"]))

            # Step 7: 核销对手【同时】去收款单表和应收单表查（不猜前缀，自动区分现金收款 vs 红字/折让/转销对冲）
            partners = sorted(partners_all)
            rec_rows = qd("AR_RECEIVEBILL",
                          "FID,FBillNo,FDATE,FREALRECAMOUNTFOR,FDOCUMENTSTATUS,FWRITTENOFFSTATUS,F_RDDX_TSYWFJ,F_RDDX_AttachmentCount",
                          partners, lambda c: f"FBillNo in {_kd_in_clause(c)}")
            off_ar_rows = qd("AR_receivable",
                             "FID,FBillNo,FDATE,FALLAMOUNTFOR,FCURRENCYID.FName,FDocumentStatus,FWRITTENOFFSTATUS,FCUSTOMERID.FName,FBillTypeID.FName",
                             partners, lambda c: f"FBillNo in {_kd_in_clause(c)}")
            rec_by_no = {_kd_clean_s(r["FBillNo"]): r for r in rec_rows if _kd_clean_s(r.get("FBillNo")) in partners_all}
            off_ar_by_no = {_kd_clean_s(r["FBillNo"]): r for r in off_ar_rows if _kd_clean_s(r.get("FBillNo")) in partners_all}

            # Step 8: 销售专用发票 IV_SALESIC 批查（注意：数电票常未做金蝶开票核销关联，附件 PDF 另在出库/订单附件中）
            os_nos = sorted(set(_kd_clean_s(r["FBillNo"]) for r in os_rows if _kd_clean_s(r.get("FBillNo"))))
            IV_KEYS = ("FBillNo,FDATE,FDOCUMENTSTATUS,FCUSTOMERID.FName,FSRCBILLTYPEID,FSRCBILLNO,"
                       "FSALESORDERNO,FINVOICENO,FIVNUMBER,FAFTERTOTALTAXFOR,F_RDDX_Attachments,F_RDDX_FBFJ")
            iv_rows = qd("IV_SALESIC", IV_KEYS, set(ar_nos) | set(os_nos),
                         lambda c: f"FSRCBILLNO in {_kd_in_clause(c)}", chunk=30)
            iv_rows2 = qd("IV_SALESIC", IV_KEYS, order_nos,
                          lambda c: f"FSALESORDERNO in {_kd_in_clause(c)}", chunk=30)
            iv_by_no = {}
            for r in iv_rows + iv_rows2:
                iv_by_no[_kd_clean_s(r.get("FBillNo"))] = r
            iv_uniq = list(iv_by_no.values())

            # Step 9: 标准附件面板 BOS_Attachment 补充（本账套应收链二开附件为主，标准面板多为 0，批量一次查完）
            panel_atts = {}
            bos_keys = self.clean_field_keys("BOS_Attachment",
                                            "FFileId,FAttachmentName,FAttachmentSize,FInterID,FBillType,FBillNo")
            bos_cols = bos_keys.split(",") if bos_keys else []
            for ftype, id_list in [
                ("AR_receivable", list(ar_fids.values())),
                ("SAL_OUTSTOCK", list(os_by_id.keys())),
                ("SAL_SaleOrder", [str(r["FID"]) for r in so_by_no.values() if r.get("FID")]),
                ("CRM_Contract", list(crm_by_id.keys())),
            ]:
                ids = sorted(set(_kd_clean_s(x) for x in id_list if _kd_clean_s(x)))
                if not ids:
                    continue
                for i in range(0, len(ids), 50):
                    raw = self.query("BOS_Attachment", bos_keys,
                                    filter_string=f"FBillType='{ftype}' and FInterID in {_kd_in_clause(ids[i:i+50])}",
                                    limit=1000)
                    for rr in raw or []:
                        d = dict(zip(bos_cols, rr))
                        if not d.get("FFileId"):
                            continue
                        iid = _kd_clean_s(d.get("FInterID"))
                        panel_atts.setdefault((ftype, iid), []).append(
                            {"file_id": str(d["FFileId"]), "file_name": d.get("FAttachmentName") or d["FFileId"],
                             "field": "BOS_Attachment"})

            # Step 10: 按样本组装并去重附件
            results = []
            for idx, n in enumerate(ar_nos, 1):
                ents = ar_map[n]
                my_os_ids = linked_os_by_ar[n]
                my_os_rows = [os_by_id[o] for o in my_os_ids if o in os_by_id]
                my_os_nos = sorted(set(_kd_clean_s(r["FBillNo"]) for r in my_os_rows if _kd_clean_s(r.get("FBillNo"))))
                my_order_nos = sorted(set(_kd_clean_s(e.get("FORDERNUMBER")) for e in ents
                                         if _kd_clean_s(e.get("FORDERNUMBER"))))
                my_so_rows = [so_by_no[o] for o in my_order_nos if o in so_by_no]
                my_crm_ids = set(_kd_clean_s(r["FContractId"]) for r in my_so_rows
                                 if _kd_clean_s(r.get("FContractId")) not in ("", "0", "None"))
                my_crm_rows = [crm_by_id[c] for c in my_crm_ids if c in crm_by_id]

                allocs = sorted(alloc_by_ar[n].values(), key=lambda x: (_kd_clean_s(x["vdate"]), x["other_bill"]))
                my_recs = [rec_by_no[p] for p in sorted(set(a["other_bill"] for a in allocs)) if p in rec_by_no]
                my_off_ars = [off_ar_by_no[p] for p in sorted(set(a["other_bill"] for a in allocs)) if p in off_ar_by_no]
                my_partners = set(a["other_bill"] for a in allocs)
                unmatched_partners = sorted(p for p in my_partners if p not in rec_by_no and p not in off_ar_by_no)

                my_ivs = []
                seen_iv = set()
                src_set = set([n]) | set(my_os_nos)
                ord_set = set(my_order_nos)
                for r in iv_uniq:
                    if (_kd_clean_s(r.get("FSRCBILLNO")) in src_set or _kd_clean_s(r.get("FSALESORDERNO")) in ord_set) and r.get("FBillNo") not in seen_iv:
                        seen_iv.add(r.get("FBillNo"))
                        my_ivs.append(r)

                # 非出库上游原应收单号（转销/红字上游，来自分录 FSourceBillNo）
                up_nos = sorted(set(_kd_clean_s(e.get("FSourceBillNo")) for e in ents
                                    if _kd_clean_s(e.get("FSOURCETYPE")) != "SAL_OUTSTOCK" and _kd_clean_s(e.get("FSourceBillNo"))))
                my_up_ars = [up_ar_by_no[u] for u in up_nos if u in up_ar_by_no]

                att_list, seen_fid = [], set()
                def add_att(items, src_label):
                    for it in items:
                        fid = it.get("file_id")
                        if fid and fid not in seen_fid:
                            seen_fid.add(fid)
                            att_list.append({**it, "source": src_label})

                add_att(_kd_parse_att_json([e.get("F_ora_Attachments") for e in ents], "F_ora_Attachments"),
                        f"应收单 {n} F_ora_Attachments")
                for r in panel_atts.get(("AR_receivable", ar_fids[n]), []):
                    add_att([r], f"应收单 {n} 标准面板")
                for od in my_os_rows:
                    obno = _kd_clean_s(od.get("FBillNo")) or _kd_clean_s(od.get("FID"))
                    for k in ("F_ora_Attachments", "F_ora_Attachments1", "F_ora_Attachments2"):
                        add_att(_kd_parse_att_json([od.get(k)], k), f"出库单 {obno} {k}")
                    for r in panel_atts.get(("SAL_OUTSTOCK", _kd_clean_s(od["FID"])), []):
                        add_att([r], f"出库单 {obno} 标准面板")
                for sd in my_so_rows:
                    sbno = _kd_clean_s(sd.get("FBillNo"))
                    for k in ("F_ora_Attachments", "F_ora_Attachment"):
                        add_att(_kd_parse_att_json([sd.get(k)], k), f"订单 {sbno} {k}")
                    for r in panel_atts.get(("SAL_SaleOrder", _kd_clean_s(sd["FID"])), []):
                        add_att([r], f"订单 {sbno} 标准面板")
                for cd in my_crm_rows:
                    cno = _kd_clean_s(cd.get("FBillNo"))
                    add_att(_kd_parse_att_json([cd.get("F_RDDX_XSHTHGFJ")], "F_RDDX_XSHTHGFJ"), f"合同 {cno} F_RDDX_XSHTHGFJ")
                    for r in panel_atts.get(("CRM_Contract", _kd_clean_s(cd["FID"])), []):
                        add_att([r], f"合同 {cno} 标准面板")
                for rd in my_recs:
                    rno = _kd_clean_s(rd.get("FBillNo"))
                    add_att(_kd_parse_att_json([rd.get("F_RDDX_TSYWFJ")], "F_RDDX_TSYWFJ"), f"收款单 {rno} F_RDDX_TSYWFJ")
                for iv in my_ivs:
                    ino = _kd_clean_s(iv.get("FBillNo"))
                    for k in ("F_RDDX_Attachments", "F_RDDX_FBFJ"):
                        add_att(_kd_parse_att_json([iv.get(k)], k), f"专用发票 {ino} {k}")

                first = ents[0] if ents else {}
                alloc_sum = round(sum(abs(a["amt"]) for a in allocs if a.get("active") in (True, 1, "1")), 2)
                item = {
                    "ar_no": n, "found_in_ar": bool(ents), "ar_fid": ar_fids[n],
                    "bill_status": first.get("FDocumentStatus"),
                    "wo_status": first.get("FWRITTENOFFSTATUS"), "open_status": first.get("FOPENSTATUS"),
                    "currency": first.get("FCURRENCYID.FName"), "customer": first.get("FCUSTOMERID.FName"),
                    "ar_date": first.get("FDATE"),
                    "entry_count": len(ents),
                    "qty_sum": round(sum(float(e.get("FPriceQty") or 0) for e in ents), 4),
                    "ar_amt_sum": round(sum(float(e.get("FALLAMOUNTFOR_D") or 0) for e in ents), 2),
                    "src_types": sorted(set(_kd_clean_s(e.get("FSOURCETYPE")) for e in ents if _kd_clean_s(e.get("FSOURCETYPE")))),
                    "outstock_nos": my_os_nos, "order_nos": my_order_nos,
                    "upstream_ar_nos": up_nos,
                    "upstream_ar_info": [(r.get("FBillNo"), r.get("FALLAMOUNTFOR"), r.get("FCUSTOMERID.FName")) for r in my_up_ars],
                    "crm_contract_nos": sorted(set(_kd_clean_s(r.get("FBillNo")) for r in my_crm_rows)),
                    "wo_alloc_sum_active": alloc_sum,
                    "allocations": allocs,
                    "receipts": [(r.get("FBillNo"), r.get("FDATE"), r.get("FREALRECAMOUNTFOR"), r.get("FDOCUMENTSTATUS")) for r in my_recs],
                    "offset_ar_bills": [(r.get("FBillNo"), r.get("FALLAMOUNTFOR"), r.get("FBillTypeID.FName")) for r in my_off_ars],
                    "unmatched_partners": unmatched_partners,
                    "iv_invoices": [(r.get("FBillNo"), r.get("FDATE"), r.get("FIVNUMBER") or _kd_clean_s(r.get("FINVOICENO")), r.get("FAFTERTOTALTAXFOR")) for r in my_ivs],
                    "attachment_count": len(att_list), "attachments": att_list,
                    "non_os_link_tables": non_os_table_by_ar[n],
                }

                if download and out_dir and att_list:
                    sdir = os.path.join(out_dir, n)
                    os.makedirs(sdir, exist_ok=True)
                    ok, fail = 0, []
                    for j, x in enumerate(att_list, 1):
                        safe_fn = re.sub(r'[\\/:*?"<>|]', "_", x["file_name"])
                        fp = os.path.join(sdir, f"{j:02d}_{safe_fn}")
                        try:
                            self.download_attachment(x["file_id"], save_path=fp)
                            ok += 1
                        except Exception as ex:
                            fail.append({"file": x["file_name"], "err": str(ex)[:120]})
                    item["download_ok"] = ok
                    item["download_fail"] = fail
                results.append(item)

            if out_dir:
                os.makedirs(out_dir, exist_ok=True)
                _payload = {"missing_ar_nos": missing_ar_nos, "elapsed_s": round(time.time() - t0, 2),
                            "api_calls": api_cnt[0], "samples": results}
                with open(os.path.join(out_dir, "trace_result.json"), "w", encoding="utf-8") as _f:
                    json.dump(_payload, _f, ensure_ascii=False, indent=2, default=str)
                _kd_write_trace_summary(results, os.path.join(out_dir, "trace_summary.csv"))
            return results
        finally:
            self.__dict__.pop("_raw_post", None)


    def trace_ap_batch(self, stock_nos, out_dir=None, download=False, include_standard_attachments=True):
        """采购入库单全链路批量只读抓取。

        以 STK_InStock.FBillNo 为入口，批查采购申请/委外申请、采购订单、收料单、
        应付单、付款申请、付款单和 AP_MatchRecord 核销对手，并汇总各环节附件。
        不依赖逐单 View；付款核销按应付单号及核销记录 FBILLNUMBER（采购订单号）归属，
        避免把合并付款单总额误当成本样本付款额。

        stock_nos: 采购入库单号列表；out_dir 指定时写 ap_trace_result.json / ap_trace_summary.csv；
        download=True 时下载至 out_dir/<入库单号>/，同批重复 file_id 直接复制本地文件；
        include_standard_attachments=True 时补查 BOS_Attachment 标准附件面板。
        """
        t0 = time.time()
        api_cnt = [0]
        orig_post = self._raw_post
        def _count_post(svc, payload):
            api_cnt[0] += 1
            return orig_post(svc, payload)
        self._raw_post = _count_post
        try:
            stock_nos = list(dict.fromkeys(_kd_clean_s(x) for x in (stock_nos or [])
                                           if _kd_clean_s(x) and _kd_clean_s(x) not in ("/", "总账录入")))
            if not stock_nos:
                return []

            def qd(form_id, keys, values, build_filt, limit=2000, chunk=60):
                vals = sorted(set(_kd_clean_s(v) for v in values if _kd_clean_s(v)))
                rows = []
                for i in range(0, len(vals), chunk):
                    rows.extend(self.query_dicts(form_id, keys,
                        filter_string=build_filt(vals[i:i + chunk]), limit=limit))
                return rows

            def by_fid(rows):
                out = {}
                for r in rows:
                    fid = _kd_clean_s(r.get("FID"))
                    if fid and fid not in out:
                        out[fid] = r
                return out

            # 1. 入库分录：FPOOrderNo / FSRCBillNo 已足够追上游，无需逐张 View。
            STK_KEYS = ("FID,FBillNo,FDate,FDocumentStatus,FSupplierId.FName,FBillTypeID.FName,"
                        "FCURRENCYID.FName,FBillAllAmount,FAllAmount,FRealQty,FPOOrderNo,"
                        "FSRCBILLTYPEID,FSRCBillNo,F_ora_Attachments")
            stk_rows = qd("STK_InStock", STK_KEYS, stock_nos,
                          lambda c: f"FBillNo in {_kd_in_clause(c)}", chunk=30)
            stk_by_no = {n: [] for n in stock_nos}
            for r in stk_rows:
                no = _kd_clean_s(r.get("FBillNo"))
                if no in stk_by_no:
                    stk_by_no[no].append(r)
            missing_stock_nos = [n for n in stock_nos if not stk_by_no[n]]
            stk_heads = by_fid(stk_rows)

            # 2. 应付分录：同一入库可拆多张应付；一张应付也可合并多张入库。
            AP_KEYS = ("FID,FBillNo,FDATE,FDOCUMENTSTATUS,FSUPPLIERID.FName,FBillTypeID.FName,"
                       "FCURRENCYID.FName,FALLAMOUNTFOR,FALLAMOUNTFOR_D,FNOTWRITTENOFFAMOUNTFOR,"
                       "FWRITTENOFFSTATUS,FOPENSTATUS,FSourceBillNo,FSOURCETYPE,FORDERNUMBER,"
                       "FPriceQty,F_ora_Attachments")
            ap_rows = qd("AP_PAYABLE", AP_KEYS, stock_nos,
                         lambda c: f"FSourceBillNo in {_kd_in_clause(c)}", chunk=30)
            ap_by_stock = {n: [] for n in stock_nos}
            for r in ap_rows:
                no = _kd_clean_s(r.get("FSourceBillNo"))
                if no in ap_by_stock:
                    ap_by_stock[no].append(r)
            ap_heads = by_fid(ap_rows)
            ap_nos_all = sorted(set(_kd_clean_s(r.get("FBillNo")) for r in ap_rows
                                    if _kd_clean_s(r.get("FBillNo"))))

            # 3. 订单、收料与不同业务类型的上游申请。
            order_nos = sorted(set(_kd_clean_s(r.get("FPOOrderNo")) for r in stk_rows
                                   if _kd_clean_s(r.get("FPOOrderNo"))) |
                               set(_kd_clean_s(r.get("FORDERNUMBER")) for r in ap_rows
                                   if _kd_clean_s(r.get("FORDERNUMBER"))))
            PO_KEYS = ("FID,FBillNo,FDate,FDocumentStatus,FBillTypeID.FName,FSupplierId.FName,"
                       "FPurchaseOrgId.FName,FSourceBillNo,F_ora_SourceBillNo,FSrcBillTypeId,"
                       "FSrcBillNo,FAllAmount,F_ora_Attachments")
            po_rows = qd("PUR_PurchaseOrder", PO_KEYS, order_nos,
                         lambda c: f"FBillNo in {_kd_in_clause(c)}")
            po_by_no = {}
            po_sources = {}
            for r in po_rows:
                no = _kd_clean_s(r.get("FBillNo"))
                if no and no not in po_by_no:
                    po_by_no[no] = r
                form = _kd_clean_s(r.get("FSrcBillTypeId"))
                src = _kd_clean_s(r.get("FSrcBillNo"))
                if form and src and no:
                    po_sources.setdefault(no, set()).add((form, src))

            receive_pairs = set()
            for r in stk_rows:
                if _kd_clean_s(r.get("FSRCBILLTYPEID")) == "PUR_ReceiveBill":
                    src = _kd_clean_s(r.get("FSRCBillNo"))
                    if src:
                        receive_pairs.add((_kd_clean_s(r.get("FBillNo")), src))
            receive_nos = sorted(set(x[1] for x in receive_pairs))
            RECEIVE_KEYS = ("FID,FBillNo,FDate,FDocumentStatus,FSupplierId.FName,FBillAllAmount,"
                            "FOrderBillNo,FSrcFormId,FSrcBillNo,F_ora_Attachments")
            receive_rows = qd("PUR_ReceiveBill", RECEIVE_KEYS, receive_nos,
                              lambda c: f"FBillNo in {_kd_in_clause(c)}")
            receive_by_no = {}
            for r in receive_rows:
                no = _kd_clean_s(r.get("FBillNo"))
                if no and no not in receive_by_no:
                    receive_by_no[no] = r

            upstream_pairs = set(x for values in po_sources.values() for x in values)
            upstream_by_form_no = {}
            UPSTREAM_KEYS = {
                "PUR_Requisition": "FID,FBillNo,FApplicationDate,FDocumentStatus,FBillTypeID.FName,F_PUB_Attachments",
                "SUB_SUBREQORDER": "FID,FBillNo,FDATE,FDocumentStatus",
                "SAL_SaleOrder": "FID,FBillNo,FDate,FDocumentStatus,F_ora_Attachments,F_ora_Attachment",
            }
            for form, keys in UPSTREAM_KEYS.items():
                nums = sorted(set(no for f, no in upstream_pairs if f == form))
                rows = qd(form, keys, nums, lambda c: f"FBillNo in {_kd_in_clause(c)}")
                for r in rows:
                    no = _kd_clean_s(r.get("FBillNo"))
                    if no and (form, no) not in upstream_by_form_no:
                        upstream_by_form_no[(form, no)] = r

            # 4. 应付核销：AP_MatchRecord 无 FIsActivation，不套用 AR 的生效字段。
            MR_KEYS = ("FVERIFYSEQ,FVERIFYDATE,FSRCBILLNO,FSRCBILLID,FTargetBillNO,FTargetBillID,"
                       "FCURWRITTENOFFAMOUNTFOR,FWRITTENOFFAMOUNTFOR,FNOTWRITTENOFFAMOUNTFOR,"
                       "FSRCDATE,FALLAMOUNTFOR,FBILLNUMBER")
            mr_rows = qd("AP_MatchRecord", MR_KEYS, ap_nos_all,
                         lambda c: f"(FSRCBILLNO in {_kd_in_clause(c)} or FTargetBillNO in {_kd_in_clause(c)}) and FCURWRITTENOFFAMOUNTFOR<>0",
                         limit=5000, chunk=30)
            alloc_by_ap = {n: {} for n in ap_nos_all}
            partners_all = set()
            for r in mr_rows:
                sb = _kd_clean_s(r.get("FSRCBILLNO"))
                tb = _kd_clean_s(r.get("FTargetBillNO"))
                amt = float(r.get("FCURWRITTENOFFAMOUNTFOR") or 0)
                for target, other in ((sb, tb), (tb, sb)):
                    # 应付单表头汇总行常 FTargetBillNO 为空；只保留有对手的一侧，避免双计。
                    if target not in alloc_by_ap or not other or target == other:
                        continue
                    key = (_kd_clean_s(r.get("FVERIFYSEQ")), other, round(abs(amt), 2))
                    new_alloc = {
                        "vseq": r.get("FVERIFYSEQ"), "vdate": r.get("FVERIFYDATE"),
                        "ap_no": target, "other_bill": other, "amt": amt,
                        "order_no": _kd_clean_s(r.get("FBILLNUMBER")),
                    }
                    old = alloc_by_ap[target].get(key)
                    # 同一核销的正反行只有一侧带 FBILLNUMBER；保留订单号和与目标应付同向的金额。
                    if old and old.get("order_no") and not new_alloc["order_no"]:
                        continue
                    alloc_by_ap[target][key] = new_alloc
            for values in alloc_by_ap.values():
                for a in values.values():
                    if a["other_bill"]:
                        partners_all.add(a["other_bill"])

            # 5. 对手同时查付款单和应付单；其他往来对冲单进入其他核销对手，不冒充现金付款。
            PAY_KEYS = ("FID,FBillNo,FDATE,FDOCUMENTSTATUS,FPAYAMOUNTFOR,FWRITTENOFFSTATUS,"
                        "F_ora_Supplier.FName,F_RDDX_FKFJ,F_RDDX_AttachmentCount,FSRCBILLNO,"
                        "FSOURCETYPE,FREALPAYAMOUNT_S,FPURCHASEORDERNO")
            pay_rows = qd("AP_PAYBILL", PAY_KEYS, partners_all,
                          lambda c: f"FBillNo in {_kd_in_clause(c)}")
            pay_by_no = {}
            for r in pay_rows:
                no = _kd_clean_s(r.get("FBillNo"))
                if no in partners_all and no not in pay_by_no:
                    pay_by_no[no] = r
            OFFAP_KEYS = ("FID,FBillNo,FDATE,FDOCUMENTSTATUS,FALLAMOUNTFOR,FWRITTENOFFSTATUS,"
                          "FSUPPLIERID.FName,FBillTypeID.FName,F_ora_Attachments")
            offap_rows = qd("AP_PAYABLE", OFFAP_KEYS, partners_all,
                            lambda c: f"FBillNo in {_kd_in_clause(c)}")
            offap_by_no = {}
            for r in offap_rows:
                no = _kd_clean_s(r.get("FBillNo"))
                if no in partners_all and no not in offap_by_no:
                    offap_by_no[no] = r

            apply_pairs = set()
            for pay_no, r in pay_by_no.items():
                if _kd_clean_s(r.get("FSOURCETYPE")) == "CN_PAYAPPLY" and _kd_clean_s(r.get("FSRCBILLNO")):
                    apply_pairs.add((pay_no, _kd_clean_s(r.get("FSRCBILLNO"))))
            apply_nos = sorted(set(x[1] for x in apply_pairs))
            apply_rows = qd("CN_PAYAPPLY",
                            "FBillNo,FDATE,FDOCUMENTSTATUS,FAPPLYAMOUNTFOR_H,FPAYAMOUNTFOR_H,FSOURCETYPE,FSRCBILLNO",
                            apply_nos, lambda c: f"FBillNo in {_kd_in_clause(c)}")
            apply_by_no = {}
            for r in apply_rows:
                no = _kd_clean_s(r.get("FBillNo"))
                if no and no not in apply_by_no:
                    apply_by_no[no] = r

            # 6. 标准附件面板只补充文件清单；主体附件来自各表单二开字段。
            ATT_KEYS = {
                "STK_InStock": ["F_ora_Attachments"], "PUR_ReceiveBill": ["F_ora_Attachments"],
                "PUR_PurchaseOrder": ["F_ora_Attachments"], "PUR_Requisition": ["F_PUB_Attachments"],
                "SAL_SaleOrder": ["F_ora_Attachments", "F_ora_Attachment"],
                "AP_PAYABLE": ["F_ora_Attachments"], "AP_PAYBILL": ["F_RDDX_FKFJ"],
            }
            custom_att = {}
            all_docs = {}
            for coll, form in ((stk_heads, "STK_InStock"), (receive_by_no, "PUR_ReceiveBill"),
                               (po_by_no, "PUR_PurchaseOrder"), (ap_heads, "AP_PAYABLE"),
                               (pay_by_no, "AP_PAYBILL"), (offap_by_no, "AP_PAYABLE")):
                for key, row in coll.items():
                    fid = _kd_clean_s(row.get("FID"))
                    if fid:
                        all_docs[(form, fid)] = row
            for (form, no), row in upstream_by_form_no.items():
                fid = _kd_clean_s(row.get("FID"))
                if fid:
                    all_docs[(form, fid)] = row
            for (form, fid), row in all_docs.items():
                items = []
                for key in ATT_KEYS.get(form, []):
                    items.extend(_kd_parse_att_json([row.get(key)], key))
                custom_att[(form, fid)] = items

            panel_att = {}
            if include_standard_attachments and all_docs:
                bos_keys = self.clean_field_keys("BOS_Attachment",
                    "FFileId,FAttachmentName,FAttachmentSize,FInterID,FBillType,FBillNo")
                bos_cols = bos_keys.split(",") if bos_keys else []
                for form in sorted(set(f for f, _ in all_docs)):
                    ids = sorted(fid for f, fid in all_docs if f == form)
                    for i in range(0, len(ids), 50):
                        raw = self.query("BOS_Attachment", bos_keys,
                            filter_string=f"FBillType='{form}' and FInterID in {_kd_in_clause(ids[i:i+50])}", limit=1000)
                        for rr in raw or []:
                            d = dict(zip(bos_cols, rr))
                            if d.get("FFileId"):
                                panel_att.setdefault((form, _kd_clean_s(d.get("FInterID"))), []).append({
                                    "file_id": str(d["FFileId"]),
                                    "file_name": d.get("FAttachmentName") or d["FFileId"],
                                    "field": "BOS_Attachment"})

            results = []
            download_cache = {}
            for stock_no in stock_nos:
                ents = stk_by_no[stock_no]
                first = ents[0] if ents else {}
                my_ap_rows = ap_by_stock[stock_no]
                my_ap_nos = sorted(set(_kd_clean_s(r.get("FBillNo")) for r in my_ap_rows
                                       if _kd_clean_s(r.get("FBillNo"))))
                my_orders = sorted(set(_kd_clean_s(r.get("FPOOrderNo")) for r in ents
                                       if _kd_clean_s(r.get("FPOOrderNo"))) |
                                   set(_kd_clean_s(r.get("FORDERNUMBER")) for r in my_ap_rows
                                       if _kd_clean_s(r.get("FORDERNUMBER"))))
                my_receives = sorted(set(src for stk, src in receive_pairs if stk == stock_no))
                my_upstream = sorted(set(x for o in my_orders for x in po_sources.get(o, set())))

                # 只归集本样本订单的核销金额；单应付单且订单号为空时允许兜底归属。
                allocs = []
                for ap_no in my_ap_nos:
                    for a in alloc_by_ap.get(ap_no, {}).values():
                        if a["order_no"] in my_orders or (not a["order_no"] and len(my_ap_nos) == 1):
                            allocs.append(a)
                allocs.sort(key=lambda a: (_kd_clean_s(a["vdate"]), a["ap_no"], a["other_bill"]))
                partner_nos = sorted(set(a["other_bill"] for a in allocs if a["other_bill"]))
                my_pays = [pay_by_no[p] for p in partner_nos if p in pay_by_no]
                my_offaps = [offap_by_no[p] for p in partner_nos if p in offap_by_no]
                other_offsets = sorted(p for p in partner_nos if p not in pay_by_no and p not in offap_by_no)
                my_pay_nos = set(_kd_clean_s(r.get("FBillNo")) for r in my_pays)
                my_applies = sorted(set(src for pay, src in apply_pairs if pay in my_pay_nos))

                att_list, seen_att = [], set()
                def add_doc(form, row, label):
                    fid = _kd_clean_s((row or {}).get("FID"))
                    if not fid:
                        return
                    for it in custom_att.get((form, fid), []) + panel_att.get((form, fid), []):
                        file_id = it.get("file_id")
                        if file_id and file_id not in seen_att:
                            seen_att.add(file_id)
                            att_list.append({**it, "source": label})
                for r in ents:
                    add_doc("STK_InStock", r, f"入库单 {stock_no}")
                for no in my_receives:
                    add_doc("PUR_ReceiveBill", receive_by_no.get(no), f"收料单 {no}")
                for no in my_orders:
                    add_doc("PUR_PurchaseOrder", po_by_no.get(no), f"采购订单 {no}")
                for form, no in my_upstream:
                    add_doc(form, upstream_by_form_no.get((form, no)), f"上游单据 {form} {no}")
                for no in my_ap_nos:
                    row = next((r for r in my_ap_rows if _kd_clean_s(r.get("FBillNo")) == no), None)
                    add_doc("AP_PAYABLE", row, f"应付单 {no}")
                for r in my_pays:
                    add_doc("AP_PAYBILL", r, f"付款单 {_kd_clean_s(r.get('FBillNo'))}")
                for r in my_offaps:
                    add_doc("AP_PAYABLE", r, f"对冲应付单 {_kd_clean_s(r.get('FBillNo'))}")

                ap_detail = []
                for no in my_ap_nos:
                    rows = [r for r in my_ap_rows if _kd_clean_s(r.get("FBillNo")) == no]
                    h = next((r for r in rows if _kd_clean_s(r.get("FID")) in ap_heads), rows[0] if rows else {})
                    ap_detail.append({
                        "ap_no": no, "date": h.get("FDATE"), "status": h.get("FDOCUMENTSTATUS"),
                        "wo_status": h.get("FWRITTENOFFSTATUS"),
                        "head_amount": h.get("FALLAMOUNTFOR"),
                        "linked_amount": round(sum(float(r.get("FALLAMOUNTFOR_D") or 0) for r in rows), 2),
                        "head_unwritten_amount": h.get("FNOTWRITTENOFFAMOUNTFOR"),
                    })
                item = {
                    "stock_no": stock_no, "found_in_stock": bool(ents),
                    "stock_fid": _kd_clean_s(first.get("FID")),
                    "supplier": first.get("FSupplierId.FName"), "stock_type": first.get("FBillTypeID.FName"),
                    "stock_date": first.get("FDate"), "bill_status": first.get("FDocumentStatus"),
                    "currency": first.get("FCURRENCYID.FName") or (my_ap_rows[0].get("FCURRENCYID.FName") if my_ap_rows else ""),
                    "stock_amount": round(sum(float(r.get("FAllAmount") or 0) for r in ents), 2),
                    "qty_sum": round(sum(float(r.get("FRealQty") or 0) for r in ents), 4),
                    "entry_count": len(ents), "receive_nos": my_receives, "order_nos": my_orders,
                    "upstream_sources": [{"form_id": f, "bill_no": n,
                        "found": (f, n) in upstream_by_form_no} for f, n in my_upstream],
                    "payable_nos": my_ap_nos, "payables": ap_detail,
                    "payable_linked_amount_sum": round(sum(float(r.get("FALLAMOUNTFOR_D") or 0) for r in my_ap_rows), 2),
                    "wo_alloc_sum": round(sum(abs(a["amt"]) for a in allocs), 2),
                    "allocations": allocs,
                    "payments": [{"pay_no": _kd_clean_s(r.get("FBillNo")), "date": r.get("FDATE"),
                        "head_pay_amount": r.get("FPAYAMOUNTFOR"), "status": r.get("FDOCUMENTSTATUS"),
                        "pay_apply_no": _kd_clean_s(r.get("FSRCBILLNO"))} for r in my_pays],
                    "offset_payables": [{"ap_no": _kd_clean_s(r.get("FBillNo")), "date": r.get("FDATE"),
                        "amount": r.get("FALLAMOUNTFOR"), "bill_type": r.get("FBillTypeID.FName")} for r in my_offaps],
                    "other_writeoff_nos": other_offsets,
                    "pay_applies": [{"apply_no": n, "date": (apply_by_no.get(n) or {}).get("FDATE"),
                        "status": (apply_by_no.get(n) or {}).get("FDOCUMENTSTATUS"),
                        "apply_amount": (apply_by_no.get(n) or {}).get("FAPPLYAMOUNTFOR_H")} for n in my_applies],
                    "attachment_count": len(att_list), "attachments": att_list,
                }
                item["stock_ap_amount_diff"] = round(item["stock_amount"] - item["payable_linked_amount_sum"], 2)
                item["unpaid_link_amount"] = round(item["payable_linked_amount_sum"] - item["wo_alloc_sum"], 2)

                if download and out_dir and att_list:
                    sdir = os.path.join(out_dir, stock_no)
                    os.makedirs(sdir, exist_ok=True)
                    ok, fail = 0, []
                    for j, att in enumerate(att_list, 1):
                        safe_fn = re.sub(r'[\\/:*?"<>|]', "_", att["file_name"])
                        fp = os.path.join(sdir, f"{j:02d}_{safe_fn}")
                        try:
                            if att["file_id"] in download_cache:
                                shutil.copyfile(download_cache[att["file_id"]], fp)
                            else:
                                self.download_attachment(att["file_id"], save_path=fp)
                                download_cache[att["file_id"]] = fp
                            ok += 1
                        except Exception as ex:
                            fail.append({"file": att["file_name"], "err": str(ex)[:160]})
                    item["download_ok"] = ok
                    item["download_fail"] = fail
                results.append(item)

            if out_dir:
                os.makedirs(out_dir, exist_ok=True)
                with open(os.path.join(out_dir, "ap_trace_result.json"), "w", encoding="utf-8") as f:
                    json.dump({"missing_stock_nos": missing_stock_nos,
                               "elapsed_s": round(time.time() - t0, 2), "api_calls": api_cnt[0],
                               "samples": results}, f, ensure_ascii=False, indent=2, default=str)
                _kd_write_ap_trace_summary(results, os.path.join(out_dir, "ap_trace_summary.csv"))
            return results
        finally:
            self.__dict__.pop("_raw_post", None)


# ======================= 应收全链路模块级辅助与快捷入口 =======================

TRACE_SUMMARY_FIELDS = ["ar_no", "found_in_ar", "customer", "currency", "ar_amt_sum", "bill_status",
                        "wo_status", "open_status", "outstock_count", "order_count", "attachment_count",
                        "receipt_count", "offset_ar_count", "unmatched_count", "upstream_ar_nos",
                        "download_ok", "download_fail_count"]


def _kd_write_trace_summary(results, path):
    """输出紧凑摘要表（每样本一行），供模型/人工直接读取，避免读取大体量 trace_result.json。"""
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=TRACE_SUMMARY_FIELDS)
        w.writeheader()
        for r in results:
            w.writerow({
                "ar_no": r.get("ar_no"), "found_in_ar": r.get("found_in_ar"),
                "customer": r.get("customer"), "currency": r.get("currency"), "ar_amt_sum": r.get("ar_amt_sum"),
                "bill_status": r.get("bill_status"), "wo_status": r.get("wo_status"), "open_status": r.get("open_status"),
                "outstock_count": len(r.get("outstock_nos") or []), "order_count": len(r.get("order_nos") or []),
                "attachment_count": r.get("attachment_count"), "receipt_count": len(r.get("receipts") or []),
                "offset_ar_count": len(r.get("offset_ar_bills") or []),
                "unmatched_count": len(r.get("unmatched_partners") or []),
                "upstream_ar_nos": ";".join(r.get("upstream_ar_nos") or []),
                "download_ok": r.get("download_ok", ""),
                "download_fail_count": len(r.get("download_fail") or []),
            })


def _kd_in_clause(vals):
    """生成 SQL IN (...) 字面量；自动剔除空白/'/'/'None'，防止 ' ' 匹配空白占位单。"""
    clean = []
    for v in vals or []:
        s = str(v).strip() if v is not None else ""
        if s and s not in ("/", "None"):
            s = s.replace("'", "''")
            if s not in clean:
                clean.append(s)
    return "(" + ",".join("'" + s + "'" for s in clean) + ")"


def _kd_clean_s(s):
    return str(s).strip() if s is not None else ""


def _kd_parse_att_json(values, field_key):
    """解析二开附件控件 JSON 字符串（兼容数组、单对象和 FileInfos/Files 包装）。"""
    out = []
    for v in values or []:
        if not v or str(v).strip() in ("", "[]"):
            continue
        try:
            arr = json.loads(v)
            if isinstance(arr, dict):
                arr = arr.get("FileInfos") or arr.get("Files") or [arr]
            if not isinstance(arr, list):
                continue
            for it in arr:
                if isinstance(it, dict):
                    fid = it.get("ServerFileName") or it.get("FFileID") or it.get("FileId")
                    fn = it.get("FileName") or it.get("AliasFileName") or fid
                    if fid:
                        out.append({"file_id": str(fid), "file_name": str(fn), "field": field_key})
        except Exception:
            continue
    return out


AP_TRACE_SUMMARY_FIELDS = ["stock_no", "found_in_stock", "supplier", "stock_type", "currency",
    "stock_amount", "payable_linked_amount_sum", "stock_ap_amount_diff", "wo_alloc_sum",
    "unpaid_link_amount", "receive_count", "order_count", "payable_count", "payment_count",
    "offset_payable_count", "other_writeoff_count", "pay_apply_count", "attachment_count",
    "download_ok", "download_fail_count"]


def _kd_write_ap_trace_summary(results, path):
    """采购链路紧凑摘要：模型优先读此 CSV，不整读 ap_trace_result.json。"""
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=AP_TRACE_SUMMARY_FIELDS)
        w.writeheader()
        for r in results:
            w.writerow({
                "stock_no": r.get("stock_no"), "found_in_stock": r.get("found_in_stock"),
                "supplier": r.get("supplier"), "stock_type": r.get("stock_type"),
                "currency": r.get("currency"), "stock_amount": r.get("stock_amount"),
                "payable_linked_amount_sum": r.get("payable_linked_amount_sum"),
                "stock_ap_amount_diff": r.get("stock_ap_amount_diff"),
                "wo_alloc_sum": r.get("wo_alloc_sum"), "unpaid_link_amount": r.get("unpaid_link_amount"),
                "receive_count": len(r.get("receive_nos") or []),
                "order_count": len(r.get("order_nos") or []),
                "payable_count": len(r.get("payable_nos") or []),
                "payment_count": len(r.get("payments") or []),
                "offset_payable_count": len(r.get("offset_payables") or []),
                "other_writeoff_count": len(r.get("other_writeoff_nos") or []),
                "pay_apply_count": len(r.get("pay_applies") or []),
                "attachment_count": r.get("attachment_count"),
                "download_ok": r.get("download_ok", ""),
                "download_fail_count": len(r.get("download_fail") or []),
            })


def trace_ap_batch(stock_nos, account_key="ap_default", out_dir=None, download=False,
                   include_standard_attachments=True):
    """模块级采购全链路快捷入口，默认使用通用账号 ap_default。"""
    cli = get_account_client(account_key)
    return cli.trace_ap_batch(stock_nos, out_dir=out_dir, download=download,
                              include_standard_attachments=include_standard_attachments)


def trace_ar_batch(ar_nos, account_key="ar_default", out_dir=None, download=False):
    """模块级快捷函数：自动 get_account_client(account_key) 后调用 cli.trace_ar_batch(...)。"""
    cli = get_account_client(account_key)
    return cli.trace_ar_batch(ar_nos, out_dir=out_dir, download=download)



# ======================= 多账号会话池 =======================

def get_account_client(account_key, force_relogin=False, allow_kick=False):
    """
    获取指定账号的 KingdeeClient（复用独立会话，失效自动非顶人重登）。
    返回类型统一为 KingdeeClient；本次是否新登录见 client.last_login_response（复用缓存时为 None）。
    抛 LoginConflictError 时必须停下询问用户，不可自行改传 allow_kick=True。
    """
    cfg = load_accounts_config()
    accs = cfg.get("accounts", {})
    if account_key not in accs:
        for k, v in accs.items():
            if v.get("username") == account_key:
                account_key = k
                break
        else:
            raise KeyError("未找到账号: " + account_key)

    acc = accs[account_key]
    os.makedirs(SESSIONS_DIR, exist_ok=True)
    sess_path = os.path.join(SESSIONS_DIR, f"{account_key}.json")

    cli = KingdeeClient(base_url=cfg["base_url"], acct_id=cfg["acct_id"],
                        lcid=cfg.get("lcid", 2052), username=acc["username"],
                        password=acc["password"])
    cli.account_key = account_key

    if not force_relogin and os.path.exists(sess_path):
        try:
            with open(sess_path, "r", encoding="utf-8") as f:
                saved = json.load(f)
            cli.set_cookies(saved.get("cookies") or {})
            probe = cli.query("BD_Currency", "FCurrencyID", limit=1)
            if isinstance(probe, list):
                return cli
        except Exception:
            pass

    cli.login(allow_kick=allow_kick)
    cli.save_session(sess_path)
    return cli


# ======================= 命令行入口 =======================

def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="金蝶云星空 WebAPI 只读核查客户端")
    sub = p.add_subparsers(dest="cmd", required=True)

    sub.add_parser("wifi", help="检查金蝶端口与 WLAN 状态（默认不自动切换 WiFi）")

    sp = sub.add_parser("login", help="非顶人登录指定账号并缓存会话")
    sp.add_argument("account", help="账号键名：配置文件 accounts 下的键名，如 ar_default / ap_default")
    sp.add_argument("--fresh", action="store_true", help="强制重新登录（仍然非顶人）")

    sp = sub.add_parser("query", help="ExecuteBillQuery 列表查询")
    sp.add_argument("account")
    sp.add_argument("form_id")
    sp.add_argument("field_keys")
    sp.add_argument("--filter", default="")
    sp.add_argument("--order", default="")
    sp.add_argument("--limit", type=int, default=200)
    sp.add_argument("--start", type=int, default=0)
    sp.add_argument("--all", action="store_true", help="自动分页拉全量（上限5万行）")

    sp = sub.add_parser("fields", help="列出表单字段标识、中文名与物理表名")
    sp.add_argument("account")
    sp.add_argument("form_id")
    sp.add_argument("--grep", default="", help="按关键字过滤字段标识/中文名")

    sp = sub.add_parser("view", help="View 单据详情")
    sp.add_argument("account")
    sp.add_argument("form_id")
    sp.add_argument("--id", default=None)
    sp.add_argument("--number", default=None)

    sp = sub.add_parser("attachments", help="列出单据附件（file_id/file_name）")
    sp.add_argument("account")
    sp.add_argument("form_id")
    sp.add_argument("--id", default=None)
    sp.add_argument("--number", default=None)

    sp = sub.add_parser("download", help="下载附件原件到本地")
    sp.add_argument("account")
    sp.add_argument("file_id")
    sp.add_argument("--out", required=True, help="保存目录或文件完整路径")

    sp = sub.add_parser("trace", help="应收单全链路批量抓取（合同/订单/出库/核销/附件清单，默认下载附件）")
    sp.add_argument("account")
    sp.add_argument("out_dir", help="结果 JSON 与附件输出目录")
    sp.add_argument("ar_nos", nargs="+", help="应收单号列表（一个或多个）")
    sp.add_argument("--no-download", action="store_true", help="只抓链路、清单与附件信息，不下载附件原件")

    sp = sub.add_parser("trace-ap", help="采购入库全链路批量抓取（申请/订单/收料/应付/付款/附件）")
    sp.add_argument("account")
    sp.add_argument("out_dir", help="结果 JSON、摘要 CSV 与附件输出目录")
    sp.add_argument("stock_nos", nargs="+", help="采购入库单号列表（STK_InStock.FBillNo）")
    sp.add_argument("--no-download", action="store_true", help="只抓链路和附件清单，不下载原件")
    sp.add_argument("--no-standard-attachments", action="store_true", help="不补查 BOS_Attachment 标准附件面板")

    args = p.parse_args()

    if args.cmd == "wifi":
        print(json.dumps(ensure_kingdee_network(), ensure_ascii=False))
        return

    if args.cmd == "login":
        cli = get_account_client(args.account, force_relogin=args.fresh)
        print(json.dumps({"ok": True, "account": cli.account_key,
                          "reused_session": cli.last_login_response is None,
                          "user": (cli.last_login_response or {}).get("Context", {}).get("UserName")
                          or cli.username}, ensure_ascii=False))
        return

    cli = get_account_client(args.account)
    if args.cmd == "query":
        res = cli.query_all(args.form_id, args.field_keys, args.filter, args.order) if args.all else \
            cli.query(args.form_id, args.field_keys, args.filter, args.order, args.limit, args.start)
        print(json.dumps(res, ensure_ascii=False))
    elif args.cmd == "fields":
        fields = cli.list_fields(args.form_id)
        if args.grep:
            fields = [f for f in fields if args.grep.lower() in (f["key"] or "").lower()
                      or args.grep.lower() in (f["name"] or "").lower()]
        print(json.dumps(fields, ensure_ascii=False))
    elif args.cmd == "view":
        print(json.dumps(cli.view(args.form_id, id=args.id, number=args.number), ensure_ascii=False))
    elif args.cmd == "attachments":
        print(json.dumps(cli.list_attachments(args.form_id, id=args.id, number=args.number), ensure_ascii=False))
    elif args.cmd == "trace":
        results = cli.trace_ar_batch(args.ar_nos, out_dir=args.out_dir, download=not args.no_download)
        brief = [{"ar_no": r["ar_no"], "found_in_ar": r["found_in_ar"], "entry_count": r["entry_count"],
                  "outstock_count": len(r["outstock_nos"]), "order_count": len(r["order_nos"]),
                  "upstream_ar_nos": r["upstream_ar_nos"], "wo_status": r["wo_status"],
                  "receipt_count": len(r["receipts"]), "offset_ar_count": len(r["offset_ar_bills"]),
                  "unmatched_partners": r["unmatched_partners"], "crm_contract_nos": r["crm_contract_nos"],
                  "attachment_count": r["attachment_count"], "download_ok": r.get("download_ok", 0)} for r in results]
        print(json.dumps({"out_dir": os.path.abspath(args.out_dir),
                          "trace_summary_csv": os.path.join(os.path.abspath(args.out_dir), "trace_summary.csv"),
                          "trace_result_json": os.path.join(os.path.abspath(args.out_dir), "trace_result.json"),
                          "samples": brief}, ensure_ascii=False, indent=2))
    elif args.cmd == "trace-ap":
        results = cli.trace_ap_batch(args.stock_nos, out_dir=args.out_dir,
            download=not args.no_download,
            include_standard_attachments=not args.no_standard_attachments)
        brief = [{"stock_no": r["stock_no"], "found": r["found_in_stock"],
                  "orders": r["order_nos"], "payables": r["payable_nos"],
                  "payable_amount": r["payable_linked_amount_sum"],
                  "allocated": r["wo_alloc_sum"], "unpaid": r["unpaid_link_amount"],
                  "payments": len(r["payments"]), "offset_payables": len(r["offset_payables"]),
                  "other_writeoffs": r["other_writeoff_nos"],
                  "attachments": r["attachment_count"], "download_ok": r.get("download_ok", 0)} for r in results]
        print(json.dumps({"out_dir": os.path.abspath(args.out_dir),
                          "ap_trace_summary_csv": os.path.join(os.path.abspath(args.out_dir), "ap_trace_summary.csv"),
                          "ap_trace_result_json": os.path.join(os.path.abspath(args.out_dir), "ap_trace_result.json"),
                          "samples": brief}, ensure_ascii=False, indent=2))
    elif args.cmd == "download":
        cli.download_attachment(args.file_id, save_path=args.out)
        saved = cli.last_saved_path
        print(json.dumps({"ok": True, "saved_to": saved,
                          "size": os.path.getsize(saved)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
