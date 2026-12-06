import argparse
import http.client
import json
import random
import time
import urllib.parse
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

ROOT_DIR = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG = ROOT_DIR / "config" / "accounts.json"
DEFAULT_OUTPUT = ROOT_DIR / "output" / "qyyjt_demo_top50.xlsx"

BASE_HEADERS = {
    "accept": "*/*",
    "accept-language": "zh-CN,zh;q=0.9,en;q=0.8",
    "client": "pc-web;pro",
    "terminal": "pc-web;pro",
    "system": "new",
    "system1": "Windows NT 10.0; Win64; x64;Chrome;158.0.0.0",
    "ver": "20261125",
    "connection": "keep-alive",
    "user-agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    ),
}

INDEXES = (
    "ITName,ITCode,ITCode2,regionScore,CR0202_001,rank,total,BD0320_001,BD0320_002,"
    "provinceName,provinceCode,cityName,cityCode,countiesName,countiesCode,"
    "repayAmountFutureOneYear,totalDebtAnnual,companyCreditBondAnnual,"
    "bankLoanAnnual,nonBankLoanAnnual,otherDebtAnnual,isIssuer"
)


class QyyjtDemoClient:
    def __init__(self, r_tk: str, user_header: str):
        self.r_tk = r_tk.strip()
        self.user_header = user_header.strip()
        self.s_tk = ""
        self.conn = http.client.HTTPSConnection("www.qyyjt.cn", timeout=25)
        self.request_logs = []

    def _reconnect(self):
        try:
            self.conn.close()
        except Exception:
            pass
        self.conn = http.client.HTTPSConnection("www.qyyjt.cn", timeout=25)

    def _raw_request(self, method: str, path: str, headers: dict, body: bytes | None = None, meta: dict | None = None):
        seq = len(self.request_logs) + 1
        t0 = time.perf_counter()
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]
        status = None
        data_obj = None
        err = ""

        try:
            self.conn.request(method, path, body=body, headers=headers)
            resp = self.conn.getresponse()
            status = resp.status
            raw = resp.read().decode("utf-8", errors="replace")
            if status == 200:
                data_obj = json.loads(raw)
            else:
                err = f"HTTP {status}"
        except Exception as exc:
            err = str(exc)
            self._reconnect()

        elapsed_ms = round((time.perf_counter() - t0) * 1000, 1)
        rc = data_obj.get("returncode") if isinstance(data_obj, dict) else None
        rows_ret = 0
        total_len = None
        if isinstance(data_obj, dict):
            if isinstance(data_obj.get("data"), list):
                rows_ret = len(data_obj["data"])
                total_len = data_obj.get("length")
            elif isinstance(data_obj.get("data"), dict) and isinstance(data_obj["data"].get("list"), list):
                rows_ret = len(data_obj["data"]["list"])
                total_len = data_obj["data"].get("total")
            if rc not in (0, None) and not err:
                err = str(data_obj.get("info") or "")

        entry = {
            "seq": seq,
            "timestamp": ts,
            "stage": (meta or {}).get("stage", ""),
            "attempt": (meta or {}).get("attempt", 1),
            "company_code": (meta or {}).get("company_code", ""),
            "company_name": (meta or {}).get("company_name", ""),
            "method": method,
            "url": f"https://www.qyyjt.cn{path}",
            "http_status": status,
            "returncode": rc,
            "total_length": total_len,
            "rows_returned": rows_ret,
            "elapsed_ms": elapsed_ms,
            "error": err,
        }
        self.request_logs.append(entry)
        return data_obj, entry

    def refresh_access_token(self):
        path = f"/refresh.action?time={int(time.time() * 1000)}&terminal=web"
        headers = {
            **BASE_HEADERS,
            "user": self.user_header,
            "authorization": self.r_tk,
            "referer": "https://www.qyyjt.cn/bond/cityInvestBond/platform/areaFinancingPlatform",
        }
        data, _ = self._raw_request("GET", path, headers=headers, meta={"stage": "refresh_token"})
        token = ((data or {}).get("data") or {}).get("accessToken")
        if not token:
            raise RuntimeError(f"刷新访问令牌失败，请检查 r_tk / user 是否有效: {data}")
        self.s_tk = token

    def request_json(self, method: str, path: str, extra_headers: dict | None = None, body: bytes | None = None, meta: dict | None = None):
        if not self.s_tk:
            self.refresh_access_token()

        backoff_schedule = [5, 15, 30]
        attempt = 1
        while True:
            headers = {
                **BASE_HEADERS,
                "user": self.user_header,
                "pcuss": self.s_tk,
                **(extra_headers or {}),
            }
            data, entry = self._raw_request(method, path, headers=headers, body=body, meta={**(meta or {}), "attempt": attempt})
            rc = entry["returncode"]
            if rc == 104:
                self.refresh_access_token()
                attempt += 1
                continue
            if rc == 206 and attempt <= len(backoff_schedule):
                wait_s = backoff_schedule[attempt - 1]
                print(f"  [206 限流] {entry['company_name']} -> 退避等待 {wait_s}s...", flush=True)
                time.sleep(wait_s)
                attempt += 1
                continue
            return data, entry

    def fetch_platforms(self, limit: int = 50):
        path = "/finchinaAPP/v1/finchina-economy/v1/area/govermentDebt/city-invest-platform"
        form = urllib.parse.urlencode({
            "sortKey": "CR0202_001",
            "sortRule": "desc",
            "likeStr": "",
            "indexes": INDEXES,
            "isMarketBusinessEntities": "1,2",
            "from": "0",
            "size": str(limit),
            "pageCode": "cityInvestAll",
        }).encode("utf-8")
        extra = {
            "content-type": "application/x-www-form-urlencoded;charset=UTF-8",
            "pagecode": "cityInvestAll",
            "referer": "https://www.qyyjt.cn/bond/cityInvestBond/platform/areaFinancingPlatform",
        }
        data, _ = self.request_json("POST", path, extra_headers=extra, body=form, meta={"stage": "platform_list"})
        return ((data or {}).get("data") or {}).get("list") or []

    def fetch_company_module(self, code: str, name: str, module_type: str, data_id: int, stage: str, pagesize: int = 500):
        rows = []
        skip = 0
        while True:
            qs = urllib.parse.urlencode({
                "code": code,
                "type": "company",
                "skip": str(skip),
                "pagesize": str(pagesize),
                "keyWord": "",
                "keyWordTypeNew": "2,3",
                "module_type": module_type,
                "branchCompany": "self",
                "_t": str(data_id),
            })
            extra = {
                "dataid": str(data_id),
                "referer": f"https://www.qyyjt.cn/detail/enterprise/corporateFinancing?code={code}&type=company",
            }
            data, _ = self.request_json(
                "GET",
                f"/getData.action?{qs}",
                extra_headers=extra,
                meta={"stage": stage, "company_code": code, "company_name": name},
            )
            batch = data.get("data") if isinstance(data, dict) and isinstance(data.get("data"), list) else []
            rows.extend(batch)
            total_len = data.get("length") if isinstance(data, dict) else None
            if not batch or len(batch) < pagesize or (isinstance(total_len, int) and len(rows) >= total_len):
                break
            skip += pagesize
            time.sleep(random.uniform(0.6, 1.0))
        return rows


def style_sheet(ws, headers: list[str], rows: list[list]):
    ws.append(headers)
    fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    font = Font(color="FFFFFF", bold=True)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in rows:
        ws.append(row)
    ws.freeze_panes = "A2"
    for col in ws.columns:
        max_w = max(len(str(c.value)) if c.value is not None else 0 for c in col[:200])
        ws.column_dimensions[col[0].column_letter].width = min(max(max_w + 4, 12), 45)


def main():
    parser = argparse.ArgumentParser(description="企业预警通城投平台银行借款与授信额度示例采集脚本（Demo 版）")
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG, help="账号凭证 JSON 路径")
    parser.add_argument("--limit", type=int, default=20, help="示例抓取前 N 家平台（默认 20，最大 50）")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="输出 Excel 路径")
    args = parser.parse_args()

    limit = max(1, min(args.limit, 50))
    if not args.config.exists():
        raise SystemExit(
            f"未找到配置文件 {args.config}，请先将 config/accounts.example.json 复制为 config/accounts.json 并填入 r_tk 与 user。"
        )

    cfg = json.loads(args.config.read_text(encoding="utf-8"))
    client = QyyjtDemoClient(r_tk=cfg["r_tk"], user_header=cfg["user"])

    platforms = client.fetch_platforms(limit=limit)
    print(f"已获取前 {len(platforms)} 家城投平台，开始抓取银行借款与授信额度...", flush=True)

    bank_rows = []
    credit_rows = []
    for idx, p in enumerate(platforms, 1):
        code = p.get("ITCode2", "")
        name = p.get("ITName", "")
        for b in client.fetch_company_module(code, name, "web_bank_borrow_branchCompany", 332, "bank_borrow"):
            bank_rows.append([
                code, name, b.get("declareDate"), b.get("creditor"),
                b.get("amountFinanced"), b.get("transferedAmountFinanced"),
                b.get("financeCurrency"), b.get("annualInterestRate"),
                b.get("expireDate"), b.get("startDate"), b.get("endDate"),
                b.get("isExpire"), b.get("dataSource"), b.get("relation"),
            ])
        time.sleep(random.uniform(0.6, 1.0))

        for c in client.fetch_company_module(code, name, "web_credit_amount_branchCompany", 374, "credit_line"):
            credit_rows.append([
                code, name, c.get("discloureDate"), c.get("entityName"),
                c.get("creditLine"), c.get("creditLineUsed"),
                c.get("creditLineUnused"), c.get("currencyType"),
                c.get("endDate"), c.get("isExpire"), c.get("relation"),
                c.get("creditId"),
            ])
        time.sleep(random.uniform(0.6, 1.0))
        print(f"  [{idx}/{len(platforms)}] {name} | 累计借款={len(bank_rows)} 条, 累计授信={len(credit_rows)} 条", flush=True)

    args.output.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    ws_p = wb.active
    ws_p.title = "平台列表"
    style_sheet(
        ws_p,
        ["序号", "企业名称", "企业Code(ITCode2)", "省/市", "区域评分", "城投指标", "主体评级", "债券余额(亿)", "年度总债务(亿)", "银行借款(亿)"],
        [
            [
                i, p.get("ITName"), p.get("ITCode2"), p.get("provinceName"),
                p.get("regionScore"), p.get("CR0202_001"), p.get("BD0320_001"),
                p.get("BD0320_002"), p.get("totalDebtAnnual"), p.get("bankLoanAnnual"),
            ]
            for i, p in enumerate(platforms, 1)
        ],
    )

    style_sheet(
        wb.create_sheet("银行借款"),
        ["企业Code", "企业名称", "披露日期", "银行/债权人", "融资额(展示)", "融资额(元)", "币种", "利率(%)", "期限", "起始日期", "截止日期", "是否到期", "信息来源", "关系"],
        bank_rows,
    )
    style_sheet(
        wb.create_sheet("授信额度"),
        ["企业Code", "企业名称", "披露日期", "授信机构", "授信总额(亿)", "已使用额度(亿)", "未使用额度(亿)", "币种", "截止日期", "到期状态", "关系", "creditId"],
        credit_rows,
    )
    style_sheet(
        wb.create_sheet("请求记录"),
        ["序号", "时间", "阶段", "重试轮次", "企业Code", "企业名称", "Method", "URL", "HTTP状态", "returncode", "总条数", "返回条数", "耗时(ms)", "错误信息"],
        [
            [
                e["seq"], e["timestamp"], e["stage"], e["attempt"], e["company_code"],
                e["company_name"], e["method"], e["url"], e["http_status"],
                e["returncode"], e["total_length"], e["rows_returned"],
                e["elapsed_ms"], e["error"],
            ]
            for e in client.request_logs
        ],
    )

    wb.save(args.output)
    print(f"\n导出完成：{args.output}", flush=True)


if __name__ == "__main__":
    main()
