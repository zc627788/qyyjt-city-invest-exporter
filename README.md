# qyyjt-city-invest-exporter

企业预警通（`qyyjt.cn`）**区域融资平台（城投平台）银行借款与授信额度**自动化采集示例仓库（部分开源版）。

本仓库开源了登录态提取助手、核心鉴权自动续期客户端及小批量（Top-N）示例采集与 Excel 导出脚本，帮助理解接口协议、鉴权生命周期与限流机制。

> **获取完整版与后续内容**
> 本仓库仅包含基础单账号示例脚本（部分内容）。如需获取**完整全量工程代码**（含 1.2 万+ 城投平台多维反排补漏、百企级批量高速拉取通道、多账号轮换与限流自愈调度、SQLite WAL 断点续传、按单家公司独立 `.xlsx` 批量分拆导出等后续内容），请发送邮件联系：**1455208792@qq.com**

---

## 一、仓库目录结构

```text
qyyjt-city-invest-exporter/
├── config/
│   └── accounts.example.json       # 账号凭证配置模板（复制为 accounts.json 使用）
├── scripts/
│   ├── console_extract_token.js    # 浏览器 F12 控制台一键提取 r_tk 与 user 脚本
│   └── demo_top50_extractor.py     # Top-N 城投平台银行借款 & 授信额度示例采集脚本
├── requirements.txt                # Python 依赖（openpyxl）
└── README.md
```

---

## 二、接口协议与风控机制说明

### 1. 登录态与自动续期（JWT 双令牌）
浏览器扫码或密码登录 `https://www.qyyjt.cn` 后，`localStorage` 中维护三个核心字段：
- `s_tk`：短期访问令牌（HS256 JWT，有效期 **15 分钟**），请求接口时放入请求头 `pcuss`。
- `r_tk`：长期刷新令牌（HS256 JWT，有效期约 **30 天**），用于无感换取新的 `s_tk`。
- `u_info.encryptUser`：固定用户加密标识，请求时放入请求头 `user`。

当接口返回 `returncode: 104`（`token过时`）时，调用以下接口即可自动续期，无需重新扫码：
- **续期接口**：`GET https://www.qyyjt.cn/refresh.action?time=<ms>&terminal=web`
- **关键请求头**：`authorization: <r_tk>`、`user: <encryptUser>`
- **返回字段**：`data.accessToken`（新的 `s_tk`）

### 2. 核心数据接口（示例版覆盖）
1. **区域融资平台列表**
   - `POST /finchinaAPP/v1/finchina-economy/v1/area/govermentDebt/city-invest-platform`
   - 表单参数：`pageCode=cityInvestAll`、`isMarketBusinessEntities=1,2`、`from` / `size`、`sortKey` / `sortRule`、`indexes`
   - 主体唯一标识字段：`ITCode2`
2. **企业银行借款明细（本公司）**
   - `GET /getData.action?code=<ITCode2>&type=company&skip=<offset>&pagesize=500&module_type=web_bank_borrow_branchCompany&branchCompany=self&_t=332`
   - 请求头携带：`dataid: 332`
3. **企业授信额度明细（本公司）**
   - `GET /getData.action?code=<ITCode2>&type=company&skip=<offset>&pagesize=500&module_type=web_credit_amount_branchCompany&branchCompany=self&_t=374`
   - 请求头携带：`dataid: 374`

### 3. 已验证的风控与限流规律
- **接入层 WAF（`HTTP 418`）**：海外出口或常见商业代理池易触发华为云 WAF（`HWWAFSESID` / `418` 拦截页），建议在常规国内网络直连运行并启用 HTTP `Keep-Alive` 复用连接。
- **业务层频控（`returncode: 206`，“当前请求过多，请稍后再试”）**：
  - 按**请求次数**（而非返回数据条数）计数，将 `pagesize` 提升至 `500` 可大幅减少翻页请求消耗；
  - `银行借款`（`332`）与 `授信额度`（`374`）按模块独立计数；
  - 小批量采集保持 `0.6s–1.0s` 随机间隔即可稳定 100% 通过。

---

## 三、快速开始（示例版）

### 1. 安装依赖

```bash
pip install -r requirements.txt
```

### 2. 提取登录凭证
1. 在浏览器登录 `https://www.qyyjt.cn`。
2. 按 `F12` 打开开发者工具 **Console（控制台）**，粘贴 [`scripts/console_extract_token.js`](scripts/console_extract_token.js) 中的代码并回车，凭证 JSON 会自动复制到剪贴板。
3. 将 `config/accounts.example.json` 复制为 `config/accounts.json`（已被 `.gitignore` 忽略，不会误提交），粘贴刚才复制的 `r_tk` 与 `user`：

```json
{
  "r_tk": "eyJ0eXAiOiJKV1Qi...",
  "user": "AFF781A0CE7186B6..."
}
```

### 3. 运行示例采集并导出 Excel

```bash
# 默认抓取前 20 家城投平台（最高可设 --limit 50）
python scripts/demo_top50_extractor.py --limit 20
```

运行完成后将在 `output/qyyjt_demo_top50.xlsx` 生成包含 4 个工作表的 Excel 文件：
- `平台列表`
- `银行借款`
- `授信额度`
- `请求记录`（完整记录每次请求的耗时、HTTP 状态、`returncode` 与返回条数）

---

## 四、完整版工程能力说明（联系获取）

本公开仓库仅提供单账号小样本入门脚本。完整版工程额外包含：
1. **全量 1.2 万+ 平台无遗漏拉取**：针对同分/空值并列导致的深翻页跨页重复问题，内置多字段正反向扫描补全；
2. **百企级批量采集通道**：绕开逐家单请求瓶颈，单次批量拉取多主体银行借款明细，数分钟完成剩余数千家主体收口；
3. **多账号轮换与冷却自愈调度**：支持多账号池轮询分流，单号触发 `206` 自动隔离冷却并无缝切换备用账号；
4. **SQLite WAL 实时落盘与断点续传**：随时中断、随时接着未完成进度续跑，全量请求审计日志可追溯；
5. **按企业独立 `.xlsx` 批量分拆导出**：支持一键生成全量索引总表及每家企业独立的 `银行借款` / `授信额度` Excel 文件。

如需完整版脚本或后续扩展内容，请联系邮箱：**1455208792@qq.com**

---

## 免责声明

本仓库代码仅用于合法授权账号下的接口协议学习与个人研究，请严格遵守目标网站服务条款与访问频率限制，切勿用于任何违规或破坏性用途。
