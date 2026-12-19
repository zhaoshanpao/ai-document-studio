# AI文档工作室

在线 AI 写作、Word/PPT 生成与数字文档服务工作室。

## 已有功能

- AI 辅助写作与内容优化
- Word 文档生成与下载
- AI 规划并生成 PPT
- 客户需求提交及订单编号
- 客户订单查询凭证（仅保存哈希）及状态查询
- 已完成且存在审核文件时，客户可凭凭证下载交付文件
- 订单提交接口基础频率限制（单实例内存级）
- 管理员订单列表、状态更新和成本/收益记录

## 本地运行

```bash
pip install -r requirements.txt
export AI_API_KEY="你的硅基流动API密钥"
export AI_BASE_URL="https://api.siliconflow.cn/v1"
export AI_MODEL="XingChenAGI/Xing4.1-Preview"
export ADMIN_TOKEN="自行生成的高强度随机口令"
uvicorn main:app --host 0.0.0.0 --port 8000
``

Windows PowerShell 设置环境变量可使用：
```powershell
$env:AI_API_KEY="你的密钥"
$env:ADMIN_TOKEN="自行生成的高强度随机口令"
uvicorn main:app --host 0.0.0.0 --port 8000
``

## Render部署

Build Command:
```bash
pip install -r requirements.txt
``

Start Command:
```bash
uvicorn main:app --host 0.0.0.0 --port $PORT
``

Health Check Path: `/health`

在 Render 环境变量中配置：
- `AI_API_KEY`：硅基流动 API 密钥（已有配置请保留）
- `AI_BASE_URL`：`https://api.siliconflow.cn/v1`
- `AI_MODEL`：`XingChenAGI/Xing4.1-Preview`
- `ADMIN_TOKEN`：管理员后台高强度随机口令
- `ORDERS_DB_PATH`：建议设置为持久化磁盘路径，例如 `/var/data/orders.db`

**重要：** 当前订单数据库使用 SQLite。Render 普通实例的本地文件系统不应视为永久存储；若没有挂载持久化磁盘，重新部署或实例迁移可能导致订单数据丢失。配置持久化磁盘前，请先确认服务计划与可能产生的费用。不要把管理员口令或 API 密钥写入代码仓库。

## 订单功能

- 客户提交：网站首页的“提交制作需求”表单。
- 管理后台：访问 `/orders/admin`，输入 `ADMIN_TOKEN`。
- 管理接口：`/api/admin/orders`，通过 `X-Admin-Token` 请求头鉴权。
- 客户提交接口：`POST /api/orders`。
- 当前不接入支付、不自动承诺交付；订单由管理员确认并更新状态。
- 收入、API成本和人工成本需按真实发生情况填写；净收益为收入减去上述成本。

## V0.7 客户查询与交付安全（开发中）

- 客户提交订单后获得一次性展示的高熵查询凭证；数据库仅保存 SHA-256 哈希。
- 客户可使用订单编号和查询凭证查看状态。
- 只有订单状态为“已完成”且订单存在输出文件时，客户下载接口才允许交付。
- 订单提交接口增加单实例内存级频率限制；多实例生产环境仍需共享限流器或边缘防护。
- 查询凭证丢失后目前无法恢复；请客户妥善保存。

## 当前开发状态

V0.6 订单中心和 V0.7 客户查询/交付功能正在独立开发分支中测试。尚未合并主分支或部署线上。


## V0.8 生产安全加固（开发中）

- 对公开AI写作、AI优化、PPT生成和订单提交接口增加单实例IP频率限制；触发限制时返回HTTP 429及Retry-After。
- 客户查询凭证只允许通过 `X-Customer-Token` 请求头传递，不再接受URL查询参数，减少浏览器历史和访问日志泄露风险。
- 新增客户订单状态页：`/order-status`，客户可查询订单并在交付完成后下载文件。
- 订单状态响应与交付下载设置禁止缓存响应头。
- 订单事件审计记录订单创建、AI初稿生成开始/成功/失败和管理员状态修改；管理员可在后台查看审计记录。
- 限流为单实例内存实现，多实例环境必须替换为共享限流器或使用边缘防护；它不是成本计量器，也不能防御分布式攻击。
- 当前仍未完成持久化数据库/备份、真实AI用量成本统计和全链路线上验收。不要在未完成这些事项前将开发分支作为正式接单系统使用。


## V0.8.3 AI调用安全护栏（开发中）

- AI请求增加并发上限（默认2，可通过 `AI_MAX_CONCURRENT_REQUESTS` 调整，最大4）。
- AI请求设置超时（默认120秒，可通过 `AI_REQUEST_TIMEOUT` 调整，范围15至180秒）。
- AI输入提示词上限40,000字符、返回文本上限150,000字符，并限制单次最大输出Token（默认6,000，最大6,000）。
- Word内容上限50,000字符；PPT输入上限20,000字符；Word导出和PPT生成均增加频率限制。
- 修复限流桶过期清理逻辑，并增加限流回归测试。
- 这些措施降低异常调用和资源滥用风险，但**不是每日费用预算、实际成本计量或自动熔断**。实际费用仍需读取服务商用量/账单并建立可验证的预算机制。
- 当前限制器仍是单实例内存实现；多实例部署需共享限流器或边缘防护。
