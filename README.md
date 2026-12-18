# AI文档工作室

在线 AI 写作、Word/PPT 生成与数字文档服务工作室。

## 已有功能

- AI 辅助写作与内容优化
- Word 文档生成与下载
- AI 规划并生成 PPT
- 客户需求提交及订单编号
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

## 当前开发状态

V0.6 订单中心正在独立开发分支 `feature/v0.6-order-center` 中进行。完成测试和审核后再考虑合并到主分支及部署。
