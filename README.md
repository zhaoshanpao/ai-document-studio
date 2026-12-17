# AI文档工作室

这是一个在线 Word 和 PPT 文件生成工具。

## 功能

- 在线生成 Word 文档
- 在线生成 PowerPoint 演示文稿
- 支持浏览器访问
- 提供文件下载

## 部署方式

使用 Render 部署。

Build Command:

pip install -r requirements.txt

Start Command:

uvicorn main:app --host 0.0.0.0 --port $PORT

Health Check Path:

/health

## 当前版本

V0.1 测试版，暂未接入 AI API、支付系统和订单管理。
