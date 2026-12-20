from fastapi import APIRouter
from fastapi.responses import HTMLResponse

router = APIRouter()

@router.get("/order-status", response_class=HTMLResponse)
async def customer_order_page():
    return HTMLResponse(r"""
<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>订单查询 - AI文档工作室</title>
<style>
body{font-family:"Microsoft YaHei",Arial,sans-serif;background:#f4f6fa;color:#202938;margin:0;padding:24px}
main{max-width:680px;margin:40px auto;background:#fff;padding:28px;border-radius:16px;box-shadow:0 4px 20px #0000000a}
label{display:block;margin:18px 0 8px;font-weight:600}
input{width:100%;box-sizing:border-box;padding:13px;border:1px solid #dce1e8;border-radius:8px;font-size:15px}
button{margin-top:18px;padding:12px 20px;border:0;border-radius:8px;background:#2563eb;color:#fff;font-size:15px;cursor:pointer}
#result{margin-top:20px;line-height:1.9;white-space:pre-wrap}.hint{color:#64748b;font-size:13px}
</style></head><body><main>
<h1>订单进度查询</h1>
<p class="hint">请输入提交订单时获得的订单编号和一次性查询凭证。凭证仅通过请求头发送，不会放入网址。</p>
<label>订单编号</label><input id="order" autocomplete="off" placeholder="ADS-年月日-编号">
<label>查询凭证</label><input id="token" type="password" autocomplete="off" placeholder="粘贴提交订单后显示的凭证">
<button id="query" onclick="lookup()">查询订单</button><div id="result" role="status"></div>
<script>
async function lookup(){
 const no=document.getElementById('order').value.trim();
 const token=document.getElementById('token').value.trim();
 const result=document.getElementById('result');
 const button=document.getElementById('query');
 if(!no||!token){result.textContent='请填写订单编号和查询凭证。';return;}
 button.disabled=true;result.textContent='正在查询…';
 try{
  const headers={'X-Customer-Token':token};
  const r=await fetch('/api/orders/'+encodeURIComponent(no),{headers,cache:'no-store'});
  const d=await r.json();if(!r.ok)throw new Error(d.detail||'查询失败');
  result.textContent='订单编号：'+d.order_no+'\n服务类型：'+d.service_type+'\n主题：'+d.title+'\n当前状态：'+d.status+'\n付款状态：'+(d.payment_status||'待核验')+'\n创建时间：'+d.created_at+'\n更新时间：'+d.updated_at;
  if(d.delivery_available){
   const download=document.createElement('button');download.textContent='下载交付文件';
   download.onclick=async()=>{
    const file=await fetch('/api/orders/'+encodeURIComponent(no)+'/download',{headers,cache:'no-store'});
    if(!file.ok){const err=await file.json();result.textContent+='\n下载失败：'+(err.detail||'请稍后重试');return;}
    const blob=await file.blob(),url=URL.createObjectURL(blob),a=document.createElement('a');
    a.href=url;a.download=no+'-交付文件';document.body.appendChild(a);a.click();a.remove();URL.revokeObjectURL(url);
   };
   result.appendChild(document.createElement('br'));result.appendChild(download);
  }else{result.textContent+='\n交付文件尚未开放下载，请留意订单状态。';}
 }catch(e){result.textContent='查询失败：'+e.message;}
 finally{button.disabled=false;}
}
</script></main></body></html>
""")
