from fastapi import APIRouter
from fastapi.responses import HTMLResponse

router = APIRouter()


@router.get("/history", response_class=HTMLResponse)
async def product_history_page():
    return HTMLResponse(r"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>历史订单与生成记录 - AI文档工作室</title>
<style>
*{box-sizing:border-box}body{margin:0;padding:22px;background:linear-gradient(135deg,#eef4ff,#f7f4ff 55%,#eefbf8);font-family:"Microsoft YaHei",Arial,sans-serif;color:#1e293b}
main{max-width:1000px;margin:28px auto}.top,.panel,.record{background:#fff;border:1px solid #e4eaf3;border-radius:18px;box-shadow:0 12px 36px #23395b0d}
.top{padding:26px 28px;margin-bottom:18px;background:linear-gradient(120deg,#142c50,#263e72 62%,#315d83);color:#fff;position:relative;overflow:hidden}
.top:after{content:"";position:absolute;width:250px;height:250px;border-radius:50%;right:-55px;top:-120px;background:#8ec5ff25;box-shadow:0 0 0 32px #8ec5ff12,0 0 0 68px #8ec5ff0a}
.top h1{margin:0 0 8px;font-size:26px;position:relative;z-index:1}.top p{margin:0;color:#dbeafe;font-size:13px;position:relative;z-index:1}
.actions{display:flex;gap:10px;flex-wrap:wrap;margin-top:18px;position:relative;z-index:1}
button{border:0;border-radius:9px;padding:11px 16px;background:#2563eb;color:#fff;font-weight:600;cursor:pointer}
button.secondary{background:#e9eef7;color:#334155}button:disabled{opacity:.55;cursor:wait}
.panel{padding:20px;margin-bottom:18px}.panel h2{margin:0 0 14px;font-size:19px}
.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}
.record{padding:16px;box-shadow:none;min-width:0}.record h3{margin:0 0 9px;font-size:16px;overflow-wrap:anywhere}
.meta{font-size:13px;color:#64748b;line-height:1.8;overflow-wrap:anywhere}.status{display:inline-block;padding:4px 9px;border-radius:99px;background:#eef2ff;color:#3730a3;font-size:12px;font-weight:700;margin:6px 0}
.status.paid,.status.used,.status.success{background:#dcfce7;color:#166534}.status.unpaid{background:#fff7ed;color:#9a3412}
a{color:#1d4ed8;text-decoration:none;font-weight:600}.download{display:inline-block;margin-top:10px;padding:8px 12px;border-radius:8px;background:#eff6ff}
#message{margin:12px 0;color:#475569;font-size:14px;white-space:pre-wrap}.empty{padding:25px;text-align:center;color:#64748b;background:#f8fafc;border:1px dashed #cbd5e1;border-radius:12px}
.notice{font-size:12px;color:#64748b;line-height:1.7;margin-top:14px}
@media(max-width:680px){body{padding:12px}.grid{grid-template-columns:1fr}.top{padding:22px}.panel{padding:15px}}
</style></head><body><main>
<section class="top"><h1>历史订单与生成记录</h1><p>查看付款核验状态、历史生成时间，并重新下载已生成的文件。</p>
<div class="actions"><button id="loadBtn" type="button">加载我的历史记录</button><button id="clearBtn" class="secondary" type="button">清除本机查询凭证</button><a href="/" style="align-self:center;color:#dbeafe">返回工作室首页</a></div></section>
<section class="panel"><h2>历史订单</h2><div id="orders" class="grid"><div class="empty">点击“加载我的历史记录”。</div></div></section>
<section class="panel"><h2>历史生成</h2><div id="history" class="grid"><div class="empty">已生成的文章、Word和PPT会显示在这里。</div></div></section>
<p id="message" role="status"></p>
<p class="notice">隐私提示：为让历史记录在下次打开网页时仍可查询，订单查询凭证保存在当前浏览器本机。不要在公共或他人设备上保存凭证。清除本机凭证不会删除服务器上的订单和文件，但清除后将无法通过本页面查询这些记录。更换设备、浏览器或清理浏览器数据后，当前版本无法自动恢复历史凭证。</p>
</main>
<script>
(function(){
"use strict";
const VAULT_KEY="ads_product_order_vault_v1";
const byId=id=>document.getElementById(id);
const labels={unpaid:"待付款 / 待人工核验",paid:"已核验付款",used:"已生成并使用"};
function esc(v){return String(v==null?"":v).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
function fmt(v){if(!v)return "—";try{return new Date(v).toLocaleString("zh-CN");}catch(_){return v;}}
function loadVault(){try{const v=JSON.parse(localStorage.getItem(VAULT_KEY)||"[]");return Array.isArray(v)?v:[];}catch(_){return [];}}
function statusClass(s){return s==="paid"||s==="used"?"success":"unpaid";}
async function request(url,token){const r=await fetch(url,{headers:{"X-Product-Token":token},cache:"no-store"});const d=await r.json();if(!r.ok)throw new Error(d.detail||("HTTP "+r.status));return d;}
async function load(){
 const btn=byId("loadBtn"),ordersBox=byId("orders"),historyBox=byId("history"),msg=byId("message"),vault=loadVault();
 if(!vault.length){msg.textContent="本机没有保存的订单凭证。请在创建订单的同一浏览器中查询。";return;}
 btn.disabled=true;msg.textContent="正在读取订单与生成记录…";ordersBox.innerHTML="";historyBox.innerHTML="";
 const orderCards=[],historyCards=[];
 const results=await Promise.all(vault.map(async item=>{
   try{
    const status=await request("/api/product-orders/"+encodeURIComponent(item.order_no),item.customer_token);
    const history=await request("/api/product-history",item.customer_token);
    return {item,status,history:history.history||[]};
   }catch(error){return {item,error};}
 }));
 for(const result of results){
  const item=result.item;
  if(result.error){
   orderCards.push('<article class="record"><h3>'+esc(item.order_no)+'</h3><div class="meta">'+esc(item.product_name||item.product)+' · '+esc(item.title)+'</div><span class="status unpaid">暂时无法读取</span><div class="meta">'+esc(result.error.message)+'</div></article>');
   continue;
  }
  const o=result.status;
  orderCards.push('<article class="record"><h3>'+esc(o.order_no)+'</h3><div class="meta">'+esc(o.product_name)+' · ¥'+Number(o.amount).toFixed(2)+'<br>主题：'+esc(o.title)+'<br>创建：'+esc(fmt(o.created_at))+'</div><span class="status '+statusClass(o.status)+'">'+esc(labels[o.status]||o.status)+'</span></article>');
  for(const h of result.history){
   historyCards.push('<article class="record"><h3>'+esc(h.title)+'</h3><div class="meta">'+esc(({article:"AI文章",word:"Word文档",ppt:"PPT演示"})[h.product]||h.product)+' · '+esc(h.output_filename)+'<br>生成时间：'+esc(fmt(h.created_at))+'<br>订单：'+esc(h.order_no)+'</div><span class="status success">已生成</span><br><a class="download" href="#" data-download="'+Number(h.id)+'" data-token="'+esc(item.customer_token)+'" data-name="'+esc(h.output_filename)+'">重新下载文件</a></article>');
  }
 }
 ordersBox.innerHTML=orderCards.join("")||'<div class="empty">没有找到历史订单。</div>';
 historyBox.innerHTML=historyCards.join("")||'<div class="empty">暂时没有已保存的生成文件。完成文章生成或Word/PPT导出后会显示在这里。</div>';
 msg.textContent="查询完成：读取到 "+orderCards.length+" 笔订单、"+historyCards.length+" 条生成记录。若个别订单提示凭证无效，可能是本机凭证已过期或服务端历史数据不可用。";
 btn.disabled=false;
}
async function download(id,token,name){
 const msg=byId("message");msg.textContent="正在准备下载…";
 try{
  const r=await fetch("/api/product-history/"+encodeURIComponent(id)+"/download",{headers:{"X-Product-Token":token},cache:"no-store"});
  if(!r.ok){let d={};try{d=await r.json();}catch(_){}throw new Error(d.detail||"下载失败");}
  const blob=await r.blob(),url=URL.createObjectURL(blob),a=document.createElement("a");
  a.href=url;a.download=name||"历史生成文件";document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);
  msg.textContent="已开始下载："+name;
 }catch(e){msg.textContent="下载失败："+e.message;}
}
byId("loadBtn").addEventListener("click",load);
byId("clearBtn").addEventListener("click",function(){
 if(!window.confirm("确定清除当前浏览器保存的订单查询凭证吗？服务器订单和文件不会被删除，但清除后本页面将无法再查询。"))return;
 localStorage.removeItem(VAULT_KEY);localStorage.removeItem("ads_product_orders_v1");sessionStorage.removeItem("ads_product_orders_v1");
 byId("orders").innerHTML='<div class="empty">本机查询凭证已清除。</div>';byId("history").innerHTML='<div class="empty">本机查询凭证已清除。</div>';byId("message").textContent="已清除本机凭证；服务器记录未删除。";
});
document.addEventListener("click",function(e){const link=e.target.closest("[data-download]");if(!link)return;e.preventDefault();download(link.getAttribute("data-download"),link.getAttribute("data-token"),link.getAttribute("data-name"));});
})();
</script></body></html>""")
