const express = require('express');
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const multer = require('multer');
const XLSX = require('xlsx');

const app = express();
const PORT = process.env.PORT || 8080;
const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, 'data');
const PUBLIC_BASE_URL = (process.env.PUBLIC_BASE_URL || 'http://localhost:8080').replace(/\/$/, '');
const DASHBOARD_URL = process.env.DASHBOARD_URL || 'https://noise115.zeabur.app';
const FIELD_REPORT_URL = process.env.FIELD_REPORT_URL || 'https://out115.zeabur.app';
const ADMIN_PASSWORD = process.env.ADMIN_PASSWORD || 'Wayne0118';
const LINE_TOKEN = process.env.LINE_CHANNEL_ACCESS_TOKEN || '';
const LINE_SECRET = process.env.LINE_CHANNEL_SECRET || '';
const ANNUAL_GOAL = Number(process.env.ANNUAL_GOAL || 490);
const upload = multer({ dest: path.join(DATA_DIR, 'uploads') });
fs.mkdirSync(DATA_DIR, { recursive: true });
fs.mkdirSync(path.join(DATA_DIR, 'uploads'), { recursive: true });

app.use(express.json({ limit: '10mb' }));
app.use(express.urlencoded({ extended: true }));
app.use(express.static(path.join(__dirname, 'public')));

let debug = { lastEvents: [], lastReply: null, lastError: null, lastSignature: null };
function pushDebug(e){ debug.lastEvents.unshift({ at: new Date().toISOString(), ...e }); debug.lastEvents = debug.lastEvents.slice(0, 25); }
function loadStore(){
  const file = path.join(DATA_DIR, 'store.json');
  if (!fs.existsSync(file)) return { records: [], vehicles: [], equipment: [], summary: {}, byMonth: {}, byDistrict: {}, byPeriod: {} };
  return JSON.parse(fs.readFileSync(file, 'utf8'));
}
function saveStore(store){ fs.writeFileSync(path.join(DATA_DIR,'store.json'), JSON.stringify(store,null,2)); }
function fmt(n){ return Number(n||0).toLocaleString('zh-TW'); }
function totals(rows){
  const t = { sessions: rows.length, traffic: 0, exceed: 0, fines: 0, inspections: 0 };
  for (const r of rows){ t.traffic += Number(r.traffic||0); t.exceed += Number(r.exceed||0); t.fines += Number(r.fines||0); t.inspections += Number(r.inspections||0); }
  t.fineRate = t.exceed ? +(t.fines/t.exceed*100).toFixed(1) : 0;
  t.inspectionRate = t.exceed ? +(t.inspections/t.exceed*100).toFixed(1) : 0;
  t.kpi = +((t.fines+t.inspections)/Math.max(t.sessions,1)).toFixed(2);
  return t;
}
function rebuildIndexes(store){
  const records = store.records || [];
  store.summary = { goal: ANNUAL_GOAL, all: totals(records), completedSessions: records.filter(r=>r.completed).length, pendingSessions: Math.max(ANNUAL_GOAL-records.length,0), progressRate: +(records.length/ANNUAL_GOAL*100).toFixed(1) };
  const months = [...new Set(records.map(r=>Number(r.month)).filter(Boolean))].sort((a,b)=>a-b);
  store.byMonth = Object.fromEntries(months.map(m=>[String(m), totals(records.filter(r=>Number(r.month)===m))]));
  const dists = [...new Set(records.map(r=>r.district).filter(Boolean))].sort();
  store.byDistrict = Object.fromEntries(dists.map(d=>[d, totals(records.filter(r=>r.district===d))]));
  const periods = [...new Set(records.map(r=>r.period).filter(Boolean))].sort();
  store.byPeriod = Object.fromEntries(periods.map(p=>[p, totals(records.filter(r=>r.period===p))]));
  return store;
}
function parseExcel(file){
  const wb = XLSX.readFile(file);
  const ws = wb.Sheets['執行成效資料'] || wb.Sheets[wb.SheetNames[0]];
  const arr = XLSX.utils.sheet_to_json(ws, { defval: '' });
  const records = arr.map(d=>({
    session: String(d['場次編號']||''), device: String(d['機台編號']||''), source: String(d['案件來源']||''), period: String(d['執行時段']||''), date: String(d['日期']||''), month: Number(d['月份']||0), district: String(d['行政區']||''), address: String(d['點位地址']||''), traffic: Number(d['辨識車流']||0), exceed: Number(d['超標數']||0), fines: Number(d['告發件數']||0), inspections: Number(d['通知到檢件數']||0), amount: Number(d['告發金額']||0), completed: String(d['是否完成']||'') === '是'
  })).filter(r=>r.session||r.district||r.address);
  let vehicles = [];
  if (wb.Sheets['車輛案件資料']) {
    vehicles = XLSX.utils.sheet_to_json(wb.Sheets['車輛案件資料'], { defval: '' }).map(d=>({ type:String(d['案件類型']||''), plate:String(d['車牌']||'').toUpperCase().replace(/\s/g,''), vehicleType:String(d['車種']||''), date:String(d['日期']||''), time:String(d['量測時間']||''), district:String(d['行政區']||''), address:String(d['點位地址']||''), road:String(d['道路']||''), measured:Number(d['量測值']||0), standard:Number(d['標準值']||0), exceedDb:Number(d['超標值']||0), amount:Number(d['金額']||0), caseNo:String(d['案件編號']||'') })).filter(v=>v.plate);
  }
  return rebuildIndexes({ ...loadStore(), records, vehicles });
}
async function lineReply(replyToken, messages){
  if (!LINE_TOKEN) { debug.lastReply = { skipped: 'missing token', messages }; return; }
  const res = await fetch('https://api.line.me/v2/bot/message/reply', { method:'POST', headers: { 'Content-Type':'application/json', Authorization: `Bearer ${LINE_TOKEN}` }, body: JSON.stringify({ replyToken, messages }) });
  const txt = await res.text();
  debug.lastReply = { status: res.status, body: txt, messages };
  if (!res.ok) throw new Error(`LINE Reply API failed ${res.status}: ${txt}`);
}
async function linePush(userIds, messages){
  if (!LINE_TOKEN) return;
  for (const to of userIds) await fetch('https://api.line.me/v2/bot/message/push', { method:'POST', headers:{'Content-Type':'application/json', Authorization:`Bearer ${LINE_TOKEN}`}, body:JSON.stringify({to,messages}) });
}
function textMessage(text, quickReply){ const m = { type:'text', text }; if (quickReply) m.quickReply = quickReply; return m; }
function qr(items){ return { items: items.map(i=>({ type:'action', action:{ type:'message', label:i.label, text:i.text||i.label } })) }; }
function bubble(title, body, footerActions=[]){
  return { type:'bubble', size:'mega', header:{ type:'box', layout:'vertical', backgroundColor:'#003b88', paddingAll:'16px', contents:[{ type:'text', text:title, color:'#ffffff', weight:'bold', size:'lg' }]}, body:{ type:'box', layout:'vertical', spacing:'md', contents: body.map(x=> typeof x === 'string' ? { type:'text', text:x, wrap:true, size:'md', color:'#1f2d3d' } : x ) }, footer:{ type:'box', layout:'vertical', spacing:'sm', contents: footerActions.map(a=>({ type:'button', style:a.style||'primary', color:a.color||'#005bbb', action:a.action })) } };
}
function flex(alt, contents){ return { type:'flex', altText:alt, contents }; }
function progressReply(){ const s=loadStore().summary; const a=s.all||{}; return flex('計畫執行進度', bubble('📊 計畫執行進度', [`年度目標：${fmt(s.goal)} 場`, `已建檔場次：${fmt(a.sessions)} 場（${s.progressRate||0}%）`, `待執行：${fmt(s.pendingSessions)} 場`, `車流辨識：${fmt(a.traffic)} 件`, `超標件數：${fmt(a.exceed)} 件`, `告發：${fmt(a.fines)} 件｜通知到檢：${fmt(a.inspections)} 件`, `告發率：${a.fineRate||0}%｜通檢率：${a.inspectionRate||0}%`, `KPI：${a.kpi||0}`], [{ action:{type:'uri',label:'開啟成果平台',uri:DASHBOARD_URL}}])); }
function menuReply(){ return flex('新北市噪音車管理系統', { type:'carousel', contents:[ bubble('新北市噪音車管理系統', ['請選擇要執行的功能。也可以直接輸入：2月份執行成效、淡水區執行成效、車牌 ABC-1234。'], [{action:{type:'message',label:'KPI報表',text:'KPI報表'}},{action:{type:'message',label:'統計查詢',text:'統計選單'}}]), bubble('外部平台', ['成果查詢與外勤回報可直接開啟指定平台。'], [{action:{type:'uri',label:'成果查詢',uri:DASHBOARD_URL}},{action:{type:'uri',label:'外勤回報',uri:FIELD_REPORT_URL}}]) ] }); }
function kpiReply(){ const a=loadStore().summary.all||{}; return flex('KPI報表', bubble('📈 KPI 報表', [`執行場次：${fmt(a.sessions)} 場`, `車流辨識：${fmt(a.traffic)} 件`, `超標件數：${fmt(a.exceed)} 件`, `告發：${fmt(a.fines)} 件`, `通知到檢：${fmt(a.inspections)} 件`, `告發率：${a.fineRate}%`, `通檢率：${a.inspectionRate}%`, `KPI成效：${a.kpi}`])); }
function statsMenuReply(){ const store=loadStore(); const months=Object.keys(store.byMonth||{}).map(m=>({label:`${m}月`, text:`${m}月份執行成效`})); const d=Object.keys(store.byDistrict||{}).slice(0,12).map(x=>({label:x, text:`${x}執行成效`})); return textMessage('請選擇查詢條件：月份或行政區。', qr([...months, ...d].slice(0,13))); }
function monthReply(m){ const a=loadStore().byMonth[String(m)]; if(!a) return textMessage(`目前查無 ${m} 月資料。`, qr([{label:'統計選單'}])); return flex(`${m}月份執行成效`, bubble(`📅 ${m}月份執行成效`, [`執行場次：${fmt(a.sessions)} 場`, `車流辨識：${fmt(a.traffic)} 件`, `超標件數：${fmt(a.exceed)} 件`, `告發：${fmt(a.fines)} 件`, `通知到檢：${fmt(a.inspections)} 件`, `告發率：${a.fineRate}%｜通檢率：${a.inspectionRate}%`, `KPI：${a.kpi}`])); }
function districtReply(d){ const a=loadStore().byDistrict[d]; if(!a) return textMessage(`目前查無「${d}」資料。`, qr([{label:'統計選單'}])); return flex(`${d}執行成效`, bubble(`📍 ${d} 執行成效`, [`執行場次：${fmt(a.sessions)} 場`, `車流辨識：${fmt(a.traffic)} 件`, `超標件數：${fmt(a.exceed)} 件`, `告發：${fmt(a.fines)} 件`, `通知到檢：${fmt(a.inspections)} 件`, `告發率：${a.fineRate}%｜通檢率：${a.inspectionRate}%`, `KPI：${a.kpi}`])); }
function plateReply(text){ const plate=(text.match(/[A-Z0-9]{2,4}[-－]?[A-Z0-9]{2,4}/i)||[])[0]; if(!plate) return textMessage('請輸入車牌，例如：車牌 ABC-1234'); const key=plate.toUpperCase().replace(/[\s－-]/g,''); const rows=(loadStore().vehicles||[]).filter(v=>v.plate.replace(/[\s－-]/g,'')===key); if(!rows.length) return textMessage(`目前查無車牌 ${plate} 的案件紀錄。`); const max=Math.max(...rows.map(r=>Number(r.exceedDb||0))); return flex('車號追蹤', bubble(`🚗 車號追蹤 ${plate}`, [`案件筆數：${rows.length} 筆`, `最高超標：${max} dB`, `最近日期：${rows[0].date || '-'}`, `行政區：${rows[0].district || '-'}`, `案件類型：${rows.map(r=>r.type).filter(Boolean).slice(0,3).join('、') || '-'}`])); }
function lawReply(){ return flex('法規中心', { type:'carousel', contents:[ bubble('📚 法規中心', ['可查詢噪音管制法常用條文、最新修法重點與噪音車新聞。'], [{action:{type:'message',label:'最新修法',text:'修法'}},{action:{type:'message',label:'常用法條',text:'法條'}}]), bubble('🚨 最新修法重點', ['車輛噪音違規裁罰提高，情節重大或一年內再犯可加重處理。實際適用仍以主管機關公告為準。'], [{action:{type:'uri',label:'環境部資料',uri:'https://air.moenv.gov.tw/'} }]), bubble('📰 噪音車新聞', ['可輸入「新聞」取得環境部、噪音車平台與媒體新聞摘要。'], [{action:{type:'message',label:'查看新聞',text:'新聞'}}]) ] }); }
function lawTextReply(text){ if(text.includes('26')) return textMessage('📖 噪音管制法第26條重點：違反噪音管制相關規定者，得依規定裁處罰鍰；車輛噪音案件仍應依最新公告條文與裁罰基準辦理。'); if(text.includes('13')) return textMessage('📖 噪音管制法第13條重點：主管機關得通知疑似噪音車輛到指定地點檢驗，未依通知辦理者依規定處理。'); if(text.includes('11')) return textMessage('📖 噪音管制法第11條重點：交通工具噪音不得超過噪音管制標準，相關檢測依公告方法與標準辦理。'); return lawReply(); }
function equipmentStatus(){ const today=new Date(); const addYears=(s,y)=>{const d=new Date(s); if(isNaN(d)) return null; d.setFullYear(d.getFullYear()+y); return d}; const rows=(loadStore().equipment||[]).map(e=>{ const due=[['比測',addYears(e.compareDate,2)],['噪音計',addYears(e.noiseMeterDate,1)],['風速計',addYears(e.windMeterDate,1)]].filter(x=>x[1]); let min=9999,item='資料不足'; for(const [k,d] of due){const days=Math.ceil((d-today)/86400000); if(days<min){min=days; item=k;}} return {...e, item, days:min, light:min<0?'🔴':min<=30?'🟡':'🟢'}; }); return rows; }
function equipmentReply(){ const rows=equipmentStatus(); const normal=rows.filter(r=>r.light==='🟢').length, soon=rows.filter(r=>r.light==='🟡').length, overdue=rows.filter(r=>r.light==='🔴').length; return flex('設備管理', bubble('🔧 設備管理', [`設備總數：${rows.length} 台`, `🟢 正常：${normal} 台`, `🟡 30天內到期：${soon} 台`, `🔴 已逾期：${overdue} 台`, '週期：比測2年、噪音計1年、風速計1年。'], [{action:{type:'message',label:'查看設備清單',text:'設備清單'}}])); }
function equipmentListReply(){ const rows=equipmentStatus().slice(0,10); return textMessage('🔧 設備清單\n' + rows.map(r=>`${r.light} ${r.device}｜${r.item}｜${r.days<0?'逾期 '+Math.abs(r.days)+'天':'剩 '+r.days+'天'}`).join('\n')); }
function newsReply(){ return flex('噪音車新聞', bubble('📰 噪音車新聞', ['新聞來源建議追蹤：環境部、環境部噪音車平台、國環院、新北環保局、中央社。', '目前版本提供來源入口；若需自動抓取新聞，可接 n8n 或新聞 API。'], [{action:{type:'uri',label:'環境部空保資訊',uri:'https://air.moenv.gov.tw/' }},{action:{type:'uri',label:'噪音車平台',uri:'https://noisecar.moenv.gov.tw/'}}])); }
function handleText(text){
  const store=loadStore(); const t=String(text||'').trim();
  if(['選單','menu','功能'].includes(t)) return [menuReply()];
  if(t==='進度'||t==='成果查詢') return [progressReply()];
  if(t==='KPI報表'||t.toLowerCase()==='kpi') return [kpiReply()];
  if(t==='統計選單'||t==='統計查詢') return [statsMenuReply()];
  if(t==='法規中心'||t==='法條'||t==='修法'||/^法條\d+/.test(t)) return [lawTextReply(t)];
  if(t==='新聞') return [newsReply()];
  if(t==='設備管理'||t==='設備') return [equipmentReply()];
  if(t==='設備清單') return [equipmentListReply()];
  if(t==='車號追蹤'||t==='車牌查詢') return [textMessage('請輸入車牌，例如：車牌 ABC-1234')];
  if(/車牌|[A-Z0-9]{2,4}[-－]?[A-Z0-9]{2,4}/i.test(t)) return [plateReply(t)];
  const mm=t.match(/(\d{1,2})\s*月/); if(mm) return [monthReply(Number(mm[1]))];
  const dist=Object.keys(store.byDistrict||{}).find(d=>t.includes(d)); if(dist) return [districtReply(dist)];
  if(t==='管理功能') return [textMessage(`管理後台：${PUBLIC_BASE_URL}/admin.html`), menuReply()];
  return [textMessage('感謝您的回覆🙂')];
}
function verifySignature(req){ if(!LINE_SECRET) return true; const sig=req.get('x-line-signature')||''; const body=JSON.stringify(req.body); const hash=crypto.createHmac('sha256', LINE_SECRET).update(body).digest('base64'); return sig===hash; }
app.post('/api/line/webhook', async (req,res)=>{
  const valid=verifySignature(req); debug.lastSignature={at:new Date().toISOString(), valid, hasSecret:!!LINE_SECRET};
  if(!valid) return res.status(401).send('Invalid signature');
  res.status(200).send('OK');
  for(const event of (req.body.events||[])){
    if(event.type==='message' && event.message.type==='text'){
      const text=event.message.text; pushDebug({type:'message', userId:event.source && event.source.userId, text});
      try{ await lineReply(event.replyToken, handleText(text)); }
      catch(e){ debug.lastError={at:new Date().toISOString(), message:e.message, stack:e.stack}; console.error('LINE reply failed', e); try{ await lineReply(event.replyToken, [textMessage('感謝您的回覆🙂')]); }catch(_){} }
    }
  }
});
function richMenuSpec(){ return { size:{width:2500,height:1686}, selected:true, name:'新北噪音車V16正式版圖文選單', chatBarText:'管理選單', areas:[
  {bounds:{x:0,y:260,width:625,height:713},action:{type:'uri',uri:DASHBOARD_URL}},
  {bounds:{x:625,y:260,width:625,height:713},action:{type:'uri',uri:FIELD_REPORT_URL}},
  {bounds:{x:1250,y:260,width:625,height:713},action:{type:'message',text:'車號追蹤'}},
  {bounds:{x:1875,y:260,width:625,height:713},action:{type:'message',text:'KPI報表'}},
  {bounds:{x:0,y:973,width:625,height:713},action:{type:'message',text:'統計選單'}},
  {bounds:{x:625,y:973,width:625,height:713},action:{type:'message',text:'法規中心'}},
  {bounds:{x:1250,y:973,width:625,height:713},action:{type:'message',text:'設備管理'}},
  {bounds:{x:1875,y:973,width:625,height:713},action:{type:'message',text:'管理功能'}}
]}; }
async function createRichMenu(){
  if(!LINE_TOKEN) throw new Error('LINE_CHANNEL_ACCESS_TOKEN missing');
  const spec=richMenuSpec();
  const r1=await fetch('https://api.line.me/v2/bot/richmenu',{method:'POST',headers:{'Content-Type':'application/json',Authorization:`Bearer ${LINE_TOKEN}`},body:JSON.stringify(spec)});
  const j=await r1.json(); if(!r1.ok) throw new Error(JSON.stringify(j));
  const id=j.richMenuId; const img=fs.readFileSync(path.join(__dirname,'public/assets/line-rich-menu.jpg'));
  const r2=await fetch(`https://api-data.line.me/v2/bot/richmenu/${id}/content`,{method:'POST',headers:{'Content-Type':'image/jpeg',Authorization:`Bearer ${LINE_TOKEN}`},body:img}); if(!r2.ok) throw new Error(await r2.text());
  const r3=await fetch(`https://api.line.me/v2/bot/user/all/richmenu/${id}`,{method:'POST',headers:{Authorization:`Bearer ${LINE_TOKEN}`}}); if(!r3.ok) throw new Error(await r3.text());
  return { richMenuId:id };
}
app.get('/healthz',(req,res)=>res.json({ok:true,service:'newtaipei-noise-control-system-v16-production',hasToken:!!LINE_TOKEN,hasSecret:!!LINE_SECRET}));
app.get('/api/line/test',(req,res)=>res.json({ok:true,service:'v16-production',message:'LINE BOT OK',hasToken:!!LINE_TOKEN,hasSecret:!!LINE_SECRET}));
app.get('/api/line/debug/latest',(req,res)=>res.json({ok:true,debug}));
app.get('/api/line/rich-menu-spec',(req,res)=>res.json({ok:true,image:`${PUBLIC_BASE_URL}/assets/line-rich-menu.jpg`,spec:richMenuSpec()}));
app.post('/api/line/create-rich-menu', async (req,res)=>{ try{ res.json({ok:true, ...(await createRichMenu())}); } catch(e){ res.status(500).json({ok:false,error:e.message}); } });
app.get('/api/data/summary',(req,res)=>res.json(rebuildIndexes(loadStore())));
app.post('/api/admin/import', upload.single('file'), (req,res)=>{ try{ const store=parseExcel(req.file.path); saveStore(store); res.json({ok:true, summary:store.summary}); } catch(e){ res.status(500).json({ok:false,error:e.message}); } });
app.get('/admin.html',(req,res)=>res.sendFile(path.join(__dirname,'public/admin.html')));
app.get('/',(req,res)=>res.sendFile(path.join(__dirname,'public/index.html')));
app.listen(PORT,()=>console.log(`New Taipei noise control system V16 production running on :${PORT}`));
