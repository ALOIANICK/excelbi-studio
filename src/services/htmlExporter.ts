import echartsRaw from 'echarts/dist/echarts.min.js?raw';
import { DashboardProject } from '../types/dashboard';
import { getThemeById } from '../engine/themes';
import { encryptJsonPayload } from './cryptoService';
import { stripUnusedColumnsForDashOnly } from './workbookIO';

export interface StandaloneHtmlExportOptions {
  password?: string;
  includeRawSheets?: boolean;
  fileName?: string;
}

function escapeScriptClose(str: string): string {
  return str.replace(/<\/script>/gi, '<\\/script>');
}

export async function generateStandaloneHtml(
  project: DashboardProject,
  options: StandaloneHtmlExportOptions = {},
): Promise<string> {
  const theme = getThemeById(project.themeId);
  const bg = project.customBackground ?? theme.background;

  const trimmedProject: DashboardProject = {
    ...project,
    sheets: options.includeRawSheets
      ? project.sheets.filter((s) => s.integrated)
      : stripUnusedColumnsForDashOnly(project),
  };

  const shouldEncrypt =
    project.security.enabled &&
    Boolean(options.password) &&
    (options.includeRawSheets
      ? project.security.applyToWithBases
      : project.security.applyToDashOnly);

  const payloadWrapper =
    shouldEncrypt && options.password
      ? {
          encrypted: true,
          security: {
            lockTitle: project.security.lockTitle,
            lockSubtitle: project.security.lockSubtitle,
            hint: project.security.hint,
          },
          envelope: await encryptJsonPayload(
            { project: trimmedProject, theme, background: bg },
            options.password,
          ),
        }
      : {
          encrypted: false,
          data: { project: trimmedProject, theme, background: bg },
        };

  const payloadJson = escapeScriptClose(JSON.stringify(payloadWrapper));
  const safeEcharts = escapeScriptClose(echartsRaw);
  const safeTitle = (project.name || 'Dashboard ExcelBI').replace(/[<>&"]/g, '');

  return `<!doctype html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>${safeTitle} — ExcelBI Studio</title>
<style>
*{box-sizing:border-box;margin:0;padding:0;font-family:Inter,system-ui,-apple-system,Segoe UI,Roboto,sans-serif}
html,body{width:100%;height:100%;overflow:hidden;background:#090d16;color:#f8fafc}
#app{width:100%;height:100%;display:flex;position:relative;overflow:hidden}
::-webkit-scrollbar{width:7px;height:7px}
::-webkit-scrollbar-track{background:rgba(15,23,42,.22)}
::-webkit-scrollbar-thumb{background:rgba(148,163,184,.36);border-radius:999px}
.lock-screen{position:fixed;inset:0;z-index:9999;display:flex;align-items:center;justify-content:center;background:radial-gradient(circle at top,#1e1b4b 0%,#090d16 70%);padding:16px}
.lock-card{width:100%;max-width:420px;background:rgba(15,23,42,.92);border:1px solid rgba(148,163,184,.22);border-radius:22px;padding:32px;box-shadow:0 25px 60px rgba(0,0,0,.6);backdrop-filter:blur(16px);text-align:center}
.lock-badge{width:58px;height:58px;margin:0 auto 16px;border-radius:16px;background:linear-gradient(135deg,#005a9c,#009fe3);display:flex;align-items:center;justify-content:center;font-size:26px}
.lock-title{font-size:22px;font-weight:700;margin-bottom:6px;color:#f8fafc}
.lock-sub{font-size:13px;color:#94a3b8;margin-bottom:22px}
.lock-input{width:100%;padding:12px 14px;border-radius:12px;border:1px solid rgba(148,163,184,.28);background:rgba(2,6,23,.8);color:#fff;font-size:15px;outline:none;margin-bottom:12px}
.lock-input:focus{border-color:#009fe3;box-shadow:0 0 0 3px rgba(0,159,227,.25)}
.lock-btn{width:100%;padding:12px;border-radius:12px;border:none;background:linear-gradient(135deg,#005a9c,#009fe3);color:#fff;font-weight:600;font-size:14px;cursor:pointer}
.lock-btn:hover{filter:brightness(1.1)}
.lock-err{color:#fb7185;font-size:12px;margin-top:10px;min-height:18px}
.lock-hint{color:#94a3b8;font-size:12px;margin-top:8px}
.nav-sidebar{flex-shrink:0;display:flex;flex-direction:column;padding:16px 12px;gap:6px;border-right:1px solid rgba(148,163,184,.16);backdrop-filter:blur(14px);z-index:20}
.nav-topbar{width:100%;display:flex;align-items:center;justify-content:space-between;padding:10px 20px;border-bottom:1px solid rgba(148,163,184,.16);backdrop-filter:blur(14px);z-index:20;gap:12px;flex-wrap:wrap}
.nav-pills{position:fixed;left:50%;transform:translateX(-50%);z-index:35;display:flex;gap:6px;padding:6px;border-radius:999px;border:1px solid rgba(148,163,184,.22);backdrop-filter:blur(16px);box-shadow:0 12px 32px rgba(0,0,0,.35)}
.nav-btn{border:none;background:transparent;color:inherit;padding:9px 12px;border-radius:10px;cursor:pointer;font-size:12px;font-weight:500;display:flex;align-items:center;gap:8px;opacity:.8;transition:.15s;text-align:left}
.nav-btn:hover{opacity:1;background:rgba(148,163,184,.14)}
.nav-btn.active{opacity:1;font-weight:700;color:#fff}
.canvas-wrap{flex:1;overflow:auto;position:relative;padding:10px}
.canvas-bg-img{position:fixed;inset:0;background-size:cover;background-position:center;pointer-events:none;z-index:0}
.canvas-pattern{position:absolute;inset:0;pointer-events:none;z-index:0}
.canvas-stage{position:relative;margin:0 auto;z-index:1}
.widget-card{position:absolute;display:flex;flex-direction:column;overflow:hidden;backdrop-filter:blur(12px);transition:box-shadow .15s}
.widget-hdr{display:flex;align-items:flex-start;justify-content:space-between;margin-bottom:8px;gap:8px;flex-shrink:0}
.widget-title{font-size:13px;font-weight:700;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;letter-spacing:-.01em}
.widget-sub{font-size:10px;opacity:.7;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.widget-body{flex:1;min-height:0;position:relative;overflow:hidden;display:flex;flex-direction:column}
.kpi-val{font-size:28px;font-weight:800;letter-spacing:-.02em;line-height:1.15}
.kpi-badge{display:inline-flex;align-items:center;gap:4px;font-size:10px;font-weight:700;padding:2px 7px;border-radius:999px}
.stat-row{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:6px;flex-shrink:0}
.stat-pill{font-size:10px;padding:2px 8px;border-radius:999px;background:rgba(245,158,11,.14);border:1px solid rgba(245,158,11,.35);color:#fcd34d;white-space:nowrap;display:inline-flex;align-items:center;gap:6px}
.stat-pill.light{background:rgba(245,158,11,.15);border-color:rgba(217,119,6,.45);color:#92400e}
.stat-pill-out{background:rgba(244,63,94,.16);border-color:rgba(244,63,94,.4);color:#fda4af}
.stat-pill-out.light{background:rgba(244,63,94,.12);border-color:rgba(225,29,72,.38);color:#be123c}
.tbl-toolbar{display:flex;align-items:center;gap:8px;margin-bottom:8px;flex-shrink:0}
.tbl-search{flex:1;padding:5px 9px;border-radius:8px;border:1px solid rgba(148,163,184,.24);background:rgba(2,6,23,.25);color:inherit;font-size:11px;outline:none}
.tbl-btn{padding:5px 8px;border-radius:8px;border:1px solid rgba(148,163,184,.24);background:transparent;color:inherit;font-size:11px;cursor:pointer}
.tbl-btn:hover{background:rgba(148,163,184,.14)}
.tbl-scroll{flex:1;min-height:0;overflow:auto;border-radius:8px;border:1px solid rgba(148,163,184,.16)}
table.bi-tbl{width:100%;border-collapse:separate;border-spacing:0;font-size:12px}
table.bi-tbl th,table.bi-tbl td{padding:7px 10px;text-align:left;white-space:nowrap}
table.bi-tbl th{font-weight:600;position:sticky;top:0;z-index:20;cursor:pointer;user-select:none}
table.bi-tbl td.num,table.bi-tbl th.num{text-align:right;font-variant-numeric:tabular-nums}
table.bi-tbl tfoot td{position:sticky;bottom:0;z-index:20;font-weight:700;box-shadow:0 -4px 10px rgba(0,0,0,.22)}
.slicer-chip{padding:4px 9px;border-radius:8px;border:1px solid rgba(148,163,184,.26);background:transparent;color:inherit;font-size:11px;font-weight:500;cursor:pointer;transition:.12s}
.slicer-chip:hover{opacity:1}
.slicer-chip.active{color:#fff}
.slicer-preset{padding:2px 6px;border-radius:6px;border:1px solid rgba(148,163,184,.24);background:transparent;color:inherit;font-size:10px;font-weight:600;cursor:pointer;white-space:nowrap}
.slicer-preset.active{color:#fff}
.filter-banner{position:fixed;top:12px;left:50%;transform:translateX(-50%);z-index:60;display:none;align-items:center;gap:10px;padding:7px 14px;border-radius:999px;background:rgba(9,16,29,.95);border:1px solid rgba(0,159,227,.55);color:#fff;font-size:12px;box-shadow:0 12px 30px rgba(0,0,0,.45);backdrop-filter:blur(10px)}
.filter-banner button{background:#009fe3;color:#fff;border:none;padding:4px 10px;border-radius:999px;cursor:pointer;font-size:11px;font-weight:700}
</style>
</head>
<body>
<div id="app"></div>
<div id="filterBanner" class="filter-banner"><span id="filterBannerText"></span><button id="clearFiltersBtn">Limpar Filtros</button></div>
<script>${safeEcharts}</script>
<script>
(function(){
const PAYLOAD = ${payloadJson};
const appEl = document.getElementById('app');
const bannerEl = document.getElementById('filterBanner');
const bannerTxt = document.getElementById('filterBannerText');
document.getElementById('clearFiltersBtn').onclick = function(){
  state.filters = [];
  state.crossFilters = [];
  renderDashboard();
};

const state = {
  project: null,
  theme: null,
  bg: null,
  activePageId: null,
  filters: [],
  crossFilters: [],
  multiKeyHeld: false,
  charts: [],
  tableUi: {},
  matrixUi: {},
  slicerSearch: {}
};

window.addEventListener('keydown', e=>{ if(e.shiftKey||e.ctrlKey||e.metaKey) state.multiKeyHeld = true; });
window.addEventListener('keyup', e=>{ state.multiKeyHeld = Boolean(e.shiftKey||e.ctrlKey||e.metaKey); });
window.addEventListener('blur', ()=>{ state.multiKeyHeld = false; });

function toggleCrossFilterState(sourceWidgetId, sheetName, field, value, additive){
  if(!additive){
    if(state.crossFilters.length===1 && state.crossFilters[0].sourceWidgetId===sourceWidgetId && state.crossFilters[0].sheetName===sheetName && state.crossFilters[0].field===field && state.crossFilters[0].values.length===1 && state.crossFilters[0].values[0]===value){
      state.crossFilters = [];
    } else {
      state.crossFilters = [{sourceWidgetId, sheetName, field, values:[value]}];
    }
    return;
  }
  const idx = state.crossFilters.findIndex(cf=>cf.sourceWidgetId===sourceWidgetId && cf.sheetName===sheetName && cf.field===field);
  if(idx === -1){
    state.crossFilters = [...state.crossFilters, {sourceWidgetId, sheetName, field, values:[value]}];
    return;
  }
  const ex = state.crossFilters[idx];
  const nv = ex.values.includes(value) ? ex.values.filter(v=>v!==value) : [...ex.values, value];
  if(!nv.length) state.crossFilters = state.crossFilters.filter((_,i)=>i!==idx);
  else state.crossFilters = state.crossFilters.map((cf,i)=>i===idx?{...cf,values:nv}:cf);
}

function getCrossSelectedSet(sheetName, field){
  const s = new Set();
  if(!sheetName || !field) return s;
  state.crossFilters.forEach(cf=>{ if(cf.sheetName===sheetName && cf.field===field) cf.values.forEach(v=>s.add(v)); });
  return s;
}

const AGG_LABELS = {sum:'Soma',avg:'Média',count:'Contagem',countDistinct:'Distintos',min:'Mínimo',max:'Máximo',median:'Mediana'};

function normTxt(v){
  return String(v == null ? '' : v).normalize('NFD').replace(/[\\u0300-\\u036f]/g,'').toLowerCase().trim();
}

function escHtml(s){
  return String(s == null ? '' : s)
    .replace(/&/g,'&amp;')
    .replace(/</g,'&lt;')
    .replace(/>/g,'&gt;')
    .replace(/"/g,'&quot;');
}

function b64ToBytes(b64){
  const bin = atob(b64);
  const arr = new Uint8Array(bin.length);
  for(let i=0;i<bin.length;i++) arr[i]=bin.charCodeAt(i);
  return arr;
}

async function decryptEnvelope(env, password){
  if(!window.crypto || !window.crypto.subtle){
    throw new Error('WebCrypto indisponível neste contexto');
  }
  const enc = new TextEncoder();
  const baseKey = await crypto.subtle.importKey('raw', enc.encode(password), {name:'PBKDF2'}, false, ['deriveKey']);
  const key = await crypto.subtle.deriveKey(
    {name:'PBKDF2', salt:b64ToBytes(env.salt), iterations:env.iterations || 120000, hash:'SHA-256'},
    baseKey, {name:'AES-GCM', length:256}, false, ['decrypt']
  );
  const plain = await crypto.subtle.decrypt({name:'AES-GCM', iv:b64ToBytes(env.iv)}, key, b64ToBytes(env.ciphertext));
  return JSON.parse(new TextDecoder().decode(plain));
}

function toNum(v){
  if(typeof v === 'number') return Number.isFinite(v) ? v : 0;
  if(typeof v === 'boolean') return v ? 1 : 0;
  if(v == null || v === '') return 0;
  const raw = String(v).trim().replace(/^R\\$\\s*/i,'').replace(/^US\\$\\s*/i,'').replace(/\\s+/g,'');
  const isPct = raw.endsWith('%');
  const s = isPct ? raw.slice(0,-1) : raw;
  let n = NaN;
  if(/^-?\\d{1,3}(\\.\\d{3})+(,\\d+)?$/.test(s)) n = Number(s.replace(/\\./g,'').replace(',','.'));
  else if(/^-?\\d+,\\d+$/.test(s)) n = Number(s.replace(',','.'));
  else n = Number(s);
  if(!Number.isFinite(n)) return 0;
  return isPct ? n/100 : n;
}

function isNumVal(v){
  if(typeof v === 'number') return Number.isFinite(v);
  if(typeof v !== 'string') return false;
  const raw = v.trim().replace(/^R\\$\\s*/i,'').replace(/^US\\$\\s*/i,'').replace(/\\s+/g,'');
  if(!raw) return false;
  const s = raw.endsWith('%') ? raw.slice(0,-1) : raw;
  if(!s) return false;
  if(/^-?\\d{1,3}(\\.\\d{3})+(,\\d+)?$/.test(s)) return true;
  if(/^-?\\d+,\\d+$/.test(s)) return true;
  return Number.isFinite(Number(s));
}

function toIsoDate(v){
  if(v == null || v === '') return null;
  const s = String(v).trim();
  const iso = s.match(/^(\\d{4})-(\\d{2})-(\\d{2})/);
  if(iso) return iso[1]+'-'+iso[2]+'-'+iso[3];
  const br = s.match(/^(\\d{2})\\/(\\d{2})\\/(\\d{4})$/);
  if(br) return br[3]+'-'+br[2]+'-'+br[1];
  if(typeof v === 'number' && v > 29000 && v < 75000){
    const d = new Date((v - 25569) * 86400 * 1000);
    if(!Number.isNaN(d.getTime())) return d.toISOString().slice(0,10);
  }
  const t = Date.parse(s);
  if(!Number.isNaN(t)) return new Date(t).toISOString().slice(0,10);
  return null;
}

function fmtVal(v, fmt){
  if(v == null) return '—';
  if(typeof v === 'boolean') return v ? 'Sim' : 'Não';
  if(typeof v === 'string') return v;
  if(!Number.isFinite(v)) return '—';
  if(fmt === 'currency-brl') return v.toLocaleString('pt-BR',{style:'currency',currency:'BRL',maximumFractionDigits:Math.abs(v)>=1000?0:2});
  if(fmt === 'currency-usd') return v.toLocaleString('en-US',{style:'currency',currency:'USD',maximumFractionDigits:Math.abs(v)>=1000?0:2});
  if(fmt === 'percent') return (v*100).toLocaleString('pt-BR',{maximumFractionDigits:1})+'%';
  if(fmt === 'compact'){
    const a=Math.abs(v);
    if(a>=1e9) return (v/1e9).toLocaleString('pt-BR',{maximumFractionDigits:2})+'B';
    if(a>=1e6) return (v/1e6).toLocaleString('pt-BR',{maximumFractionDigits:2})+'M';
    if(a>=1e3) return (v/1e3).toLocaleString('pt-BR',{maximumFractionDigits:1})+'K';
  }
  if(fmt === 'integer') return Math.round(v).toLocaleString('pt-BR');
  if(fmt === 'decimal2') return v.toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2});
  return v.toLocaleString('pt-BR',{maximumFractionDigits:Math.abs(v)>=1000?1:2});
}

function fmtDataLbl(v, fmt){
  if(fmt === 'percent' || fmt === 'integer' || fmt === 'decimal2') return fmtVal(v, fmt);
  if(Math.abs(v) >= 10000) return fmtVal(v, 'compact');
  return fmtVal(v, fmt);
}

function agg(vals, type){
  if(type==='count') return vals.filter(v=>v!==''&&v!=null).length;
  if(type==='countDistinct') return new Set(vals.filter(v=>v!==''&&v!=null).map(String)).size;
  const nums = vals.filter(v=>v!==''&&v!=null).map(toNum).filter(Number.isFinite);
  if(!nums.length) return 0;
  if(type==='sum') return nums.reduce((a,b)=>a+b,0);
  if(type==='avg') return nums.reduce((a,b)=>a+b,0)/nums.length;
  if(type==='min') return Math.min(...nums);
  if(type==='max') return Math.max(...nums);
  if(type==='median'){
    const s=[...nums].sort((a,b)=>a-b);
    const m=Math.floor(s.length/2);
    return s.length%2 ? s[m] : (s[m-1]+s[m])/2;
  }
  return 0;
}

function getSheet(sheetName){
  const list = state.project.sheets || [];
  return list.find(s=>s.name===sheetName) || list.find(s=>s.integrated) || list[0] || null;
}

function getRawRows(sheetName){
  const s = getSheet(sheetName);
  return s ? s.rows : [];
}

function getFilteredRows(sheetName, excludeWidgetId){
  const sheet = getSheet(sheetName);
  if(!sheet) return [];
  return sheet.rows.filter(row=>{
    for(const f of state.filters){
      if(f.sheetName !== sheet.name || f.widgetId === excludeWidgetId) continue;
      if(f.values && f.values.length && !f.values.includes(String(row[f.field] ?? ''))) return false;
      if(f.range){
        const n = toNum(row[f.field]);
        if(n < f.range[0] || n > f.range[1]) return false;
      }
      if(f.dateRange){
        const rowIso = toIsoDate(row[f.field]);
        if(!rowIso) return false;
        if(f.dateRange[0] && rowIso < f.dateRange[0]) return false;
        if(f.dateRange[1] && rowIso > f.dateRange[1]) return false;
      }
      if(f.searchQuery && String(f.searchQuery).trim()){
        const needle = normTxt(f.searchQuery);
        const flds = (f.searchFields && f.searchFields.length) ? f.searchFields : [f.field];
        if(!flds.some(sf => normTxt(row[sf]).includes(needle))) return false;
      }
    }
    for(const cf of state.crossFilters){
      if(cf.sheetName === sheet.name && cf.sourceWidgetId !== excludeWidgetId && cf.values.length){
        if(!cf.values.includes(String(row[cf.field] ?? ''))) return false;
      }
    }
    return true;
  });
}

function cmpGroupRowsByField(rowsA, rowsB, sortField){
  const va = rowsA.map(r=>r[sortField]).filter(v=>v!=null&&v!=='');
  const vb = rowsB.map(r=>r[sortField]).filter(v=>v!=null&&v!=='');
  if(!va.length && !vb.length) return 0;
  if(!va.length) return 1;
  if(!vb.length) return -1;
  const da = va.map(toIsoDate).filter(Boolean).sort();
  const db = vb.map(toIsoDate).filter(Boolean).sort();
  if(da.length && db.length && da.length >= va.length*0.6 && db.length >= vb.length*0.6){
    return da[0].localeCompare(db[0]);
  }
  if(va.every(isNumVal) && vb.every(isNumVal)){
    const aa = va.reduce((s,v)=>s+toNum(v),0)/va.length;
    const ab = vb.reduce((s,v)=>s+toNum(v),0)/vb.length;
    return aa - ab;
  }
  return String(va[0]).localeCompare(String(vb[0]),'pt-BR',{numeric:true});
}

// === ANALYTICS ENGINE COMPLETO (Linear, Polinomial 2/3, Exponencial, Log, Potência, Auto, Média Móvel, Outliers, Pareto, Forecast) ===
function computeStats(vals){
  const clean = vals.filter(Number.isFinite);
  if(!clean.length) return {count:0,mean:0,median:0,stdDev:0,min:0,max:0,q1:0,q3:0,iqr:0};
  const s = [...clean].sort((a,b)=>a-b);
  const n = s.length;
  const mean = s.reduce((a,b)=>a+b,0)/n;
  const variance = n>1 ? s.reduce((a,v)=>a+(v-mean)**2,0)/(n-1) : 0;
  const q = p => {
    const pos = (n-1)*p, b = Math.floor(pos), r = pos - b;
    return s[b+1]!==undefined ? s[b] + r*(s[b+1]-s[b]) : s[b];
  };
  const q1 = q(0.25), median = q(0.5), q3 = q(0.75);
  return {count:n,mean,median,stdDev:Math.sqrt(variance),min:s[0],max:s[n-1],q1,q3,iqr:q3-q1};
}

function solveLinear(A, b){
  const n = A.length;
  const M = A.map((row,i)=>[...row, b[i]]);
  for(let col=0; col<n; col++){
    let piv = col;
    for(let r=col+1; r<n; r++) if(Math.abs(M[r][col]) > Math.abs(M[piv][col])) piv = r;
    if(Math.abs(M[piv][col]) < 1e-12) return null;
    [M[col], M[piv]] = [M[piv], M[col]];
    const d = M[col][col];
    for(let j=col; j<=n; j++) M[col][j] /= d;
    for(let r=0; r<n; r++){
      if(r === col) continue;
      const f = M[r][col];
      for(let j=col; j<=n; j++) M[r][j] -= f * M[col][j];
    }
  }
  return M.map(row=>row[n]);
}

function fmtCoef(n){
  if(!Number.isFinite(n)) return '0';
  const a = Math.abs(n);
  if(a>=1000) return n.toLocaleString('pt-BR',{maximumFractionDigits:1});
  if(a>=1) return n.toLocaleString('pt-BR',{maximumFractionDigits:2});
  if(a>=0.001) return n.toLocaleString('pt-BR',{maximumFractionDigits:4});
  return n.toExponential(2);
}

function r2Metrics(actual, pred, pCount){
  const n = actual.length;
  if(!n) return {r2:0,adjustedR2:0,stdError:0};
  const meanY = actual.reduce((s,v)=>s+v,0)/n;
  let ssRes=0, ssTot=0;
  for(let i=0;i<n;i++){ ssRes += (actual[i]-pred[i])**2; ssTot += (actual[i]-meanY)**2; }
  const r2 = ssTot===0 ? 1 : Math.max(0, 1 - ssRes/ssTot);
  const dof = Math.max(1, n - pCount);
  const adjustedR2 = n > pCount ? Math.max(0, 1 - ((1-r2)*(n-1))/(n-pCount)) : r2;
  return {r2, adjustedR2, stdError: Math.sqrt(ssRes/dof)};
}

function buildRegCurves(xs, predict, stdError, forecastPeriods){
  const sx = [...xs].sort((a,b)=>a-b);
  const meanX = sx.reduce((s,v)=>s+v,0)/Math.max(1,sx.length);
  const sxx = sx.reduce((s,v)=>s+(v-meanX)**2,0) || 1;
  const n = Math.max(1, sx.length);
  const margin = (x, isF) => 1.96 * stdError * Math.sqrt((isF?1:0) + 1/n + ((x-meanX)**2)/sxx);
  const predictedPoints = xs.map(x=>{ const y = predict(x), m = margin(x,false); return {x,y,lower:y-m,upper:y+m}; });
  const forecastPoints = [];
  if(forecastPeriods > 0 && sx.length >= 2){
    const step = (sx[sx.length-1] - sx[0]) / (sx.length - 1) || 1;
    const lastX = sx[sx.length-1];
    for(let k=1;k<=forecastPeriods;k++){
      const fx = lastX + step*k, fy = predict(fx), m = margin(fx,true);
      forecastPoints.push({x:fx,y:fy,lower:fy-m,upper:fy+m});
    }
  }
  return {predictedPoints, forecastPoints};
}

function fitLinearReg(pts, fp){
  const n = pts.length;
  if(n < 2) return null;
  let sx=0,sy=0,sxy=0,sxx=0,syy=0;
  pts.forEach(p=>{sx+=p.x;sy+=p.y;sxy+=p.x*p.y;sxx+=p.x*p.x;syy+=p.y*p.y;});
  const d = n*sxx - sx*sx;
  if(Math.abs(d) < 1e-12) return null;
  const slope = (n*sxy - sx*sy)/d, intercept = (sy - slope*sx)/n;
  const predict = x => slope*x + intercept;
  const met = r2Metrics(pts.map(p=>p.y), pts.map(p=>predict(p.x)), 2);
  const pDen = Math.sqrt(Math.max(0,(n*sxx - sx*sx)*(n*syy - sy*sy)));
  const pearsonR = pDen > 0 ? (n*sxy - sx*sy)/pDen : 0;
  const eq = 'y = '+fmtCoef(slope)+'x '+(intercept>=0?'+ ':'- ')+fmtCoef(Math.abs(intercept));
  return {type:'linear',label:'Regressão Linear (OLS)',equation:eq,...met,pearsonR,predict,...buildRegCurves(pts.map(p=>p.x),predict,met.stdError,fp),coefficients:[intercept,slope]};
}

function fitPolyReg(pts, deg, fp){
  const n = pts.length;
  if(n <= deg) return null;
  const size = deg + 1;
  const xs = pts.map(p=>p.x);
  const meanX = xs.reduce((s,v)=>s+v,0)/n;
  const scaleX = Math.max(1e-9, Math.sqrt(xs.reduce((s,v)=>s+(v-meanX)**2,0)/n));
  const norm = pts.map(p=>({x:(p.x-meanX)/scaleX, y:p.y}));
  const A = Array.from({length:size}, ()=>Array(size).fill(0));
  const b = Array(size).fill(0);
  for(let i=0;i<size;i++){
    for(let j=0;j<size;j++){ let s=0; norm.forEach(p=>{s+=p.x**(i+j);}); A[i][j]=s; }
    let sy=0; norm.forEach(p=>{sy+=p.y*(p.x**i);}); b[i]=sy;
  }
  const cn = solveLinear(A, b);
  if(!cn) return null;
  const predict = x => { const u=(x-meanX)/scaleX; let r=0; for(let i=0;i<cn.length;i++) r+=cn[i]*(u**i); return r; };
  const met = r2Metrics(pts.map(p=>p.y), pts.map(p=>predict(p.x)), size);
  const eq = deg===2 ? 'Polinomial Grau 2' : 'Polinomial Grau 3';
  return {type:deg===2?'polynomial2':'polynomial3',label:'Polinomial (Grau '+deg+')',equation:eq,...met,predict,...buildRegCurves(xs,predict,met.stdError,fp)};
}

function fitExpReg(pts, fp){
  const valid = pts.filter(p=>p.y>0);
  if(valid.length < 2) return null;
  const lin = fitLinearReg(valid.map(p=>({x:p.x,y:Math.log(p.y)})), 0);
  if(!lin) return null;
  const a = Math.exp(lin.coefficients[0]), b = lin.coefficients[1];
  const predict = x => a * Math.exp(b*x);
  const met = r2Metrics(pts.map(p=>p.y), pts.map(p=>predict(p.x)), 2);
  return {type:'exponential',label:'Regressão Exponencial',equation:'y = '+fmtCoef(a)+'·e^('+fmtCoef(b)+'x)',...met,predict,...buildRegCurves(pts.map(p=>p.x),predict,met.stdError,fp)};
}

function fitLogReg(pts, fp){
  const minX = Math.min(...pts.map(p=>p.x));
  const shift = minX <= 0 ? Math.abs(minX) + 1 : 0;
  const lin = fitLinearReg(pts.map(p=>({x:Math.log(p.x+shift), y:p.y})), 0);
  if(!lin) return null;
  const b = lin.coefficients[0], a = lin.coefficients[1];
  const predict = x => a * Math.log(Math.max(1e-6, x+shift)) + b;
  const met = r2Metrics(pts.map(p=>p.y), pts.map(p=>predict(p.x)), 2);
  return {type:'logarithmic',label:'Regressão Logarítmica',equation:'y = '+fmtCoef(a)+'·ln(x) '+(b>=0?'+ ':'- ')+fmtCoef(Math.abs(b)),...met,predict,...buildRegCurves(pts.map(p=>p.x),predict,met.stdError,fp)};
}

function fitPowReg(pts, fp){
  const minX = Math.min(...pts.map(p=>p.x));
  const shift = minX <= 0 ? Math.abs(minX) + 1 : 0;
  const valid = pts.filter(p=>p.y>0 && p.x+shift>0);
  if(valid.length < 2) return null;
  const lin = fitLinearReg(valid.map(p=>({x:Math.log(p.x+shift), y:Math.log(p.y)})), 0);
  if(!lin) return null;
  const a = Math.exp(lin.coefficients[0]), b = lin.coefficients[1];
  const predict = x => a * (Math.max(1e-6, x+shift)**b);
  const met = r2Metrics(pts.map(p=>p.y), pts.map(p=>predict(p.x)), 2);
  return {type:'power',label:'Regressão de Potência',equation:'y = '+fmtCoef(a)+'·x^('+fmtCoef(b)+')',...met,predict,...buildRegCurves(pts.map(p=>p.x),predict,met.stdError,fp)};
}

function computeRegression(pts, type, fp){
  if(!type || type==='none' || pts.length < 2) return null;
  if(type==='linear') return fitLinearReg(pts, fp);
  if(type==='polynomial2') return fitPolyReg(pts, 2, fp);
  if(type==='polynomial3') return fitPolyReg(pts, 3, fp);
  if(type==='exponential') return fitExpReg(pts, fp);
  if(type==='logarithmic') return fitLogReg(pts, fp);
  if(type==='power') return fitPowReg(pts, fp);
  const cands = [fitLinearReg(pts,fp),fitPolyReg(pts,2,fp),fitPolyReg(pts,3,fp),fitExpReg(pts,fp),fitLogReg(pts,fp),fitPowReg(pts,fp)].filter(c=>c && Number.isFinite(c.adjustedR2));
  if(!cands.length) return null;
  cands.sort((a,b)=>b.adjustedR2 - a.adjustedR2);
  return {...cands[0], label:'Auto ('+cands[0].label+')'};
}

function computeMA(vals, win){
  if(win < 2) return vals.map(()=>null);
  return vals.map((_,i)=>{
    if(i < win-1) return null;
    let s=0; for(let k=i-win+1;k<=i;k++) s+=vals[k];
    return s/win;
  });
}

function detectOutliers(vals){
  const st = computeStats(vals);
  if(st.count < 4) return vals.map(()=>false);
  const lo = st.q1 - 1.5*st.iqr, hi = st.q3 + 1.5*st.iqr;
  return vals.map(v=> Number.isFinite(v) && (v<lo || v>hi || (st.stdDev>0 && Math.abs((v-st.mean)/st.stdDev)>2.2)));
}

function computePareto(vals){
  const tot = vals.reduce((s,v)=>s+Math.max(0,v),0);
  if(!tot) return vals.map(()=>0);
  let acc = 0;
  return vals.map(v=>{ acc += Math.max(0,v); return Number(((acc/tot)*100).toFixed(1)); });
}

// === MOTOR DE FÓRMULAS EXCEL COMPLETO (PT-BR & EN) ===
function matchCriteria(cellVal, crit){
  if(crit == null) return cellVal === crit;
  const cs = String(crit).trim();
  const m = cs.match(/^(>=|<=|<>|!=|>|<|=)(.*)$/);
  if(m){
    const op = m[1], rhsRaw = m[2].trim(), rhsNum = Number(rhsRaw.replace(',','.')), lhsNum = toNum(cellVal);
    const useN = rhsRaw !== '' && Number.isFinite(rhsNum) && isNumVal(cellVal);
    if(op==='>') return useN ? lhsNum > rhsNum : String(cellVal) > rhsRaw;
    if(op==='>=') return useN ? lhsNum >= rhsNum : String(cellVal) >= rhsRaw;
    if(op==='<') return useN ? lhsNum < rhsNum : String(cellVal) < rhsRaw;
    if(op==='<=') return useN ? lhsNum <= rhsNum : String(cellVal) <= rhsRaw;
    if(op==='<>'||op==='!=') return useN ? lhsNum !== rhsNum : String(cellVal??'').toLowerCase() !== rhsRaw.toLowerCase();
    return useN ? lhsNum === rhsNum : String(cellVal??'').toLowerCase() === rhsRaw.toLowerCase();
  }
  return String(cellVal??'').trim().toLowerCase() === cs.toLowerCase();
}

function evalExcelFormula(formulaInput, defaultSheetName, useRaw){
  if(!formulaInput) return null;
  let expr = String(formulaInput).trim();
  if(expr.startsWith('=')) expr = expr.slice(1).trim();
  if(!expr) return null;

  const getRows = (sName) => useRaw ? getRawRows(sName || defaultSheetName) : getFilteredRows(sName || defaultSheetName);
  const normColKey = s => String(s||'').replace(/\\s+/g,' ').trim().toLowerCase();
  const findColInSheet = (sh, colQ) => {
    if(!sh || !sh.columns) return null;
    const ex = sh.columns.find(c=>c.name.toLowerCase()===colQ.toLowerCase());
    if(ex) return ex.name;
    const nq = normColKey(colQ);
    const fz = sh.columns.find(c=>normColKey(c.name)===nq);
    return fz ? fz.name : null;
  };
  const readSheetCol = (sName, colQ) => {
    const exactSheet = (state.project.sheets || []).find(s=>s.name.toLowerCase()===String(sName||'').toLowerCase());
    if(exactSheet){
      const cn = findColInSheet(exactSheet, colQ) || colQ;
      return getRows(exactSheet.name).map(r=>r[cn]);
    }
    const defSh = getSheet(defaultSheetName);
    const cands = [...(defSh?[defSh]:[]), ...(state.project.sheets||[]).filter(s=>s!==defSh)];
    for(const sh of cands){
      const cn = findColInSheet(sh, colQ);
      if(cn) return getRows(sh.name).map(r=>r[cn]);
    }
    return getRows(sName).map(r=>r[colQ]);
  };
  const resolveColRef = (raw) => {
    if(raw.startsWith('[') && raw.endsWith(']')) return readSheetCol(defaultSheetName, raw.slice(1,-1).trim());
    const bm = raw.match(/^'?([^'!\\[]+)'?\\[([^\\]]+)\\]$/);
    if(bm) return readSheetCol(bm[1].trim(), bm[2].trim());
    const am = raw.match(/^'?([^'!]+)'?!(.+)$/);
    if(am) return readSheetCol(am[1].trim(), am[2].trim());
    return [];
  };

  // Tokenizer & parser recursivo compacto
  const toks = [];
  const specialSheets = (state.project.sheets || []).map(s=>s.name).filter(n=>/[^A-Za-zÀ-ÿ0-9_.]/.test(n)).sort((a,b)=>b.length-a.length);
  let i = 0;
  while(i < expr.length){
    const ch = expr[i];
    if(/\\s/.test(ch)){ i++; continue; }
    let matchedSp = false;
    for(const sn of specialSheets){
      if(expr.slice(i,i+sn.length).toLowerCase()===sn.toLowerCase()){
        const aft = expr[i+sn.length];
        if(aft==='['){
          let ref="'"+sn+"'["; i+=sn.length+1;
          while(i<expr.length && expr[i]!==']') ref+=expr[i++];
          if(i<expr.length) ref+=expr[i++];
          toks.push({t:'ref',v:ref}); matchedSp=true; break;
        } else if(aft==='!'){
          let ref="'"+sn+"'!"; i+=sn.length+1;
          while(i<expr.length && /[A-Za-zÀ-ÿ0-9_$:]/.test(expr[i])) ref+=expr[i++];
          toks.push({t:'ref',v:ref}); matchedSp=true; break;
        }
      }
    }
    if(matchedSp) continue;
    if(ch === '"'){
      let s=''; i++;
      while(i<expr.length && expr[i]!=='"'){ s+=expr[i++]; }
      i++; toks.push({t:'str',v:s}); continue;
    }
    if(ch === "'"){
      let raw="'"; i++;
      while(i<expr.length && expr[i]!=="'") raw+=expr[i++];
      if(i<expr.length) raw+=expr[i++];
      if(expr[i]==='['){ while(i<expr.length && expr[i]!==']') raw+=expr[i++]; if(i<expr.length) raw+=expr[i++]; }
      else if(expr[i]==='!'){ raw+=expr[i++]; while(i<expr.length && /[\\wÀ-ÿ$:]/.test(expr[i])) raw+=expr[i++]; }
      toks.push({t:'ref',v:raw}); continue;
    }
    if(/\\d/.test(ch) || (ch==='.' && /\\d/.test(expr[i+1]||''))){
      let num=''; while(i<expr.length && /[\\d.]/.test(expr[i])) num+=expr[i++];
      toks.push({t:'num',v:num}); continue;
    }
    const two = expr.slice(i,i+2);
    if(['>=','<=','<>','!='].includes(two)){ toks.push({t:'op',v:two}); i+=2; continue; }
    if('+-*/^&=<>,;()'.includes(ch)){
      toks.push({t: ch==='('?'lp':ch===')'?'rp':(ch===';'||ch===',')?'sep':'op', v:ch});
      i++; continue;
    }
    if(/[A-Za-zÀ-ÿ_]/.test(ch)){
      let id=''; while(i<expr.length && /[A-Za-zÀ-ÿ0-9_.]/.test(expr[i])) id+=expr[i++];
      if(expr[i]==='['){ let ref=id+'['; i++; while(i<expr.length && expr[i]!==']') ref+=expr[i++]; if(i<expr.length) ref+=expr[i++]; toks.push({t:'ref',v:ref}); }
      else if(expr[i]==='!'){ let ref=id+'!'; i++; while(i<expr.length && /[A-Za-zÀ-ÿ0-9_$:]/.test(expr[i])) ref+=expr[i++]; toks.push({t:'ref',v:ref}); }
      else toks.push({t:'id',v:id});
      continue;
    }
    i++;
  }

  let pos = 0;
  const peek = () => toks[pos], next = () => toks[pos++];
  const normFn = s => s.normalize('NFD').replace(/[\\u0300-\\u036f]/g,'').toUpperCase();
  const flatNums = args => {
    const out=[];
    args.forEach(a=>{
      if(Array.isArray(a)) a.forEach(x=>{ if(x!=null&&x!==''&&isNumVal(x)) out.push(toNum(x)); });
      else if(a!=null&&a!=='') out.push(toNum(a));
    });
    return out;
  };

  function pCmp(){
    let l = pAdd();
    while(peek()?.t==='op' && ['=','<>','!=','<','<=','>','>='].includes(peek().v)){
      const op = next().v, r = pAdd(), ln = toNum(l), rn = toNum(r);
      if(op==='=') l = String(l??'').toLowerCase()===String(r??'').toLowerCase() || (isNumVal(l)&&isNumVal(r)&&ln===rn);
      else if(op==='<>'||op==='!=') l = !(String(l??'').toLowerCase()===String(r??'').toLowerCase());
      else if(op==='>') l = ln > rn;
      else if(op==='>=') l = ln >= rn;
      else if(op==='<') l = ln < rn;
      else l = ln <= rn;
    }
    return l;
  }
  function pAdd(){
    let l = pMul();
    while(peek()?.t==='op' && (peek().v==='+'||peek().v==='-'||peek().v==='&')){
      const op = next().v, r = pMul();
      if(op==='&') l = String(l??'') + String(r??'');
      else l = op==='+' ? toNum(l)+toNum(r) : toNum(l)-toNum(r);
    }
    return l;
  }
  function pMul(){
    let l = pUn();
    while(peek()?.t==='op' && (peek().v==='*'||peek().v==='/'||peek().v==='^')){
      const op = next().v, r = pUn();
      if(op==='*') l = toNum(l)*toNum(r);
      else if(op==='^') l = toNum(l)**toNum(r);
      else { const d = toNum(r); if(d===0) throw new Error('#DIV/0!'); l = toNum(l)/d; }
    }
    return l;
  }
  function pUn(){
    if(peek()?.t==='op' && peek().v==='-'){ next(); return -toNum(pUn()); }
    if(peek()?.t==='op' && peek().v==='+'){ next(); return toNum(pUn()); }
    return pPrim();
  }
  function callFn(rawName, args){
    const fn = normFn(rawName);
    if(fn==='SOMA'||fn==='SUM') return flatNums(args).reduce((a,b)=>a+b,0);
    if(fn==='PRODUTO'||fn==='PRODUCT'){ const n=flatNums(args); return n.length?n.reduce((p,v)=>p*v,1):0; }
    if(fn==='SUBTOTAL'){
      const rc = Math.round(toNum(args[0])), code = rc>=100 ? rc-100 : rc, rest = args.slice(1);
      if(code===1) return callFn('MEDIA', rest);
      if(code===2) return callFn('CONT.NUM', rest);
      if(code===3) return callFn('CONT.VALORES', rest);
      if(code===4) return callFn('MAXIMO', rest);
      if(code===5) return callFn('MINIMO', rest);
      if(code===6) return callFn('PRODUTO', rest);
      if(code===7||code===8) return callFn('DESVPAD', rest);
      if(code===10||code===11){ const sd = computeStats(flatNums(rest)).stdDev; return sd*sd; }
      return callFn('SOMA', rest);
    }
    if(fn==='MEDIA'||fn==='AVERAGE'){ const n=flatNums(args); return n.length?n.reduce((a,b)=>a+b,0)/n.length:0; }
    if(fn==='CONT.NUM'||fn==='COUNT') return flatNums(args).length;
    if(fn==='CONT.VALORES'||fn==='COUNTA') return args.reduce((c,a)=>c+(Array.isArray(a)?a.filter(x=>x!=null&&x!=='').length:(a!=null&&a!==''?1:0)),0);
    if(fn==='CONT.DISTINTOS'||fn==='COUNTUNIQUE'){ const s=new Set(); args.forEach(a=>(Array.isArray(a)?a:[a]).forEach(x=>{if(x!=null&&x!=='') s.add(String(x));})); return s.size; }
    if(fn==='MAXIMO'||fn==='MAXIMOA'||fn==='MAX'){ const n=flatNums(args); return n.length?Math.max(...n):0; }
    if(fn==='MINIMO'||fn==='MINIMOA'||fn==='MIN'){ const n=flatNums(args); return n.length?Math.min(...n):0; }
    if(fn==='MAXIMOSES'||fn==='MAXSES'||fn==='MAXIFS'){
      const vr = Array.isArray(args[0])?args[0]:[args[0]], out=[];
      for(let k=0;k<vr.length;k++){
        let ok=true; for(let p=1;p+1<args.length;p+=2){ const cr=Array.isArray(args[p])?args[p]:[args[p]]; if(!matchCriteria(cr[k],args[p+1])){ok=false;break;} }
        if(ok && isNumVal(vr[k])) out.push(toNum(vr[k]));
      }
      return out.length?Math.max(...out):0;
    }
    if(fn==='MINIMOSES'||fn==='MINSES'||fn==='MINIFS'){
      const vr = Array.isArray(args[0])?args[0]:[args[0]], out=[];
      for(let k=0;k<vr.length;k++){
        let ok=true; for(let p=1;p+1<args.length;p+=2){ const cr=Array.isArray(args[p])?args[p]:[args[p]]; if(!matchCriteria(cr[k],args[p+1])){ok=false;break;} }
        if(ok && isNumVal(vr[k])) out.push(toNum(vr[k]));
      }
      return out.length?Math.min(...out):0;
    }
    if(fn==='MAIOR'||fn==='LARGE'){ const n=flatNums([args[0]]).sort((a,b)=>b-a); return n[Math.max(1,Math.round(toNum(args[1]??1)))-1]??0; }
    if(fn==='MENOR'||fn==='SMALL'){ const n=flatNums([args[0]]).sort((a,b)=>a-b); return n[Math.max(1,Math.round(toNum(args[1]??1)))-1]??0; }
    if(fn==='MED'||fn==='MEDIAN') return computeStats(flatNums(args)).median;
    if(fn==='DESVPAD'||fn==='STDEV') return computeStats(flatNums(args)).stdDev;
    if(fn==='SOMASE'||fn==='SUMIF'){
      const rng = Array.isArray(args[0])?args[0]:[args[0]], crit=args[1], sr=args[2]?(Array.isArray(args[2])?args[2]:[args[2]]):rng;
      let s=0; for(let k=0;k<rng.length;k++) if(matchCriteria(rng[k],crit)) s+=toNum(sr[k]); return s;
    }
    if(fn==='SOMASES'||fn==='SUMIFS'){
      const sr = Array.isArray(args[0])?args[0]:[args[0]];
      let s=0;
      for(let k=0;k<sr.length;k++){
        let ok=true;
        for(let p=1;p+1<args.length;p+=2){ const cr=Array.isArray(args[p])?args[p]:[args[p]]; if(!matchCriteria(cr[k],args[p+1])){ok=false;break;} }
        if(ok) s+=toNum(sr[k]);
      }
      return s;
    }
    if(fn==='CONT.SE'||fn==='COUNTIF'){
      const rng = Array.isArray(args[0])?args[0]:[args[0]];
      return rng.filter(v=>matchCriteria(v,args[1])).length;
    }
    if(fn==='CONT.SES'||fn==='COUNTIFS'){
      const r0 = Array.isArray(args[0])?args[0]:[args[0]];
      let c=0;
      for(let k=0;k<r0.length;k++){
        let ok=true;
        for(let p=0;p+1<args.length;p+=2){ const cr=Array.isArray(args[p])?args[p]:[args[p]]; if(!matchCriteria(cr[k],args[p+1])){ok=false;break;} }
        if(ok) c++;
      }
      return c;
    }
    if(fn==='SE'||fn==='IF') return args[0] ? (args[1]??true) : (args[2]??false);
    if(fn==='ARRED'||fn==='ROUND'){ const f=10**Math.round(toNum(args[1]??0)); return Math.round(toNum(args[0])*f)/f; }
    if(fn==='ABS') return Math.abs(toNum(args[0]));
    if(fn==='CORREL'||fn==='RQUAD'||fn==='RSQ'){
      const ys=(Array.isArray(args[0])?args[0]:[args[0]]).map(toNum);
      const xs=(Array.isArray(args[1])?args[1]:[args[1]]).map(toNum);
      const n=Math.min(xs.length,ys.length); if(n<2) return 0;
      let sx=0,sy=0,sxy=0,sxx=0,syy=0;
      for(let k=0;k<n;k++){sx+=xs[k];sy+=ys[k];sxy+=xs[k]*ys[k];sxx+=xs[k]*xs[k];syy+=ys[k]*ys[k];}
      const den=Math.sqrt(Math.max(0,(n*sxx-sx*sx)*(n*syy-sy*sy)));
      const r=den>0?(n*sxy-sx*sy)/den:0;
      return fn==='CORREL'?r:r*r;
    }
    return 0;
  }
  function pPrim(){
    const t = peek();
    if(!t) return null;
    if(t.t==='num'){ next(); return parseFloat(t.v); }
    if(t.t==='str'){ next(); return t.v; }
    if(t.t==='ref'){ next(); return resolveColRef(t.v); }
    if(t.t==='lp'){ next(); const v=pCmp(); if(peek()?.t==='rp') next(); return v; }
    if(t.t==='id'){
      const id = next().v, u = normFn(id);
      if(peek()?.t==='lp'){
        next();
        if(u==='SEERRO'||u==='IFERROR'){
          let v=null, err=false;
          try{ v=pCmp(); }catch{ err=true; let d=0; while(peek()){ if(peek().t==='lp') d++; else if(peek().t==='rp'){if(d===0)break;d--;} else if(peek().t==='sep'&&d===0) break; next(); } }
          if(peek()?.t==='sep'){ next(); const fb=pCmp(); if(peek()?.t==='rp') next(); return err?fb:v; }
          if(peek()?.t==='rp') next(); return v;
        }
        const args=[];
        if(peek()?.t!=='rp'){ args.push(pCmp()); while(peek()?.t==='sep'){ next(); args.push(pCmp()); } }
        if(peek()?.t==='rp') next();
        return callFn(id, args);
      }
      if(u==='VERDADEIRO'||u==='TRUE') return true;
      if(u==='FALSO'||u==='FALSE') return false;
      return getRows(defaultSheetName).map(r=>r[id]);
    }
    return null;
  }

  try{
    const res = pCmp();
    return Array.isArray(res) ? res[0] : res;
  }catch{
    return null;
  }
}

function resolveTargetVal(w){
  const mode = w.kpiTargetMode || (w.kpiTargetField ? 'field' : (w.kpiTarget != null ? 'fixed' : 'none'));
  if(mode === 'none') return null;
  if(mode === 'field' && w.kpiTargetField){
    const tRows = getFilteredRows(w.kpiTargetSheet || w.sheetName, w.id);
    if(!tRows.length) return null;
    return agg(tRows.map(r=>r[w.kpiTargetField]), w.kpiTargetAggregation || 'avg');
  }
  if(mode === 'fixed' && w.kpiTarget != null) return w.kpiTarget;
  return null;
}

function buildLegendOpt(show, pos, mutedColor){
  const base = {show:Boolean(show), type:'scroll', textStyle:{color:mutedColor,fontSize:11}};
  if(pos === 'right') return {...base, orient:'vertical', right:4, top:'middle'};
  if(pos === 'top') return {...base, orient:'horizontal', top:0, left:'center'};
  return {...base, orient:'horizontal', bottom:0, left:'center'};
}

function renderLockScreen(){
  const sec = PAYLOAD.security || {};
  appEl.innerHTML = '<div class="lock-screen"><div class="lock-card">'+
    '<div class="lock-badge">🔒</div>'+
    '<div class="lock-title">'+escHtml(sec.lockTitle || 'Dashboard Protegido')+'</div>'+
    '<div class="lock-sub">'+escHtml(sec.lockSubtitle || 'Insira a senha para descriptografar e visualizar os dados.')+'</div>'+
    '<form id="unlockForm"><input id="pwdInput" class="lock-input" type="password" placeholder="Digite a senha de acesso..." autofocus />'+
    '<button class="lock-btn" type="submit">Desbloquear Dashboard</button></form>'+
    '<div id="pwdErr" class="lock-err"></div>'+
    (sec.hint ? '<div class="lock-hint">Dica: '+escHtml(String(sec.hint).replace(/^dica\\s*:\\s*/i,''))+'</div>' : '')+
    '</div></div>';

  document.getElementById('unlockForm').onsubmit = async function(e){
    e.preventDefault();
    const pwd = document.getElementById('pwdInput').value;
    const errEl = document.getElementById('pwdErr');
    errEl.textContent = 'Verificando criptografia AES-256...';
    try{
      const unlocked = await decryptEnvelope(PAYLOAD.envelope, pwd);
      state.project = unlocked.project;
      state.theme = unlocked.theme;
      state.bg = unlocked.background;
      state.activePageId = state.project.activePageId || state.project.pages[0].id;
      renderDashboard();
    }catch(ex){
      errEl.textContent = (ex && ex.message && ex.message.includes('WebCrypto'))
        ? 'Este navegador bloqueou WebCrypto em file://. Abra via Chrome/Edge atual ou HTTPS.'
        : 'Senha incorreta. Tente novamente.';
    }
  };
}

function applyBg(el, bg){
  if(bg.mode === 'gradient'){
    const stops = [bg.gradientFrom, bg.gradientVia, bg.gradientTo].filter(Boolean).join(',');
    el.style.background = 'linear-gradient('+bg.gradientAngle+'deg,'+stops+')';
  } else {
    el.style.background = bg.color;
  }
}

function renderDashboard(){
  const activeEl = document.activeElement;
  const keepFocusKey = activeEl && activeEl.dataset ? activeEl.dataset.keepFocus : null;
  const keepSelStart = activeEl && typeof activeEl.selectionStart === 'number' ? activeEl.selectionStart : null;
  const keepSelEnd = activeEl && typeof activeEl.selectionEnd === 'number' ? activeEl.selectionEnd : null;

  state.charts.forEach(c=>{try{c.dispose();}catch{}});
  state.charts = [];

  const {project, theme, bg} = state;
  const page = project.pages.find(p=>p.id===state.activePageId) || project.pages[0];
  const pageBg = page.backgroundOverride || bg;
  const nav = project.navigation;

  appEl.innerHTML = '';
  appEl.style.color = theme.textColor;
  appEl.style.flexDirection = nav.style === 'topbar' ? 'column' : 'row';
  applyBg(appEl, pageBg);

  // Filter / Cross-filter banner (suporta múltiplos filtros combinados com Shift+Clique!)
  const activeCount = state.filters.length + state.crossFilters.length;
  if(activeCount > 0){
    bannerEl.style.display = 'flex';
    if(state.crossFilters.length > 0){
      const summary = state.crossFilters.map(cf=>cf.field+': '+cf.values.join(', ')).join(' • ');
      bannerTxt.textContent = 'Filtrando: ' + summary + (state.filters.length ? ' (+'+state.filters.length+' filtro)' : '') + '  (Shift+clique combina)';
    } else {
      bannerTxt.textContent = activeCount + ' filtro(s) ativo(s)';
    }
  } else {
    bannerEl.style.display = 'none';
  }

  // Navigation Menu (com contraste corrigido para temas claros com sidebar escura como Saint-Gobain Corporate!)
  const isLightMenu = theme.mode === 'light' && theme.id !== 'ocean-slate' && theme.id !== 'saint-gobain-light';
  const menuText = isLightMenu ? '#0f172a' : '#f8fafc';

  if(nav.style !== 'hidden'){
    const navEl = document.createElement('nav');
    navEl.style.background = theme.menuBg;
    navEl.style.borderColor = theme.menuBorder;
    navEl.style.color = menuText;
    if(nav.style === 'sidebar' || nav.style === 'rail'){
      navEl.className = 'nav-sidebar';
      navEl.style.width = (nav.style === 'rail' ? 68 : (nav.width || 224)) + 'px';
      if(nav.showLogo){
        const brand = document.createElement('div');
        brand.style.padding = '6px 8px 14px';
        brand.innerHTML = '<div style="font-weight:800;font-size:15px">'+escHtml(nav.style==='rail'?'BI':nav.brandTitle)+'</div>'+
          (nav.style==='rail'?'':'<div style="font-size:11px;opacity:.68">'+escHtml(nav.brandSubtitle)+'</div>');
        navEl.appendChild(brand);
      }
    } else if(nav.style === 'topbar'){
      navEl.className = 'nav-topbar';
      const brand = document.createElement('div');
      brand.innerHTML = '<strong style="font-size:15px">'+escHtml(nav.brandTitle)+'</strong>';
      navEl.appendChild(brand);
    } else if(nav.style === 'floating-pills'){
      navEl.className = 'nav-pills';
      navEl.style[nav.position === 'bottom' ? 'bottom' : 'top'] = '14px';
    }

    const btnWrap = document.createElement('div');
    btnWrap.style.display = 'flex';
    btnWrap.style.flexDirection = (nav.style === 'sidebar' || nav.style === 'rail') ? 'column' : 'row';
    btnWrap.style.gap = '6px';

    project.pages.forEach(p=>{
      const b = document.createElement('button');
      b.className = 'nav-btn' + (p.id === page.id ? ' active' : '');
      if(p.id === page.id) b.style.background = theme.accentColor;
      b.textContent = nav.style === 'rail' ? p.name.slice(0,2).toUpperCase() : p.name;
      b.onclick = ()=>{ state.activePageId = p.id; renderDashboard(); };
      btnWrap.appendChild(b);
    });
    navEl.appendChild(btnWrap);
    appEl.appendChild(navEl);
  }

  // Canvas
  const wrap = document.createElement('div');
  wrap.className = 'canvas-wrap';

  if(pageBg.mode === 'image' && pageBg.imageDataUrl){
    const imgBg = document.createElement('div');
    imgBg.className = 'canvas-bg-img';
    imgBg.style.backgroundImage = 'url('+pageBg.imageDataUrl+')';
    imgBg.style.opacity = String(pageBg.imageOpacity ?? 0.25);
    if(pageBg.imageBlur) imgBg.style.filter = 'blur('+pageBg.imageBlur+'px)';
    wrap.appendChild(imgBg);
  }

  const rawStageW = page.widgets.reduce((m,w)=>Math.max(m, w.x + w.w + 24), 1248);
  const rawStageH = page.widgets.reduce((m,w)=>Math.max(m, w.y + w.h + 80), 840);
  appEl.appendChild(wrap);

  // Escala responsiva inteligente para evitar cortes laterais em notebooks (1366px / 1440px) mantendo ECharts em DPI nativo
  const availW = Math.max(360, wrap.clientWidth - 20);
  const sx = availW < rawStageW ? Math.max(0.72, availW / rawStageW) : 1;
  const stageW = Math.round(rawStageW * sx);
  const stageH = Math.round(rawStageH * sx);

  if(pageBg.pattern && pageBg.pattern !== 'none'){
    const pat = document.createElement('div');
    pat.className = 'canvas-pattern';
    pat.style.minWidth = stageW + 'px';
    pat.style.minHeight = stageH + 'px';
    if(pageBg.pattern === 'dots'){
      pat.style.backgroundImage = 'radial-gradient('+(theme.mode==='dark'?'rgba(148,163,184,0.16)':'rgba(15,23,42,0.1)')+' 1px, transparent 1px)';
      pat.style.backgroundSize = '20px 20px';
    } else {
      const lc = theme.mode==='dark'?'rgba(148,163,184,0.06)':'rgba(15,23,42,0.05)';
      pat.style.backgroundImage = 'linear-gradient('+lc+' 1px, transparent 1px), linear-gradient(90deg, '+lc+' 1px, transparent 1px)';
      pat.style.backgroundSize = '32px 32px';
    }
    wrap.appendChild(pat);
  }

  const stage = document.createElement('div');
  stage.className = 'canvas-stage';
  stage.style.width = stageW + 'px';
  stage.style.height = stageH + 'px';
  wrap.appendChild(stage);

  const shadowMap = {none:'none',sm:'0 2px 10px rgba(0,0,0,0.14)',md:'0 10px 28px rgba(0,0,0,0.22)',lg:'0 18px 46px rgba(0,0,0,0.34)'};

  page.widgets.forEach(w=>{
    const card = document.createElement('div');
    card.className = 'widget-card';
    card.style.left = Math.round(w.x * sx) + 'px';
    card.style.top = Math.round(w.y * sx) + 'px';
    card.style.width = Math.round(w.w * sx) + 'px';
    card.style.height = Math.round(w.h * sx) + 'px';
    card.style.zIndex = String(w.zIndex || 2);
    card.style.background = w.style.backgroundColor || theme.surfaceColor;
    card.style.border = '1px solid ' + (w.style.borderColor || theme.surfaceBorder);
    card.style.borderRadius = (w.style.borderRadius ?? 16) + 'px';
    card.style.padding = (w.style.padding ?? 14) + 'px';
    card.style.opacity = String(w.style.opacity ?? 0.96);
    card.style.boxShadow = shadowMap[w.style.shadow] || shadowMap.md;

    if(w.style.showHeader && w.type !== 'text'){
      const hdr = document.createElement('div');
      hdr.className = 'widget-hdr';
      hdr.innerHTML = '<div style="min-width:0"><div class="widget-title" style="color:'+(w.style.titleColor||theme.textColor)+'">'+escHtml(w.title||'')+'</div>'+(w.subtitle?'<div class="widget-sub" style="color:'+theme.mutedTextColor+'">'+escHtml(w.subtitle)+'</div>':'')+'</div>';
      const wCross = state.crossFilters.filter(cf=>cf.sourceWidgetId === w.id);
      if(wCross.length > 0){
        const clr = document.createElement('button');
        clr.textContent = wCross.flatMap(cf=>cf.values).join(', ') + ' ×';
        clr.style.cssText = 'max-width:160px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;border:1px solid rgba(0,159,227,.5);background:rgba(0,159,227,.2);color:#7dd3fc;border-radius:999px;padding:2px 8px;font-size:10px;font-weight:700;cursor:pointer;flex-shrink:0';
        clr.onclick = ()=>{ state.crossFilters = state.crossFilters.filter(cf=>cf.sourceWidgetId!==w.id); renderDashboard(); };
        hdr.appendChild(clr);
      }
      card.appendChild(hdr);
    }

    const body = document.createElement('div');
    body.className = 'widget-body';
    card.appendChild(body);
    stage.appendChild(card);

    renderWidget(w, body);
  });

  if(keepFocusKey){
    const targetEl = appEl.querySelector('[data-keep-focus="'+keepFocusKey+'"]');
    if(targetEl){
      targetEl.focus();
      if(keepSelStart != null && targetEl.setSelectionRange){
        try{ targetEl.setSelectionRange(keepSelStart, keepSelEnd ?? keepSelStart); }catch{}
      }
    }
  }
}

function renderWidget(w, body){
  const {theme} = state;
  const sheet = getSheet(w.sheetName);
  const rows = getFilteredRows(w.sheetName, w.id);
  const rawRows = getRawRows(w.sheetName);
  const palette = (w.style.colorPalette && w.style.colorPalette.length) ? w.style.colorPalette : theme.palette;
  const sColors = w.style.seriesColors || {};
  const cFor = (k, idx) => sColors[k] || palette[idx % palette.length];
  const accent = w.style.accentColor || theme.accentColor;

  // 1. TEXT (com interpolação inteligente de fórmulas {=SOMA(...)} e {=CONT.DISTINTOS(...)})
  if(w.type === 'text'){
    const raw = w.textContent || w.title || '';
    const rendered = raw.replace(/\\{(=[^}]+)\\}/g, (_, f) => {
      const fv = evalExcelFormula(f, w.sheetName, false);
      const isCount = /^=\\s*(CONT\\.|COUNT)/i.test(f);
      const fmt = isCount ? 'integer' : (w.numberFormat || 'number');
      return fmtVal(fv, fmt);
    });
    const sz = w.textSize==='2xl'?'24px':w.textSize==='xl'?'20px':w.textSize==='lg'?'16px':w.textSize==='md'?'14px':'12px';
    body.innerHTML = '<div style="display:flex;align-items:center;height:100%;justify-content:'+(w.textAlign==='center'?'center':w.textAlign==='right'?'flex-end':'flex-start')+';text-align:'+(w.textAlign||'left')+';font-size:'+sz+';font-weight:700;white-space:pre-wrap;color:'+(w.style.titleColor||theme.textColor)+'">'+escHtml(rendered)+'</div>';
    return;
  }

  // 2. KPI CARD (Fórmula Excel + Meta da Planilha + Sparkline + Participação % no Cross-Filter)
  if(w.type === 'kpi'){
    const usesFormula = Boolean(w.excelFormula) && (w.useExcelFormula || !w.valueField);
    let val = 0;
    if(usesFormula){
      val = evalExcelFormula(w.excelFormula, w.sheetName, false);
    } else if(w.valueField){
      val = agg(rows.map(r=>r[w.valueField]), w.aggregation);
    }
    const numVal = typeof val === 'number' ? val : toNum(val);
    const targetVal = resolveTargetVal(w);

    let filterHtml = '';
    if(rows.length < rawRows.length && typeof val === 'number'){
      let unf = null;
      if(usesFormula){
        const r = evalExcelFormula(w.excelFormula, w.sheetName, true);
        if(typeof r === 'number') unf = r;
      } else if(w.valueField && (w.aggregation==='sum'||w.aggregation==='count'||w.aggregation==='countDistinct')){
        unf = agg(rawRows.map(r=>r[w.valueField]), w.aggregation);
      }
      const share = unf && unf > 0 ? ((numVal/unf)*100).toFixed(1).replace('.',',')+'% do total' : '';
      const sCross = sheet ? state.crossFilters.filter(cf=>cf.sheetName===sheet.name) : [];
      const allCrossVals = sCross.flatMap(cf=>cf.values);
      const lbl = allCrossVals.length ? (allCrossVals.slice(0,3).join(' + ') + (allCrossVals.length>3?'…':'')) : 'Filtrado';
      filterHtml = '<div style="display:flex;flex-wrap:wrap;align-items:center;gap:6px;font-size:10px;font-weight:700;margin-bottom:4px">'+
        '<span class="kpi-badge" style="background:'+accent+'25;color:'+accent+'">⚡ '+escHtml(lbl)+'</span>'+
        (share ? '<span style="color:'+theme.mutedTextColor+'">'+share+'</span>' : '')+'</div>';
    }

    let targetHtml = '';
    if(targetVal && targetVal !== 0 && typeof val === 'number'){
      const pct = (numVal / targetVal) * 100;
      const clamped = Math.min(100, Math.max(0, pct));
      const ok = pct >= 100;
      targetHtml = '<div style="display:flex;align-items:center;gap:6px;margin-bottom:4px">'+
        '<span class="kpi-badge" style="background:'+(ok?'rgba(16,185,129,.18)':'rgba(245,158,11,.18)')+';color:'+(ok?'#10b981':'#f59e0b')+'">'+pct.toFixed(1)+'%</span>'+
        '<span style="font-size:10px;opacity:.75;color:'+theme.mutedTextColor+'">Ref: '+escHtml(fmtVal(targetVal, w.numberFormat))+'</span></div>'+
        '<div style="height:6px;border-radius:999px;background:rgba(148,163,184,.2);overflow:hidden"><div style="height:100%;width:'+clamped+'%;border-radius:999px;background:'+(ok?'#10b981':accent)+'"></div></div>';
    }
    const bottomHtml = (filterHtml || targetHtml) ? '<div style="flex:1;min-width:0">'+filterHtml+targetHtml+'</div>' : '';

    let sparkHtml = '';
    if(w.kpiSparklineField && rows.length >= 2){
      const sp = rows.slice(-18).map(r=>toNum(r[w.kpiSparklineField]));
      const mn = Math.min(...sp), mx = Math.max(...sp), span = mx - mn || 1;
      const d = 'M ' + sp.map((v,i)=>((i/(sp.length-1))*90).toFixed(1)+','+(26-((v-mn)/span)*22).toFixed(1)).join(' L ');
      sparkHtml = '<svg width="90" height="28" style="flex-shrink:0;overflow:visible"><path d="'+d+'" fill="none" stroke="'+accent+'" stroke-width="2" stroke-linecap="round"/></svg>';
    }

    body.innerHTML = '<div style="display:flex;flex-direction:column;justify-content:space-between;height:100%;gap:6px">'+
      '<div class="kpi-val" style="color:'+theme.textColor+'">'+escHtml((w.kpiPrefix||'')+fmtVal(val, w.numberFormat)+(w.kpiSuffix||''))+'</div>'+
      '<div style="display:flex;align-items:flex-end;justify-content:space-between;gap:8px">'+bottomHtml+sparkHtml+'</div>'+
      '</div>';
    return;
  }

  // 3. SLICER (Todos os 5 modos: dateRange com Trimestres, buttons, dropdown, list com busca, range slider!)
  if(w.type === 'slicer'){
    const field = w.slicerField || w.categoryField || (sheet && sheet.columns[0] && sheet.columns[0].name);
    if(!field || !sheet) return;
    const mode = w.slicerMode || 'buttons';
    const cur = state.filters.find(f=>f.widgetId===w.id);

    if(mode === 'search'){
      const uniqAll = Array.from(new Set(rawRows.map(r=>String(r[field]??'')))).filter(Boolean).sort((a,b)=>a.localeCompare(b,'pt-BR'));
      const curQ = (cur && cur.searchQuery) || (cur && cur.values && cur.values[0]) || state.slicerSearch[w.id] || '';
      const needle = normTxt(curQ);
      const matches = needle ? uniqAll.filter(v=>normTxt(v).includes(needle)) : uniqAll;
      const selVals = (cur && cur.values) || [];

      const wrap = document.createElement('div');
      wrap.style.cssText = 'display:flex;flex-direction:column;gap:6px;justify-content:center;height:100%';
      const row1 = document.createElement('div');
      row1.style.cssText = 'display:flex;align-items:center;gap:6px';
      const inp = document.createElement('input');
      inp.className = 'tbl-search';
      inp.dataset.keepFocus = 'slicer-search-' + w.id;
      inp.placeholder = 'Pesquisar ' + field + '...';
      inp.value = curQ;
      inp.style.borderColor = (curQ.trim() || selVals.length) ? accent : theme.surfaceBorder;
      inp.oninput = ()=>{
        state.slicerSearch[w.id] = inp.value;
        state.filters = state.filters.filter(f=>f.widgetId!==w.id);
        if(inp.value.trim()){
          state.filters.push({widgetId:w.id, sheetName:sheet.name, field, searchQuery:inp.value, global:w.slicerGlobal!==false});
        }
        renderDashboard();
      };
      const badge = document.createElement('span');
      badge.style.cssText = 'font-size:10px;font-weight:700;padding:3px 6px;border-radius:6px;border:1px solid '+theme.surfaceBorder+';color:'+(curQ.trim()?accent:theme.mutedTextColor)+';white-space:nowrap';
      badge.textContent = matches.length + '/' + uniqAll.length;
      row1.appendChild(inp);
      if(curQ || selVals.length){
        const clr = document.createElement('button');
        clr.className = 'tbl-btn';
        clr.textContent = '×';
        clr.title = 'Limpar pesquisa';
        clr.onclick = ()=>{
          state.slicerSearch[w.id] = '';
          state.filters = state.filters.filter(f=>f.widgetId!==w.id);
          renderDashboard();
        };
        row1.appendChild(clr);
      }
      row1.appendChild(badge);
      wrap.appendChild(row1);

      if(curQ.trim() || selVals.length){
        const chips = document.createElement('div');
        chips.style.cssText = 'display:flex;flex-wrap:wrap;gap:4px;max-height:54px;overflow:auto';
        if(!matches.length){
          chips.innerHTML = '<span style="font-size:11px;opacity:.6">Nenhum resultado para "'+escHtml(curQ)+'"</span>';
        } else {
          matches.slice(0,18).forEach(v=>{
            const picked = selVals.includes(v);
            const b = document.createElement('button');
            b.className = 'slicer-preset' + (picked ? ' active' : '');
            if(picked){ b.style.background = accent; b.style.borderColor = accent; }
            else { b.style.background = accent + '18'; b.style.borderColor = accent + '44'; }
            b.textContent = v;
            b.onclick = ()=>{
              state.filters = state.filters.filter(f=>f.widgetId!==w.id);
              if(picked){
                state.slicerSearch[w.id] = '';
              } else {
                state.slicerSearch[w.id] = v;
                state.filters.push({widgetId:w.id, sheetName:sheet.name, field, values:[v], global:w.slicerGlobal!==false});
              }
              renderDashboard();
            };
            chips.appendChild(b);
          });
        }
        wrap.appendChild(chips);
      }
      body.appendChild(wrap);
      return;
    }

    if(mode === 'dateRange'){
      const dates = rawRows.map(r=>toIsoDate(r[field])).filter(Boolean).sort();
      const minD = dates[0] || '', maxD = dates[dates.length-1] || '';
      const yr = (maxD || '2026').slice(0,4);
      const sVal = (cur && cur.dateRange && cur.dateRange[0]) || minD;
      const eVal = (cur && cur.dateRange && cur.dateRange[1]) || maxD;
      const hasD = Boolean(cur && cur.dateRange);
      const wrap = document.createElement('div');
      wrap.style.cssText = 'display:flex;flex-direction:column;gap:5px;justify-content:center;height:100%;overflow:auto';
      const row1 = document.createElement('div');
      row1.style.cssText = 'display:flex;align-items:center;gap:6px';
      const inStyle = 'flex:1;padding:5px 7px;border-radius:8px;border:1px solid '+(hasD?accent:'rgba(148,163,184,.28)')+';background:'+(theme.mode==='dark'?'rgba(2,6,23,.5)':'#f8fafc')+';color:inherit;font-size:11px;color-scheme:'+(theme.mode==='dark'?'dark':'light');
      row1.innerHTML = '<input id="d1-'+w.id+'" type="date" value="'+sVal+'" style="'+inStyle+'" /><span style="font-size:10px;opacity:.65">até</span><input id="d2-'+w.id+'" type="date" value="'+eVal+'" style="'+inStyle+'" />';
      wrap.appendChild(row1);

      const presetsRow = document.createElement('div');
      presetsRow.style.cssText = 'display:flex;flex-wrap:wrap;gap:4px';
      const presets = [
        {l:'Tudo',a:'',b:''},
        {l:'1º Tri',a:yr+'-01-01',b:yr+'-03-31'},
        {l:'2º Tri',a:yr+'-04-01',b:yr+'-06-30'},
        {l:'3º Tri',a:yr+'-07-01',b:yr+'-09-30'},
        {l:'4º Tri',a:yr+'-10-01',b:yr+'-12-31'},
        {l:'1º Sem',a:yr+'-01-01',b:yr+'-06-30'},
        {l:'2º Sem',a:yr+'-07-01',b:yr+'-12-31'}
      ];
      presets.forEach(pr=>{
        const b = document.createElement('button');
        const act = pr.l==='Tudo' ? !hasD : (cur && cur.dateRange && cur.dateRange[0]===pr.a && cur.dateRange[1]===pr.b);
        b.className = 'slicer-preset' + (act ? ' active' : '');
        if(act){ b.style.background = accent; b.style.borderColor = accent; }
        b.textContent = pr.l;
        b.onclick = ()=>{
          state.filters = state.filters.filter(f=>f.widgetId!==w.id);
          if(pr.l!=='Tudo') state.filters.push({widgetId:w.id, sheetName:sheet.name, field, dateRange:[pr.a,pr.b], global:w.slicerGlobal!==false});
          renderDashboard();
        };
        presetsRow.appendChild(b);
      });
      wrap.appendChild(presetsRow);
      body.appendChild(wrap);

      const applyD = ()=>{
        const d1 = document.getElementById('d1-'+w.id).value;
        const d2 = document.getElementById('d2-'+w.id).value;
        state.filters = state.filters.filter(f=>f.widgetId!==w.id);
        if(d1 || d2) state.filters.push({widgetId:w.id, sheetName:sheet.name, field, dateRange:[d1,d2], global:w.slicerGlobal!==false});
        renderDashboard();
      };
      document.getElementById('d1-'+w.id).onchange = applyD;
      document.getElementById('d2-'+w.id).onchange = applyD;
      return;
    }

    if(mode === 'range'){
      const nums = rawRows.map(r=>toNum(r[field])).filter(Number.isFinite);
      const mn = nums.length ? Math.min(...nums) : 0, mx = nums.length ? Math.max(...nums) : 100;
      const lo = (cur && cur.range) ? cur.range[0] : mn;
      const hi = (cur && cur.range) ? cur.range[1] : mx;
      body.innerHTML = '<div style="display:flex;flex-direction:column;gap:6px;justify-content:center;height:100%">'+
        '<div style="display:flex;justify-content:space-between;font-size:11px;font-family:monospace"><span>'+fmtVal(lo,w.numberFormat)+'</span><span>'+fmtVal(hi,w.numberFormat)+'</span></div>'+
        '<div style="display:flex;gap:8px"><input id="r1-'+w.id+'" type="range" min="'+mn+'" max="'+mx+'" value="'+lo+'" style="flex:1;accent-color:'+accent+'" /><input id="r2-'+w.id+'" type="range" min="'+mn+'" max="'+mx+'" value="'+hi+'" style="flex:1;accent-color:'+accent+'" /></div></div>';
      const applyR = ()=>{
        const v1 = Number(document.getElementById('r1-'+w.id).value);
        const v2 = Number(document.getElementById('r2-'+w.id).value);
        state.filters = state.filters.filter(f=>f.widgetId!==w.id);
        state.filters.push({widgetId:w.id, sheetName:sheet.name, field, range:[Math.min(v1,v2), Math.max(v1,v2)], global:w.slicerGlobal!==false});
        renderDashboard();
      };
      document.getElementById('r1-'+w.id).onchange = applyR;
      document.getElementById('r2-'+w.id).onchange = applyR;
      return;
    }

    const uniq = Array.from(new Set(rawRows.map(r=>String(r[field]??'')))).filter(Boolean).sort((a,b)=>a.localeCompare(b,'pt-BR'));
    const selected = cur ? (cur.values || []) : [];

    if(mode === 'dropdown'){
      const sel = document.createElement('select');
      sel.style.cssText = 'width:100%;padding:7px 10px;border-radius:8px;border:1px solid '+theme.surfaceBorder+';background:'+(theme.mode==='dark'?'#0f172a':'#ffffff')+';color:'+theme.textColor+';font-size:12px;outline:none';
      sel.innerHTML = '<option value="">Todos ('+uniq.length+')</option>' + uniq.map(v=>'<option value="'+escHtml(v)+'"'+(selected[0]===v?' selected':'')+'>'+escHtml(v)+'</option>').join('');
      sel.onchange = ()=>{
        state.filters = state.filters.filter(f=>f.widgetId!==w.id);
        if(sel.value) state.filters.push({widgetId:w.id, sheetName:sheet.name, field, values:[sel.value], global:w.slicerGlobal!==false});
        renderDashboard();
      };
      body.style.justifyContent = 'center';
      body.appendChild(sel);
      return;
    }

    const toggleVal = val => {
      const next = selected.includes(val) ? selected.filter(x=>x!==val) : [...selected, val];
      state.filters = state.filters.filter(f=>f.widgetId!==w.id);
      if(next.length) state.filters.push({widgetId:w.id, sheetName:sheet.name, field, values:next, global:w.slicerGlobal!==false});
      renderDashboard();
    };

    if(mode === 'list'){
      const listEl = document.createElement('div');
      listEl.style.cssText = 'flex:1;min-height:0;overflow:auto;display:flex;flex-direction:column;gap:3px';
      const renderListItems = () => {
        const q = (state.slicerSearch[w.id] || '').toLowerCase();
        listEl.innerHTML = '';
        uniq.filter(v=>!q || v.toLowerCase().includes(q)).forEach(val=>{
          const act = selected.includes(val);
          const lbl = document.createElement('label');
          lbl.style.cssText = 'display:flex;align-items:center;gap:8px;padding:4px 8px;border-radius:7px;font-size:12px;cursor:pointer;'+(act?'background:'+accent+'25':'');
          lbl.innerHTML = '<input type="checkbox"'+(act?' checked':'')+' style="accent-color:'+accent+'" /><span>'+escHtml(val)+'</span>';
          lbl.querySelector('input').onchange = ()=>toggleVal(val);
          listEl.appendChild(lbl);
        });
      };
      if(uniq.length > 8){
        const inp = document.createElement('input');
        inp.className = 'tbl-search';
        inp.style.marginBottom = '6px';
        inp.placeholder = 'Buscar opção...';
        inp.value = state.slicerSearch[w.id] || '';
        inp.oninput = ()=>{ state.slicerSearch[w.id] = inp.value; renderListItems(); };
        body.appendChild(inp);
      }
      renderListItems();
      body.appendChild(listEl);
      return;
    }

    // Buttons / Chips
    const wrap = document.createElement('div');
    wrap.style.cssText = 'display:flex;flex-wrap:wrap;gap:6px;overflow:auto;align-content:flex-start';
    const allBtn = document.createElement('button');
    allBtn.className = 'slicer-chip' + (selected.length===0 ? ' active' : '');
    if(selected.length===0){ allBtn.style.background = accent; allBtn.style.borderColor = accent; }
    allBtn.textContent = 'Todos';
    allBtn.onclick = ()=>{ state.filters = state.filters.filter(f=>f.widgetId!==w.id); renderDashboard(); };
    wrap.appendChild(allBtn);
    uniq.forEach(val=>{
      const act = selected.includes(val);
      const btn = document.createElement('button');
      btn.className = 'slicer-chip' + (act ? ' active' : '');
      if(act){ btn.style.background = accent; btn.style.borderColor = accent; }
      else if(selected.length > 0){ btn.style.opacity = '0.62'; }
      btn.textContent = val;
      btn.onclick = ()=>toggleVal(val);
      wrap.appendChild(btn);
    });
    body.appendChild(wrap);
    return;
  }

  // 4. MATRIX (Hierarquia Expansível + Múltiplos Valores c/ Agregação Individual + Pesquisa Sincronizada + Heatmap + % + Cross-Filter)
  if(w.type === 'matrix'){
    if(!sheet) return;
    const rFields = (w.matrixRowFields && w.matrixRowFields.length)
      ? w.matrixRowFields.filter(Boolean)
      : [w.matrixRowField || w.categoryField || (sheet.columns[0] && sheet.columns[0].name), w.matrixSubRowField].filter(Boolean);
    const cField = w.matrixColField;
    const specs = (w.matrixValues && w.matrixValues.length)
      ? w.matrixValues.filter(v=>v && v.field)
      : (w.valueField ? [{field:w.valueField, aggregation:w.aggregation||'sum', numberFormat:w.numberFormat||'auto'}] : []);
    if(!rFields.length || !specs.length) return;

    const mSync = w.searchSyncWithDashboard !== false;
    if(!state.matrixUi[w.id]){
      state.matrixUi[w.id] = {search:'', expanded:{}};
    }
    const mui = state.matrixUi[w.id];
    const hasFilter = state.filters.find(f=>f.widgetId===w.id);
    if(!hasFilter && mSync && mui.search) mui.search = '';
    const searchFields = [...rFields, ...(cField && !rFields.includes(cField) ? [cField] : [])];

    const mRows = mui.search.trim()
      ? rows.filter(r=>searchFields.some(f=>normTxt(r[f]).includes(normTxt(mui.search))))
      : rows;

    const hasColPivot = Boolean(cField);
    const cKeys = hasColPivot ? Array.from(new Set(mRows.map(r=>String(r[cField]??'(Vazio)')))) : ['__TOTAL__'];
    const multiSpecPivot = hasColPivot && specs.length > 1;
    const hasHier = rFields.length > 1;
    const minBySpec = specs.map(()=>Infinity), maxBySpec = specs.map(()=>-Infinity);
    const calcSpecs = sub => specs.map(sp => sub.length ? agg(sub.map(r=>r[sp.field]), sp.aggregation||'sum') : 0);

    function buildLevel(subRows, depth, pPath){
      const fld = rFields[depth];
      if(!fld) return [];
      const grp = new Map();
      subRows.forEach(r=>{
        const k = String(r[fld]??'(Vazio)');
        if(!grp.has(k)) grp.set(k,[]);
        grp.get(k).push(r);
      });
      const nodes = [];
      grp.forEach((gRows, lbl)=>{
        const id = pPath ? (pPath+'|||'+lbl) : lbl;
        const vals = {};
        cKeys.forEach(ck=>{
          const cSub = hasColPivot ? gRows.filter(r=>String(r[cField]??'(Vazio)')===ck) : gRows;
          const al = calcSpecs(cSub);
          vals[ck] = al;
          if(cSub.length) al.forEach((v,idx)=>{ if(v<minBySpec[idx]) minBySpec[idx]=v; if(v>maxBySpec[idx]) maxBySpec[idx]=v; });
        });
        const rTots = calcSpecs(gRows);
        const children = depth+1 < rFields.length ? buildLevel(gRows, depth+1, id) : [];
        nodes.push({id, label:lbl, field:fld, depth, values:vals, rowTotals:rTots, children});
      });
      if(w.sortByField) nodes.sort((a,b)=>cmpGroupRowsByField(grp.get(a.label)||[], grp.get(b.label)||[], w.sortByField));
      else if(w.sortBy==='value-desc') nodes.sort((a,b)=>(b.rowTotals[0]||0)-(a.rowTotals[0]||0));
      else if(w.sortBy==='value-asc') nodes.sort((a,b)=>(a.rowTotals[0]||0)-(b.rowTotals[0]||0));
      else if(w.sortBy==='label-asc') nodes.sort((a,b)=>a.label.localeCompare(b.label,'pt-BR',{numeric:true}));
      if(w.reverseOrder) nodes.reverse();
      return nodes;
    }

    const rootNodes = buildLevel(mRows, 0, '');
    const colTots = {};
    cKeys.forEach(ck=>{ colTots[ck] = calcSpecs(hasColPivot ? mRows.filter(r=>String(r[cField]??'(Vazio)')===ck) : mRows); });
    const grandTots = calcSpecs(mRows);

    // Toolbar (Pesquisa + Expandir/Recolher)
    const tb = document.createElement('div');
    tb.className = 'tbl-toolbar';
    const inp = document.createElement('input');
    inp.className = 'tbl-search';
    inp.dataset.keepFocus = 'matrix-search-' + w.id;
    inp.placeholder = 'Pesquisar em ' + rFields.join(', ') + '...';
    inp.value = mui.search;
    inp.oninput = ()=>{
      mui.search = inp.value;
      if(mSync){
        state.filters = state.filters.filter(f=>f.widgetId!==w.id);
        if(mui.search.trim()) state.filters.push({widgetId:w.id, sheetName:sheet.name, field:rFields[0], searchQuery:mui.search, searchFields, global:true});
      }
      renderDashboard();
    };
    tb.appendChild(inp);

    if(hasHier){
      const expBtn = document.createElement('button');
      expBtn.className = 'tbl-btn'; expBtn.textContent = '+'; expBtn.title = 'Expandir tudo';
      expBtn.onclick = ()=>{
        const walkAll = list => list.forEach(n=>{ if(n.children.length){ mui.expanded[n.id]=true; walkAll(n.children); } });
        walkAll(rootNodes); renderDashboard();
      };
      const colBtn = document.createElement('button');
      colBtn.className = 'tbl-btn'; colBtn.textContent = '−'; colBtn.title = 'Recolher tudo';
      colBtn.onclick = ()=>{ mui.expanded = {}; renderDashboard(); };
      tb.appendChild(expBtn); tb.appendChild(colBtn);
    }
    body.appendChild(tb);

    const flat = [];
    const walkVis = list => list.forEach(n=>{
      flat.push(n);
      if(n.children.length && (mui.search.trim() || mui.expanded[n.id])) walkVis(n.children);
    });
    walkVis(rootNodes);

    const thBg = theme.mode==='dark' ? '#0d1729' : '#f1f5f9';
    const tfBg = theme.mode==='dark' ? '#0b1526' : '#e8eef5';
    const scroll = document.createElement('div');
    scroll.className = 'tbl-scroll';
    scroll.style.borderColor = theme.surfaceBorder;
    const spLbl = sp => sp.label || (sp.field + ' (' + (AGG_LABELS[sp.aggregation||'sum']||sp.aggregation) + ')');

    const tbl = document.createElement('table');
    tbl.className = 'bi-tbl';
    if(multiSpecPivot){
      tbl.innerHTML = '<thead><tr><th rowspan="2" style="background:'+thBg+';color:'+theme.mutedTextColor+';border-bottom:1px solid '+theme.surfaceBorder+'">'+escHtml(rFields.join(' › ')+' \\\\ '+cField)+'</th>'+
        cKeys.map(c=>'<th colspan="'+specs.length+'" style="text-align:center;background:'+thBg+';color:'+theme.textColor+';border-bottom:1px solid '+theme.surfaceBorder+';border-left:1px solid '+theme.surfaceBorder+'">'+escHtml(c)+'</th>').join('')+
        (w.matrixShowTotals!==false ? '<th colspan="'+specs.length+'" style="text-align:center;background:'+thBg+';color:'+accent+';border-bottom:1px solid '+theme.surfaceBorder+';border-left:1px solid '+theme.surfaceBorder+'">Total</th>' : '')+
        '</tr><tr>'+
        cKeys.map(()=>specs.map((sp,si)=>'<th class="num" style="top:30px;font-size:10px;background:'+thBg+';color:'+theme.mutedTextColor+';border-bottom:1px solid '+theme.surfaceBorder+(si===0?';border-left:1px solid '+theme.surfaceBorder:'')+'">'+escHtml(spLbl(sp))+'</th>').join('')).join('')+
        (w.matrixShowTotals!==false ? specs.map((sp,si)=>'<th class="num" style="top:30px;font-size:10px;background:'+thBg+';color:'+accent+';border-bottom:1px solid '+theme.surfaceBorder+(si===0?';border-left:1px solid '+theme.surfaceBorder:'')+'">'+escHtml(spLbl(sp))+'</th>').join('') : '')+
        '</tr></thead>';
    } else {
      tbl.innerHTML = '<thead><tr><th style="background:'+thBg+';color:'+theme.mutedTextColor+';border-bottom:1px solid '+theme.surfaceBorder+'">'+escHtml(rFields.join(' › ')+(cField?' \\\\ '+cField:''))+'</th>'+
        (hasColPivot
          ? cKeys.map(c=>'<th class="num" style="background:'+thBg+';color:'+theme.mutedTextColor+';border-bottom:1px solid '+theme.surfaceBorder+'">'+escHtml(c)+'</th>').join('')
          : specs.map(sp=>'<th class="num" style="background:'+thBg+';color:'+theme.mutedTextColor+';border-bottom:1px solid '+theme.surfaceBorder+'">'+escHtml(spLbl(sp))+'</th>').join(''))+
        (hasColPivot && w.matrixShowTotals!==false ? '<th class="num" style="background:'+thBg+';color:'+theme.textColor+';border-bottom:1px solid '+theme.surfaceBorder+'">Total</th>' : '')+
        '</tr></thead>';
    }

    const tbody = document.createElement('tbody');
    flat.forEach(node=>{
      const tr = document.createElement('tr');
      const isExp = Boolean(mui.search.trim() || mui.expanded[node.id]);
      const isSel = getCrossSelectedSet(sheet.name, node.field).has(node.label);
      tr.style.cursor = 'pointer';
      tr.title = 'Clique para filtrar • Shift+clique para combinar';
      if(isSel) tr.style.background = accent + '26';
      tr.onclick = ev=>{
        const add = Boolean(ev && (ev.shiftKey||ev.ctrlKey||ev.metaKey) || state.multiKeyHeld);
        toggleCrossFilterState(w.id, sheet.name, node.field, node.label, add);
        renderDashboard();
      };
      const firstTd = document.createElement('td');
      firstTd.style.cssText = 'border-bottom:1px solid '+theme.surfaceBorder+';padding-left:'+(10+node.depth*18)+'px;font-weight:'+(node.children.length?700:500);
      if(node.children.length){
        const btn = document.createElement('button');
        btn.textContent = isExp ? '▾' : '▸';
        btn.style.cssText = 'margin-right:6px;width:17px;height:17px;border-radius:4px;border:1px solid '+theme.surfaceBorder+';background:transparent;color:'+accent+';cursor:pointer;font-size:10px';
        btn.onclick = ev => { ev.stopPropagation(); mui.expanded[node.id] = !mui.expanded[node.id]; renderDashboard(); };
        firstTd.appendChild(btn);
      } else if(hasHier){
        const dot = document.createElement('span'); dot.textContent = '• '; dot.style.opacity = '0.4';
        firstTd.appendChild(dot);
      }
      const lblSpan = document.createElement('span');
      lblSpan.textContent = node.label + (node.children.length ? ' ('+node.children.length+')' : '');
      firstTd.appendChild(lblSpan);
      tr.appendChild(firstTd);

      const addMetricTd = (val, sp, sIdx, bold, leftSep) => {
        const td = document.createElement('td');
        td.className = 'num';
        const fmt = sp.numberFormat || w.numberFormat;
        const mn = Number.isFinite(minBySpec[sIdx])?minBySpec[sIdx]:0;
        const mx = Number.isFinite(maxBySpec[sIdx])?maxBySpec[sIdx]:0;
        const spn = mx - mn || 1;
        const alpha = (!bold && w.matrixShowHeatmap) ? Math.max(0.05, Math.min(0.42, ((val - mn)/spn)*0.42)).toFixed(2) : 0;
        td.style.cssText = 'border-bottom:1px solid '+theme.surfaceBorder+(leftSep?';border-left:1px solid '+theme.surfaceBorder:'')+(bold?';color:'+accent+';font-weight:700':(w.matrixShowHeatmap?';background:rgba(0,159,227,'+alpha+')':''));
        const gt = grandTots[sIdx] || 0;
        const pct = (w.matrixShowPercent && gt > 0 && (sp.aggregation||'sum')==='sum') ? '<div style="font-size:10px;opacity:.65">'+((val/gt)*100).toFixed(1).replace('.',',')+'%</div>' : '';
        td.innerHTML = '<div>'+escHtml(fmtVal(val, fmt))+'</div>'+pct;
        tr.appendChild(td);
      };

      if(hasColPivot){
        cKeys.forEach(ck=>specs.forEach((sp,si)=>addMetricTd(node.values[ck][si]??0, sp, si, false, multiSpecPivot && si===0)));
        if(w.matrixShowTotals!==false) specs.forEach((sp,si)=>addMetricTd(node.rowTotals[si]??0, sp, si, true, multiSpecPivot && si===0));
      } else {
        specs.forEach((sp,si)=>addMetricTd(node.rowTotals[si]??0, sp, si, false, false));
      }
      tbody.appendChild(tr);
    });
    tbl.appendChild(tbody);

    if(w.matrixShowTotals!==false){
      const tfoot = document.createElement('tfoot');
      let fHtml = '<tr><td style="background:'+tfBg+';border-top:2px solid '+accent+'66">Total Geral</td>';
      if(hasColPivot){
        cKeys.forEach(ck=>specs.forEach((sp,si)=>{ fHtml += '<td class="num" style="background:'+tfBg+';border-top:2px solid '+accent+'66'+(multiSpecPivot&&si===0?';border-left:1px solid '+theme.surfaceBorder:'')+'">'+escHtml(fmtVal(colTots[ck][si]??0, sp.numberFormat||w.numberFormat))+'</td>'; }));
        specs.forEach((sp,si)=>{ fHtml += '<td class="num" style="background:'+tfBg+';color:'+accent+';border-top:2px solid '+accent+'66'+(multiSpecPivot&&si===0?';border-left:1px solid '+theme.surfaceBorder:'')+'">'+escHtml(fmtVal(grandTots[si]??0, sp.numberFormat||w.numberFormat))+'</td>'; });
      } else {
        specs.forEach((sp,si)=>{ fHtml += '<td class="num" style="background:'+tfBg+';color:'+accent+';border-top:2px solid '+accent+'66">'+escHtml(fmtVal(grandTots[si]??0, sp.numberFormat||w.numberFormat))+'</td>'; });
      }
      tfoot.innerHTML = fHtml + '</tr>';
      tbl.appendChild(tfoot);
    }
    scroll.appendChild(tbl);
    body.appendChild(scroll);
    return;
  }

  // 5. TABLE (Ordem exata de colunas + Busca + Ordenação clicável + Barra de Dados + Total opaco + CSV + Cross-Filter)
  if(w.type === 'table'){
    if(!sheet) return;
    const cols = (w.tableColumns && w.tableColumns.length)
      ? w.tableColumns.filter(c=>sheet.columns.some(sc=>sc.name===c))
      : sheet.columns.slice(0,8).map(c=>c.name);
    const numCols = new Set(sheet.columns.filter(c=>c.type==='number').map(c=>c.name));
    const tSync = w.searchSyncWithDashboard !== false;
    if(!state.tableUi[w.id]){
      state.tableUi[w.id] = {search:'', sortCol: w.tableSortColumn || null, sortDir: w.tableSortDir || 'desc'};
    }
    const ui = state.tableUi[w.id];
    const hasTblFilter = state.filters.find(f=>f.widgetId===w.id);
    if(!hasTblFilter && tSync && ui.search) ui.search = '';

    const getViewRows = () => {
      let vr = rows;
      if(ui.search.trim()){
        const q = normTxt(ui.search);
        vr = vr.filter(r=>cols.some(c=>normTxt(r[c]).includes(q)));
      }
      if(ui.sortCol){
        const isN = numCols.has(ui.sortCol);
        vr = [...vr].sort((a,b)=>{
          const cmp = isN ? (toNum(a[ui.sortCol]) - toNum(b[ui.sortCol])) : String(a[ui.sortCol]??'').localeCompare(String(b[ui.sortCol]??''),'pt-BR',{numeric:true});
          return ui.sortDir === 'asc' ? cmp : -cmp;
        });
      }
      return vr;
    };

    const tb = document.createElement('div');
    tb.className = 'tbl-toolbar';
    const inp = document.createElement('input');
    inp.className = 'tbl-search';
    inp.dataset.keepFocus = 'table-search-' + w.id;
    inp.placeholder = 'Pesquisar registros...';
    inp.value = ui.search;
    const cnt = document.createElement('span');
    cnt.style.cssText = 'font-size:11px;opacity:.65;white-space:nowrap';
    const csvBtn = document.createElement('button');
    csvBtn.className = 'tbl-btn';
    csvBtn.textContent = 'CSV';
    csvBtn.title = 'Exportar tabela filtrada em CSV';
    csvBtn.onclick = ()=>{
      const vr = getViewRows();
      const esc = v => '"'+String(v??'').replace(/"/g,'""')+'"';
      const csv = '\\ufeff' + [cols.map(esc).join(';'), ...vr.map(r=>cols.map(c=>esc(r[c])).join(';'))].join('\\n');
      const url = URL.createObjectURL(new Blob([csv],{type:'text/csv;charset=utf-8;'}));
      const a = document.createElement('a'); a.href=url; a.download=(w.title||'tabela')+'.csv'; a.click();
      setTimeout(()=>URL.revokeObjectURL(url),1000);
    };
    tb.appendChild(inp); tb.appendChild(cnt); tb.appendChild(csvBtn);
    body.appendChild(tb);

    const thBg = theme.mode==='dark' ? '#0d1729' : '#f1f5f9';
    const tfBg = theme.mode==='dark' ? '#0b1526' : '#e8eef5';
    const scroll = document.createElement('div');
    scroll.className = 'tbl-scroll';
    scroll.style.borderColor = theme.surfaceBorder;
    body.appendChild(scroll);

    const renderTableContent = () => {
      const viewRows = getViewRows();
      cnt.textContent = viewRows.length + ' linhas';
      const barMax = w.tableDataBarColumn ? Math.max(...viewRows.map(r=>Math.abs(toNum(r[w.tableDataBarColumn]))), 1) : 1;
      scroll.innerHTML = '';
      const tbl = document.createElement('table');
      tbl.className = 'bi-tbl';

      const thead = document.createElement('thead');
      const htr = document.createElement('tr');
      cols.forEach(c=>{
        const th = document.createElement('th');
        th.className = numCols.has(c) ? 'num' : '';
        th.style.cssText = 'background:'+thBg+';color:'+(ui.sortCol===c?accent:theme.mutedTextColor)+';border-bottom:1px solid '+theme.surfaceBorder;
        th.textContent = c + (ui.sortCol===c ? (ui.sortDir==='asc'?' ↑':' ↓') : '');
        th.onclick = ()=>{
          if(ui.sortCol === c) ui.sortDir = ui.sortDir==='asc' ? 'desc' : 'asc';
          else { ui.sortCol = c; ui.sortDir = 'desc'; }
          renderTableContent();
        };
        htr.appendChild(th);
      });
      thead.appendChild(htr);
      tbl.appendChild(thead);

      const tbody = document.createElement('tbody');
      viewRows.slice(0,150).forEach((r, rIdx)=>{
        const tr = document.createElement('tr');
        if(rIdx % 2 === 1) tr.style.background = theme.mode==='dark'?'rgba(255,255,255,.025)':'rgba(15,23,42,.025)';
        cols.forEach(c=>{
          const td = document.createElement('td');
          const isN = numCols.has(c);
          const sVal = String(r[c] ?? '');
          const isSel = !isN && getCrossSelectedSet(sheet.name, c).has(sVal);
          td.className = isN ? 'num' : '';
          td.style.cssText = 'position:relative;border-bottom:1px solid '+theme.surfaceBorder+';'+(isSel?'background:'+accent+'24;color:'+accent+';font-weight:700;':'')+(!isN?'cursor:pointer;':'');
          if(!isN && sVal){
            td.title = 'Clique para filtrar • Shift+clique para combinar';
            td.onclick = ev=>{
              const add = Boolean(ev && (ev.shiftKey||ev.ctrlKey||ev.metaKey) || state.multiKeyHeld);
              toggleCrossFilterState(w.id, sheet.name, c, sVal, add);
              renderDashboard();
            };
          }
          const barHtml = w.tableDataBarColumn===c
            ? '<div style="position:absolute;inset:3px auto 3px 4px;border-radius:4px;pointer-events:none;width:'+Math.min(100,(Math.abs(toNum(r[c]))/barMax)*100).toFixed(1)+'%;background:'+accent+'28"></div>'
            : '';
          td.innerHTML = barHtml + '<span style="position:relative;z-index:1">' + escHtml(isN ? fmtVal(toNum(r[c]), w.numberFormat) : sVal) + '</span>';
          tr.appendChild(td);
        });
        tbody.appendChild(tr);
      });
      tbl.appendChild(tbody);

      if(w.tableShowTotals){
        const tfoot = document.createElement('tfoot');
        const ftr = document.createElement('tr');
        cols.forEach((c, idx)=>{
          const td = document.createElement('td');
          const isN = numCols.has(c);
          td.className = isN ? 'num' : '';
          td.style.cssText = 'background:'+tfBg+';border-top:2px solid '+accent+'66;color:'+(idx===0&&!isN?theme.textColor:accent);
          if(idx===0 && !isN) td.textContent = 'Total';
          else if(isN) td.textContent = fmtVal(viewRows.reduce((s,r)=>s+toNum(r[c]),0), w.numberFormat);
          ftr.appendChild(td);
        });
        tfoot.appendChild(ftr);
        tbl.appendChild(tfoot);
      }

      scroll.appendChild(tbl);
    };

    inp.oninput = ()=>{
      ui.search = inp.value;
      if(tSync){
        state.filters = state.filters.filter(f=>f.widgetId!==w.id);
        if(ui.search.trim()) state.filters.push({widgetId:w.id, sheetName:sheet.name, field:cols[0]||'', searchQuery:ui.search, searchFields:cols, global:true});
        renderDashboard();
      } else {
        renderTableContent();
      }
    };
    renderTableContent();
    return;
  }

  // 6. ECHARTS VISUALS (100% paridade: todos os gráficos, rótulos, Donut Total, Combo, Radar, SeriesField+Stacked, Analytics completo, Cross-Filter)
  const resolvedCatField = w.categoryField || (sheet && ((sheet.columns.find(c=>c.type==='string')||sheet.columns[0])||{}).name) || '';
  const resolvedValField = w.valueField || (sheet && ((sheet.columns.find(c=>c.type==='number')||sheet.columns[1])||{}).name) || resolvedCatField;
  const legendPos = w.style.legendPosition || 'bottom';
  const legendOpt = buildLegendOpt(w.style.showLegend, legendPos, theme.mutedTextColor);
  const tooltipStyle = {
    backgroundColor: theme.mode==='dark' ? 'rgba(12,20,36,.96)' : 'rgba(255,255,255,.98)',
    borderColor: theme.surfaceBorder,
    borderWidth: 1,
    textStyle: {color: theme.textColor, fontSize: 12}
  };

  const statRow = document.createElement('div');
  statRow.className = 'stat-row';
  statRow.style.display = 'none';
  body.appendChild(statRow);

  const chartDiv = document.createElement('div');
  chartDiv.style.cssText = 'flex:1;min-height:0;width:100%;cursor:pointer';
  body.appendChild(chartDiv);
  const chart = echarts.init(chartDiv);
  state.charts.push(chart);

  if(!sheet || rows.length === 0){
    chart.setOption({title:{text:'Sem dados para os filtros atuais',left:'center',top:'middle',textStyle:{color:theme.mutedTextColor,fontSize:12}}});
    return;
  }

  const showAnalyticsBanner = (reg, outCnt) => {
    const parts = [];
    const lightCls = theme.mode === 'light' ? ' light' : '';
    if(reg && (w.analytics.showEquation || w.analytics.showR2)){
      const showEq = w.analytics.showEquation && reg.equation && reg.equation.includes('=');
      parts.push('<span class="stat-pill'+lightCls+'"><span>'+escHtml(reg.label)+'</span>'+
        (showEq ? '<span style="font-family:monospace">'+escHtml(reg.equation)+'</span>' : '')+
        (w.analytics.showR2 ? '<strong>R² = '+(reg.r2*100).toFixed(1)+'%</strong>' : '')+
        (reg.pearsonR!==undefined ? '<span>r = '+reg.pearsonR.toFixed(2)+'</span>' : '')+'</span>');
    }
    if(outCnt > 0){
      parts.push('<span class="stat-pill stat-pill-out'+lightCls+'">⚠ '+outCnt+' outlier(s)</span>');
    }
    if(parts.length){
      statRow.innerHTML = parts.join('');
      statRow.style.display = 'flex';
      chart.resize();
    }
  };

  if(w.type === 'gauge'){
    const total = agg(rows.map(r=>r[resolvedValField]), w.aggregation);
    const dynTarget = resolveTargetVal(w);
    const maxVal = (dynTarget && dynTarget > 0) ? dynTarget : Math.max(100, total*1.25);
    const pct = maxVal > 0 ? (total/maxVal)*100 : 0;
    const fVal = fmtVal(total, w.numberFormat);
    const disp = fVal.length > 10 && w.numberFormat==='currency-brl' ? 'R$ '+fmtVal(total,'compact') : fVal;
    const pCol = cFor(resolvedValField || 'Principal', 0);
    const sCol = cFor('Meta', 2);
    chart.setOption({
      tooltip:{...tooltipStyle, formatter:()=>'<b>'+escHtml(w.title)+'</b><br/>Atual: '+escHtml(fVal)+'<br/>Meta: '+escHtml(fmtVal(maxVal,w.numberFormat))+' ('+pct.toFixed(1)+'%)'},
      series:[{type:'gauge',startAngle:185,endAngle:-5,center:['50%','72%'],radius:'104%',max:maxVal,pointer:{show:false},axisTick:{show:false},splitLine:{show:false},axisLabel:{show:false},progress:{show:true,roundCap:true,width:14,itemStyle:{color:new echarts.graphic.LinearGradient(0,0,1,0,[{offset:0,color:pCol},{offset:1,color:sCol}])}},axisLine:{roundCap:true,lineStyle:{width:14,color:[[1,'rgba(148,163,184,0.18)']]}},title:{offsetCenter:[0,'14%'],color:theme.mutedTextColor,fontSize:11},detail:{valueAnimation:true,offsetCenter:[0,'-16%'],color:theme.textColor,fontSize:disp.length>9?16:20,fontWeight:800,formatter:()=>disp},data:[{value:total,name:pct.toFixed(1)+'% da meta'}]}]
    });
    return;
  }

  if(w.type === 'scatter'){
    const xF = w.categoryField || (sheet.columns.find(c=>c.type==='number')||{}).name || '';
    const yF = w.valueField || (sheet.columns.find(c=>c.type==='number'&&c.name!==xF)||{}).name || xF;
    const pts = rows.map(r=>({x:toNum(r[xF]), y:toNum(r[yF])}));
    const outFlags = (w.analytics && w.analytics.highlightOutliers) ? detectOutliers(pts.map(p=>p.y)) : pts.map(()=>false);
    const normPts = [], outPts = [];
    pts.forEach((p,i)=>{ if(outFlags[i]) outPts.push([p.x,p.y]); else normPts.push([p.x,p.y]); });
    const series = [{name:xF+' × '+yF, type:'scatter', data:normPts, symbolSize:10, itemStyle:{color:cFor(yF,0),opacity:0.85}}];
    if(outPts.length) series.push({name:'Outliers ('+outPts.length+')', type:'effectScatter', data:outPts, symbolSize:12, itemStyle:{color:'#f43f5e'}});

    let reg = null;
    if(w.analytics && w.analytics.regressionType !== 'none' && pts.length >= 2){
      reg = computeRegression(pts, w.analytics.regressionType, 0);
      if(reg){
        const xs = pts.map(p=>p.x), minX = Math.min(...xs), maxX = Math.max(...xs);
        const curve=[], up=[], lo=[];
        for(let s=0;s<=40;s++){
          const x = minX + ((maxX-minX)*s)/40, y = reg.predict(x);
          if(Number.isFinite(y)){ curve.push([x,y]); up.push([x,y+1.96*reg.stdError]); lo.push([x,y-1.96*reg.stdError]); }
        }
        if(w.analytics.showConfidenceBand){
          series.push({name:'IC 95% Sup.',type:'line',data:up,showSymbol:false,lineStyle:{width:1,type:'dotted',color:'rgba(245,158,11,.5)'}});
          series.push({name:'IC 95% Inf.',type:'line',data:lo,showSymbol:false,lineStyle:{width:1,type:'dotted',color:'rgba(245,158,11,.5)'}});
        }
        series.push({name:reg.label,type:'line',data:curve,smooth:true,showSymbol:false,lineStyle:{width:2.8,color:'#f59e0b'},itemStyle:{color:'#f59e0b'}});
      }
    }
    showAnalyticsBanner(reg, outPts.length);
    chart.setOption({
      color:palette,
      tooltip:{...tooltipStyle,trigger:'item'},
      legend:legendOpt,
      grid:{top:legendPos==='top'&&w.style.showLegend?32:18,right:legendPos==='right'&&w.style.showLegend?115:20,bottom:legendPos==='bottom'&&w.style.showLegend?62:40,left:60},
      xAxis:{type:'value',name:xF,nameLocation:'middle',nameGap:22,nameTextStyle:{color:theme.mutedTextColor,fontSize:11},axisLabel:{color:theme.mutedTextColor,fontSize:11},splitLine:{show:w.style.showGridLines,lineStyle:{color:theme.surfaceBorder}}},
      yAxis:{type:'value',axisLabel:{color:theme.mutedTextColor,fontSize:11,formatter:v=>fmtVal(v,'compact')},splitLine:{show:w.style.showGridLines,lineStyle:{color:theme.surfaceBorder}}},
      series
    });
    return;
  }

  // Grouped entries (com ordenação por outra coluna + inversão Esq <-> Dir!)
  const map = new Map();
  rows.forEach(r=>{
    const k = String(r[resolvedCatField]??'(Vazio)');
    if(!map.has(k)) map.set(k,[]);
    map.get(k).push(r);
  });
  let entries = Array.from(map.entries()).map(([label, list])=>({
    label,
    _rows: list,
    value: agg(list.map(r=>r[resolvedValField]), w.aggregation),
    sec: w.secondaryValueField ? agg(list.map(r=>r[w.secondaryValueField]), w.secondaryAggregation||'avg') : undefined
  }));
  if(w.sortByField) entries.sort((a,b)=>cmpGroupRowsByField(a._rows, b._rows, w.sortByField));
  else if(w.sortBy==='value-desc') entries.sort((a,b)=>b.value-a.value);
  else if(w.sortBy==='value-asc') entries.sort((a,b)=>a.value-b.value);
  else if(w.sortBy==='label-asc') entries.sort((a,b)=>a.label.localeCompare(b.label,'pt-BR',{numeric:true}));
  if(w.topN && w.topN > 0) entries = entries.slice(0, w.topN);
  if(w.reverseOrder) entries.reverse();

  const labels = entries.map(e=>e.label);
  const values = entries.map(e=>e.value);
  const grandSum = values.reduce((s,v)=>s+Math.max(0,v),0) || 1;
  const selCrossSet = getCrossSelectedSet(sheet.name, resolvedCatField);
  const hasCrossCat = selCrossSet.size > 0;

  if(w.type === 'pie' || w.type === 'donut'){
    const lMode = w.style.dataLabelMode || 'value-percent';
    const lPos = w.style.dataLabelPosition || 'outside';
    const showTotal = w.type === 'donut' && w.style.showDonutCenterTotal !== false;
    const cx = legendPos==='right' && w.style.showLegend ? '38%' : '50%';
    const cy = legendPos==='top' && w.style.showLegend ? '56%' : (legendPos==='bottom' && w.style.showLegend ? '44%' : '50%');
    const rad = w.type==='donut' ? (w.style.showDataLabels&&lPos==='outside'?['44%','66%']:['48%','74%']) : (w.style.showDataLabels&&lPos==='outside'?'64%':'74%');
    const totDisp = fmtDataLbl(grandSum, w.numberFormat);

    chart.setOption({
      color:palette,
      title: showTotal ? {text:totDisp,subtext:'Total',left:cx,top:cy,textAlign:'center',textVerticalAlign:'middle',itemGap:2,textStyle:{color:theme.textColor,fontSize:totDisp.length>9?14:18,fontWeight:800},subtextStyle:{color:theme.mutedTextColor,fontSize:10}} : undefined,
      tooltip:{...tooltipStyle,trigger:'item',formatter:p=>'<b>'+escHtml(p.name)+'</b><br/>'+escHtml(resolvedValField)+': <strong>'+escHtml(fmtVal(p.value,w.numberFormat))+'</strong> ('+p.percent+'%)'},
      legend:legendOpt,
      series:[{
        type:'pie',radius:rad,center:[cx,cy],avoidLabelOverlap:true,
        itemStyle:{borderRadius:6,borderColor:theme.mode==='dark'?'#0b1320':'#ffffff',borderWidth:2},
        label:{
          show:Boolean(w.style.showDataLabels),position:lPos,color:lPos==='inside'?'#ffffff':theme.textColor,fontSize:11,fontWeight:lPos==='inside'?700:500,
          formatter:p=>{
            const fv=fmtDataLbl(p.value,w.numberFormat), ps=p.percent.toFixed(1).replace('.',',')+'%';
            if(lMode==='value') return fv;
            if(lMode==='percent') return ps;
            if(lMode==='name-percent') return p.name+': '+ps;
            if(lMode==='name-value-percent') return p.name+'\\n'+fv+' ('+ps+')';
            return fv+' ('+ps+')';
          }
        },
        labelLine:{show:Boolean(w.style.showDataLabels && lPos==='outside'),length:10,length2:10,smooth:0.2},
        data:entries.map((e,i)=>{
          const isSel = hasCrossCat && selCrossSet.has(e.label);
          const isDim = hasCrossCat && !selCrossSet.has(e.label);
          return {name:e.label,value:e.value,selected:isSel,itemStyle:{color:cFor(e.label,i),opacity:isDim?0.3:1}};
        })
      }]
    });
  } else if(w.type === 'funnel'){
    chart.setOption({
      color:palette,
      tooltip:{...tooltipStyle,trigger:'item',formatter:p=>'<b>'+escHtml(p.name)+'</b><br/>'+escHtml(fmtVal(p.value,w.numberFormat))+' ('+((p.value/grandSum)*100).toFixed(1)+'%)'},
      legend:legendOpt,
      series:[{type:'funnel',left:'8%',right:'8%',top:12,bottom:legendPos==='bottom'&&w.style.showLegend?36:12,sort:'descending',gap:4,label:{show:w.style.showDataLabels!==false,position:'inside',color:'#fff',fontSize:11,fontWeight:600,formatter:p=>p.name+' — '+fmtDataLbl(p.value,w.numberFormat)},data:entries.map((e,i)=>({name:e.label,value:e.value,itemStyle:{color:cFor(e.label,i),opacity:hasCrossCat&&!selCrossSet.has(e.label)?0.32:1}}))}]
    });
  } else if(w.type === 'treemap'){
    chart.setOption({
      color:palette,
      tooltip:{...tooltipStyle,formatter:p=>'<b>'+escHtml(p.name)+'</b><br/>'+escHtml(fmtVal(p.value,w.numberFormat))+' ('+((p.value/grandSum)*100).toFixed(1)+'%)'},
      series:[{type:'treemap',roam:false,nodeClick:false,breadcrumb:{show:false},itemStyle:{borderRadius:6,gapWidth:3},label:{show:true,color:'#fff',fontWeight:600},data:entries.map((e,i)=>({name:e.label,value:e.value,itemStyle:{color:cFor(e.label,i)}}))}]
    });
  } else if(w.type === 'radar'){
    const maxV = Math.max(...values, 1) * 1.15;
    const rc = cFor(resolvedValField, 0);
    chart.setOption({
      color:[rc,...palette],
      tooltip:tooltipStyle,
      radar:{radius:'46%',center:['50%','52%'],axisNameGap:6,indicator:labels.map(l=>({name:l,max:maxV})),axisName:{color:theme.mutedTextColor,fontSize:10,formatter:v=>v.length>11?v.slice(0,10)+'…':v},splitLine:{lineStyle:{color:theme.surfaceBorder}}},
      series:[{type:'radar',data:[{value:values,name:resolvedValField,areaStyle:{opacity:0.25,color:rc},lineStyle:{color:rc,width:2.2},itemStyle:{color:rc}}]}]
    });
  } else {
    const isH = w.type === 'horizontalBar';
    const isLine = w.type === 'line' || w.type === 'area';
    const hasMulti = Boolean(w.seriesField) && w.seriesField !== resolvedCatField && w.type !== 'combo';

    if(hasMulti){
      const sField = w.seriesField;
      const sKeys = Array.from(new Set(rows.map(r=>String(r[sField]??'(Vazio)')))).slice(0,12);
      const multiSeries = sKeys.map((sk, sIdx)=>{
        const sc = cFor(sk, sIdx);
        return {
          name: sk,
          type: isLine ? 'line' : 'bar',
          stack: w.style.stacked ? 'total' : undefined,
          smooth: w.style.smoothLine,
          barMaxWidth: 38,
          areaStyle: w.type==='area' ? {opacity:0.25} : undefined,
          lineStyle: isLine ? {color:sc, width:2.2} : undefined,
          itemStyle: {color: sc},
          label: {show:Boolean(w.style.showDataLabels),position:w.style.stacked?'inside':(isH?'right':'top'),color:w.style.stacked?'#fff':theme.mutedTextColor,fontSize:10,formatter:p=>p.value?fmtDataLbl(p.value,w.numberFormat):''},
          data: labels.map(cl=>{
            const sub = rows.filter(r=>String(r[resolvedCatField]??'(Vazio)')===cl && String(r[sField]??'(Vazio)')===sk);
            return {value: sub.length ? agg(sub.map(r=>r[resolvedValField]), w.aggregation) : 0, itemStyle:{color:sc, opacity:hasCrossCat&&!selCrossSet.has(cl)?0.32:1}};
          })
        };
      });
      const rot = !isH && labels.length > 7;
      chart.setOption({
        color:palette, tooltip:{...tooltipStyle,trigger:'axis'}, legend:legendOpt,
        grid:{top:legendPos==='top'&&w.style.showLegend?34:18,right:isH&&w.style.showDataLabels?92:(legendPos==='right'&&w.style.showLegend?115:18),bottom:(legendPos==='bottom'&&w.style.showLegend?40:20)+(rot?38:0),left:isH?96:58},
        xAxis: isH ? {type:'value',axisLabel:{color:theme.mutedTextColor,fontSize:11,formatter:v=>fmtVal(v,'compact')},splitLine:{show:w.style.showGridLines,lineStyle:{color:theme.surfaceBorder}}} : {type:'category',data:labels,axisLabel:{interval:labels.length<=12?0:'auto',color:theme.mutedTextColor,fontSize:11,rotate:rot?28:0,formatter:v=>v.length>16?v.slice(0,15)+'…':v}},
        yAxis: isH ? {type:'category',data:labels,axisLabel:{color:theme.mutedTextColor,fontSize:11}} : {type:'value',axisLabel:{color:theme.mutedTextColor,fontSize:11,formatter:v=>fmtVal(v,'compact')},splitLine:{show:w.style.showGridLines,lineStyle:{color:theme.surfaceBorder}}},
        series: multiSeries
      });
    } else {
      const stats = computeStats(values);
      const outFlags = (w.analytics && w.analytics.highlightOutliers) ? detectOutliers(values) : values.map(()=>false);
      const outCnt = outFlags.filter(Boolean).length;
      const extLabels = [...labels];
      let reg = null;
      if(!isH && w.analytics && w.analytics.regressionType !== 'none' && values.length >= 2){
        reg = computeRegression(values.map((y,i)=>({x:i+1,y})), w.analytics.regressionType, w.analytics.forecastPeriods || 0);
        if(reg && reg.forecastPoints.length) reg.forecastPoints.forEach((_,i)=>extLabels.push('Prev +'+(i+1)));
      }
      showAnalyticsBanner(reg, outCnt);
      const fPad = reg ? reg.forecastPoints.length : 0;
      const mainCol = cFor(resolvedValField, 0);

      // Reference lines (Média / Mediana / Meta da Planilha ou Fixa)
      const markLineData = [];
      if(!isH && w.analytics && w.analytics.showAverageLine){
        markLineData.push({yAxis:stats.mean,lineStyle:{color:'#38bdf8',type:'dashed',width:1.5},label:{position:'insideEndTop',formatter:'Média: '+fmtVal(stats.mean,'compact'),color:'#38bdf8',fontSize:10}});
      }
      if(!isH && w.analytics && w.analytics.showMedianLine){
        markLineData.push({yAxis:stats.median,lineStyle:{color:'#a855f7',type:'dotted',width:1.5},label:{position:'insideEndTop',formatter:'Mediana: '+fmtVal(stats.median,'compact'),color:'#a855f7',fontSize:10}});
      }
      if(!isH && w.analytics){
        const tm = w.analytics.targetMode || (w.analytics.targetField ? 'field' : (w.analytics.targetValue!=null?'fixed':'none'));
        let tVal = null;
        if(tm==='field' && w.analytics.targetField){
          const tr = getFilteredRows(w.analytics.targetSheet || w.sheetName, w.id);
          if(tr.length) tVal = agg(tr.map(r=>r[w.analytics.targetField]), w.analytics.targetAggregation || 'avg');
        } else if(tm==='fixed' && w.analytics.targetValue!=null) tVal = w.analytics.targetValue;
        if(tVal != null && Number.isFinite(tVal)){
          const tl = w.analytics.targetLabel || w.analytics.targetField || 'Meta';
          markLineData.push({yAxis:tVal,lineStyle:{color:'#10b981',width:2},label:{position:'insideEndTop',formatter:tl+': '+fmtVal(tVal,'compact'),color:'#10b981',fontSize:10}});
        }
      }

      const markAreaData = (!isH && w.analytics && w.analytics.showStdDevBand && stats.stdDev > 0)
        ? [[{yAxis:Math.max(0,stats.mean-stats.stdDev),itemStyle:{color:'rgba(99,102,241,.09)'},label:{show:true,position:'insideTopRight',formatter:'±1σ',color:theme.mutedTextColor,fontSize:10}},{yAxis:stats.mean+stats.stdDev}]]
        : [];

      const series = [{
        name: resolvedValField,
        type: isLine ? 'line' : 'bar',
        smooth: w.style.smoothLine,
        barMaxWidth: 42,
        symbolSize: 7,
        lineStyle: isLine ? {color:mainCol,width:2.5} : undefined,
        itemStyle: {color:mainCol},
        areaStyle: w.type==='area' ? {color:new echarts.graphic.LinearGradient(0,0,0,1,[{offset:0,color:mainCol+'66'},{offset:1,color:mainCol+'05'}])} : undefined,
        label: {
          show: Boolean(w.style.showDataLabels), position: isH?'right':'top', color: theme.textColor, fontSize: 10, fontWeight: 600,
          formatter: p => {
            if(p.value==null) return '';
            const lm = w.style.dataLabelMode || 'value';
            const ps = ((p.value/grandSum)*100).toFixed(1).replace('.',',')+'%';
            if(lm==='percent') return ps;
            if(lm==='value-percent') return fmtDataLbl(p.value,w.numberFormat)+' ('+ps+')';
            return fmtDataLbl(p.value,w.numberFormat);
          }
        },
        markLine: markLineData.length ? {symbol:'none',data:markLineData} : undefined,
        markArea: markAreaData.length ? {silent:true,data:markAreaData} : undefined,
        data: [
          ...values.map((v,i)=>({
            value:v,
            itemStyle:{
              color: outFlags[i] ? '#f43f5e' : (sColors[labels[i]] || mainCol),
              opacity: hasCrossCat&&!selCrossSet.has(labels[i]) ? 0.32 : 1,
              borderRadius: isLine ? 0 : (isH ? [0,6,6,0] : [6,6,0,0])
            }
          })),
          ...Array(fPad).fill(null)
        ]
      }];

      const usePareto = !isH && w.analytics && w.analytics.showParetoLine;
      const useComboRight = !isH && !usePareto && w.type === 'combo' && Boolean(w.secondaryValueField) && w.secondaryYAxis !== false;
      const secAgg = w.secondaryAggregation || 'avg';
      const secFmt = w.secondaryNumberFormat || w.numberFormat;
      const secName = w.secondaryValueField ? (w.secondaryValueField + ' (' + (AGG_LABELS[secAgg]||secAgg) + ')') : '';
      const secCol = w.secondaryValueField ? cFor(w.secondaryValueField, 1) : '#009fe3';

      if(w.type === 'combo' && w.secondaryValueField){
        series.push({
          name:secName, type:'line', yAxisIndex: useComboRight ? 1 : 0, smooth:w.style.smoothLine, symbolSize:7,
          data:[...entries.map(e=>e.sec??0),...Array(fPad).fill(null)],
          lineStyle:{width:2.6,color:secCol}, itemStyle:{color:secCol},
          label:{show:Boolean(w.style.showDataLabels),position:'top',distance:10,color:secCol,fontSize:10,fontWeight:700,backgroundColor:theme.mode==='dark'?'rgba(9,13,22,0.75)':'rgba(255,255,255,0.85)',padding:[1,4],borderRadius:4,formatter:p=>p.value!=null?fmtDataLbl(p.value,secFmt):''}
        });
      }
      if(!isH && w.analytics && w.analytics.movingAveragePeriod >= 2){
        series.push({name:'Média Móvel ('+w.analytics.movingAveragePeriod+'p)',type:'line',smooth:true,showSymbol:false,data:[...computeMA(values,w.analytics.movingAveragePeriod),...Array(fPad).fill(null)],lineStyle:{color:'#22d3ee',width:2.2}});
      }
      if(reg && !isH){
        const rv = reg.predictedPoints.map(p=>Number(p.y.toFixed(2)));
        const fv = reg.forecastPoints.map(p=>Number(p.y.toFixed(2)));
        if(w.analytics.showConfidenceBand){
          series.push({name:'IC 95% Sup.',type:'line',smooth:true,showSymbol:false,data:[...reg.predictedPoints.map(p=>Number(p.upper.toFixed(2))),...reg.forecastPoints.map(p=>Number(p.upper.toFixed(2)))],lineStyle:{color:'rgba(245,158,11,.4)',width:1,type:'dotted'}});
          series.push({name:'IC 95% Inf.',type:'line',smooth:true,showSymbol:false,data:[...reg.predictedPoints.map(p=>Number(Math.max(0,p.lower).toFixed(2))),...reg.forecastPoints.map(p=>Number(Math.max(0,p.lower).toFixed(2)))],lineStyle:{color:'rgba(245,158,11,.4)',width:1,type:'dotted'}});
        }
        series.push({name:reg.label,type:'line',smooth:true,showSymbol:false,data:[...rv,...Array(fPad).fill(null)],lineStyle:{color:'#f59e0b',width:2.4,type:'dashed'}});
        if(fv.length){
          series.push({name:'Previsão ('+fv.length+'p)',type:'line',smooth:true,symbolSize:7,data:[...Array(Math.max(0,rv.length-1)).fill(null),rv[rv.length-1],...fv],lineStyle:{color:'#10b981',width:2.6,type:'dashed'},itemStyle:{color:'#10b981'}});
        }
      }
      if(usePareto){
        series.push({name:'Pareto (%)',type:'line',yAxisIndex:1,smooth:true,symbolSize:6,data:[...computePareto(values),...Array(fPad).fill(null)],lineStyle:{color:'#f59e0b',width:2.4},markLine:{symbol:'none',data:[{yAxis:80,lineStyle:{color:'#f43f5e',type:'dashed',width:1.2},label:{formatter:'80%',color:'#f43f5e',fontSize:10}}]}});
      }

      const fmtAx = (v, fmt) => (fmt==='percent'||fmt==='integer') ? fmtVal(v,fmt) : fmtVal(v,'compact');
      const yAxes = isH
        ? [{type:'category',data:labels,axisLabel:{color:theme.mutedTextColor,fontSize:11}}]
        : [{type:'value',axisLabel:{color:theme.mutedTextColor,fontSize:11,formatter:v=>fmtAx(v,w.numberFormat)},splitLine:{show:w.style.showGridLines,lineStyle:{color:theme.surfaceBorder}}}];
      if(usePareto) yAxes.push({type:'value',min:0,max:100,axisLabel:{color:'#f59e0b',fontSize:10,formatter:'{value}%'},splitLine:{show:false}});
      else if(useComboRight) yAxes.push({type:'value',axisLabel:{color:secCol,fontSize:10,formatter:v=>fmtAx(v,secFmt)},splitLine:{show:false}});
      const rot = !isH && extLabels.length > 7;

      const hRight = isH && w.style.showDataLabels ? 96 : ((usePareto || useComboRight) ? 56 : (legendPos==='right'&&w.style.showLegend ? 115 : 18));
      chart.setOption({
        color:palette,
        tooltip:{
          ...tooltipStyle, trigger:'axis', axisPointer:{type:isLine?'line':'shadow'},
          formatter: params => {
            const arr = Array.isArray(params)?params:[params];
            if(!arr[0]) return '';
            const lines = ['<b>'+escHtml(arr[0].axisValueLabel||'')+'</b>'];
            arr.forEach(it=>{
              if(it.value==null) return;
              const isPar = String(it.seriesName||'').includes('Pareto');
              const isSec = secName && it.seriesName === secName;
              const fv = isPar ? it.value+'%' : fmtVal(it.value, isSec ? secFmt : w.numberFormat);
              lines.push(it.marker+' '+escHtml(it.seriesName)+': <strong>'+escHtml(fv)+'</strong>');
            });
            return lines.join('<br/>');
          }
        },
        legend:legendOpt,
        grid:{top:legendPos==='top'&&w.style.showLegend?34:18,right:hRight,bottom:(legendPos==='bottom'&&w.style.showLegend?40:20)+(rot?38:0),left:isH?102:58},
        xAxis: isH
          ? {type:'value',axisLabel:{color:theme.mutedTextColor,fontSize:11,formatter:v=>fmtAx(v,w.numberFormat)},splitLine:{show:w.style.showGridLines,lineStyle:{color:theme.surfaceBorder}}}
          : {type:'category',data:extLabels,axisLabel:{interval:extLabels.length<=12?0:'auto',color:theme.mutedTextColor,fontSize:11,rotate:rot?28:0,formatter:v=>v.length>16?v.slice(0,15)+'…':v}},
        yAxis: yAxes,
        series
      });
    }
  }

  chart.on('click', function(params){
    if(params.name && resolvedCatField && !String(params.name).startsWith('Prev +')){
      const domEv = params.event && params.event.event;
      const add = Boolean((domEv && (domEv.shiftKey||domEv.ctrlKey||domEv.metaKey)) || state.multiKeyHeld);
      toggleCrossFilterState(w.id, sheet.name, resolvedCatField, params.name, add);
      renderDashboard();
    }
  });
}

let resizeTimer = null;
window.addEventListener('resize', ()=>{
  clearTimeout(resizeTimer);
  resizeTimer = setTimeout(()=>{ if(state.project) renderDashboard(); }, 180);
});

if(PAYLOAD.encrypted){
  renderLockScreen();
} else {
  state.project = PAYLOAD.data.project;
  state.theme = PAYLOAD.data.theme;
  state.bg = PAYLOAD.data.background;
  state.activePageId = state.project.activePageId || state.project.pages[0].id;
  renderDashboard();
}
})();
</script>
</body>
</html>`;
}

export async function downloadStandaloneHtml(
  project: DashboardProject,
  options: StandaloneHtmlExportOptions = {},
): Promise<void> {
  const html = await generateStandaloneHtml(project, options);
  const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const safeName = (options.fileName || project.name || 'Dashboard').replace(/[^\wÀ-ÿ-]+/g, '_');
  a.href = url;
  a.download = `${safeName}_Dashboard_Interativo.html`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
