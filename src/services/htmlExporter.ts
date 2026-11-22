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
    project.security.applyToDashOnly;

  const payloadWrapper = shouldEncrypt && options.password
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
.lock-screen{position:fixed;inset:0;z-index:9999;display:flex;align-items:center;justify-content:center;background:radial-gradient(circle at top,#1e1b4b 0%,#090d16 70%)}
.lock-card{width:100%;max-width:420px;background:rgba(15,23,42,.92);border:1px solid rgba(148,163,184,.22);border-radius:20px;padding:32px;box-shadow:0 25px 60px rgba(0,0,0,.6);backdrop-filter:blur(16px);text-align:center}
.lock-badge{width:58px;height:58px;margin:0 auto 16px;border-radius:16px;background:linear-gradient(135deg,#6366f1,#22d3ee);display:flex;align-items:center;justify-content:center;font-size:26px}
.lock-title{font-size:22px;font-weight:700;margin-bottom:6px;color:#f8fafc}
.lock-sub{font-size:13px;color:#94a3b8;margin-bottom:22px}
.lock-input{width:100%;padding:12px 14px;border-radius:12px;border:1px solid rgba(148,163,184,.28);background:rgba(2,6,23,.8);color:#fff;font-size:15px;outline:none;margin-bottom:12px}
.lock-input:focus{border-color:#6366f1;box-shadow:0 0 0 3px rgba(99,102,241,.25)}
.lock-btn{width:100%;padding:12px;border-radius:12px;border:none;background:linear-gradient(135deg,#6366f1,#4f46e5);color:#fff;font-weight:600;font-size:14px;cursor:pointer}
.lock-btn:hover{filter:brightness(1.1)}
.lock-err{color:#fb7185;font-size:12px;margin-top:10px;min-height:18px}
.lock-hint{color:#94a3b8;font-size:12px;margin-top:8px}
.nav-sidebar{flex-shrink:0;display:flex;flex-direction:column;padding:16px 12px;gap:6px;border-right:1px solid rgba(148,163,184,.16);backdrop-filter:blur(14px);z-index:20}
.nav-topbar{width:100%;display:flex;align-items:center;justify-content:space-between;padding:10px 20px;border-bottom:1px solid rgba(148,163,184,.16);backdrop-filter:blur(14px);z-index:20;gap:12px;flex-wrap:wrap}
.nav-pills{position:fixed;left:50%;transform:translateX(-50%);z-index:30;display:flex;gap:6px;padding:6px;border-radius:999px;border:1px solid rgba(148,163,184,.22);backdrop-filter:blur(16px);box-shadow:0 12px 32px rgba(0,0,0,.35)}
.nav-btn{border:none;background:transparent;color:inherit;padding:9px 12px;border-radius:10px;cursor:pointer;font-size:13px;font-weight:500;display:flex;align-items:center;gap:8px;opacity:.78;transition:.15s;text-align:left}
.nav-btn:hover{opacity:1;background:rgba(148,163,184,.12)}
.nav-btn.active{opacity:1;font-weight:600;color:#fff}
.canvas-wrap{flex:1;overflow:auto;position:relative;padding:18px}
.canvas-stage{position:relative;min-width:1240px;min-height:820px;margin:0 auto}
.widget-card{position:absolute;display:flex;flex-direction:column;overflow:hidden;backdrop-filter:blur(12px);transition:box-shadow .15s}
.widget-hdr{display:flex;align-items:center;justify-content:space-between;margin-bottom:8px;gap:8px}
.widget-title{font-size:13px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.widget-sub{font-size:11px;opacity:.68}
.widget-body{flex:1;min-height:0;position:relative;overflow:auto}
.kpi-val{font-size:32px;font-weight:800;letter-spacing:-.02em;line-height:1.15}
.kpi-badge{display:inline-flex;align-items:center;gap:4px;font-size:11px;font-weight:600;padding:3px 8px;border-radius:999px;margin-top:8px}
.stat-pill{font-size:10px;padding:3px 8px;border-radius:999px;background:rgba(99,102,241,.18);border:1px solid rgba(99,102,241,.35);white-space:nowrap}
table.bi-tbl{width:100%;border-collapse:collapse;font-size:12px}
table.bi-tbl th,table.bi-tbl td{padding:7px 9px;border-bottom:1px solid rgba(148,163,184,.14);text-align:left;white-space:nowrap}
table.bi-tbl th{font-weight:600;opacity:.8;position:sticky;top:0;backdrop-filter:blur(8px)}
table.bi-tbl td.num,table.bi-tbl th.num{text-align:right}
.slicer-chip{padding:5px 10px;border-radius:8px;border:1px solid rgba(148,163,184,.25);background:transparent;color:inherit;font-size:12px;cursor:pointer}
.slicer-chip.active{background:#6366f1;color:#fff;border-color:#6366f1}
.filter-banner{position:fixed;bottom:14px;right:18px;z-index:40;display:none;align-items:center;gap:8px;padding:8px 14px;border-radius:999px;background:rgba(15,23,42,.92);border:1px solid rgba(99,102,241,.5);color:#fff;font-size:12px;box-shadow:0 10px 25px rgba(0,0,0,.4)}
.filter-banner button{background:#6366f1;color:#fff;border:none;padding:4px 10px;border-radius:999px;cursor:pointer;font-size:11px;font-weight:600}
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
  state.crossFilter = null;
  renderDashboard();
};

const state = {
  project: null,
  theme: null,
  bg: null,
  activePageId: null,
  filters: [],
  crossFilter: null,
  charts: []
};

function b64ToBytes(b64){
  const bin = atob(b64);
  const arr = new Uint8Array(bin.length);
  for(let i=0;i<bin.length;i++) arr[i]=bin.charCodeAt(i);
  return arr;
}

async function decryptEnvelope(env, password){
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
  if(v == null || v === '') return 0;
  const s = String(v).trim().replace(/^R\\$\\s*/i,'').replace(/\\s+/g,'');
  if(/^-?\\d{1,3}(\\.\\d{3})+(,\\d+)?$/.test(s)) return Number(s.replace(/\\./g,'').replace(',','.')) || 0;
  if(/^-?\\d+,\\d+$/.test(s)) return Number(s.replace(',','.')) || 0;
  const n = Number(s.replace('%',''));
  return Number.isFinite(n) ? (s.endsWith('%') ? n/100 : n) : 0;
}

function fmtVal(v, fmt){
  if(v == null) return '—';
  if(typeof v === 'string') return v;
  if(!Number.isFinite(v)) return '—';
  if(fmt === 'currency-brl') return v.toLocaleString('pt-BR',{style:'currency',currency:'BRL',maximumFractionDigits:Math.abs(v)>=1000?0:2});
  if(fmt === 'currency-usd') return v.toLocaleString('en-US',{style:'currency',currency:'USD',maximumFractionDigits:Math.abs(v)>=1000?0:2});
  if(fmt === 'percent') return (v*(Math.abs(v)<=2?100:1)).toLocaleString('pt-BR',{maximumFractionDigits:1})+'%';
  if(fmt === 'compact'){
    const a=Math.abs(v);
    if(a>=1e9) return (v/1e9).toFixed(2)+'B';
    if(a>=1e6) return (v/1e6).toFixed(2)+'M';
    if(a>=1e3) return (v/1e3).toFixed(1)+'K';
  }
  if(fmt === 'integer') return Math.round(v).toLocaleString('pt-BR');
  if(fmt === 'decimal2') return v.toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2});
  return v.toLocaleString('pt-BR',{maximumFractionDigits:Math.abs(v)>=1000?1:2});
}

function agg(vals, type){
  if(type==='count') return vals.filter(v=>v!==''&&v!=null).length;
  if(type==='countDistinct') return new Set(vals.filter(v=>v!==''&&v!=null).map(String)).size;
  const nums = vals.filter(v=>v!==''&&v!=null).map(toNum);
  if(!nums.length) return 0;
  if(type==='sum') return nums.reduce((a,b)=>a+b,0);
  if(type==='avg') return nums.reduce((a,b)=>a+b,0)/nums.length;
  if(type==='min') return Math.min(...nums);
  if(type==='max') return Math.max(...nums);
  if(type==='median'){const s=[...nums].sort((a,b)=>a-b);const m=Math.floor(s.length/2);return s.length%2?s[m]:(s[m-1]+s[m])/2;}
  return 0;
}

function getFilteredRows(sheetName, excludeWidgetId){
  const sheet = state.project.sheets.find(s=>s.name===sheetName) || state.project.sheets[0];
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
        const rawD = String(row[f.field] ?? '').slice(0,10);
        if(!rawD) return false;
        if(f.dateRange[0] && rawD < f.dateRange[0]) return false;
        if(f.dateRange[1] && rawD > f.dateRange[1]) return false;
      }
    }
    if(state.crossFilter && state.crossFilter.sheetName === sheet.name && state.crossFilter.sourceWidgetId !== excludeWidgetId){
      if(String(row[state.crossFilter.field] ?? '') !== state.crossFilter.value) return false;
    }
    return true;
  });
}

function evalSimpleExcelFormula(formula, defaultSheetName){
  if(!formula) return null;
  let expr = formula.trim();
  if(expr.startsWith('=')) expr = expr.slice(1).trim();
  // Support basic SOMA/SUM, MEDIA/AVERAGE, CONT.DISTINTOS, MAX, MIN, SOMASES with Sheet[Col]
  const resolveCol = (sheetN, colN) => getFilteredRows(sheetN || defaultSheetName).map(r=>r[colN]);
  const fnRe = /(SOMA|SUM|MÉDIA|MEDIA|AVERAGE|MÁXIMO|MAXIMO|MAX|MÍNIMO|MINIMO|MIN|CONT\\.DISTINTOS|COUNTUNIQUE|CONT\\.NÚM|COUNT)\\s*\\(\\s*([^\\)]+)\\s*\\)/gi;
  const replaced = expr.replace(fnRe, (_, fnName, inner)=>{
    const m = inner.trim().match(/^'?([^'!\\[]+)'?\\[([^\\]]+)\\]$/);
    if(!m) return '0';
    const vals = resolveCol(m[1].trim(), m[2].trim());
    const u = fnName.normalize('NFD').replace(/[\\u0300-\\u036f]/g,'').toUpperCase();
    if(u==='SOMA'||u==='SUM') return String(agg(vals,'sum'));
    if(u==='MEDIA'||u==='AVERAGE') return String(agg(vals,'avg'));
    if(u==='MAXIMO'||u==='MAX') return String(agg(vals,'max'));
    if(u==='MINIMO'||u==='MIN') return String(agg(vals,'min'));
    if(u==='CONT.DISTINTOS'||u==='COUNTUNIQUE') return String(agg(vals,'countDistinct'));
    return String(agg(vals,'count'));
  });
  try{
    if(/^[0-9.+\\-*/()\\s]+$/.test(replaced)) return Function('"use strict";return ('+replaced+')')();
  }catch{}
  return replaced;
}

function linearRegression(xs, ys){
  const n = xs.length;
  if(n < 2) return null;
  let sx=0,sy=0,sxy=0,sxx=0;
  for(let i=0;i<n;i++){sx+=xs[i];sy+=ys[i];sxy+=xs[i]*ys[i];sxx+=xs[i]*xs[i];}
  const d = n*sxx - sx*sx;
  if(Math.abs(d)<1e-12) return null;
  const m = (n*sxy - sx*sy)/d;
  const b = (sy - m*sx)/n;
  const meanY = sy/n;
  let ssRes=0, ssTot=0;
  const preds = xs.map((x,i)=>{const p=m*x+b; ssRes+=(ys[i]-p)**2; ssTot+=(ys[i]-meanY)**2; return p;});
  const r2 = ssTot===0 ? 1 : Math.max(0, 1 - ssRes/ssTot);
  return {m, b, r2, preds, eq: 'y = '+m.toFixed(2)+'x '+(b>=0?'+ ':'- ')+Math.abs(b).toFixed(1)};
}

function renderLockScreen(){
  const sec = PAYLOAD.security || {};
  appEl.innerHTML = '<div class="lock-screen"><div class="lock-card">'+
    '<div class="lock-badge">🔒</div>'+
    '<div class="lock-title">'+(sec.lockTitle || 'Dashboard Protegido')+'</div>'+
    '<div class="lock-sub">'+(sec.lockSubtitle || 'Insira a senha para descriptografar e visualizar os dados.')+'</div>'+
    '<form id="unlockForm"><input id="pwdInput" class="lock-input" type="password" placeholder="Digite a senha de acesso..." autofocus />'+
    '<button class="lock-btn" type="submit">Desbloquear Dashboard</button></form>'+
    '<div id="pwdErr" class="lock-err"></div>'+
    (sec.hint ? '<div class="lock-hint">Dica: '+sec.hint+'</div>' : '')+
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
    }catch{
      errEl.textContent = 'Senha incorreta. Tente novamente.';
    }
  };
}

function applyBg(el, bg){
  if(bg.mode === 'gradient'){
    el.style.background = 'linear-gradient('+bg.gradientAngle+'deg,'+bg.gradientFrom+(bg.gradientVia?','+bg.gradientVia:'')+','+bg.gradientTo+')';
  } else {
    el.style.background = bg.color;
  }
}

function renderDashboard(){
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

  // Filter banner
  const activeCount = state.filters.length + (state.crossFilter ? 1 : 0);
  if(activeCount > 0){
    bannerEl.style.display = 'flex';
    bannerTxt.textContent = activeCount + ' filtro(s) ativo(s)';
  } else {
    bannerEl.style.display = 'none';
  }

  // Navigation Menu
  if(nav.style !== 'hidden'){
    const navEl = document.createElement('nav');
    navEl.style.background = theme.menuBg;
    navEl.style.borderColor = theme.menuBorder;
    if(nav.style === 'sidebar' || nav.style === 'rail'){
      navEl.className = 'nav-sidebar';
      navEl.style.width = (nav.style === 'rail' ? 68 : (nav.width || 220)) + 'px';
      if(nav.showLogo){
        const brand = document.createElement('div');
        brand.style.padding = '6px 8px 14px';
        brand.innerHTML = '<div style="font-weight:800;font-size:15px">'+(nav.style==='rail'?'BI':nav.brandTitle)+'</div>'+
          (nav.style==='rail'?'':'<div style="font-size:11px;opacity:.65">'+nav.brandSubtitle+'</div>');
        navEl.appendChild(brand);
      }
    } else if(nav.style === 'topbar'){
      navEl.className = 'nav-topbar';
      const brand = document.createElement('div');
      brand.innerHTML = '<strong style="font-size:15px">'+nav.brandTitle+'</strong>';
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
      b.onclick = ()=>{state.activePageId = p.id; renderDashboard();};
      btnWrap.appendChild(b);
    });
    navEl.appendChild(btnWrap);
    appEl.appendChild(navEl);
  }

  // Canvas
  const wrap = document.createElement('div');
  wrap.className = 'canvas-wrap';
  const stage = document.createElement('div');
  stage.className = 'canvas-stage';
  wrap.appendChild(stage);
  appEl.appendChild(wrap);

  page.widgets.forEach(w=>{
    const card = document.createElement('div');
    card.className = 'widget-card';
    card.style.left = w.x + 'px';
    card.style.top = w.y + 'px';
    card.style.width = w.w + 'px';
    card.style.height = w.h + 'px';
    card.style.zIndex = String(w.zIndex || 1);
    card.style.background = w.style.backgroundColor || theme.surfaceColor;
    card.style.border = '1px solid ' + (w.style.borderColor || theme.surfaceBorder);
    card.style.borderRadius = (w.style.borderRadius ?? 16) + 'px';
    card.style.padding = (w.style.padding ?? 14) + 'px';
    card.style.opacity = String(w.style.opacity ?? 0.96);

    if(w.style.showHeader && w.type !== 'text'){
      const hdr = document.createElement('div');
      hdr.className = 'widget-hdr';
      hdr.innerHTML = '<div><div class="widget-title">'+(w.title||'')+'</div>'+(w.subtitle?'<div class="widget-sub">'+w.subtitle+'</div>':'')+'</div>';
      card.appendChild(hdr);
    }

    const body = document.createElement('div');
    body.className = 'widget-body';
    card.appendChild(body);
    stage.appendChild(card);

    renderWidget(w, body, card);
  });
}

function renderWidget(w, body, card){
  const {theme} = state;
  const rows = getFilteredRows(w.sheetName, w.id);
  const palette = (w.style.colorPalette && w.style.colorPalette.length) ? w.style.colorPalette : theme.palette;
  const sColors = w.style.seriesColors || {};
  const cFor = (k, idx) => sColors[k] || palette[idx % palette.length];

  if(w.type === 'text'){
    body.innerHTML = '<div style="text-align:'+(w.textAlign||'left')+';font-size:'+(w.textSize==='2xl'?'24px':w.textSize==='xl'?'20px':w.textSize==='lg'?'16px':'13px')+';font-weight:700">'+(w.textContent||w.title)+'</div>';
    return;
  }

  if(w.type === 'kpi'){
    let val = 0;
    if(w.useExcelFormula && w.excelFormula){
      val = evalSimpleExcelFormula(w.excelFormula, w.sheetName);
    } else if(w.valueField){
      val = agg(rows.map(r=>r[w.valueField]), w.aggregation);
    }
    const accent = w.style.accentColor || theme.accentColor;
    body.innerHTML = '<div style="display:flex;flex-direction:column;justify-content:center;height:100%">'+
      '<div class="kpi-val" style="color:'+accent+'">'+(w.kpiPrefix||'')+fmtVal(val, w.numberFormat)+(w.kpiSuffix||'')+'</div>'+
      (w.kpiTarget ? '<div class="kpi-badge" style="background:rgba(16,185,129,.16);color:#34d399;width:fit-content">Meta: '+fmtVal(w.kpiTarget, w.numberFormat)+' ('+((toNum(val)/w.kpiTarget)*100).toFixed(1)+'%)</div>' : '')+
      '</div>';
    return;
  }

  if(w.type === 'slicer'){
    const field = w.slicerField || w.categoryField;
    const allRows = getFilteredRows(w.sheetName, w.id);
    const cur = state.filters.find(f=>f.widgetId===w.id);

    if(w.slicerMode === 'dateRange'){
      const dates = allRows.map(r=>String(r[field]??'').slice(0,10)).filter(s=>/^\\d{4}-\\d{2}-\\d{2}$/.test(s)).sort();
      const minD = dates[0] || '';
      const maxD = dates[dates.length-1] || '';
      const startVal = (cur && cur.dateRange && cur.dateRange[0]) || minD;
      const endVal = (cur && cur.dateRange && cur.dateRange[1]) || maxD;
      const wrap = document.createElement('div');
      wrap.style.display = 'flex';
      wrap.style.alignItems = 'center';
      wrap.style.gap = '6px';
      wrap.innerHTML = '<input id="d1-'+w.id+'" type="date" value="'+startVal+'" style="flex:1;padding:5px 7px;border-radius:8px;border:1px solid rgba(148,163,184,.28);background:rgba(2,6,23,.5);color:inherit;font-size:11px" />'+
        '<span style="font-size:10px;opacity:.65">até</span>'+
        '<input id="d2-'+w.id+'" type="date" value="'+endVal+'" style="flex:1;padding:5px 7px;border-radius:8px;border:1px solid rgba(148,163,184,.28);background:rgba(2,6,23,.5);color:inherit;font-size:11px" />';
      body.appendChild(wrap);
      const apply = ()=>{
        const d1 = document.getElementById('d1-'+w.id).value;
        const d2 = document.getElementById('d2-'+w.id).value;
        state.filters = state.filters.filter(f=>f.widgetId!==w.id);
        if(d1 || d2) state.filters.push({widgetId:w.id, sheetName:w.sheetName, field, dateRange:[d1,d2], global:Boolean(w.slicerGlobal)});
        renderDashboard();
      };
      document.getElementById('d1-'+w.id).onchange = apply;
      document.getElementById('d2-'+w.id).onchange = apply;
      return;
    }

    const uniq = Array.from(new Set(allRows.map(r=>String(r[field]??'')))).filter(Boolean).sort();
    const selected = cur ? (cur.values || []) : [];
    const wrap = document.createElement('div');
    wrap.style.display = 'flex';
    wrap.style.flexWrap = 'wrap';
    wrap.style.gap = '6px';
    uniq.forEach(val=>{
      const btn = document.createElement('button');
      btn.className = 'slicer-chip' + (selected.includes(val) ? ' active' : '');
      btn.textContent = val;
      btn.onclick = ()=>{
        const next = selected.includes(val) ? selected.filter(x=>x!==val) : [...selected, val];
        state.filters = state.filters.filter(f=>f.widgetId!==w.id);
        if(next.length) state.filters.push({widgetId:w.id, sheetName:w.sheetName, field, values:next, global:Boolean(w.slicerGlobal)});
        renderDashboard();
      };
      wrap.appendChild(btn);
    });
    body.appendChild(wrap);
    return;
  }

  if(w.type === 'matrix'){
    const rField = w.matrixRowField || w.categoryField;
    const cField = w.matrixColField;
    const vField = w.valueField;
    if(!rField || !vField) return;
    const rKeys = Array.from(new Set(rows.map(r=>String(r[rField]??''))));
    const cKeys = cField ? Array.from(new Set(rows.map(r=>String(r[cField]??'')))) : ['Total'];
    let html = '<table class="bi-tbl"><thead><tr><th>'+rField+'</th>'+cKeys.map(c=>'<th class="num">'+c+'</th>').join('')+'<th class="num">Total</th></tr></thead><tbody>';
    rKeys.forEach(rk=>{
      let rowVals = [];
      html += '<tr><td><strong>'+rk+'</strong></td>';
      cKeys.forEach(ck=>{
        const subset = rows.filter(r=>String(r[rField]??'')===rk && (!cField || String(r[cField]??'')===ck));
        const v = agg(subset.map(r=>r[vField]), w.aggregation);
        rowVals.push(...subset.map(r=>r[vField]));
        html += '<td class="num">'+fmtVal(v, w.numberFormat)+'</td>';
      });
      html += '<td class="num"><strong>'+fmtVal(agg(rowVals, w.aggregation), w.numberFormat)+'</strong></td></tr>';
    });
    html += '</tbody></table>';
    body.innerHTML = html;
    return;
  }

  if(w.type === 'table'){
    const cols = (w.tableColumns && w.tableColumns.length) ? w.tableColumns : Object.keys(rows[0]||{});
    let html = '<table class="bi-tbl"><thead><tr>'+cols.map(c=>'<th>'+c+'</th>').join('')+'</tr></thead><tbody>';
    rows.slice(0,100).forEach(r=>{
      html += '<tr>'+cols.map(c=>'<td>'+(r[c]??'')+'</td>').join('')+'</tr>';
    });
    html += '</tbody></table>';
    body.innerHTML = html;
    return;
  }

  // ECharts visuals
  const chartDiv = document.createElement('div');
  chartDiv.style.width = '100%';
  chartDiv.style.height = '100%';
  body.appendChild(chartDiv);
  const chart = echarts.init(chartDiv);
  state.charts.push(chart);

  if(w.type === 'scatter'){
    const pts = rows.map(r=>[toNum(r[w.categoryField]), toNum(r[w.valueField])]);
    const xs = pts.map(p=>p[0]), ys = pts.map(p=>p[1]);
    const series = [{name:w.valueField, type:'scatter', data:pts, itemStyle:{color:palette[0]}, symbolSize:9}];
    if(w.analytics && w.analytics.regressionType !== 'none'){
      const reg = linearRegression(xs, ys);
      if(reg){
        const minX = Math.min(...xs), maxX = Math.max(...xs);
        series.push({name:'Tendência (R²='+(reg.r2*100).toFixed(1)+'%)', type:'line', showSymbol:false, data:[[minX, reg.m*minX+reg.b],[maxX, reg.m*maxX+reg.b]], lineStyle:{color:'#f59e0b',width:2.5,type:'dashed'}});
      }
    }
    chart.setOption({
      tooltip:{trigger:'item'},
      legend:{show:w.style.showLegend,textStyle:{color:theme.mutedTextColor},bottom:0},
      grid:{top:16,right:18,bottom:36,left:48},
      xAxis:{type:'value',axisLabel:{color:theme.mutedTextColor},splitLine:{lineStyle:{color:theme.surfaceBorder}}},
      yAxis:{type:'value',axisLabel:{color:theme.mutedTextColor},splitLine:{lineStyle:{color:theme.surfaceBorder}}},
      series
    });
    return;
  }

  // Grouped chart
  const map = new Map();
  rows.forEach(r=>{
    const k = String(r[w.categoryField]??'(Vazio)');
    if(!map.has(k)) map.set(k,[]);
    map.get(k).push(r);
  });
  let entries = Array.from(map.entries()).map(([label, list])=>({
    label,
    value: agg(list.map(r=>r[w.valueField]), w.aggregation),
    sec: w.secondaryValueField ? agg(list.map(r=>r[w.secondaryValueField]), w.secondaryAggregation||'avg') : undefined
  }));
  if(w.sortBy==='value-desc') entries.sort((a,b)=>b.value-a.value);
  if(w.sortBy==='value-asc') entries.sort((a,b)=>a.value-b.value);
  if(w.topN) entries = entries.slice(0, w.topN);

  const labels = entries.map(e=>e.label);
  const values = entries.map(e=>e.value);

  if(w.type === 'pie' || w.type === 'donut'){
    chart.setOption({
      color:palette,
      tooltip:{trigger:'item'},
      legend:{show:w.style.showLegend,bottom:0,textStyle:{color:theme.mutedTextColor}},
      series:[{type:'pie',radius:w.type==='donut'?['45%','72%']:'70%',data:entries.map((e,i)=>({name:e.label,value:e.value,itemStyle:{color:cFor(e.label,i)}})),label:{color:theme.textColor}}]
    });
  } else if(w.type === 'gauge'){
    const total = agg(rows.map(r=>r[w.valueField]), w.aggregation);
    const maxVal = w.kpiTarget || Math.max(100, total*1.25);
    const pct = maxVal > 0 ? (total/maxVal)*100 : 0;
    const disp = fmtVal(total, w.numberFormat).length > 10 && w.numberFormat==='currency-brl' ? 'R$ '+fmtVal(total,'compact') : fmtVal(total, w.numberFormat);
    chart.setOption({
      series:[{type:'gauge',startAngle:185,endAngle:-5,center:['50%','72%'],radius:'104%',max:maxVal,pointer:{show:false},axisTick:{show:false},splitLine:{show:false},axisLabel:{show:false},progress:{show:true,roundCap:true,width:14,itemStyle:{color:palette[0]}},axisLine:{roundCap:true,lineStyle:{width:14,color:[[1,'rgba(148,163,184,0.18)']]}},title:{offsetCenter:[0,'14%'],color:theme.mutedTextColor,fontSize:11},detail:{valueAnimation:true,offsetCenter:[0,'-16%'],color:theme.textColor,fontSize:17,fontWeight:800,formatter:()=>disp},data:[{value:total,name:pct.toFixed(1)+'% da meta'}]}]
    });
  } else if(w.type === 'funnel'){
    chart.setOption({
      color:palette,
      tooltip:{trigger:'item'},
      series:[{type:'funnel',data:entries.map(e=>({name:e.label,value:e.value})),label:{color:theme.textColor}}]
    });
  } else if(w.type === 'treemap'){
    chart.setOption({
      color:palette,
      tooltip:{trigger:'item'},
      series:[{type:'treemap',data:entries.map(e=>({name:e.label,value:e.value}))}]
    });
  } else {
    const isH = w.type === 'horizontalBar';
    const baseType = (w.type === 'line' || w.type === 'area') ? 'line' : 'bar';
    const mainCol = cFor(w.valueField, 0);
    const series = [{
      name: w.valueField,
      type: baseType,
      data: values.map((v,i)=>({value:v, itemStyle:{color: sColors[labels[i]] || mainCol, borderRadius: baseType==='bar'?[6,6,0,0]:0}})),
      smooth: w.style.smoothLine,
      areaStyle: w.type === 'area' ? {opacity:0.25} : undefined,
      lineStyle: baseType==='line' ? {color: mainCol} : undefined,
      itemStyle: {color: mainCol}
    }];
    if(w.analytics && w.analytics.regressionType !== 'none' && !isH && values.length>=2){
      const reg = linearRegression(values.map((_,i)=>i+1), values);
      if(reg){
        series.push({name:'Tendência (R²='+(reg.r2*100).toFixed(1)+'%)', type:'line', data:reg.preds, smooth:true, showSymbol:false, lineStyle:{color:'#f59e0b',width:2.5,type:'dashed'}});
      }
    }
    chart.setOption({
      color:palette,
      tooltip:{trigger:'axis'},
      legend:{show:w.style.showLegend,bottom:0,textStyle:{color:theme.mutedTextColor}},
      grid:{top:16,right:18,bottom:36,left:52},
      xAxis: isH ? {type:'value',axisLabel:{color:theme.mutedTextColor}} : {type:'category',data:labels,axisLabel:{color:theme.mutedTextColor}},
      yAxis: isH ? {type:'category',data:labels,axisLabel:{color:theme.mutedTextColor}} : {type:'value',axisLabel:{color:theme.mutedTextColor},splitLine:{lineStyle:{color:theme.surfaceBorder}}},
      series
    });
  }

  chart.on('click', function(params){
    if(params.name && w.categoryField){
      if(state.crossFilter && state.crossFilter.value === params.name && state.crossFilter.sourceWidgetId === w.id){
        state.crossFilter = null;
      } else {
        state.crossFilter = {sourceWidgetId:w.id, sheetName:w.sheetName, field:w.categoryField, value:params.name};
      }
      renderDashboard();
    }
  });
}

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
