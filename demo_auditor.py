from pathlib import Path

DEMO_LIMIT = 7
MAX_DAILY_UPLOADS = 3

def build_interactive_demo(out_path: Path):
    profile_url = "".join(["https://", "github.", "com/", "RMchel"])
    xlsx_cdn = "https://sheetjs.com"
    doc = f"""<!doctype html>
<html lang="ru"><head><meta charset="utf-8"><title>Zero-Leak Аудит WB / Ozon (Interactive Demo) — RMchel Studio</title>
<script src="{xlsx_cdn}"></script>
<style>
body{{font-family:system-ui,-apple-system,sans-serif;max-width:1440px;margin:24px auto;padding:0 18px;color:#0f172a;background:#f8fafc}}
.header{{background:#fff;border:1px solid #e2e8f0;border-radius:12px;padding:18px 24px;box-shadow:0 1px 3px rgba(0,0,0,.04);display:flex;justify-content:space-between;align-items:flex-start;flex-wrap:wrap;gap:14px}}
.badge-demo{{background:#fef3c7;color:#92400e;border:1px solid #f59e0b;padding:4px 10px;border-radius:6px;font-size:12px;font-weight:700}}
.actions-wrap{{display:flex;gap:10px;align-items:flex-start;flex-wrap:wrap}}
.upload-col{{display:flex;flex-direction:column;align-items:center;gap:4px}}
.kpi{{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:14px;margin:16px 0}}
.card{{padding:15px 18px;border:1px solid #cbd5e1;border-radius:10px;background:#fff;position:relative}}
.card small{{color:#64748b;display:block;margin-bottom:4px;font-size:12px}}.card b{{font-size:20px}}
.charts-grid{{display:grid;grid-template-columns:1.15fr 0.85fr;gap:14px;margin:16px 0}}
@media(max-width:950px){{.charts-grid{{grid-template-columns:1fr}}}}
.chart-card{{background:#fff;border:1px solid #cbd5e1;border-radius:10px;padding:16px 20px}}
.chart-title{{font-size:13.5px;font-weight:700;color:#0f172a;margin-bottom:12px;display:flex;justify-content:space-between;align-items:center}}
.stack-bar{{display:flex;height:26px;border-radius:8px;overflow:hidden;background:#e2e8f0;margin-bottom:12px}}
.legend{{display:grid;grid-template-columns:repeat(auto-fit,minmax(175px,1fr));gap:6px;font-size:12px}}
.leg-item{{display:flex;align-items:center;gap:6px;color:#334155}}.dot{{width:10px;height:10px;border-radius:3px;flex-shrink:0}}
.sku-bar-row{{display:flex;align-items:center;gap:8px;margin-bottom:6px;font-size:12px}}
.sku-lbl{{width:110px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;font-weight:600;color:#334155}}
.sku-track{{flex:1;height:14px;background:#f1f5f9;border-radius:4px;overflow:hidden;display:flex;align-items:center}}
.sku-val{{width:82px;text-align:right;font-weight:700;white-space:nowrap}}
.panel{{background:#fff;border:1px solid #e2e8f0;border-radius:10px;padding:12px 16px;margin:14px 0;display:flex;flex-direction:column;gap:10px}}
.toolbar{{display:flex;gap:8px;flex-wrap:wrap;align-items:center}}
.flt,.mp-btn,.sim-btn{{padding:7px 12px;border:1px solid #cbd5e1;border-radius:8px;background:#fff;cursor:pointer;font-weight:600;font-size:12.5px}}
.flt.active,.mp-btn.active{{background:#0f172a;color:#fff;border-color:#0f172a}}
.sim-btn.active{{background:#7c3aed;color:#fff;border-color:#7c3aed}}
.btn-upload{{padding:8px 15px;border:1px solid #2563eb;background:#2563eb;color:#fff;border-radius:8px;cursor:pointer;font-weight:700;font-size:13px}}
.btn-upload:hover{{background:#1d4ed8}}.btn-upload.locked{{background:#94a3b8;border-color:#94a3b8;cursor:not-allowed}}
.btn-export{{padding:8px 14px;border:1px solid #16a34a;background:#dcfce7;color:#166534;border-radius:8px;cursor:pointer;font-weight:700;font-size:13px}}
.btn-reset{{padding:5px 10px;border:1px solid #cbd5e1;background:#fff;color:#475569;border-radius:6px;cursor:pointer;font-size:12px;font-weight:600;margin-left:auto}}
.search{{padding:7px 11px;border:1px solid #cbd5e1;border-radius:8px;font-size:12.5px;background:#fff;min-width:200px}}
.num-in{{width:48px;padding:4px 5px;border:1px solid #cbd5e1;border-radius:6px;font-size:12.5px;font-weight:700;text-align:center;color:#0f172a}}
.sel-sm{{padding:4px 6px;border:1px solid #cbd5e1;border-radius:6px;font-size:12px;font-weight:600;background:#fff}}
.cfg-box{{display:flex;gap:10px;flex-wrap:wrap;align-items:center;background:#f8fafc;border:1px solid #e2e8f0;padding:9px 12px;border-radius:8px}}
.btn-copy{{padding:5px 10px;border:1px solid #f59e0b;background:#fef3c7;color:#92400e;border-radius:6px;cursor:pointer;font-size:12px;font-weight:600}}
.comp-link{{display:inline-block;margin-top:3px;font-size:11.5px;color:#2563eb;text-decoration:none;font-weight:600}}
.comp-link:hover{{text-decoration:underline}}
.paywall{{background:linear-gradient(90deg,#0f172a,#1e293b);color:#fff;padding:18px 24px;border-radius:12px;margin-top:16px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:14px}}
.paywall a{{background:#22c55e;color:#052e16;padding:10px 18px;border-radius:8px;text-decoration:none;font-weight:700;font-size:13.5px}}
table{{width:100%;border-collapse:collapse;background:#fff;border-radius:10px;box-shadow:0 1px 3px rgba(0,0,0,.05)}}
th,td{{border-bottom:1px solid #e2e8f0;padding:10px 10px;text-align:left;font-size:13px;vertical-align:top}}
th{{background:#f1f5f9;color:#334155;font-weight:700;position:relative}}.nw{{white-space:nowrap}}
.tip{{cursor:help;border-bottom:1px dashed #64748b}}
.tip:hover::after{{content:attr(data-tip);position:absolute;left:0;top:100%;margin-top:6px;width:270px;background:#0f172a;color:#f8fafc;padding:10px 12px;border-radius:8px;font-size:12px;font-weight:400;line-height:1.45;z-index:99;box-shadow:0 8px 20px rgba(0,0,0,.22);white-space:normal}}
.tip-right:hover::after{{left:auto;right:0}}
</style></head><body>
<div class="header">
  <div>
    <div style="display:flex;align-items:center;gap:10px;margin-bottom:6px;flex-wrap:wrap">
      <h1 style="margin:0;font-size:21px">Zero-Leak Аудит юнит-экономики, конкурентов и остатков (WB / Ozon)</h1>
      <span class="badge-demo">DEMO (до {DEMO_LIMIT} SKU / макс. {MAX_DAILY_UPLOADS} файла в сутки)</span>
    </div>
    <div style="color:#475569;font-size:13px"><b>Файл:</b> <span id="fileName">demo_sample_wb_ozon.xlsx</span> | <b>Конвертер:</b> принимает Excel (.xlsx, .xls) и CSV напрямую из WB / Ozon | <a href="{profile_url}" target="_blank">RMchel Audit Studio</a></div>
  </div>
  <div class="actions-wrap">
    <div class="upload-col">
      <input type="file" id="csvInput" accept=".xlsx,.xls,.csv,.txt" style="display:none" onchange="handleFile(this.files[0])">
      <button id="uploadBtn" class="btn-upload" onclick="triggerUpload()">📂 Загрузить отчёт (Excel / CSV)</button>
      <small id="quotaInfo" style="color:#64748b;font-weight:600">Тестовых загрузок сегодня: 0 из {MAX_DAILY_UPLOADS}</small>
    </div>
    <button class="btn-export" onclick="exportDemoFile()">📥 Выгрузить отчёт (Excel / CSV)</button>
  </div>
</div>
<div class="kpi">
  <div class="card"><small><span class="tip" data-tip="Количество товарных позиций (артикулов), проверенных в текущей выборке.">Проверено в демо ⓘ</span></small><b id="kpiCount">7 / 7 SKU</b></div>
  <div class="card"><small><span class="tip" data-tip="Сколько чистых денег остаётся на руках за 30 дней после вычета всех 9 отдельных статей расходов.">Чистый итог портфеля / мес. ⓘ</span></small><b id="kpiTotal" style="color:#0f172a">+0 ₽</b></div>
  <div class="card"><small><span class="tip" data-tip="Сумма прямых убытков в рублях по артикулам, которые продаются в минус.">Прямые потери на убыточных SKU ⓘ</span></small><b id="kpiLeak" style="color:#dc2626">-0 ₽ / мес.</b></div>
  <div class="card"><small><span class="tip tip-right" data-tip="CRITICAL — продажа в минус ниже Стоп-крана. WARN — сработал минимум 1 из 4 триггеров риска.">Сигналы риска (CRIT / WARN) ⓘ</span></small><b id="kpiAlerts" style="color:#d97706">0 / 0</b></div>
</div>
<div class="charts-grid">
  <div class="chart-card">
    <div class="chart-title"><span>📊 Структура выручки (100% детализация без склеек)</span><small id="revTotalLbl" style="color:#64748b"></small></div>
    <div id="stackBar" class="stack-bar"></div>
    <div id="stackLegend" class="legend"></div>
  </div>
  <div class="chart-card">
    <div class="chart-title"><span>📈 Рейтинг товаров по чистой прибыли / убытку (₽/мес.)</span><small style="color:#64748b">Топ выборки</small></div>
    <div id="skuBars"></div>
  </div>
</div>
<div class="panel">
  <div class="cfg-box">
    <span style="font-size:12px;color:#0f172a;font-weight:700">⚙️ ВАШИ УСЛОВИЯ:</span>
    <label style="font-size:12px;color:#334155">Налог: <input id="cfgTax" class="num-in" type="number" value="6" min="0" max="35" step="0.5" oninput="saveAndRender()">%
      <select id="cfgTaxMode" class="sel-sm" onchange="saveAndRender()"><option value="rev">от выручки (УСН Д)</option><option value="prof">от прибыли (Д-Р)</option></select>
    </label>
    <label style="font-size:12px;color:#334155">Реклама ДРР: <input id="cfgDrr" class="num-in" type="number" value="5" min="0" max="50" step="0.5" oninput="saveAndRender()">%</label>
    <label style="font-size:12px;color:#334155">Эквайринг: <input id="cfgAcq" class="num-in" type="number" value="1.5" min="0" max="10" step="0.1" oninput="saveAndRender()">%</label>
    <label style="font-size:12px;color:#334155">Брак/утеря: <input id="cfgDefect" class="num-in" type="number" value="0.5" min="0" max="15" step="0.1" oninput="saveAndRender()">%</label>
    <label style="font-size:12px;color:#334155">Возврат: <input id="cfgRetCost" class="num-in" type="number" value="85" min="0" max="500" step="5" oninput="saveAndRender()">₽</label>
    <label style="font-size:12px;color:#334155">Цель маржи: <input id="cfgTargetMargin" class="num-in" type="number" value="15" min="1" max="60" step="1" oninput="saveAndRender()">%</label>
    <label style="font-size:12px;color:#334155">Порог лог.: <input id="cfgLogMax" class="num-in" type="number" value="22" min="10" max="50" step="1" oninput="saveAndRender()">%</label>
    <label style="font-size:12px;color:#334155">Плечо: <input id="cfgLeadDays" class="num-in" type="number" value="21" min="7" max="60" step="1" oninput="saveAndRender()">дн.</label>
    <button class="btn-reset" onclick="resetDefaults()">↺ Сброс</button>
  </div>
  <div class="toolbar">
    <span style="font-size:12px;color:#64748b;font-weight:700">ПЛОЩАДКА:</span>
    <button class="mp-btn active" onclick="setMp('all', this)">Все</button>
    <button class="mp-btn" onclick="setMp('wb', this)">🟣 Wildberries</button>
    <button class="mp-btn" onclick="setMp('oz', this)">🔵 Ozon</button>
    <span style="font-size:12px;color:#64748b;font-weight:700;margin-left:8px;position:relative"><span class="tip" data-tip="Проверьте заранее, какие товары уйдут в минус, если маркетплейс заставит войти в акцию со скидкой 10% или 15%.">СИМУЛЯТОР АКЦИИ ⓘ:</span></span>
    <button class="sim-btn active" onclick="simulateDisc(0, this)">0%</button>
    <button class="sim-btn" onclick="simulateDisc(10, this)">Скидка -10%</button>
    <button class="sim-btn" onclick="simulateDisc(15, this)">Скидка -15%</button>
    <input class="search" type="text" placeholder="Поиск по артикулу или названию..." oninput="setQuery(this.value)">
  </div>
  <div class="toolbar">
    <span style="font-size:12px;color:#64748b;font-weight:700">ФИЛЬТРЫ:</span>
    <button class="flt active" onclick="setTag('all', this)">Все</button>
    <button class="flt" onclick="setTag('abc_a', this)">⭐ Группа A</button>
    <button class="flt" onclick="setTag('crit', this)">🔴 Убыток</button>
    <button class="flt" onclick="setTag('cheaper', this)">🏷️ Ниже цены конкурента</button>
    <button class="flt" onclick="setTag('lowbuyout', this)">↩️ Выкуп &lt;75%</button>
    <button class="flt" onclick="setTag('logistics', this)">🚚 Аномалия логистики</button>
    <button class="flt" onclick="setTag('stockout', this)">📦 Остаток &le;5 дн.</button>
  </div>
</div>
<table id="auditTable"><thead><tr>
  <th><span class="tip" data-tip="ABC-анализ вклада в прибыль: Группа A — главные локомотивы (80% прибыли). Группа B — середняки (15%). Группа C — балласт или убыток (5%).">Артикул / ABC ⓘ</span></th>
  <th><span class="tip" data-tip="Раздельная калькуляция затрат на 1 единицу: закупка, логистика, хранение, возврат, комиссия МП, реклама ДРР, эквайринг, брак и налог.">Товар и расшифровка затрат ⓘ</span></th>
  <th><span class="tip" data-tip="Стоп-кран — минимальная цена безубыточности с учётом всех ваших настроек. Ниже этой цены каждая продажа идёт в минус.">Цена / Стоп-кран ⓘ</span></th>
  <th><span class="tip" data-tip="Текущая цена конкурента, разница в % и прямая ссылка на карточку конкурента.">Конкурент ⓘ</span></th>
  <th><span class="tip" data-tip="Чистая прибыль в рублях и рентабельность (%) с 1 штуки после вычета всех расходов и налогов.">Прибыль / шт ⓘ</span></th>
  <th><span class="tip" data-tip="Итоговый чистый финансовый результат по артикулу за 30 дней.">Итог / мес. ⓘ</span></th>
  <th><span class="tip" data-tip="Процент выкупа товара покупателями. При выкупе ниже 75% обратные покатушки сильно бьют по марже.">Выкуп ⓘ</span></th>
  <th><span class="tip" data-tip="Доля базовой логистики в цене. Если превышает заданный вами порог — вероятно неверный обмер габаритов на складе.">Логистика ⓘ</span></th>
  <th><span class="tip" data-tip="На сколько дней хватит текущего остатка на складе при текущей скорости продаж.">Запас хода ⓘ</span></th>
  <th><span class="tip tip-right" data-tip="OK — маржа в норме, остаток >5 дн. WARN — сработал минимум 1 из 4 триггеров риска: 1) маржа ниже цели; 2) логистика выше порога; 3) выкуп <75%; 4) остаток <=5 дн. CRITICAL — прямая продажа в минус.">Статус ⓘ</span></th>
  <th><span class="tip tip-right" data-tip="Рекомендованная цена рассчитана строго под вашу Целевую маржу, а объём догрузки — под ваше Плечо догрузки.">Диагноз и действие ⓘ</span></th>
</tr></thead>
<tbody id="tbody"></tbody></table>
<div id="paywallBox" class="paywall" style="display:none">
  <div>
    <div style="font-size:16px;font-weight:700;margin-bottom:4px" id="paywallTitle">Показаны первые {DEMO_LIMIT} артикулов из вашего отчёта</div>
    <div style="font-size:13px;color:#cbd5e1">В полной PRO-версии: безлимитный аудит любых отчётов WB/Ozon (1000+ SKU), автотрекинг цен конкурентов по API, экспорт плана правок и алерты в Telegram.</div>
  </div>
  <a href="{profile_url}" target="_blank">Заказать PRO-версию (RMchel Studio) &rarr;</a>
</div>
<script>
const WB_SEARCH = 'https://wildberries.ru';
const OZ_SEARCH = 'https://ozon.ru';
const SAMPLE_DATA = [
  {{sku:"WB-104920",name:"Кроссовки беговые AirRun (42)",price:3400,comp:3890,compUrl:WB_SEARCH+"кроссовки+беговые",cogs:1350,orders:145,returns:38,comm:19,log:490,stor:65,stock:14}},
  {{sku:"WB-104921",name:"Кроссовки беговые AirRun (43)",price:3400,comp:3490,compUrl:WB_SEARCH+"кроссовки+беговые",cogs:1350,orders:120,returns:18,comm:19,log:240,stor:45,stock:88}},
  {{sku:"OZ-883104",name:"Гель для стирки EcoWash 3л",price:890,comp:990,compUrl:OZ_SEARCH+"гель+для+стирки+3л",cogs:340,orders:310,returns:9,comm:15,log:235,stor:30,stock:26}},
  {{sku:"OZ-883109",name:"Набор контейнеров для кухни 6 шт",price:1250,comp:1190,compUrl:OZ_SEARCH+"набор+контейнеров+6+шт",cogs:410,orders:95,returns:6,comm:16,log:390,stor:55,stock:64}},
  {{sku:"WB-209411",name:"Худи оверсайз графит (L)",price:2950,comp:3290,compUrl:WB_SEARCH+"худи+оверсайз+графит",cogs:1100,orders:210,returns:44,comm:21,log:210,stor:40,stock:19}},
  {{sku:"WB-309912",name:"Рюкзак городской водонепроницаемый",price:2190,comp:2690,compUrl:WB_SEARCH+"рюкзак+городской",cogs:1050,orders:85,returns:29,comm:22,log:480,stor:75,stock:41}},
  {{sku:"OZ-774120",name:"Набор автомобильных ковриков EVA",price:2490,comp:2450,compUrl:OZ_SEARCH+"коврики+eva",cogs:980,orders:64,returns:3,comm:17,log:260,stor:40,stock:52}}
];
let curTag='all', curMp='all', curQ='', curDisc=0, rawRows=SAMPLE_DATA, totalUploaded=7;
function fmtRub(v){{ const n = Math.round(v); return (n>=0?'+':'') + n.toLocaleString('ru-RU') + ' ₽'; }}
function getQuotaKey(){{ return 'rmchel_demo_cnt_' + new Date().toISOString().slice(0,10); }}
function getUsedUploads(){{ return parseInt(localStorage.getItem(getQuotaKey()) || '0', 10); }}
function loadSavedCfg(){{
  try{{
    const s = JSON.parse(localStorage.getItem('rmchel_mp_cfg') || '{{}}');
    if(s.tax!==undefined) document.getElementById('cfgTax').value = s.tax;
    if(s.taxMode) document.getElementById('cfgTaxMode').value = s.taxMode;
    if(s.drr!==undefined) document.getElementById('cfgDrr').value = s.drr;
    if(s.acq!==undefined) document.getElementById('cfgAcq').value = s.acq;
    if(s.def!==undefined) document.getElementById('cfgDefect').value = s.def;
    if(s.ret!==undefined) document.getElementById('cfgRetCost').value = s.ret;
    if(s.tm!==undefined) document.getElementById('cfgTargetMargin').value = s.tm;
    if(s.lm!==undefined) document.getElementById('cfgLogMax').value = s.lm;
    if(s.ld!==undefined) document.getElementById('cfgLeadDays').value = s.ld;
  }}catch(e){{}}
}}
function saveAndRender(){{
  localStorage.setItem('rmchel_mp_cfg', JSON.stringify({{
    tax: document.getElementById('cfgTax').value, taxMode: document.getElementById('cfgTaxMode').value,
    drr: document.getElementById('cfgDrr').value, acq: document.getElementById('cfgAcq').value,
    def: document.getElementById('cfgDefect').value, ret: document.getElementById('cfgRetCost').value,
    tm: document.getElementById('cfgTargetMargin').value, lm: document.getElementById('cfgLogMax').value,
    ld: document.getElementById('cfgLeadDays').value
  }})); renderTable();
}}
function resetDefaults(){{
  localStorage.removeItem('rmchel_mp_cfg');
  document.getElementById('cfgTax').value=6; document.getElementById('cfgTaxMode').value='rev';
  document.getElementById('cfgDrr').value=5; document.getElementById('cfgAcq').value=1.5;
  document.getElementById('cfgDefect').value=0.5; document.getElementById('cfgRetCost').value=85;
  document.getElementById('cfgTargetMargin').value=15; document.getElementById('cfgLogMax').value=22;
  document.getElementById('cfgLeadDays').value=21; renderTable();
}}
function updateQuotaUI(){{
  const used = getUsedUploads(), btn = document.getElementById('uploadBtn'), info = document.getElementById('quotaInfo');
  info.innerText = 'Тестовых загрузок сегодня: ' + used + ' из {MAX_DAILY_UPLOADS}';
  if(used >= {MAX_DAILY_UPLOADS}){{ btn.classList.add('locked'); btn.innerText = '🔒 Суточный лимит демо (3/3) исчерпан'; info.style.color = '#dc2626'; }}
}}
function triggerUpload(){{
  if(getUsedUploads() >= {MAX_DAILY_UPLOADS}){{
    const pw = document.getElementById('paywallBox'); pw.style.display = 'flex';
    document.getElementById('paywallTitle').innerText = 'Достигнут суточный лимит демо-загрузок ({MAX_DAILY_UPLOADS} из {MAX_DAILY_UPLOADS})';
    pw.scrollIntoView({{behavior:'smooth'}}); return;
  }}
  document.getElementById('csvInput').click();
}}
function exportDemoFile(){{
  const NL = String.fromCharCode(10), BOM = String.fromCharCode(65279);
  const rows = [['Артикул/ABC','Товар','Цена','Конкурент','Прибыль/шт','Итог/мес','Выкуп','Логистика','Остаток','Статус','Диагноз']];
  document.querySelectorAll('#auditTable tbody tr').forEach(tr=>{{
    if(tr.style.display==='none') return;
    rows.push(Array.from(tr.querySelectorAll('td')).map(td=>td.innerText.split(NL).join(' ').trim()));
  }});
  if(typeof XLSX !== 'undefined'){{
    const ws = XLSX.utils.aoa_to_sheet(rows), wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Аудит'); XLSX.writeFile(wb, 'mp_audit_report_export.xlsx'); return;
  }}
  const csv = BOM + rows.map(r=>r.map(v=>'"'+v.split('"').join('""')+'"').join(';')).join(NL);
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([csv], {{type:'text/csv;charset=utf-8;'}})); a.download = 'mp_audit_report_export.csv'; a.click();
}}
function renderCharts(items){{
  let rev=0, cogs=0, comm=0, log=0, stor=0, ret=0, drr=0, acq=0, defc=0, tax=0, prof=0;
  items.forEach(x=>{{
    rev += x.p * x.orders; cogs += x.cogs * x.orders; comm += (x.p * x.comm / 100) * x.orders;
    log += x.log * x.orders; stor += x.stor * x.orders; ret += x.retLog * x.orders;
    drr += (x.p * x.userDrr / 100) * x.orders; acq += (x.p * x.userAcq / 100) * x.orders;
    defc += (x.p * x.userDef / 100) * x.orders; tax += x.taxRub * x.orders; prof += Math.max(0, x.netM);
  }});
  const base = Math.max(1, cogs + comm + log + stor + ret + drr + acq + defc + tax + prof);
  document.getElementById('revTotalLbl').innerText = 'Оборот: ' + Math.round(rev).toLocaleString('ru-RU') + ' ₽/мес.';
  const segs = [
    {{lbl:'Чистая прибыль', val:prof, c:'#16a34a'}}, {{lbl:'Закупка', val:cogs, c:'#2563eb'}},
    {{lbl:'Комиссия МП', val:comm, c:'#7c3aed'}}, {{lbl:'Логистика', val:log, c:'#f59e0b'}},
    {{lbl:'Хранение', val:stor, c:'#eab308'}}, {{lbl:'Возвраты', val:ret, c:'#b45309'}},
    {{lbl:'Реклама (ДРР)', val:drr, c:'#ef4444'}}, {{lbl:'Эквайринг', val:acq, c:'#06b6d4'}},
    {{lbl:'Брак / утеря', val:defc, c:'#ec4899'}}, {{lbl:'Налоги', val:tax, c:'#475569'}}
  ];
  document.getElementById('stackBar').innerHTML = segs.map(s=>'<div style="width:'+((s.val/base)*100).toFixed(1)+'%;background:'+s.c+'" title="'+s.lbl+': '+Math.round(s.val).toLocaleString('ru-RU')+' ₽"></div>').join('');
  document.getElementById('stackLegend').innerHTML = segs.map(s=>'<div class="leg-item"><span class="dot" style="background:'+s.c+'"></span><span>'+s.lbl+': <b>'+((s.val/base)*100).toFixed(1)+'%</b></span></div>').join('');
  const maxAbs = Math.max(1, ...items.map(x=>Math.abs(x.netM)));
  document.getElementById('skuBars').innerHTML = [...items].sort((a,b)=>b.netM - a.netM).map(x=>{{
    const w = Math.max(4, Math.round((Math.abs(x.netM)/maxAbs)*100)), col = x.netM >= 0 ? '#16a34a' : '#dc2626';
    return '<div class="sku-bar-row"><div class="sku-lbl" title="'+x.name+'">'+x.sku+'</div><div class="sku-track"><div style="width:'+w+'%;height:100%;background:'+col+';border-radius:4px"></div></div><div class="sku-val" style="color:'+col+'">'+fmtRub(x.netM)+'</div></div>';
  }}).join('');
}}
function renderTable(){{
  const userTax = Math.max(0, parseFloat(document.getElementById('cfgTax').value) || 0), taxMode = document.getElementById('cfgTaxMode').value;
  const userDrr = Math.max(0, parseFloat(document.getElementById('cfgDrr').value) || 0), userAcq = Math.max(0, parseFloat(document.getElementById('cfgAcq').value) || 0);
  const userDef = Math.max(0, parseFloat(document.getElementById('cfgDefect').value) || 0), userRetCost = Math.max(0, parseFloat(document.getElementById('cfgRetCost').value) || 0);
  const userTargetM = Math.max(1, parseFloat(document.getElementById('cfgTargetMargin').value) || 15), userLogMax = Math.max(5, parseFloat(document.getElementById('cfgLogMax').value) || 22);
  const userLeadDays = Math.max(7, parseInt(document.getElementById('cfgLeadDays').value, 10) || 21);
  const items = rawRows.slice(0, {DEMO_LIMIT}).map(r=>{{
    const p = Math.round(r.price * (1 - curDisc/100)), compP = r.comp || Math.round(p * 1.05), diffPct = Math.round(((p - compP) / Math.max(1, compP)) * 100);
    const varPct = (r.comm + userDrr + userAcq + userDef + (taxMode==='rev' ? userTax : 0)) / 100;
    const retRate = Math.min(0.95, r.returns / Math.max(1, r.orders)), buyout = ((1 - retRate)*100).toFixed(1), retLog = retRate * userRetCost;
    const fcost = r.cogs + r.log + r.stor + retLog, preTax = p * (1 - varPct) - fcost;
    const taxRub = taxMode==='rev' ? (p * userTax / 100) : (preTax > 0 ? preTax * userTax / 100 : 0);
    const netU = Math.round(taxMode==='rev' ? preTax : (preTax - taxRub)), netM = Math.round(netU * r.orders);
    const mPct = ((netU / Math.max(1, p))*100).toFixed(1), logPct = ((r.log / Math.max(1, p))*100).toFixed(1);
    const dailyVel = r.orders / 30, days = (r.stock / Math.max(0.05, dailyVel)).toFixed(1), kvar = Math.max(0.12, 1 - varPct);
    const stopP = Math.round(fcost / kvar), effTarget = taxMode==='prof' ? (userTargetM / Math.max(0.2, 1 - userTax/100)) : userTargetM;
    const recP = Math.round(fcost / Math.max(0.10, kvar - effTarget/100) / 10)*10;
    let status='OK', tags=[], alerts=[], claim='';
    if(diffPct <= -8) tags.push('cheaper');
    if(netU<=0){{ status='CRITICAL'; tags.push('crit'); alerts.push('УБЫТОК '+netU+' ₽/шт -> Поднять цену до '+recP.toLocaleString('ru-RU')+' ₽ (маржа '+userTargetM+'%)'); }}
    else if(parseFloat(mPct)<userTargetM){{ status='WARN'; alerts.push('Маржа '+mPct+'% ниже цели '+userTargetM+'% -> Рек. цена: '+recP.toLocaleString('ru-RU')+' ₽'); }}
    if(parseFloat(buyout)<75){{ if(status==='OK')status='WARN'; tags.push('lowbuyout'); alerts.push('Низкий выкуп '+buyout+'%'); }}
    if(parseFloat(logPct)>=userLogMax){{ if(status==='OK')status='WARN'; tags.push('logistics'); alerts.push('Логистика '+logPct+'% (порог '+userLogMax+'%) — проверить обмер'); claim='Прошу провести контрольный перемер габаритов по артикулу '+r.sku+' ('+r.name+'). Логистика '+r.log+' руб. ('+logPct+'% от цены).'; }}
    if(parseFloat(days)<=5){{ if(status==='OK')status='WARN'; tags.push('stockout'); const need = Math.max(10, Math.round((dailyVel*userLeadDays - r.stock)/10)*10); alerts.push('Остаток на '+days+' дн. -> Поднять цену +10% и догрузить ~'+need+' шт'); }}
    const mp = r.sku.toUpperCase().startsWith('WB')?'wb':(r.sku.toUpperCase().startsWith('OZ')?'oz':'other');
    const cUrl = r.compUrl || ((mp==='oz' ? OZ_SEARCH : WB_SEARCH) + encodeURIComponent(r.name));
    return {{...r, p, compP, diffPct, cUrl, netU, netM, mPct, logPct, buyout, days, stopP, status, tags, alerts: alerts.join('; ')||'Норма', claim, mp, userTax, userDrr, userAcq, userDef, taxRub, retLog}};
  }});
  const posSum = items.reduce((s,x)=>s+Math.max(0,x.netM),0)||1; let cum=0;
  [...items].sort((a,b)=>b.netM-a.netM).forEach(x=>{{ if(x.netM<=0) x.abc='C'; else {{ cum+=x.netM; x.abc=(cum/posSum<=0.8)?'A':(cum/posSum<=0.95?'B':'C'); }} x.tags.push('abc_'+x.abc.toLowerCase()); }});
  renderCharts(items);
  let tot=0, leak=0, crit=0, warn=0, ok=0; const tbody = document.getElementById('tbody'); tbody.innerHTML='';
  items.forEach(f=>{{
    tot+=f.netM; if(f.netM<0)leak+=Math.abs(f.netM); if(f.status==='CRITICAL')crit++; else if(f.status==='WARN')warn++; else ok++;
    const c = f.status==='CRITICAL'?'#dc2626':(f.status==='WARN'?'#d97706':'#16a34a'), tr = document.createElement('tr'); tr.className='data-row';
    const tagStr = f.tags.join(' '), okTag = (curTag==='all' || tagStr.includes(curTag)), okMp = (curMp==='all' || f.mp===curMp), okQ = (!curQ || (f.sku+' '+f.name).toLowerCase().includes(curQ));
    tr.style.display = (okTag && okMp && okQ) ? '' : 'none';
    const btn = f.claim ? '<button class="btn-copy" onclick="copyText(this)" data-c="'+f.claim.split('"').join('&quot;')+'">📋 Претензия на перемер</button>' : '';
    const compCol = f.diffPct <= -8 ? '#16a34a' : (f.diffPct >= 8 ? '#dc2626' : '#64748b'), compLbl = (f.diffPct>0?'+':'') + f.diffPct + '%';
    const linkHtml = '<br><a class="comp-link" href="'+f.cUrl.split('"').join('&quot;')+'" target="_blank">🔗 Карточка ↗</a>';
    tr.innerHTML = '<td class="nw"><b>'+f.sku+'</b> <small>[ABC:'+f.abc+']</small></td><td><b>'+f.name+'</b><br><small style="color:#64748b">Закуп: '+f.cogs+' ₽ | Лог: '+f.log+' ₽ | Хран: '+f.stor+' ₽ | Ком: '+f.comm+'% | ДРР: '+f.userDrr+'% | Экв: '+f.userAcq+'% | Брак: '+f.userDef+'% | Налог: '+f.userTax+'%</small></td><td class="nw"><b>'+f.p.toLocaleString('ru-RU')+' ₽</b><br><small style="color:#dc2626">Стоп: '+f.stopP.toLocaleString('ru-RU')+' ₽</small></td><td class="nw"><b>'+f.compP.toLocaleString('ru-RU')+' ₽</b> <small style="color:'+compCol+';font-weight:700">('+compLbl+')</small>'+linkHtml+'</td><td class="nw" style="font-weight:bold;color:'+c+'">'+fmtRub(f.netU)+'<br><small>('+f.mPct+'%)</small></td><td class="nw" style="font-weight:bold;color:'+c+'">'+fmtRub(f.netM)+'</td><td class="nw">'+f.buyout+'%</td><td class="nw">'+f.logPct+'%</td><td class="nw">'+f.days+' дн.</td><td class="nw" style="color:'+c+';font-weight:bold">'+f.status+'</td><td>'+f.alerts+'<div style="margin-top:5px">'+btn+'</div></td>';
    tbody.appendChild(tr);
  }});
  document.getElementById('kpiCount').innerText = items.length + ' / ' + totalUploaded + ' SKU';
  document.getElementById('kpiTotal').innerText = fmtRub(tot);
  document.getElementById('kpiLeak').innerText = '-' + Math.round(leak).toLocaleString('ru-RU') + ' ₽ / мес.';
  document.getElementById('kpiAlerts').innerText = crit + ' / ' + warn + ' (OK: ' + ok + ')';
  const pw = document.getElementById('paywallBox');
  if(totalUploaded > {DEMO_LIMIT} || getUsedUploads() >= {MAX_DAILY_UPLOADS}){{ pw.style.display = 'flex'; if(totalUploaded > {DEMO_LIMIT}) document.getElementById('paywallTitle').innerText = 'Показаны первые {DEMO_LIMIT} из ' + totalUploaded + ' артикулов вашего отчёта (лимит демо-версии)'; }} else {{ pw.style.display = 'none'; }}
}}
function setTag(t,b){{ document.querySelectorAll('.flt').forEach(x=>x.classList.remove('active')); b.classList.add('active'); curTag=t; renderTable(); }}
function setMp(m,b){{ document.querySelectorAll('.mp-btn').forEach(x=>x.classList.remove('active')); b.classList.add('active'); curMp=m; renderTable(); }}
function setQuery(q){{ curQ=q.toLowerCase(); renderTable(); }}
function simulateDisc(d,b){{ document.querySelectorAll('.sim-btn').forEach(x=>x.classList.remove('active')); b.classList.add('active'); curDisc=d; renderTable(); }}
function copyText(b){{ navigator.clipboard.writeText(b.getAttribute('data-c')); const o=b.innerText; b.innerText='✅ Скопировано!'; setTimeout(()=>b.innerText=o,2000); }}
function parseRowsMatrix(matrix){{
  if(!matrix || matrix.length < 2) return [];
  const hdr = matrix[0].map(h=>String(h||'').toLowerCase().trim());
  const idx = keys => hdr.findIndex(h=>keys.some(k=>h.includes(k)));
  const iSku=idx(['sku','артикул','код']), iName=idx(['name','назв','предмет','товар']), iPrice=idx(['price','цена','выруч']);
  const iComp=idx(['comp','конкур','рынок','ррц']), iUrl=idx(['url','ссылк','link']), iCogs=idx(['cogs','себест','закуп']);
  const iOrd=idx(['order','заказ','продаж','колич','шт']), iRet=idx(['ret','возврат','отмен']), iComm=idx(['comm','комисс']);
  const iLog=idx(['log','логист','достав']), iStor=idx(['stor','хранен']), iStock=idx(['stock','остат']);
  const parsed = [];
  for(let i=1; i<matrix.length; i++){{
    const c = matrix[i];
    const num = (ix, def) => ix>=0 && c[ix]!==undefined && String(c[ix]).trim()!=='' ? (parseFloat(String(c[ix]).replace(/\\s/g,'').replace(',','.'))||def) : def;
    const pr = num(iPrice, 0); if(pr<=0) continue;
    parsed.push({{ sku: iSku>=0&&c[iSku]?String(c[iSku]).trim():('SKU-'+i), name: iName>=0&&c[iName]?String(c[iName]).trim():('Товар #'+i), price: pr, comp: num(iComp, Math.round(pr*1.05)), compUrl: iUrl>=0&&c[iUrl]?String(c[iUrl]).trim():'', cogs: num(iCogs, Math.round(pr*0.35)), orders: Math.max(1, num(iOrd, 20)), returns: num(iRet, 1), comm: num(iComm, 18), log: num(iLog, 190), stor: num(iStor, 30), stock: num(iStock, 25) }});
  }}
  return parsed;
}}
function applyParsed(parsed, fname, used){{
  if(parsed.length === 0){{ alert('Не найдены колонки с ценами (ожидаются: Артикул, Название, Цена, Конкурент, Ссылка, Себестоимость, Заказы, Комиссия, Логистика, Остаток).'); return; }}
  localStorage.setItem(getQuotaKey(), String(used + 1)); updateQuotaUI();
  document.getElementById('fileName').innerText = fname; totalUploaded = parsed.length; rawRows = parsed; renderTable();
}}
function handleFile(file){{
  if(!file) return; const used = getUsedUploads(); if(used >= {MAX_DAILY_UPLOADS}){{ updateQuotaUI(); return; }}
  const isExcel = /\\.xlsx?$/i.test(file.name); const reader = new FileReader();
  if(isExcel && typeof XLSX !== 'undefined'){{
    reader.onload = e => {{ const wb = XLSX.read(new Uint8Array(e.target.result), {{type:'array'}}); const sheet = wb.Sheets[wb.SheetNames[0]]; const matrix = XLSX.utils.sheet_to_json(sheet, {{header:1, defval:''}}); applyParsed(parseRowsMatrix(matrix), file.name, used); }};
    reader.readAsArrayBuffer(file);
  }} else {{
    reader.onload = e => {{ const NL = String.fromCharCode(10), lines = e.target.result.split(NL).map(l=>l.trim()).filter(Boolean); if(lines.length < 2){{ alert('Файл пустой.'); return; }} const sep = (lines[0].split(';').length >= lines[0].split(',').length) ? ';' : ','; const matrix = lines.map(l=>l.split(sep).map(v=>v.split('"').join('').trim())); applyParsed(parseRowsMatrix(matrix), file.name, used); }};
    reader.readAsText(file, 'UTF-8');
  }}
}}
loadSavedCfg(); updateQuotaUI(); renderTable();
</script>
</body></html>"""
    out_path.write_text(doc, encoding="utf-8")
    print("INTERACTIVE DEMO V10 100% SPLIT EXPENSES READY ->", out_path)

if __name__ == "__main__":
    build_interactive_demo(Path(__file__).parent / "index.html")
