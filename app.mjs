import {membersFor, connectionsFor, selectionSummary, percent, numericId, connectionCsv, matrixCsv, importWorksheet} from './network-model.mjs';
const $=id=>document.getElementById(id);
const defaults={selection:'all',direction:'outgoing',cutoff:.005,limit:'5',nodeSize:'outgoing',labels:true,retention:true,flush:true};
const state = {...defaults};
let manifest, data, singleMap, shoreline, workbook, loadedFile, resizeObserver;
let comparison = [], panels = [], loadedVersion = -1, syncingMaps = false;
const limits = {single: defaults.limit, compare: 'all'};
const worksheetColors = ['#356aaa', '#a65232', '#765293'];
let allRows = false, fileVersion = 0;
const colors={outgoing:'#17695f',incoming:'#3e73ad',internal:'#94713c'};
const option=(text,value)=>{const o=document.createElement('option');o.textContent=text;o.value=value;return o;};
const escapeText=value=>String(value).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
async function fetchJson(path){const r=await fetch(path);if(!r.ok)throw new Error(`Could not load ${path} (${r.status})`);return r.json();}
function sizeMetric(id = state.nodeSize) {
  const metric = manifest.nodeMetrics.find(entry => entry.id === id);
  if (metric && id === 'incoming') {
    return {...metric, maximum: Math.max(metric.maximum, data.incomingMaximum, ...comparison.map(tab => tab.incomingMaximum))};
  }
  return metric;
}
function metricLabel(value, metric) {
  return metric.count ? String(value) : Number(value.toPrecision(3)).toString();
}
function setSizeOptions() {
  const options = manifest.nodeMetrics.slice().sort((a, b) =>
    Number(b.id === 'outgoing') - Number(a.id === 'outgoing'));
  $('node-size').replaceChildren(...options.map(metric => option(metric.label, metric.id)),
    option('Equal size', 'constant'));
  $('node-size').value = state.nodeSize;
}
function setSelectionOptions(){
  const groups=document.createElement('optgroup');groups.label='Release sets';
  for(const name of ['Hudson River Park Release','West Shore Tappan Zee Release','East Shore Tappan Zee Release','Tappan Zee Release'])
    if(data.releaseSets[name]) groups.append(option(name,`group:${name}`));
  const nodes=document.createElement('optgroup');nodes.label='Individual habitat polygons';
  data.nodes.filter(n=>!n.is_flush).sort((a,b)=>numericId(a.name)-numericId(b.name)).forEach(n=>nodes.append(option(n.name,`node:${n.name}`)));
  $('selection').replaceChildren(option('All habitat polygons','all'),groups,nodes);
  $('selection').value=state.selection;
}
function selectionName(){return state.selection==='all'?'All habitats':state.selection.startsWith('group:')?state.selection.slice(6):state.selection.slice(5);}
function uploadStatus(message, error = false) {
  $('upload-status').textContent = message;
  $('upload-status').classList.toggle('error', error);
}

async function chooseWorkbook() {
  const version = ++fileVersion;
  const file = $('workbook-file').files[0];
  workbook = null;
  $('worksheet').replaceChildren();
  for (const id of ['worksheet', 'worksheet-2', 'worksheet-3', 'load-matrix']) $(id).disabled = true;
  $('view-mode').querySelector('[value="compare"]').disabled = false;
  if (!file) return uploadStatus('Choose an Excel workbook.');
  if (!/\.xlsx$/i.test(file.name) || file.size > 25 * 1024 * 1024) {
    return uploadStatus('Choose an .xlsx workbook up to 25 MB.', true);
  }
  uploadStatus('Reading workbook…');
  try {
    const bytes = new Uint8Array(await file.arrayBuffer());
    if (version !== fileVersion) return;
    if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new Error('The file is not an .xlsx workbook.');
    const opened = XLSX.read(bytes, {type: 'array', cellFormula: false, cellHTML: false});
    if (!opened.SheetNames.length) throw new Error('This workbook contains no worksheets.');
    workbook = opened;
    loadedFile = file.name;
    $('worksheet').replaceChildren(...opened.SheetNames.map(name => option(name, name)));
    const matrixTabs = opened.SheetNames.filter(name => Object.values(opened.Sheets[name]).some(cell =>
      cell?.v === 'Connectivity Yellow Polygons 30 runs Combined'));
    if (matrixTabs.length) $('worksheet').value = matrixTabs[0];
    const second = $('worksheet-2');
    const third = $('worksheet-3');
    second.replaceChildren(...opened.SheetNames.map(name => option(name, name)));
    third.replaceChildren(option('None', ''), ...opened.SheetNames.map(name => option(name, name)));
    second.value = [...matrixTabs, ...opened.SheetNames].find(name => name !== $('worksheet').value) ?? '';
    const canCompare = opened.SheetNames.length > 1;
    $('view-mode').querySelector('[value="compare"]').disabled = !canCompare;
    if (!canCompare) $('view-mode').value = 'single';
    for (const id of ['worksheet', 'worksheet-2', 'worksheet-3', 'load-matrix']) $(id).disabled = false;
    for (const id of ['matrix-range', 'matrix-range-2', 'matrix-range-3']) $(id).value = '';
    updateModeControls();
    const instructions = canCompare ? 'Choose the worksheets to display.' :
      'This workbook has one worksheet. To compare tabs, choose a workbook with at least two.';
    uploadStatus(`${file.name} · ${instructions}`);
  } catch (error) {
    if (version === fileVersion) uploadStatus(error.message, true);
  }
}

function updateModeControls() {
  const comparing = $('view-mode').value === 'compare';
  $('comparison-fields').hidden = !comparing;
  $('worksheet-label').textContent = comparing ? 'First worksheet' : 'Worksheet';
  $('load-matrix').textContent = comparing ? 'Load comparison' : 'Load worksheet';
  $('range-3-label').hidden = !$('worksheet-3').value;
}

function readWorksheet(sheet, range) {
  try {
    const tab = importWorksheet(workbook.Sheets[sheet], XLSX, $('matrix-units').value,
      manifest, range);
    const habitats = tab.nodes.filter(node => !node.is_flush);
    return {...tab, sheet, filename: loadedFile,
      id: sheet.replace(/[^a-z0-9_-]+/gi, '_').slice(0, 70) || 'uploaded',
      incomingMaximum: Math.ceil(Math.max(...habitats.map(node => node.incoming_habitat_exchange))),
      flushMaximum: Math.ceil(10 * Math.max(...habitats.map(node => node.export_to_flush))) / 10};
  } catch (error) {
    throw new Error(`${sheet}: ${error.message}`);
  }
}

function loadWorksheet({revealMap = false} = {}) {
  if (!workbook) return;
  const compare = $('view-mode').value === 'compare';
  const choices = [[$('worksheet').value, $('matrix-range').value]];
  if (compare) {
    choices.push([$('worksheet-2').value, $('matrix-range-2').value]);
    if ($('worksheet-3').value) choices.push([$('worksheet-3').value, $('matrix-range-3').value]);
  }
  try {
    if (new Set(choices.map(([sheet]) => sheet)).size !== choices.length) {
      throw new Error('Choose different worksheets for each panel.');
    }
    const tabs = choices.map(([sheet, range]) => readWorksheet(sheet, range));
    const previousView = comparison.length ? 'compare' : 'single';
    const nextView = compare ? 'compare' : 'single';
    const previousMap = panels[0]?.context.map ?? singleMap.map;
    const camera = data ? [previousMap.getCenter(), previousMap.getZoom()] : null;
    const firstLoad = !data;
    data = tabs[0];
    comparison = compare ? tabs : [];
    limits[previousView] = state.limit;
    state.limit = limits[nextView];
    $('limit').value = state.limit;
    if (firstLoad) {
      const habitats = data.nodes.filter(node => !node.is_flush);
      const strongest = habitats.reduce((a, b) => b.outgoing_habitat_exchange > a.outgoing_habitat_exchange ? b : a);
      state.selection = `node:${strongest.name}`;
    }
    allRows = false;
    loadedVersion = fileVersion;
    setSelectionOptions();
    $('explorer').hidden = false;
    $('explorer').classList.toggle('comparing', compare);
    $('comparison-view').hidden = !compare;
    $('explorer').querySelector('.map-column').hidden = compare;
    $('explorer').querySelector('.details-column').hidden = compare;
    $('download-matrix').textContent = compare ? 'Download first worksheet matrix' : 'Download complete matrix';

    if (compare) {
      buildComparisonMaps(tabs, previousView === 'compare' ? camera : null);
    } else {
      clearComparisonMaps();
      singleMap.map.invalidateSize({pan: false});
      if (camera) singleMap.map.setView(...camera, {animate: false});
      else fitMap();
    }
    render();
    uploadStatus(compare ? `Loaded ${tabs.length} worksheets for comparison.` :
      `Loaded ${data.sheet}, range ${data.range} · ${data.nodes.length} polygons.`);
    if (revealMap) $(compare ? 'comparison-view' : 'map').scrollIntoView({block: 'start'});
  } catch (error) {
    uploadStatus(error.message, true);
  }
}

function fitMap(target = singleMap.map) {
  const habitats = data.nodes.filter(node => !node.is_flush);
  target.fitBounds(L.latLngBounds(habitats.map(node => [node.latitude,node.longitude])), {
    padding: target === singleMap.map ? [40, 45] : [25, 38], animate: false,
  });
}

function initializeMap(container) {
  const map = L.map(container, {zoomControl:false,minZoom:8,maxZoom:17,zoomSnap:.25,attributionControl:true});
  L.control.zoom({position:'topleft'}).addTo(map);
  L.control.scale({position:'topleft',imperial:false}).addTo(map);
  map.attributionControl.setPrefix(false);
  map.attributionControl.addAttribution(`<a href="${escapeText(manifest.shoreline.sourceUrl)}" target="_blank" rel="noopener">Hudson Estuary PHU shoreline</a>`);
  map.createPane('shoreline');map.getPane('shoreline').style.zIndex=200;
  map.createPane('edges');map.getPane('edges').style.zIndex=410;
  map.createPane('nodes');map.getPane('nodes').style.zIndex=430;
  L.geoJSON(shoreline,{pane:'shoreline',interactive:false,style:{color:'#a9bdb4',weight:1.15,opacity:.85,fill:false}}).addTo(map);
  return {map, edgeLayer: L.layerGroup().addTo(map), nodeLayer: L.layerGroup().addTo(map)};
}

function clearComparisonMaps() {
  for (const {context} of panels) {
    resizeObserver.unobserve(context.map.getContainer());
    context.map.remove();
  }
  panels = [];
  $('comparison-maps').replaceChildren();
}

function synchronizeMaps(source) {
  if (syncingMaps) return;
  syncingMaps = true;
  try {
    const center = source.getCenter();
    const zoom = source.getZoom();
    for (const {context: {map}} of panels) {
      if (map !== source && (map.getZoom() !== zoom || !map.getCenter().equals(center, 1e-7))) {
        map.setView(center, zoom, {animate: false});
      }
    }
  } finally {
    syncingMaps = false;
  }
}

function buildComparisonMaps(tabs, camera) {
  clearComparisonMaps();
  const grid = $('comparison-maps');
  grid.style.setProperty('--panel-count', tabs.length);
  grid.dataset.count = tabs.length;
  let initialCamera = camera;
  panels = tabs.map((tab, index) => {
    const card = document.createElement('section');
    card.className = 'card comparison-panel';
    card.innerHTML = '<h3></h3><div class="comparison-map"></div><p class="subtle link-count"></p><div class="metric-grid"></div>';
    card.querySelector('h3').textContent = tab.sheet;
    card.style.borderTop = `3px solid ${worksheetColors[index]}`;
    const container = card.querySelector('.comparison-map');
    container.setAttribute('aria-label', `Connectivity map for ${tab.sheet}`);
    grid.append(card);
    const context = initializeMap(container);
    if (initialCamera) context.map.setView(...initialCamera, {animate: false});
    else {
      fitMap(context.map);
      initialCamera = [context.map.getCenter(), context.map.getZoom()];
    }
    return {card, context, tab};
  });
  for (const {tab, context} of panels) {
    const {map} = context;
    map.on('moveend', () => synchronizeMaps(map));
    map.on('zoomend', () => renderMap(context, tab));
    resizeObserver.observe(map.getContainer());
  }
}
function curve(a,b){
  const p=L.CRS.EPSG3857.project(L.latLng(a.latitude,a.longitude)),q=L.CRS.EPSG3857.project(L.latLng(b.latitude,b.longitude));
  const dx=q.x-p.x,dy=q.y-p.y,d=Math.hypot(dx,dy)||1;
  const fan=(numericId(a.name)*.65+numericId(b.name)*.35)/40;
  const bow=Math.min(d*.6,1300+9000*fan);
  const cx=(p.x+q.x)/2-dy/d*bow,cy=(p.y+q.y)/2+dx/d*bow;
  return Array.from({length:41},(_,i)=>{const t=i/40,u=1-t;return L.CRS.EPSG3857.unproject(L.point(u*u*p.x+2*u*t*cx+t*t*q.x,u*u*p.y+2*u*t*cy+t*t*q.y));});
}
function arrowhead(map,path,color,tip){
  const a=map.latLngToLayerPoint(path[32]),b=map.latLngToLayerPoint(path[34]),theta=Math.atan2(b.y-a.y,b.x-a.x);
  const size=7;
  const corners=[b,L.point(b.x-size*Math.cos(theta)+size*.5*Math.sin(theta),b.y-size*Math.sin(theta)-size*.5*Math.cos(theta)),L.point(b.x-size*Math.cos(theta)-size*.5*Math.sin(theta),b.y-size*Math.sin(theta)+size*.5*Math.cos(theta))];
  const marker=L.polygon(corners.map(p=>map.layerPointToLatLng(p)),{pane:'edges',stroke:false,fillColor:color,fillOpacity:.95});
  marker.bindTooltip(tip,{className:'connection-tip',sticky:true});return marker;
}
function renderMap({map, edgeLayer, nodeLayer}, tab){
  if(!tab||!map._loaded)return;
  edgeLayer.clearLayers();nodeLayer.clearLayers();
  const selected=new Set(membersFor(tab,state.selection)),connections=connectionsFor(tab,state),byId=new Map(tab.nodes.map(n=>[n.name,n]));
  const active=new Set([...selected,...connections.shown.flatMap(e=>[e.from,e.to])]);
  // Draw small links first so the strongest remain visible at crossings.
  for(const e of [...connections.shown].reverse()){
    const color=state.selection==='all'?(state.direction==='incoming'?colors.incoming:colors.outgoing):colors[e.relation];
    const points=curve(byId.get(e.from),byId.get(e.to));
    const width=2+8*Math.sqrt(e.weight/manifest.scales.edge_weight_max);
    const tip=`<strong>${e.from} → ${e.to}</strong><br>${percent(e.weight,3)} of releases from ${e.from}`;
    const line=L.polyline(points,{pane:'edges',color,weight:width,opacity:.78,smoothFactor:0});
    line.bindTooltip(tip,{sticky:true,className:'connection-tip'});
    line.on('mouseover',()=>line.setStyle({weight:width+2,opacity:1}));
    line.on('mouseout',()=>line.setStyle({weight:width,opacity:.78}));
    edgeLayer.addLayer(line);edgeLayer.addLayer(arrowhead(map,points,color,tip));
  }
  const metric = sizeMetric();
  for(const n of tab.nodes.filter(n=>!n.is_flush)){
    const xy=[n.latitude,n.longitude],isSelected=selected.has(n.name);
    const value = metric ? n[metric.attribute] : null;
    const radius = value === null ? 5.5 : 22 * Math.sqrt(value / metric.maximum);
    const fill = ['incoming', 'in-degree', 'authority'].includes(state.nodeSize) ? '#78a6cf' : '#77b3a3';
    const hit=L.circleMarker(xy,{pane:'nodes',radius:Math.max(10,radius),stroke:false,fillOpacity:0,fill:true});
    hit.on('click',()=>selectNode(n.name));
    const sizeDetail = metric && !['incoming', 'outgoing'].includes(metric.id)
      ? `<br>${escapeText(metric.label)}: ${metricLabel(value, metric)}` : '';
    hit.bindTooltip(`<strong>${n.name}</strong><br>Outgoing: ${percent(n.outgoing_habitat_exchange)}<br>Incoming strength: ${n.incoming_habitat_exchange.toPrecision(4)}<br>Self-retention: ${percent(n.self_retention_original,3)}<br>Flush export: ${percent(n.export_to_flush)}${sizeDetail}<br><em>Click to follow this habitat</em>`,{className:'connection-tip',direction:'auto'});
    nodeLayer.addLayer(hit);
    if(isSelected)nodeLayer.addLayer(L.circleMarker(xy,{pane:'nodes',radius:Math.max(3,radius)+3,weight:2,color:'#bd8836',fill:false,interactive:false}));
    const visible=L.circleMarker(xy,{pane:'nodes',radius:value===0?2:radius,color:'#365f58',weight:1.3,fillColor:fill,fillOpacity:active.has(n.name)?.95:.4,interactive:false});
    if(value===0)visible.setStyle({fillOpacity:0});
    if(state.labels&&active.has(n.name))visible.bindTooltip(n.name,{permanent:true,direction:numericId(n.name)%2?'right':'left',offset:[numericId(n.name)%2?radius+3:-radius-3,0],className:'polygon-label'});
    nodeLayer.addLayer(visible);
    if(state.retention&&isSelected&&n.self_retention_original>0){
      const p=map.latLngToLayerPoint(xy),r=7,cx=p.x+Math.max(radius,3)+r+2;
      const points=Array.from({length:33},(_,i)=>{const theta=Math.PI+.2+i/32*(2*Math.PI-.4);return map.layerPointToLatLng(L.point(cx+r*Math.cos(theta),p.y+r*Math.sin(theta)));});
      const loop=L.polyline(points,{pane:'nodes',color:'#c78b35',weight:2.4,opacity:1});
      loop.bindTooltip(`${n.name} self-retention: ${percent(n.self_retention_original,3)} of source releases`,{className:'connection-tip'});nodeLayer.addLayer(loop);
    }
  }
}
function renderTable(connections){
  $('table-title').textContent=`${state.direction==='incoming'?'Incoming':state.direction==='outgoing'?'Outgoing':'Incoming & outgoing'} habitat connections`;
  const visible=new Set(connections.shown.map(e=>`${e.from}:${e.to}`));
  $('table-note').textContent=`${connections.all.length} complete-matrix links match this selection. Fractions use each row’s source denominator.${state.selection==='all'?' Every network edge has a source and destination; direction changes emphasis, not membership.':''}`;
  const rows=allRows?connections.all:connections.all.slice(0,25);
  const fragment=document.createDocumentFragment();
  for(const e of rows){const tr=document.createElement('tr');
    for(const id of [e.from,e.to]){const td=document.createElement('td'),button=document.createElement('button');button.textContent=id;button.type='button';button.addEventListener('click',()=>selectNode(id));td.append(button);tr.append(td);}
    const value=document.createElement('td');value.textContent=percent(e.weight,3);tr.append(value);
    const status=document.createElement('td'),badge=document.createElement('span');const onMap=visible.has(`${e.from}:${e.to}`);badge.className=`map-state ${onMap?'visible':''}`;badge.textContent=onMap?'On map':e.weight<state.cutoff?'Below cutoff':'Outside top N';status.append(badge);tr.append(status);fragment.append(tr);
  }
  if(!rows.length){const tr=document.createElement('tr'),td=document.createElement('td');td.colSpan=4;td.textContent='No habitat links in this direction. Try Both or another selection.';tr.append(td);fragment.append(tr);}
  $('edge-table').replaceChildren(fragment);$('show-more').hidden=allRows||connections.all.length<=25;
}
const plotConfig={responsive:true,displayModeBar:false,displaylogo:false,staticPlot:false};
function baseLayout(height,left=105){return {height,paper_bgcolor:'rgba(0,0,0,0)',plot_bgcolor:'rgba(0,0,0,0)',margin:{t:12,r:36,b:32,l:left},font:{family:'Arial, Helvetica, sans-serif',size:11,color:'#333333'},showlegend:false,xaxis:{fixedrange:true,showline:false,zeroline:false,gridcolor:'#ecf0ea',tickfont:{size:10}},yaxis:{fixedrange:true,showgrid:false,zeroline:false,autorange:'reversed',tickfont:{size:10}},bargap:.4};}
function renderCharts(summary){
  const values=[summary.self,summary.internal,summary.outside,summary.loss,summary.residual];
  const labels=['Self-retention','Other set members','Other habitat','Flush zones','Not in matrix'];
  const layout=baseLayout(220);layout.xaxis={...layout.xaxis,range:[0,100],ticksuffix:'%',dtick:50};
  Plotly.react('fate-chart',[{type:'bar',orientation:'h',x:values.map(v=>v*100),y:labels,marker:{color:['#cd9348','#9a81b1','#5b9eaa','#7f8c86','#dce3dc']},text:values.map(v=>percent(v,2)),textposition:'outside',cliponaxis:false,textfont:{size:11},customdata:values,hovertemplate:'%{y}: %{x:.4f}%<extra></extra>'}],layout,plotConfig);
  $('flush-card').hidden = !state.flush || !summary.flush.length;
  if (state.flush && summary.flush.length){const lossLayout=baseLayout(135,42);lossLayout.xaxis={...lossLayout.xaxis,range:[0,Math.max(manifest.scales.flush_loss_max, data.flushMaximum)*100],ticksuffix:'%',dtick:10};
    Plotly.react('flush-chart',[{type:'bar',orientation:'h',y:summary.flush.map(f=>f.id),x:summary.flush.map(f=>f.weight*100),marker:{color:['#637c71','#b0beb4']},text:summary.flush.map(f=>percent(f.weight)),textposition:'outside',cliponaxis:false,hovertemplate:'%{y}: %{x:.4f}% of source releases<extra></extra>'}],lossLayout,plotConfig);}
  const metric = sizeMetric() || sizeMetric(state.direction === 'incoming' ? 'incoming' : 'outgoing');
  const top = data.nodes.filter(n => !n.is_flush)
    .sort((a, b) => b[metric.attribute] - a[metric.attribute] || numericId(a.name) - numericId(b.name))
    .slice(0, 5);
  const rankLayout = baseLayout(220, 40);
  rankLayout.xaxis = {...rankLayout.xaxis, range: [0, metric.maximum],
    tickformat: metric.count ? 'd' : undefined};
  Plotly.react('rank-chart', [{type: 'bar', orientation: 'h',
    x: top.map(n => n[metric.attribute]), y: top.map(n => n.name),
    marker: {color: ['incoming', 'in-degree', 'authority'].includes(metric.id)
      ? colors.incoming : colors.outgoing},
    text: top.map(n => metricLabel(n[metric.attribute], metric)),
    textposition: 'outside', cliponaxis: false,
    hovertemplate: '%{y}<br>%{x:.6g}<extra></extra>'}], rankLayout, plotConfig);
  $('rank-title').textContent = metric.label;
  $('rank-note').textContent = 'Top five habitats. Click a bar to select a habitat.';
  const chart=$('rank-chart');if(chart.removeAllListeners)chart.removeAllListeners('plotly_click');chart.on('plotly_click',event=>selectNode(event.points[0].y));
}
function groupedBars(id, summaries, labels, valuesFor, maximum, height) {
  const traces = summaries.map((summary, index) => {
    const values = valuesFor(summary);
    return {
      type: 'bar', orientation: 'h', name: comparison[index].sheet,
      y: labels, x: values.map(value => value === null ? null : value * 100),
      marker: {color: worksheetColors[index]},
      text: values.map(value => value === null ? '' : percent(value)),
      textposition: 'outside', cliponaxis: false,
      hovertemplate: '%{y}: %{x:.4g}%<extra>%{fullData.name}</extra>',
    };
  });
  const layout = baseLayout(height, 122);
  layout.barmode = 'group';
  layout.margin.r = 44;
  layout.yaxis.categoryorder = 'array';
  layout.yaxis.categoryarray = labels;
  layout.xaxis = {...layout.xaxis, range: [0, maximum], ticksuffix: '%'};
  Plotly.react(id, traces, layout, plotConfig);
}

function renderComparison() {
  $('comparison-title').textContent = `Compare ${selectionName()}`;
  $('provenance').textContent = `Workbook ${data.filename}. ${comparison.map(tab => `${tab.sheet} (${tab.range})`).join(', ')}. Summaries use the complete matrix. Source fractions are averaged equally across selected release-set members.`;
  const summaries = panels.map(({card, context, tab}) => {
    const summary = selectionSummary(tab, state.selection);
    const {shown, qualifying, all} = connectionsFor(tab, state);
    card.querySelector('.link-count').textContent =
      `${shown.length} shown · ${qualifying.length} above cutoff · ${all.length} total matching`;
    const metrics = [
      ['Outgoing habitat', percent(summary.outgoing)],
      ['Incoming strength', summary.incoming.toPrecision(4)],
      ['Self-retention', percent(summary.self, 3)],
      ['Flush export', summary.flush.length ? percent(summary.loss) : 'Unavailable'],
    ];
    card.querySelector('.metric-grid').replaceChildren(...metrics.map(([label, value]) => {
      const tile = document.createElement('div');
      const name = document.createElement('span');
      const result = document.createElement('strong');
      name.textContent = label;
      result.textContent = value;
      tile.append(name, result);
      return tile;
    }));
    renderMap(context, tab);
    return summary;
  });
  $('comparison-key').replaceChildren(...comparison.map((tab, index) => {
    const entry = document.createElement('span');
    const swatch = document.createElement('i');
    swatch.style.backgroundColor = worksheetColors[index];
    entry.append(swatch, document.createTextNode(tab.sheet));
    return entry;
  }));
  const includeInternal = summaries[0].members.length > 1;
  const outcomes = ['Self-retention', ...(includeInternal ? ['Other set members'] : []),
    'Other habitat', 'Flush zones', 'Not in matrix'];
  groupedBars('compare-fate-chart', summaries, outcomes, summary =>
    [summary.self, ...(includeInternal ? [summary.internal] : []), summary.outside,
      summary.flush.length ? summary.loss : null, summary.residual], 100, 300);

  $('comparison-flush').hidden = !state.flush;
  if (!state.flush) return;
  const zones = ['Y39', 'Y40'];
  const missing = summaries.flatMap((summary, index) => zones
    .filter(id => !summary.flush.some(zone => zone.id === id))
    .map(id => `${comparison[index].sheet}: ${id}`));
  const maximum = 100 * Math.max(manifest.scales.flush_loss_max,
    ...comparison.map(tab => tab.flushMaximum));
  groupedBars('compare-flush-chart', summaries, zones, summary =>
    zones.map(id => summary.flush.find(zone => zone.id === id)?.weight ?? null), maximum, 210);
  $('compare-flush-note').textContent = missing.length ?
    `Unavailable in the matrix: ${missing.join('; ')}.` :
    'Y39 and Y40 are model loss zones. Values are percentages of source releases.';
}

function renderSingle(){
  const summary=selectionSummary(data,state.selection),connections=connectionsFor(data,state);
  $('scenario-label').textContent=data.sheet;
  $('map-title').textContent=selectionName();$('selection-title').textContent=selectionName();
  $('selection-members').textContent=summary.members.length===1?'Individual habitat polygon':`${summary.members.length} source habitats · ${summary.members.join(' + ')}`;
  $('metric-out').textContent=percent(summary.outgoing);$('metric-in').textContent=summary.incoming.toPrecision(4);$('metric-self').textContent=percent(summary.self,3);$('metric-flush').textContent=percent(summary.loss);
  $('group-note').textContent=summary.members.length>1?'Metrics average equally across member source polygons. Outgoing habitat strength includes exchange to other members. Incoming strength may include arrivals from other members.':'Metrics use the complete matrix. Incoming strength sums source-specific fractions and is not an arrival probability.';
  $('edge-status').textContent=`${connections.shown.length} shown / ${connections.qualifying.length} above ${percent(state.cutoff,2)} · ${connections.all.length} total matching`;
  $('empty-map').hidden=connections.shown.length>0;
  $('empty-map').textContent=connections.all.length?'No links pass this cutoff. Weaker connections still exist; lower the cutoff or inspect the table.':'There are no habitat links for this selection and direction.';
  $('provenance').textContent = `Workbook ${data.filename}, worksheet ${data.sheet}, range ${data.range}. Metrics calculated in this browser. Weights are source release fractions. Shoreline from Hudson Estuary Physical Habitat Units.`;
  renderMap(singleMap, data);
  renderTable(connections);
  renderCharts(summary);
}

function render() {
  const metric = sizeMetric();
  const definition = $(`metric-definition-${state.nodeSize}`).textContent;
  if ($('node-size-help').textContent !== definition) {
    $('node-size-help').textContent = definition;
  }
  $('map-scale').hidden = !metric;
  if (metric) {
    $('scale-title').textContent = metric.label;
    const relative = ['hub', 'authority'].includes(metric.id);
    $('scale-note').textContent = relative ? 'Highest score within each worksheet = 1' :
      metric.id === 'incoming' && metric.maximum > manifest.scales.node_strength_max ?
        `Scale maximum expanded to ${metric.maximum}${comparison.length ? " across these worksheets" : ""}` :
        `Scale maximum: ${metric.maximum}`;
    const values = [0.1, 0.5].map(fraction => metric.count
      ? Math.max(1, Math.round(fraction * metric.maximum)) : fraction * metric.maximum);
    const key = $('map-scale').querySelector('svg');
    key.setAttribute('aria-label', `${metric.label} area key`);
    key.querySelectorAll('circle').forEach((circle, index) => {
      circle.setAttribute('r', 22 * Math.sqrt(values[index] / metric.maximum));
      circle.style.fill = ['incoming', 'in-degree', 'authority'].includes(metric.id) ? '#78a6cf' : '#77b3a3';
    });
    key.querySelectorAll('text').forEach((label, index) => {
      label.textContent = metricLabel(values[index], metric);
    });
  }
  if (comparison.length) renderComparison();
  else renderSingle();
}

function selectNode(id){state.selection=`node:${id}`;$('selection').value=state.selection;allRows=false;render();}
function setCutoff(value){if(!Number.isFinite(value)||value<0||value>100)return;state.cutoff=value/100;$('cutoff').value=Math.min(value,5);$('cutoff-exact').value=value;$('cutoff-value').textContent=percent(state.cutoff,2);allRows=false;render();}
function download(text,filename,type='text/csv'){const url=URL.createObjectURL(new Blob([text],{type}));const link=document.createElement('a');link.href=url;link.download=filename;link.click();setTimeout(()=>URL.revokeObjectURL(url),1000);}
function bindControls(){
  $('workbook-file').addEventListener('change', chooseWorkbook);
  $('view-mode').addEventListener('change', () => {
    updateModeControls();
    if (loadedVersion === fileVersion) loadWorksheet();
  });
  for (const suffix of ['', '-2', '-3']) {
    $(`worksheet${suffix}`).addEventListener('change', () => {
      $(`matrix-range${suffix}`).value = '';
      updateModeControls();
    });
  }
  $('load-matrix').addEventListener('click', () => loadWorksheet({revealMap: true}));
  $('selection').addEventListener('change',()=>{state.selection=$('selection').value;allRows=false;render();});
  document.querySelectorAll('input[name=direction]').forEach(input=>input.addEventListener('change',()=>{state.direction=input.value;if(input.value!=='both' && ['incoming','outgoing'].includes(state.nodeSize)){state.nodeSize=input.value;$('node-size').value=state.nodeSize;}allRows=false;render();}));
  $('limit').addEventListener('change',()=>{state.limit=$('limit').value;render();});
  $('cutoff').addEventListener('input',()=>setCutoff(Number($('cutoff').value)));
  $('cutoff-exact').addEventListener('change',()=>{const value=Number($('cutoff-exact').value);if(!Number.isFinite(value)||value<0||value>100){$('cutoff-exact').setCustomValidity('Choose a percentage from 0 to 100.');$('cutoff-exact').reportValidity();return;}$('cutoff-exact').setCustomValidity('');setCutoff(value);});
  $('node-size').addEventListener('change',()=>{state.nodeSize=$('node-size').value;render();});
  for(const key of ['labels','retention','flush'])$(key).addEventListener('change',()=>{state[key]=$(key).checked;render();});
  $('fit-map').addEventListener('click', () => fitMap());
  $('fit-comparison').addEventListener('click', () => fitMap(panels[0].context.map));
  $('show-more').addEventListener('click',()=>{allRows=true;renderTable(connectionsFor(data,state));});
  $('download-links').addEventListener('click',()=>download(connectionCsv(connectionsFor(data,state).all),`hudson_${data.id}_${selectionName().replace(/\W+/g,'_')}_${state.direction}_habitat_links.csv`));
  $('download-matrix').addEventListener('click',()=>download(matrixCsv(data),`hudson_${data.id}_complete_matrix.csv`));
  $('reset').addEventListener('click', () => {
    Object.assign(state, defaults, {limit: comparison.length ? 'all' : defaults.limit});
    allRows = false;
    $('selection').value = state.selection;
    $('limit').value = state.limit;
    $('node-size').value = state.nodeSize;
    $('cutoff').value = '0.5';
    $('cutoff-exact').value = '0.5';
    $('cutoff-exact').setCustomValidity('');
    $('cutoff-value').textContent = '0.5%';
    document.querySelector('input[name=direction][value=outgoing]').checked = true;
    for (const key of ['labels', 'retention', 'flush']) $(key).checked = true;
    fitMap(panels[0]?.context.map);
    render();
  });
}
function showError(error){console.error(error);$('load-status').hidden=false;$('load-status').classList.add('error');$('load-status').textContent=`The viewer could not load: ${error.message}. Reload the page to try again.`;}
async function start(){
  manifest=await fetchJson('data/manifest.json');shoreline=await fetchJson(`data/${manifest.shoreline.file}`);
  setSizeOptions();
  singleMap = initializeMap($('map'));
  singleMap.map.on('zoomend', () => renderMap(singleMap, data));
  resizeObserver = new ResizeObserver(() => {
    for (const {map} of comparison.length ? panels.map(panel => panel.context) : [singleMap]) {
      map.invalidateSize({pan: false});
    }
    for (const id of ['fate-chart','flush-chart','rank-chart','compare-fate-chart','compare-flush-chart']) {
      if ($(id).data && !$(id).closest('[hidden]')) Plotly.Plots.resize(id);
    }
  });
  resizeObserver.observe($('map'));
  bindControls();
  $('load-status').hidden = true;
  $('workbook-file').disabled = false;
  if ($('workbook-file').files.length) await chooseWorkbook();
}
start().catch(showError);
