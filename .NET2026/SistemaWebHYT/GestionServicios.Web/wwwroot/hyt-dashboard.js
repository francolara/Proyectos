// Firma: FRANCO LARA - 10/12/2026 | Tendencia con degradados, guía y recuadro flotante al pasar el mouse, período actual resaltado y totales por serie; agrupación segmentada; barras con esquinas superiores redondeadas y vista horizontal en celular; dona con detalle central y leyenda enlazada; minigráficos con punto final; puntos en cero visibles solo al inspeccionar.
// Firma: FRANCO LARA - 02/12/2026 | Presenta los estados comerciales en las gráficas del panel.
// Firma: FRANCO LARA - 11/11/2026 | Estilo de gestión con área de tendencia, colores por serie y barras animadas con escala común y selector de cobertura documental, minigráficos por período y entrada de la distribución de facturación.
// Firma: FRANCO LARA - 06/11/2026 | Nombres comerciales de estados del presupuesto/OC y navegación por fuente independiente. Curvas con nombres legibles Confirmación del cliente y Facturado sobre registros vigentes.
// Firma: FRANCO LARA - 03/11/2026 | Gráficos SVG HYT con curvas sin sobrepasar valores, detalle por teclado y agrupación acotada.
// Firma: FRANCO LARA - 05/11/2026 | Agrupación día/semana/mes, eventos diferenciados y navegación por intervalo con espera compartida y gráficos legibles en ambos temas.
(()=>{
const source=document.querySelector('#hyt-dashboard-data');if(!source)return;
const model=JSON.parse(source.textContent),data=model.data,ns='http://www.w3.org/2000/svg';
const stateLabel=state=>({BORRADOR:'Registrado',ENVIADO:'Enviada',APROBADO:'Aceptada',LISTA_FACTURAR:'Lista para Facturar',FACTURADA:'Facturada',CANCELADO:'No Ganada',REGISTRADA:'Registrado',EJECUTADO:'Ejecutado',CONFIRMADO:'Confirmado',FACTURADO:'Facturado',CANCELADA:'Cancelada'}[state]??state);
const seriesColors = {
    Presupuestos: 'var(--hyt-dashboard-blue)',
    Ordenes: 'var(--hyt-dashboard-indigo)',
    Confirmaciones: 'var(--hyt-dashboard-amber)',
    Marcados: 'var(--hyt-dashboard-green)'
};
const stateColors = {
    BORRADOR: 'var(--hyt-dashboard-blue)', ENVIADO: 'var(--hyt-dashboard-indigo)',
    OBSERVADO: 'var(--hyt-dashboard-amber)', APROBADO: 'var(--hyt-dashboard-green)',
    RECHAZADO: 'var(--hyt-link)', CANCELADO: 'var(--hyt-chart-muted)',
    REGISTRADA: 'var(--hyt-dashboard-blue)', EJECUTADO: 'var(--hyt-dashboard-indigo)', CONFIRMADO: 'var(--hyt-dashboard-amber)',
    FACTURADO: 'var(--hyt-dashboard-green)', CANCELADA: 'var(--hyt-chart-muted)'
};
const value=n=>Number.isFinite(Number(n))?Math.max(0,Number(n)):0;
const number=n=>Number(n).toLocaleString('es-PE');
function node(tag,attrs={},text){const element=document.createElementNS(ns,tag);for(const [key,val] of Object.entries(attrs))element.setAttribute(key,String(val));if(text!==undefined)element.textContent=text;return element;}
function title(element,text){element.append(node('title',{},text));return element;}
function gradient(id,color,opacity){
    const element=node('linearGradient',{id,x1:0,y1:0,x2:0,y2:1});
    const top=node('stop',{offset:'0%'}),bottom=node('stop',{offset:'100%'});
    top.style.stopColor=color;top.style.stopOpacity=String(opacity);
    bottom.style.stopColor=color;bottom.style.stopOpacity='0';
    element.append(top,bottom);
    return element;
}
const day=iso=>Date.parse(iso+'T00:00:00Z'),date=ms=>new Intl.DateTimeFormat('es-PE',{day:'2-digit',month:'2-digit',year:'numeric',timeZone:'UTC'}).format(ms);
const shortDate=ms=>new Intl.DateTimeFormat('es-PE',{day:'numeric',month:'short',timeZone:'UTC'}).format(ms).replace('.','');
const todayMs=day(new Intl.DateTimeFormat('en-CA',{timeZone:'America/Lima'}).format(new Date()));
const from=day(model.from),until=day(model.to),days=Math.round((until-from)/86400000)+1;
const series=['Presupuestos','Ordenes','Confirmaciones','Marcados'],seriesLabels={Presupuestos:'Presupuestos',Ordenes:'OC del cliente',Confirmaciones:'Confirmación del cliente',Marcados:'Facturado'};
const groupControl=document.querySelector('[data-chart-group]');
let buckets=[],step=1,grouping='day';
function regroup(){
 grouping=groupControl?.querySelector('input:checked')?.value||'day';buckets=[];
 if(grouping==='month'){
  const start=new Date(from),end=new Date(until),firstMonth=start.getUTCFullYear()*12+start.getUTCMonth(),lastMonth=end.getUTCFullYear()*12+end.getUTCMonth(),stride=Math.max(1,Math.ceil((lastMonth-firstMonth+1)/90));
  for(let month=firstMonth;month<=lastMonth;month+=stride){const startDate=new Date(0),endDate=new Date(0);startDate.setUTCFullYear(Math.floor(month/12),month%12,1);endDate.setUTCFullYear(Math.floor((month+stride)/12),(month+stride)%12,1);buckets.push({date:Math.max(from,startDate.getTime()),end:Math.min(until,endDate.getTime()-86400000),Presupuestos:0,Ordenes:0,Confirmaciones:0,Marcados:0});}step=0;
 }else{
  const unit=grouping==='week'?7:1;step=Math.max(unit,Math.ceil(days/90/unit)*unit);
  buckets=Array.from({length:Math.ceil(days/step)},(_,index)=>({date:from+index*step*86400000,end:Math.min(until,from+((index+1)*step-1)*86400000),Presupuestos:0,Ordenes:0,Confirmaciones:0,Marcados:0}));
 }
 for(const record of data.Movimientos){const time=day(record.Fecha),bucket=buckets.find(item=>time>=item.date&&time<=item.end);if(bucket)for(const key of series)bucket[key]+=value(record[key]);}
}
regroup();
for(const total of document.querySelectorAll('[data-series-total]')){
    const key=total.dataset.seriesTotal;
    total.textContent=number(buckets.reduce((sum,bucket)=>sum+bucket[key],0));
}
for (const sparkline of document.querySelectorAll('[data-sparkline]')) {
    const key = sparkline.dataset.sparkline;
    const samples = buckets.map(bucket => bucket[key]);
    const maximum = Math.max(0, ...samples);
    if (maximum === 0 || samples.length < 2) continue;

    const points = samples.map((count, index) => [
        2 + index * 106 / (samples.length - 1),
        34 - count * 28 / maximum
    ]);
    const line = points.map(point => point.join(' ')).join(' L ');
    const area = 'M ' + line + ' L 108 35 L 2 35 Z';
    const id = 'hyt-spark-' + key;
    const defs = node('defs');
    defs.append(gradient(id, seriesColors[key], .32));
    const last = points.at(-1);
    sparkline.append(defs, node('path', { d: area, fill: `url(#${id})` }),
        node('path', { d: 'M ' + line, fill: 'none', stroke: seriesColors[key], 'stroke-width': 1.75, 'stroke-linejoin': 'round', 'stroke-linecap': 'round' }),
        node('circle', { cx: last[0], cy: last[1], r: 2.75, fill: seriesColors[key], stroke: 'var(--hyt-surface)', 'stroke-width': 1.5 }));
    sparkline.removeAttribute('hidden');
}
// Firma: FRANCO LARA - 17/11/2026 | Pestañas con teclado y detalle del gráfico por rango o punto.
const coveragePanel = document.querySelector('[data-budget-coverage]');
const coverageTabs = [...(coveragePanel?.querySelectorAll('[data-coverage-select]') ?? [])];
function selectCoverage(tab) {
    coverageTabs.forEach(control => {
        const active = control === tab;
        control.setAttribute('aria-selected', String(active));
        control.tabIndex = active ? 0 : -1;
    });
    coveragePanel.querySelectorAll('[data-coverage-view]').forEach(view => {
        view.hidden = view.dataset.coverageView !== tab.dataset.coverageSelect;
    });
}
coverageTabs.forEach((tab, index) => {
    tab.addEventListener('click', () => selectCoverage(tab));
    tab.addEventListener('keydown', event => {
        const length = coverageTabs.length;
        const targets = { ArrowLeft: (index + length - 1) % length, ArrowRight: (index + 1) % length, Home: 0, End: length - 1 };
        if (!Object.hasOwn(targets, event.key)) return;
        event.preventDefault();
        const next = coverageTabs[targets[event.key]];
        selectCoverage(next);
        next.focus();
    });
});

const trend=document.querySelector('[data-chart=trend]'),readout=document.querySelector('[data-chart-readout]'),note=document.querySelector('[data-chart-note]');
const trendLink = document.querySelector('[data-chart-link]');
const tooltip = document.createElement('div');
tooltip.className = 'hyt-chart-tooltip';
tooltip.hidden = true;
tooltip.setAttribute('aria-hidden', 'true');
trend?.parentElement?.append(tooltip);
let firstTrendRender = true;
const labelFor=bucket=>date(bucket.date)+(bucket.end>bucket.date?' – '+date(bucket.end):'');
function showCounts(label, keys, count) {
    readout.textContent = keys.length ? label + ' · ' + keys.map(key =>
        seriesLabels[key] + ': ' + count(key).toLocaleString('es-PE')).join(' · ') : '';
}
function selectInterval(bucket, key) {
    if (key !== 'Presupuestos' && key !== 'Ordenes') return;
    const params = new URLSearchParams({
        from: new Date(bucket.date).toISOString().slice(0, 10),
        to: new Date(bucket.end).toISOString().slice(0, 10)
    });
    if (model.client) params.set('client', model.client);
    if (model.store) params.set('store', model.store);
    const route = key === 'Presupuestos' ? '/Presupuestos' : '/Seguimiento/oc-cliente';
    trendLink.href = route + '?' + params;
    trendLink.textContent = 'Abrir ' + seriesLabels[key] + ' del intervalo';
    trendLink.hidden = false;
}
function renderTrend(){
if (!trend) return;
trendLink.hidden = true;
tooltip.hidden = true;
trend.replaceChildren();
const keys=[...document.querySelectorAll('[data-chart-series]:checked')].map(input=>input.dataset.chartSeries);
showCounts('Total del rango', keys, key => buckets.reduce((total, bucket) => total + bucket[key], 0));
const hasRecords=buckets.some(bucket=>keys.some(key=>bucket[key]>0));
trend.style.display=keys.length&&hasRecords?'':'none';
note.textContent=!keys.length?'Selecciona una serie para consultar los registros.':!hasRecords?'No hay registros de las series seleccionadas en este período.':grouping==='month'?'Intervalos por mes, hasta 90 grupos; detalle exacto al seleccionar.':step>1?`Cada punto reúne ${step} días desde el inicio del período; hasta 90 intervalos.`:'Cada punto representa un día, incluidos los días sin registros.';
if(!keys.length||!hasRecords)return;
const maximum=Math.max(4,Math.ceil(Math.max(0,...buckets.flatMap(bucket=>keys.map(key=>bucket[key])))/4)*4),left=52,right=740,top=22,bottom=220;
const x=index=>buckets.length===1?(left+right)/2:left+index*(right-left)/(buckets.length-1),y=count=>bottom-count/maximum*(bottom-top);
const defs = node('defs');
keys.forEach((key, index) => defs.append(gradient('hyt-trend-' + key, seriesColors[key], index === 0 ? .3 : .12)));
trend.append(defs);
const current = buckets.findIndex(bucket => todayMs >= bucket.date && todayMs <= bucket.end);
if (current >= 0 && buckets.length > 1) {
    const half = (right - left) / (buckets.length - 1) / 2;
    const start = Math.max(left, x(current) - half), end = Math.min(right, x(current) + half);
    trend.append(node('rect', { x: start, y: top - 10, width: Math.max(2, end - start), height: bottom - top + 10, class: 'hyt-chart-now' }),
        node('text', { x: (start + end) / 2, y: top - 14, 'text-anchor': end >= right - 4 ? 'end' : 'middle', class: 'hyt-chart-now-label' }, 'Actual'));
}
for(let tick=0;tick<=4;tick++){const count=maximum*tick/4,position=y(count);trend.append(node('line',{x1:left,x2:right,y1:position,y2:position,class:tick===0?'hyt-chart-axis':'hyt-chart-grid'}));if(tick>0)trend.append(node('text',{x:42,y:position+4,'text-anchor':'end'},number(Math.ceil(count))));}
const plot = node('g', { class: firstTrendRender ? 'hyt-chart-reveal' : '' });
firstTrendRender = false;
trend.append(plot);
const paths = keys.map(key => {
    const points=buckets.map((bucket,index)=>[x(index),y(bucket[key])]);let path=`M ${points[0][0]} ${points[0][1]}`;
    for(let index=1;index<points.length;index++){const previous=points[index-1],next=points[index],middle=(previous[0]+next[0])/2;path+=` C ${middle} ${previous[1]},${middle} ${next[1]},${next[0]} ${next[1]}`;}
    return { key, points, path };
});
for (const { key, points, path } of paths) {
    if (points.length > 1) {
        plot.append(node('path', {
            d: path + ' L ' + points.at(-1)[0] + ' ' + bottom + ' L ' + points[0][0] + ' ' + bottom + ' Z',
            fill: `url(#hyt-trend-${key})`, 'pointer-events': 'none'
        }));
    }
}
for (const { key, path } of paths) {
    plot.append(node('path',{d:path,fill:'none',stroke:seriesColors[key],'stroke-width':2.5,'stroke-linecap':'round','stroke-linejoin':'round','stroke-dasharray':key==='Confirmaciones'?'8 5':key==='Marcados'?'3 5':'none'}));
}
const guide = node('line', { x1: 0, x2: 0, y1: top - 6, y2: bottom, class: 'hyt-chart-guide', visibility: 'hidden' });
trend.append(guide);
const overlay = node('rect', { x: left - 12, y: top - 10, width: right - left + 24, height: bottom - top + 10, class: 'hyt-chart-overlay' });
trend.append(overlay);
const dots = [];
const dense = buckets.length > 45;
let active = -1;
function hide() {
    active = -1;
    guide.setAttribute('visibility', 'hidden');
    tooltip.hidden = true;
    dots.forEach(dot => dot.classList.remove('is-active'));
}
function inspect(index) {
    if (index === active) return;
    active = index;
    const bucket = buckets[index];
    guide.setAttribute('x1', x(index));
    guide.setAttribute('x2', x(index));
    guide.setAttribute('visibility', 'visible');
    dots.forEach(dot => dot.classList.toggle('is-active', Number(dot.dataset.index) === index));
    showCounts(labelFor(bucket), keys, key => bucket[key]);
    const heading = document.createElement('strong');
    heading.textContent = labelFor(bucket);
    const list = document.createElement('ul');
    for (const key of keys) {
        const item = document.createElement('li'), swatch = document.createElement('span'), name = document.createElement('span'), count = document.createElement('b');
        swatch.className = 'hyt-chart-swatch';
        swatch.style.backgroundColor = seriesColors[key];
        name.textContent = seriesLabels[key];
        count.textContent = number(bucket[key]);
        item.append(swatch, name, count);
        list.append(item);
    }
    tooltip.replaceChildren(heading, list);
    tooltip.hidden = false;
    const box = trend.getBoundingClientRect(), frame = trend.parentElement.getBoundingClientRect();
    const scale = box.width / 760, position = box.left - frame.left + x(index) * scale;
    tooltip.style.left = position + 'px';
    tooltip.style.top = (box.top - frame.top + top * scale) + 'px';
    tooltip.classList.toggle('is-flipped', position > frame.width * .62);
}
function nearest(event) {
    const point = new DOMPoint(event.clientX, event.clientY).matrixTransform(trend.getScreenCTM().inverse());
    if (buckets.length === 1) return 0;
    return Math.min(buckets.length - 1, Math.max(0, Math.round((point.x - left) / (right - left) * (buckets.length - 1))));
}
overlay.addEventListener('pointermove', event => inspect(nearest(event)));
overlay.addEventListener('pointerleave', hide);
overlay.addEventListener('click', event => {
    const index = nearest(event);
    inspect(index);
    selectInterval(buckets[index], keys.find(key => key === 'Presupuestos' || key === 'Ordenes'));
});
for (const key of keys) {
buckets.forEach((bucket, index) => {
    const text = labelFor(bucket) + ' · ' + seriesLabels[key] + ': ' + bucket[key];
    const circle = title(node('circle', {
        cx: x(index), cy: y(bucket[key]), r: dense ? 2.5 : 3.5, fill: seriesColors[key], class: 'hyt-chart-dot' + (dense ? ' is-dense' : '') + (bucket[key] === 0 ? ' is-zero' : ''),
        'data-index': index, tabindex: 0, role: 'img', 'aria-label': text
    }), text);
    circle.addEventListener('focus', () => inspect(index));
    circle.addEventListener('blur', hide);
    circle.addEventListener('pointerenter', () => inspect(index));
    circle.addEventListener('pointerleave', hide);
    const select = () => {
        inspect(index);
        trendLink.hidden = true;
        selectInterval(bucket, key);
    };
    circle.addEventListener('click', select);
    circle.addEventListener('keydown', event => {
        if (event.key !== 'Enter' && event.key !== ' ') return;
        event.preventDefault();
        select();
    });
    dots.push(circle);
    trend.append(circle);
});
}
const middle = buckets[Math.floor((buckets.length - 1) / 2)];
trend.append(node('text',{x:left,y:250},shortDate(from)),node('text',{x:right,y:250,'text-anchor':'end'},shortDate(until)));
if (buckets.length > 4) trend.append(node('text', { x: (left + right) / 2, y: 250, 'text-anchor': 'middle' }, shortDate(middle.date)));
}
groupControl?.addEventListener('change', () => {
    regroup();
    renderTrend();
});
document.querySelectorAll('[data-chart-series]').forEach(input => input.addEventListener('change', renderTrend));
renderTrend();

const narrow = matchMedia('(max-width: 650px)');
const columnPath = (x, y, width, height, radius) => {
    const r = Math.min(radius, width / 2, height);
    return `M ${x} ${y + height} V ${y + r} Q ${x} ${y} ${x + r} ${y} H ${x + width - r} Q ${x + width} ${y} ${x + width} ${y + r} V ${y + height} Z`;
};
const rowPath = (x, y, width, height, radius) => {
    const r = Math.min(radius, height / 2, width);
    return `M ${x} ${y} H ${x + width - r} Q ${x + width} ${y} ${x + width} ${y + r} V ${y + height - r} Q ${x + width} ${y + height} ${x + width - r} ${y + height} H ${x} Z`;
};
function openState(isBudget, row) {
    const url = new URL(isBudget ? '/Presupuestos' : '/Seguimiento/oc-cliente', location.origin);
    url.searchParams.set('from', model.from);
    url.searchParams.set('to', model.to);
    url.searchParams.set('state', row.Estado);
    if (model.client) url.searchParams.set('client', model.client);
    if (model.store) url.searchParams.set('store', model.store);
    globalThis.hytLoading?.navigation();
    location.assign(url.pathname + url.search);
}
function stateBar(isBudget, row, attrs, text) {
    const bar = title(node('path', { ...attrs, fill: stateColors[row.Estado] ?? 'var(--hyt-chart-muted)', tabindex: 0, role: 'link', 'aria-label': text + ' · Abrir listado' }), text);
    bar.addEventListener('click', () => openState(isBudget, row));
    bar.addEventListener('keydown', event => {
        if (event.key === 'Enter' || event.key === ' ') {
            event.preventDefault();
            openState(isBudget, row);
        }
    });
    return bar;
}
function renderStates(states, rows, isBudget) {
    states.replaceChildren();
    const maximum = Math.max(4, Math.ceil(Math.max(0, ...rows.map(row => value(row.Cantidad))) / 4) * 4);
    states.classList.toggle('is-horizontal', narrow.matches);
    if (narrow.matches) {
        const rowHeight = 64, labelWidth = 300, barMax = 360;
        states.setAttribute('viewBox', `0 0 760 ${rows.length * rowHeight + 8}`);
        rows.forEach((row, index) => {
            const label = stateLabel(row.Estado), text = label + ': ' + row.Cantidad, center = index * rowHeight + rowHeight / 2;
            const width = value(row.Cantidad) / maximum * barMax;
            states.append(node('rect', { x: labelWidth, y: center - 14, width: barMax, height: 28, rx: 14, class: 'hyt-chart-track' }));
            states.append(stateBar(isBudget, row, { d: rowPath(labelWidth, center - 14, Math.max(width, 3), 28, 14), class: 'hyt-chart-bar-h' }, text));
            states.append(title(node('text', { x: 0, y: center + 8 }, label), label));
            states.append(node('text', { x: labelWidth + barMax + 16, y: center + 8, class: 'hyt-chart-value' }, number(value(row.Cantidad))));
        });
        return;
    }
    states.setAttribute('viewBox', '0 0 760 300');
    const left = 54, width = 690, bottom = 220, plotHeight = 184;
    for (let tick = 0; tick <= 4; tick++) {
        const position = bottom - tick * plotHeight / 4;
        states.append(node('line', { x1: left, x2: 744, y1: position, y2: position, class: tick === 0 ? 'hyt-chart-axis' : 'hyt-chart-grid' }),
            node('text', { x: left - 8, y: position + 4, 'text-anchor': 'end' }, number(maximum * tick / 4)));
    }
    rows.forEach((row, index) => {
        const slot = width / rows.length, barWidth = Math.min(slot * .6, 72), x = left + slot * index + (slot - barWidth) / 2;
        const height = value(row.Cantidad) / maximum * plotHeight, label = stateLabel(row.Estado), text = label + ': ' + row.Cantidad;
        states.append(stateBar(isBudget, row, { d: columnPath(x, bottom - height, barWidth, height, 8), class: 'hyt-chart-bar' }, text));
        states.append(node('text', { x: x + barWidth / 2, y: bottom - height - 10, 'text-anchor': 'middle', class: 'hyt-chart-value' }, number(value(row.Cantidad))));
        states.append(title(node('text', { x: x + barWidth / 2, y: 244, 'text-anchor': 'middle' }, label), label));
    });
}
const stateCharts = [];
for (const states of document.querySelectorAll('[data-state-source]')) {
    const isBudget = states.dataset.stateSource === 'PRESUPUESTO', rows = isBudget ? data.EstadosPresupuesto : data.EstadosOC;
    states.replaceChildren();
    if (!rows.length) {
        states.style.display = 'none';
        const empty = document.createElement('p');
        empty.textContent = 'Sin documentos para distribuir por estado.';
        states.after(empty);
        continue;
    }
    renderStates(states, rows, isBudget);
    stateCharts.push(() => renderStates(states, rows, isBudget));
    const legend = document.createElement('ul');
    legend.className = 'hyt-states-legend';
    for (const row of rows) {
        const item = document.createElement('li'), swatch = document.createElement('span');
        swatch.className = 'hyt-chart-swatch';
        swatch.style.backgroundColor = stateColors[row.Estado] ?? 'var(--hyt-chart-muted)';
        item.append(swatch, document.createTextNode(stateLabel(row.Estado) + ' · ' + number(value(row.Cantidad))));
        legend.append(item);
    }
    states.after(legend);
}
narrow.addEventListener('change', () => stateCharts.forEach(render => render()));

const donut=document.querySelector('[data-chart=donut]'),legend=document.querySelector('[data-donut-legend]');
if(donut){
const categories=[{label:'Sin confirmar',count:value(data.SinConfirmar),color:'var(--hyt-dashboard-amber)'},{label:'Confirmadas sin marcar',count:value(data.ConfirmadasSinMarcar),color:'var(--hyt-dashboard-blue)'},{label:'Facturadas',count:value(data.Facturadas),color:'var(--hyt-dashboard-green)'}],total=categories.reduce((sum,item)=>sum+item.count,0),circumference=2*Math.PI*84;let offset=0;
donut.append(node('circle',{cx:180,cy:125,r:84,fill:'none',stroke:'var(--hyt-border)','stroke-width':28}));
const segments = node('g', { class: 'hyt-dashboard-donut-segments' });
donut.append(segments);
const centerValue = node('text', { x: 180, y: 128, 'text-anchor': 'middle', class: 'hyt-donut-value' });
const centerLabel = node('text', { x: 180, y: 152, 'text-anchor': 'middle' });
const centerShare = node('text', { x: 180, y: 172, 'text-anchor': 'middle', class: 'hyt-donut-share' });
const percent = count => total ? Math.round(count / total * 100) + ' %' : '';
const billed = categories[2].count;
function resetCenter() {
    centerValue.textContent = number(total);
    centerLabel.textContent = total ? 'OC activas' : 'Sin OC activas';
    centerShare.textContent = total ? percent(billed) + ' facturadas' : '';
    segments.querySelectorAll('[data-segment]').forEach(segment => segment.classList.remove('is-active'));
    legend?.querySelectorAll('li').forEach(line => line.classList.remove('is-active'));
}
const pairs = [];
for(const item of categories){
    let segment = null;
    if(total&&item.count){
        const fraction=item.count/total,text=item.label+': '+item.count+' ('+(fraction*100).toFixed(2)+' %)',a=offset/circumference*Math.PI*2-Math.PI/2,b=a+fraction*Math.PI*2;
        const point=(radius,angle)=>`${180+radius*Math.cos(angle)} ${125+radius*Math.sin(angle)}`;
        if(item.count===total)segment=node('circle',{cx:180,cy:125,r:84,fill:'none',stroke:item.color,'stroke-width':28});
        else segment=node('path',{d:`M ${point(98,a)} A 98 98 0 ${fraction>.5?1:0} 1 ${point(98,b)} L ${point(70,b)} A 70 70 0 ${fraction>.5?1:0} 0 ${point(70,a)} Z`,fill:item.color});
        segment.setAttribute('tabindex','0');segment.setAttribute('role','img');segment.setAttribute('aria-label',text);segment.setAttribute('data-segment','');segments.append(title(segment,text));offset+=fraction*circumference;
    }
    const line=document.createElement('li'),swatch=document.createElement('span');swatch.className='hyt-chart-swatch';swatch.style.backgroundColor=item.color;line.append(swatch,document.createTextNode(item.label+' · '+number(item.count)+(total?' · '+percent(item.count):'')));legend?.append(line);
    pairs.push({ item, segment, line });
}
for (const { item, segment, line } of pairs) {
    if (!segment) continue;
    const highlight = () => {
        resetCenter();
        segment.classList.add('is-active');
        line.classList.add('is-active');
        centerValue.textContent = number(item.count);
        centerLabel.textContent = item.label;
        centerShare.textContent = percent(item.count) + ' del total';
    };
    for (const target of [segment, line]) {
        target.addEventListener('pointerenter', highlight);
        target.addEventListener('pointerleave', resetCenter);
    }
    segment.addEventListener('focus', highlight);
    segment.addEventListener('blur', resetCenter);
}
donut.append(centerValue, centerLabel, centerShare);
resetCenter();
}
})();
