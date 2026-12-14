/* Control Tower · SAP OData browser connector
   OData V2/V4 read-only client. No local agent, executable or installation. */
(() => {
  'use strict';
  const $ = id => document.getElementById(id);
  const state = { root:'', sets:[] };
  const log = (message, type='info') => {
    const box=$('logs'); const line='['+new Date().toLocaleTimeString('es-PE')+'] '+message;
    box.textContent=(box.textContent ? box.textContent+'\n' : '')+line;
    box.scrollTop=box.scrollHeight;
    if(type==='error') $('notice').textContent=message;
  };
  const cleanRoot = value => value.trim().replace(/\/+$/,'');
  const xmlEscape = value => String(value ?? '').replace(/[<>&"']/g,c=>({'<':'&lt;','>':'&gt;','&':'&amp;','"':'&quot;',"'":'&apos;'}[c]));
  const safeSheetName = value => String(value).replace(/[\\/*?:[\]]/g,' ').slice(0,31) || 'Datos';
  const cell = value => {
    if(value===null || value===undefined) return '<Cell><Data ss:Type="String"></Data></Cell>';
    const type=typeof value==='number' && Number.isFinite(value) ? 'Number' : 'String';
    return '<Cell><Data ss:Type="'+type+'">'+xmlEscape(value)+'</Data></Cell>';
  };
  function downloadWorkbook(sheets, filename) {
    const body=sheets.map(s=>{
      const rows=[s.columns, ...s.rows.map(row=>s.columns.map(k=>row[k] ?? ''))];
      return '<Worksheet ss:Name="'+xmlEscape(safeSheetName(s.name))+'"><Table>'+
        rows.map(r=>'<Row>'+r.map(cell).join('')+'</Row>').join('')+
        '</Table></Worksheet>';
    }).join('');
    const xml='<?xml version="1.0"?><?mso-application progid="Excel.Sheet"?>'+
      '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">'+body+'</Workbook>';
    const blob=new Blob([xml],{type:'application/vnd.ms-excel;charset=utf-8'});
    const url=URL.createObjectURL(blob); const a=document.createElement('a');
    a.href=url; a.download=filename; a.click(); setTimeout(()=>URL.revokeObjectURL(url),1500);
  }
  async function request(url) {
    const response=await fetch(url,{method:'GET',credentials:'include',mode:'cors',headers:{'Accept':'application/json, application/xml;q=0.9, */*;q=0.8','X-Requested-With':'XMLHttpRequest'}});
    if(!response.ok) {
      const detail=(await response.text()).slice(0,500);
      throw new Error('SAP respondió HTTP '+response.status+'. '+detail);
    }
    return response;
  }
  function getEntitySets(xmlText) {
    const doc=new DOMParser().parseFromString(xmlText,'application/xml');
    if(doc.querySelector('parsererror')) throw new Error('SAP devolvió metadatos XML no válidos.');
    return [...doc.getElementsByTagName('*')]
      .filter(el=>el.localName==='EntitySet')
      .map(el=>el.getAttribute('Name')).filter(Boolean);
  }
  async function loadMetadata() {
    const root=cleanRoot($('serviceRoot').value);
    if(!/^https?:\/\//i.test(root)) throw new Error('Ingresa la URL completa del servicio OData, incluido https://.');
    state.root=root;
    log('Consultando metadatos SAP: '+root+'/$metadata');
    const response=await request(root+'/$metadata');
    const sets=getEntitySets(await response.text());
    if(!sets.length) throw new Error('La metadata respondió, pero no se encontraron EntitySet.');
    state.sets=sets;
    $('kpiEntities').textContent=String(sets.length);
    ['setTTII','setVL','setRECO'].forEach(id=>{
      const select=$(id); const previous=select.value;
      select.innerHTML='<option value="">Seleccionar entidad…</option>'+sets.map(s=>'<option value="'+xmlEscape(s)+'">'+xmlEscape(s)+'</option>').join('');
      if(sets.includes(previous)) select.value=previous;
    });
    localStorage.setItem('ct_odata_root',root);
    log('Metadata cargada. '+sets.length+' entidades disponibles.','success');
    $('connectionText').textContent='OData · metadata disponible';
    $('connection').className='connection ok';
    $('kpiAgent').textContent='OData disponible';
    $('setPanel').hidden=false;
    return sets;
  }
  async function readEntity(entitySet) {
    if(!entitySet) throw new Error('Selecciona una entidad SAP antes de ejecutar.');
    const base=state.root || cleanRoot($('serviceRoot').value);
    let next=base+'/'+encodeURIComponent(entitySet)+'?$format=json&$top=1000';
    const records=[]; let pages=0;
    while(next) {
      if(++pages>1000) throw new Error('Se detuvo la consulta por superar 1000 páginas.');
      const response=await request(next);
      const payload=await response.json();
      const data=payload?.d?.results ?? payload?.value ?? payload?.d ?? [];
      if(Array.isArray(data)) records.push(...data);
      else if(data && typeof data==='object') records.push(data);
      next=payload?.d?.__next ?? payload?.['@odata.nextLink'] ?? null;
      if(next && next.startsWith('/')) next=new URL(next,base).toString();
    }
    return records.map(item=>{
      const copy={...item}; delete copy.__metadata; delete copy.__deferred;
      return copy;
    });
  }
  function field(row,name) { return row?.[name] ?? ''; }
  function norm(value) { let s=String(value??'').trim(); if(s.endsWith('.0')) s=s.slice(0,-2); return s; }
  function num(value) { const n=Number(String(value??'0').replace(',','.')); return Number.isFinite(n)?n:0; }
  function classifyTTNN(vl,reco) {
    const requiredVL=['Documento compras','Peso total','Centro','Destinatario mcía.'];
    const requiredRECO=['Pedido'];
    const missingVL=requiredVL.filter(k=>!Object.keys(vl[0]||{}).includes(k));
    const missingRECO=requiredRECO.filter(k=>!Object.keys(reco[0]||{}).includes(k));
    if(missingVL.length||missingRECO.length) throw new Error('No coinciden los nombres de campos configurados. Faltan: '+[...missingVL,...missingRECO].join(', '));
    const pedidos=new Set(reco.map(r=>norm(r.Pedido)).filter(Boolean).filter(p=>!/^Detalle Ruta/i.test(p)));
    const groups=new Map();
    const enriched=vl.map(row=>{
      const centro=String(row.Centro??'').trim(), destino=String(row['Destinatario mcía.']??'').trim();
      const peso=num(row['Peso total'])/1000;
      const key=centro+'\u0000'+destino;
      if(!groups.has(key)) groups.set(key,{centro,destino,total:0,matched:0,rows:[]});
      const g=groups.get(key); g.total+=peso; if(pedidos.has(norm(row['Documento compras']))) g.matched+=peso;
      g.rows.push({row,peso}); return row;
    });
    const summary=[];
    for(const g of groups.values()) {
      const coverage=g.total>0?g.matched/g.total:0;
      const special=['1053','1054','1010'].includes(g.centro)||['1053','1054','1010'].includes(g.destino);
      let reason;
      if(special && coverage>=0.95 && g.matched>6) reason='Falta de Unidad';
      else if(g.total<15) reason='Por consolidación';
      else if(g.matched>15) reason='Falta de Unidad';
      else reason='No prioritario';
      for(const item of g.rows) item.row.Motivo=reason;
      summary.push({'Centro':g.centro,'Destinatario mcía.':g.destino,'Peso pendiente TN':Number(g.total.toFixed(2)),'Peso contemplado RECO TN':Number(g.matched.toFixed(2)),'Cobertura RECO (%)':Number((coverage*100).toFixed(2)),'Motivo':reason});
    }
    const columns=[...new Set(vl.flatMap(r=>Object.keys(r)))];
    if(!columns.includes('Motivo')) columns.push('Motivo');
    const routeRows=summary.map(r=>({'Centro → Destino':r.Centro+' → '+r['Destinatario mcía.'],'Motivo':r.Motivo,'Peso TN':r['Peso pendiente TN']}));
    return {sheets:[
      {name:'VL06F Clasificado',columns,rows:vl},
      {name:'Resumen',columns:Object.keys(summary[0]||{'Centro':'','Destinatario mcía.':'','Peso pendiente TN':'','Peso contemplado RECO TN':'','Cobertura RECO (%)':'','Motivo':''}),rows:summary},
      {name:'Cuadro General',columns:['Centro → Destino','Motivo','Peso TN'],rows:routeRows}
    ],summary};
  }
  async function runTTII() {
    const btn=$('runTTII'); btn.disabled=true;
    try {
      const rows=await readEntity($('setTTII').value);
      if(!rows.length) throw new Error('La entidad TTII no devolvió registros.');
      const columns=[...new Set(rows.flatMap(r=>Object.keys(r)))];
      downloadWorkbook([{name:'Datos TTII',columns,rows}], 'Reporte_TTII_'+new Date().toISOString().replace(/[-:TZ.]/g,'').slice(0,14)+'.xls');
      log('TTII: '+rows.length+' registros exportados. La salida contiene los datos entregados por el servicio OData; no aplica todavía transformaciones específicas del reporte original.');
      $('kpiRows').textContent=rows.length.toLocaleString('es-PE');
    } catch(e) { log('TTII: '+e.message,'error'); $('notice').hidden=false; $('notice').textContent=e.message; }
    finally { btn.disabled=false; }
  }
  async function runTTNN() {
    const btn=$('runTTNN'); btn.disabled=true;
    try {
      log('TTNN: consultando entidad de entregas (VL06F)…');
      let vl=await readEntity($('setVL').value);
      log('TTNN: '+vl.length+' filas VL06F. Consultando entidad RECO…');
      let reco=await readEntity($('setRECO').value);
      log('TTNN: '+reco.length+' filas RECO. Aplicando mapeo de propiedades y clasificación…');
      const mapping={doc:$('fieldDoc').value.trim(),weight:$('fieldWeight').value.trim(),center:$('fieldCenter').value.trim(),dest:$('fieldDest').value.trim(),pedido:$('fieldPedido').value.trim()};
      const missing=[mapping.doc,mapping.weight,mapping.center,mapping.dest,mapping.pedido].filter(x=>!x);
      if(missing.length) throw new Error('Completa todos los nombres de propiedades para TTNN.');
      vl=vl.map(r=>({...r,'Documento compras':r[mapping.doc],'Peso total':r[mapping.weight],'Centro':r[mapping.center],'Destinatario mcía.':r[mapping.dest]}));
      reco=reco.map(r=>({...r,'Pedido':r[mapping.pedido]}));
      const result=classifyTTNN(vl,reco);
      downloadWorkbook(result.sheets,'Reporte_Entregas_Clasificado_'+new Date().toISOString().replace(/[-:TZ.]/g,'').slice(0,14)+'.xls');
      log('TTNN: reporte generado. '+vl.length+' filas VL06F, '+reco.length+' filas RECO y '+result.summary.length+' rutas.');
      $('kpiRows').textContent=vl.length.toLocaleString('es-PE');
    } catch(e) { log('TTNN: '+e.message,'error'); $('notice').hidden=false; $('notice').textContent=e.message; }
    finally { btn.disabled=false; }
  }
  function init() {
    $('serviceRoot').value=localStorage.getItem('ct_odata_root')||'';
    $('connect').addEventListener('click',async()=>{
      $('connect').disabled=true;
      try { await loadMetadata(); } catch(e) { $('connection').className='connection bad'; $('connectionText').textContent='No se pudo conectar'; $('kpiAgent').textContent='Sin conexión'; log(e.message,'error'); $('notice').hidden=false; $('notice').textContent='No se pudo consultar SAP OData: '+e.message; }
      finally { $('connect').disabled=false; }
    });
    $('runTTII').addEventListener('click',runTTII);
    $('runTTNN').addEventListener('click',runTTNN);
    $('clearLogs').addEventListener('click',()=>{$('logs').textContent='';});
  }
  document.addEventListener('DOMContentLoaded',init);
})();