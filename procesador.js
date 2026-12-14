(() => {
  const $ = id => document.getElementById(id);
  const log = (msg, type="info") => {
    const box=$("logs");
    if(box){ box.textContent += "\n["+new Date().toLocaleTimeString("es-PE")+"] "+msg; box.scrollTop=box.scrollHeight; }
  };
  const clean = v => v == null ? "" : String(v).trim();
  const normDoc = v => clean(v).replace(/\.0$/,"");
  const number = v => {
    if(typeof v==="number") return Number.isFinite(v)?v:0;
    let s=clean(v).replace(/\s/g,"");
    if(!s) return 0;
    if(s.includes(",") && s.includes(".")){
      if(s.lastIndexOf(",")>s.lastIndexOf(".")) s=s.replace(/\./g,"").replace(",",".");
      else s=s.replace(/,/g,"");
    } else if(s.includes(",")) s=s.replace(",",".");
    const n=Number(s); return Number.isFinite(n)?n:0;
  };
  const readExcel = async file => {
    if(!file) throw new Error("Selecciona el archivo Excel requerido.");
    const data=await file.arrayBuffer();
    const wb=XLSX.read(data,{type:"array",cellDates:false});
    const ws=wb.Sheets[wb.SheetNames[0]];
    if(!ws) throw new Error("El archivo no contiene una hoja de datos.");
    return XLSX.utils.sheet_to_json(ws,{defval:"",raw:false});
  };
  const checkCols=(rows,cols,label)=>{
    if(!rows.length) throw new Error(label+": el archivo no contiene registros.");
    const found=Object.keys(rows[0]);
    const missing=cols.filter(c=>!found.includes(c));
    if(missing.length) throw new Error(label+": faltan columnas: "+missing.join(", "));
  };
  const sheet=(rows,headers)=>{
    const data=[headers,...rows.map(r=>headers.map(h=>r[h]??""))];
    const ws=XLSX.utils.aoa_to_sheet(data);
    ws["!cols"]=headers.map(h=>({wch:Math.min(Math.max(String(h).length+3,14),34)}));
    ws["!autofilter"]={ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:Math.max(rows.length,1),c:headers.length-1}})};
    for(let c=0;c<headers.length;c++){
      const cell=ws[XLSX.utils.encode_cell({r:0,c})];
      if(cell) cell.s={font:{bold:true,color:{rgb:"FFFFFF"}},fill:{fgColor:{rgb:"17365D"}},alignment:{vertical:"center",wrapText:true}};
    }
    for(let r=1;r<=rows.length;r++) for(let c=0;c<headers.length;c++){
      const cell=ws[XLSX.utils.encode_cell({r,c})];
      if(cell && typeof cell.v==="number") cell.z="#,##0.00;[Red]-#,##0.00;-";
    }
    ws["!freeze"]={xSplit:0,ySplit:1};
    return ws;
  };
  const addSheet=(wb,name,rows,headers)=>XLSX.utils.book_append_sheet(wb,sheet(rows,headers),name);
  const download=(wb,name)=>{
    XLSX.writeFile(wb,name,{bookType:"xlsx",compression:true});
    log("Archivo generado: "+name);
  };
  const names={
    "1000":"Piura","1001":"Paita","1002":"Chiclayo","1003":"Trujillo","1004":"Tarapoto","1005":"Pucallpa","1006":"Iquitos","1007":"Arequipa","1008":"Cusco","1010":"Huachipa","1011":"Fideería Lima","1012":"Copsa","1013":"Maquilas Perú","1014":"Gal e Ins","1015":"Mol Callao","1016":"Mol Faucet","1019":"Ransa","1023":"Molino Arequipa","1024":"Det y Jab","1033":"Det Intrdvco Lurín","1036":"Planta 1 Intrdvco","1037":"Intracloro","1040":"Cajamarquilla","1051":"Juliaca","1052":"Huánuco","1053":"Latam 1","1054":"Latam 400","1057":"Ransa AS","1058":"Multicategoría Lima","1059":"Cross Trujillo","1060":"Panetones","1061":"Lego 2","1062":"Latam Callao","1506":"APT Planta 1","1602":"Planta MB Ñaña","1063":"Alvarez Bohl"
  };
  const reasons=["Falta de Unidad","Por consolidación","No prioritario"];
  function processTTNN(vlRows,recoRows){
    checkCols(vlRows,["Documento compras","Peso total","Centro","Destinatario mcía."],"VL06F");
    checkCols(recoRows,["Pedido"],"RECO");
    const recoSet=new Set(recoRows.map(r=>normDoc(r.Pedido)).filter(x=>x && !/^Detalle Ruta/i.test(x)));
    const groups=new Map();
    const rows=vlRows.map(src=>{
      const r={...src};
      r["Documento compras"]=normDoc(r["Documento compras"]);
      r.Centro=clean(r.Centro); r["Destinatario mcía."]=clean(r["Destinatario mcía."]);
      r["Peso total"]=number(r["Peso total"]);
      const key=r.Centro+"\u0000"+r["Destinatario mcía."];
      if(!groups.has(key)) groups.set(key,{centro:r.Centro,destino:r["Destinatario mcía."],items:[],total:0,covered:0});
      const g=groups.get(key), tn=r["Peso total"]/1000;
      g.items.push({r,tn}); g.total+=tn;
      if(recoSet.has(r["Documento compras"])) g.covered+=tn;
      return r;
    });
    for(const g of groups.values()){
      const coverage=g.total>0?g.covered/g.total:0;
      const special=["1053","1054","1010"].includes(g.centro)||["1053","1054","1010"].includes(g.destino);
      let reason;
      if(special && coverage>=.95 && g.covered>6) reason=reasons[0];
      else if(g.total<15) reason=reasons[1];
      else if(g.covered>15) reason=reasons[0];
      else reason=reasons[2];
      g.reason=reason;
      for(const x of g.items) x.r.Motivo=reason;
    }
    const classified=rows.map(r=>({...r}));
    const summary=[...groups.values()].map(g=>({
      "Centro":g.centro,"Destinatario mcía.":g.destino,
      "Peso pendiente TN":round(g.total,2),
      "Peso contemplado RECO TN":round(g.covered,2),
      "Cobertura RECO (%)":round(g.total>0?g.covered/g.total*100:0,2),
      "Motivo":g.reason
    }));
    const valid=classified.filter(r=>clean(r.Entrega)&&clean(r.Centro)&&clean(r["Destinatario mcía."]));
    if(!valid.length) throw new Error("VL06F no contiene filas con Entrega, Centro y Destinatario mcía. válidos.");
    const dash=valid.map(r=>{
      const centro=clean(r.Centro), dest=clean(r["Destinatario mcía."]);
      return {...r,"Peso TN":number(r["Peso total"])/1000,"Centro nombre":names[centro]||centro,"Destino nombre":names[dest]||dest,"Ruta":(names[centro]||centro)+" → "+(names[dest]||dest)};
    });
    const sum=(arr,fn)=>arr.reduce((a,x)=>a+fn(x),0);
    const uniq=(arr,fn)=>new Set(arr.map(fn).filter(Boolean)).size;
    const totalTN=sum(dash,r=>r["Peso TN"]);
    const motivoRows=reasons.map(reason=>{
      const part=dash.filter(r=>clean(r.Motivo).toLowerCase()===reason.toLowerCase());
      const peso=sum(part,r=>r["Peso TN"]);
      return {Motivo:reason,Entregas:uniq(part,r=>clean(r.Entrega)), "Peso TN":round(peso,2),"Participación peso":totalTN?peso/totalTN:0,Líneas:part.length};
    });
    const aggregate=(keyCode,keyName)=>{
      const map=new Map();
      for(const r of dash){
        const k=clean(r[keyCode])+"\u0000"+clean(r[keyName]);
        if(!map.has(k)) map.set(k,{[keyCode]:clean(r[keyCode]),[keyName]:clean(r[keyName]),Entregas:new Set(),Documentos:new Set(),Lineas:0,"Peso total TN":0,...Object.fromEntries(reasons.map(x=>[x+" TN",0]))});
        const a=map.get(k); if(clean(r.Entrega))a.Entregas.add(clean(r.Entrega)); if(clean(r["Documento compras"]))a.Documentos.add(clean(r["Documento compras"]));
        a.Lineas++; a["Peso total TN"]+=r["Peso TN"]; if(reasons.includes(r.Motivo))a[r.Motivo+" TN"]+=r["Peso TN"];
      }
      return [...map.values()].map(a=>({...a,Entregas:a.Entregas.size,Documentos:a.Documentos.size})).sort((a,b)=>b["Peso total TN"]-a["Peso total TN"]);
    };
    const byCenter=aggregate("Centro","Centro nombre");
    const byDest=aggregate("Destinatario mcía.","Destino nombre");
    const routes=aggregate("Centro","Ruta");
    // Agrupar rutas con su destino para evitar colisiones y conservar las métricas por origen-destino.
    const routeMap=new Map();
    for(const r of dash){
      const k=clean(r.Centro)+"\u0000"+clean(r["Destinatario mcía."]);
      if(!routeMap.has(k))routeMap.set(k,{Ruta:r.Ruta,Centro:clean(r.Centro),"Destinatario mcía.":clean(r["Destinatario mcía."]),Entregas:new Set(),Documentos:new Set(),Lineas:0,"Peso total TN":0,...Object.fromEntries(reasons.map(x=>[x+" TN",0]))});
      const a=routeMap.get(k); if(clean(r.Entrega))a.Entregas.add(clean(r.Entrega));if(clean(r["Documento compras"]))a.Documentos.add(clean(r["Documento compras"]));
      a.Lineas++;a["Peso total TN"]+=r["Peso TN"];if(reasons.includes(r.Motivo))a[r.Motivo+" TN"]+=r["Peso TN"];
    }
    const routeRows=[...routeMap.values()].map(a=>({...a,Entregas:a.Entregas.size,Documentos:a.Documentos.size,"Mismo origen/destino":a.Centro===a["Destinatario mcía."]?"Sí":"No"})).sort((a,b)=>b["Falta de Unidad TN"]-a["Falta de Unidad TN"]||b["Peso total TN"]-a["Peso total TN"]);
    const wb=XLSX.utils.book_new();
    const vlHeaders=[...Object.keys(classified[0]).filter(h=>h!=="Motivo"),"Motivo"];
    addSheet(wb,"VL06F Clasificado",classified,vlHeaders);
    addSheet(wb,"Resumen",summary,Object.keys(summary[0]||{"Centro":"","Destinatario mcía.":"","Peso pendiente TN":0,"Peso contemplado RECO TN":0,"Cobertura RECO (%)":0,"Motivo":""}));
    const general=routeRows.map(r=>({"Centro → Destino":r.Ruta,"Falta de Unidad TN":round(r["Falta de Unidad TN"],2),"Por consolidación TN":round(r["Por consolidación TN"],2),"No prioritario TN":round(r["No prioritario TN"],2),"Total general TN":round(r["Peso total TN"],2)}));
    addSheet(wb,"Cuadro General",general,["Centro → Destino","Falta de Unidad TN","Por consolidación TN","No prioritario TN","Total general TN"]);
    const totalDeliveries=uniq(dash,r=>clean(r.Entrega)), totalDocs=uniq(dash,r=>clean(r["Documento compras"]));
    const dashRows=[
      {Indicador:"Entregas pendientes",Valor:totalDeliveries},
      {Indicador:"Peso pendiente (TN)",Valor:round(totalTN,2)},
      {Indicador:"Documentos de compra",Valor:totalDocs},
      {Indicador:"Líneas válidas",Valor:dash.length},
      ...motivoRows.map(r=>({Indicador:r.Motivo+" (TN)",Valor:r["Peso TN"]}))
    ];
    addSheet(wb,"Dashboard Ejecutivo",dashRows,["Indicador","Valor"]);
    const centerHeaders=["Centro","Centro nombre","Entregas","Documentos","Lineas","Peso total TN",...reasons.map(x=>x+" TN")];
    addSheet(wb,"Análisis por Centro",byCenter,centerHeaders);
    const destHeaders=["Destinatario mcía.","Destino nombre","Entregas","Documentos","Lineas","Peso total TN",...reasons.map(x=>x+" TN")];
    addSheet(wb,"Análisis por Destino",byDest,destHeaders);
    const routeHeaders=["Ruta","Centro","Destinatario mcía.","Entregas","Documentos","Lineas","Peso total TN",...reasons.map(x=>x+" TN"),"Mismo origen/destino"];
    addSheet(wb,"Top Rutas Críticas",routeRows,routeHeaders);
    return {wb,rows:classified.length,reco:recoSet.size,valid:dash.length};
  }
  function round(n,d){const p=10**d;return Math.round((n+Number.EPSILON)*p)/p;}
  function processTTII(source){
    checkCols(source,["Centro","Destinatario mcía.","Peso total"],"TTII");
    const data=source.filter(r=>clean(r.Centro)&&clean(r["Destinatario mcía."])).map(r=>{
      const x={...r};
      const weight=number(x["Peso total"]);
      x["Centro → Destino"]=clean(x.Centro)+" → "+clean(x["Destinatario mcía."]);
      x["Peso TN"]=weight/1000;
      delete x.Centro; delete x["Destinatario mcía."];
      return x;
    });
    if(!data.length)throw new Error("No existen registros válidos para generar el reporte TTII.");
    const map=new Map();
    for(const r of data){const k=r["Centro → Destino"];map.set(k,(map.get(k)||0)+r["Peso TN"]);}
    const general=[...map.entries()].map(([route,weight])=>({"Centro → Destino":route,"Por consolidación":round(weight,3),"Total general":round(weight,3)}));
    const wb=XLSX.utils.book_new();
    addSheet(wb,"Datos TTII",data,Object.keys(data[0]));
    addSheet(wb,"Cuadro General",general,["Centro → Destino","Por consolidación","Total general"]);
    return {wb,rows:data.length};
  }
  async function runTTNN(){
    const btn=$("runTTNN");btn.disabled=true;btn.textContent="PROCESANDO…";
    try{
      log("Leyendo archivos VL06F y RECO…");
      const vl=await readExcel($("vl06fFile").files[0]);
      const reco=await readExcel($("recoFile").files[0]);
      log("Aplicando cruce de pedidos y reglas de clasificación…");
      const out=processTTNN(vl,reco);
      const stamp=new Date().toISOString().replace(/[-:T]/g,"").slice(0,15);
      download(out.wb,"Reporte_Entregas_Clasificado_"+stamp+".xlsx");
      $("ttnnStatus").textContent=out.rows+" filas VL06F · "+out.reco+" pedidos RECO identificados · "+out.valid+" líneas válidas";
      log("TTNN completado. Se generaron 7 hojas.");
    }catch(e){log(e.message,"error");$("ttnnStatus").textContent=e.message;alert(e.message);}
    finally{btn.disabled=false;btn.textContent="GENERAR REPORTE TTNN";}
  }
  async function runTTII(){
    const btn=$("runTTII");btn.disabled=true;btn.textContent="PROCESANDO…";
    try{
      log("Leyendo archivo de traslados internos…");
      const rows=await readExcel($("ttiiFile").files[0]);
      const out=processTTII(rows);
      const stamp=new Date().toISOString().replace(/[-:T]/g,"").slice(0,15);
      download(out.wb,"Reporte_TTII_FINAL_"+stamp+".xlsx");
      $("ttiiStatus").textContent=out.rows+" registros procesados";
      log("TTII completado. Se generaron Datos TTII y Cuadro General.");
    }catch(e){log(e.message,"error");$("ttiiStatus").textContent=e.message;alert(e.message);}
    finally{btn.disabled=false;btn.textContent="GENERAR REPORTE TTII";}
  }
  document.addEventListener("DOMContentLoaded",()=>{
    $("runTTNN")?.addEventListener("click",runTTNN);
    $("runTTII")?.addEventListener("click",runTTII);
    $("clearLogs")?.addEventListener("click",()=>{$("logs").textContent="Registro limpio.";});
    ["vl06fFile","recoFile","ttiiFile"].forEach(id=>$(id)?.addEventListener("change",e=>{
      const el=$(id+"Name");if(el)el.textContent=e.target.files[0]?.name||"Ningún archivo seleccionado";
    }));
  });
})();