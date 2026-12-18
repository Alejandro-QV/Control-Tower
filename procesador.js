(() => {
  const $ = id => document.getElementById(id);
  const log = (msg, type="info") => {
    const box=$("logs");
    if(box){
      const stamp=new Date().toLocaleTimeString("es-PE",{hour12:false});
      box.textContent += "\n["+stamp+"] "+(type==="error"?"[ERROR] ":"[ OK ] ")+msg;
      box.scrollTop=box.scrollHeight;
    }
  };
  const setProgress = (value,label,state="PROCESANDO") => {
    const pct=Math.max(0,Math.min(100,Math.round(value)));
    const fill=$("progressFill"), percent=$("progressPercent"), caption=$("progressLabel"), status=$("terminalState");
    if(fill) fill.style.width=pct+"%";
    if(percent) percent.textContent=pct+"%";
    if(caption) caption.textContent=label.toUpperCase();
    if(status) status.textContent=state;
  };
  const paintStep = () => new Promise(resolve=>requestAnimationFrame(()=>resolve()));
  const clean = v => v == null ? "" : String(v).trim();
  const normDoc = v => clean(v).replace(/\.0$/,"");
  // Identifica la fila resumen de SAP cuando las celdas de texto apuntan a una cadena compartida vacía.
  const normalizeSapTotalRow = source => {
    const r={...source};
    const fields=["Entrega","Documento compras","Material","Denominación de posición","Un.medida venta","Centro","Destinatario mcía.","Prioridad de entrega","Ruta"];
    const tokens=fields.map(k=>clean(r[k])).filter(Boolean);
    const placeholder=!clean(r["Cantidad entrega"]) && tokens.length>=7 && tokens.every(v=>v===tokens[0]);
    if(placeholder) for(const k of fields) if(k in r) r[k]="";
    return r;
  };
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
  // VL06F exporta pesos con formato en-US: coma de miles y punto decimal.
  // Ej.: "9,157.694" -> 9157.694 kg. Reutiliza el parser robusto
  // que distingue formatos en-US y es-PE para evitar convertirlos en cero.
  const sourceNumber = v => number(v);
  const readExcel = async file => {
    if(!file) throw new Error("Selecciona el archivo Excel requerido.");
    const data=await file.arrayBuffer();
    const wb=XLSX.read(data,{type:"array",cellDates:false});
    const ws=wb.Sheets[wb.SheetNames[0]];
    if(!ws) throw new Error("El archivo no contiene una hoja de datos.");
    // Mantiene los valores numéricos reales de Excel; raw:false los convertía a texto localizado.
    return XLSX.utils.sheet_to_json(ws,{defval:"",raw:true});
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
    checkCols(vlRows,["Entrega","Documento compras","Peso total","Centro","Destinatario mcía."],"VL06F");
    checkCols(recoRows,["Pedido"],"RECO");

    const recoValid=recoRows.map(r=>normDoc(r.Pedido)).filter(x=>x && !/^Detalle Ruta/i.test(x));
    const recoSet=new Set(recoValid);
    const groups=new Map();
    const classified=vlRows.map(src=>{
      const r=normalizeSapTotalRow(src);
      r["Documento compras"]=normDoc(r["Documento compras"]);
      r.Centro=clean(r.Centro);
      r["Destinatario mcía."]=clean(r["Destinatario mcía."]);
      r["Peso total"]=sourceNumber(r["Peso total"]);
      r.Motivo="";
      // El original agrupa también la fila de total general de SAP (Centro/Destino vacíos).
      const key=r.Centro+"\u0000"+r["Destinatario mcía."];
      if(!groups.has(key)) groups.set(key,{
        centro:r.Centro,destino:r["Destinatario mcía."],items:[],total:0,covered:0
      });
      const g=groups.get(key), tn=r["Peso total"]/1000;
      g.items.push(r);
      g.total+=tn;
      if(recoSet.has(r["Documento compras"])) g.covered+=tn;
      return r;
    });

    const reasons=["Falta de Unidad","Por consolidación","No prioritario"];
    const summary=[];
    for(const g of groups.values()){
      const coverage=g.total>0?g.covered/g.total:0;
      const special=["1053","1054","1010"].includes(g.centro)||["1053","1054","1010"].includes(g.destino);
      let reason;
      // Reglas replicadas del proceso Python validado:
      // 1) Ruta especial con cobertura >=95% y más de 6 TN RECO.
      // 2) Menos de 15 TN totales: Por consolidación.
      // 3) Más de 15 TN contempladas en RECO: Falta de Unidad.
      // 4) En cualquier otro caso: No prioritario.
      if(special && coverage>=0.95 && g.covered>6) reason="Falta de Unidad";
      else if(g.total<15) reason="Por consolidación";
      else if(g.covered>15) reason="Falta de Unidad";
      else reason="No prioritario";
      for(const r of g.items) r.Motivo=reason;
      summary.push({
        "Centro":g.centro,
        "Destinatario mcía.":g.destino,
        "Peso pendiente TN":round(g.total,2),
        "Peso contemplado RECO TN":round(g.covered,2),
        "Cobertura RECO (%)":round(coverage*100,2),
        "Motivo":reason,
        _total:g.total,
        _covered:g.covered
      });
    }

    const names={
      "1000":"Piura","1001":"Paita","1002":"Chiclayo","1003":"Trujillo","1004":"Tarapoto",
      "1005":"Pucallpa","1006":"Iquitos","1007":"Arequipa","1008":"Cusco","1010":"Huachipa",
      "1011":"Fideería Lima","1012":"Copsa","1013":"Maquilas Perú","1014":"Gal e Ins",
      "1015":"Mol Callao","1016":"Mol Faucet","1019":"Ransa","1023":"Molino Arequipa",
      "1024":"Det y Jab","1033":"Det Intrdvco Lurín","1036":"Planta 1 Intrdvco",
      "1037":"Intracloro","1040":"Cajamarquilla","1051":"Juliaca","1052":"Huánuco",
      "1053":"Latam 1","1054":"Latam 400","1057":"Ransa AS","1058":"Multicategoría Lima",
      "1059":"Cross Trujillo","1060":"Panetones","1061":"Lego 2","1062":"Latam Callao",
      "1506":"APT Planta 1","1602":"Planta MB Ñaña","1063":"Alvarez Bohl"
    };
    const valid=classified.filter(r=>clean(r.Entrega)&&clean(r.Centro)&&clean(r["Destinatario mcía."]));
    if(!valid.length) throw new Error("VL06F no contiene filas con Entrega, Centro y Destinatario mcía. válidos.");
    const dash=valid.map(r=>{
      const centro=clean(r.Centro), dest=clean(r["Destinatario mcía."]);
      return {...r,"Peso TN":number(r["Peso total"])/1000,
        "Centro nombre":names[centro]||centro,"Destino nombre":names[dest]||dest,
        "Ruta":(names[centro]||centro)+" → "+(names[dest]||dest)};
    });
    const sum=(arr,fn)=>arr.reduce((a,x)=>a+fn(x),0);
    const uniq=(arr,fn)=>new Set(arr.map(fn).filter(Boolean)).size;
    const totalTN=sum(dash,r=>r["Peso TN"]);
    const totalDeliveries=uniq(dash,r=>clean(r.Entrega));
    const totalDocs=uniq(dash,r=>clean(r["Documento compras"]));
    const reasonStats=reasons.map(reason=>{
      const part=dash.filter(r=>clean(r.Motivo).toLowerCase()===reason.toLowerCase());
      const peso=sum(part,r=>r["Peso TN"]);
      return {Motivo:reason,Entregas:uniq(part,r=>clean(r.Entrega)),
        "Peso TN":peso,"Participación peso":totalTN?peso/totalTN:0,Líneas:part.length};
    });

    const aggregate=(codeKey,nameKey)=>{
      const map=new Map();
      for(const r of dash){
        const key=clean(r[codeKey])+"\u0000"+clean(r[nameKey]);
        if(!map.has(key)) map.set(key,{
          [codeKey]:clean(r[codeKey]),[nameKey]:clean(r[nameKey]),
          Entregas:new Set(),Documentos:new Set(),Lineas:0,"Peso total TN":0,
          ...Object.fromEntries(reasons.map(x=>[x+" TN",0]))
        });
        const a=map.get(key);
        if(clean(r.Entrega)) a.Entregas.add(clean(r.Entrega));
        if(clean(r["Documento compras"])) a.Documentos.add(clean(r["Documento compras"]));
        a.Lineas++;
        a["Peso total TN"]+=r["Peso TN"];
        if(reasons.includes(r.Motivo)) a[r.Motivo+" TN"]+=r["Peso TN"];
      }
      return [...map.values()].map(a=>({...a,Entregas:a.Entregas.size,Documentos:a.Documentos.size}))
        .sort((a,b)=>b["Peso total TN"]-a["Peso total TN"]);
    };
    const byCenter=aggregate("Centro","Centro nombre");
    const byDest=aggregate("Destinatario mcía.","Destino nombre");

    const routeMap=new Map();
    for(const r of dash){
      const key=clean(r.Centro)+"\u0000"+clean(r["Destinatario mcía."]);
      if(!routeMap.has(key)) routeMap.set(key,{
        Ruta:r.Ruta,Centro:clean(r.Centro),"Destinatario mcía.":clean(r["Destinatario mcía."]),
        Entregas:new Set(),Documentos:new Set(),Lineas:0,"Peso total TN":0,
        ...Object.fromEntries(reasons.map(x=>[x+" TN",0]))
      });
      const a=routeMap.get(key);
      if(clean(r.Entrega)) a.Entregas.add(clean(r.Entrega));
      if(clean(r["Documento compras"])) a.Documentos.add(clean(r["Documento compras"]));
      a.Lineas++;
      a["Peso total TN"]+=r["Peso TN"];
      if(reasons.includes(r.Motivo)) a[r.Motivo+" TN"]+=r["Peso TN"];
    }
    const routeRows=[...routeMap.values()].map(a=>({...a,
      Entregas:a.Entregas.size,Documentos:a.Documentos.size,
      "Mismo origen/destino":a.Centro===a["Destinatario mcía."]?"Sí":"No"
    })).sort((a,b)=>b["Falta de Unidad TN"]-a["Falta de Unidad TN"]||b["Peso total TN"]-a["Peso total TN"]);

    const fmt=n=>Number(n||0).toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2});
    const makeSheet=rows=>XLSX.utils.aoa_to_sheet(rows);
    const merge=(ws,refs)=>ws["!merges"]=[...(ws["!merges"]||[]),...refs.map(ref=>XLSX.utils.decode_range(ref))];
    const paint=(ws,r1,c1,r2,c2,style)=>{
      for(let r=r1-1;r<r2;r++) for(let c=c1-1;c<c2;c++){
        const a=XLSX.utils.encode_cell({r,c});
        if(!ws[a]) ws[a]={t:"s",v:""};
        ws[a].s=Object.assign({},ws[a].s||{},style);
      }
    };
    const setStyle=(ws,addr,style)=>{
      if(!ws[addr]) ws[addr]={t:"s",v:""};
      ws[addr].s=Object.assign({},ws[addr].s||{},style);
    };
    const fill=rgb=>({patternType:"solid",fgColor:{rgb}});
    const whiteFont={color:{rgb:"FFFFFF"},bold:true};
    const navy="17365D", blue="4472C4", lightBlue="D9EAF7";
    const borderBottom={bottom:{style:"thin",color:{rgb:"D9E1F2"}}};
    const book=XLSX.utils.book_new();

    // 1. Dashboard Ejecutivo: reproduce la composición del reporte de referencia.
    const dashData=Array.from({length:17},()=>Array(12).fill(""));
    dashData[0][0]="CONTROL TOWER | REPORTE TTNN";
    dashData[1][0]="Resumen ejecutivo de entregas pendientes | Generado: "+new Date().toLocaleString("es-PE",{day:"2-digit",month:"2-digit",year:"numeric",hour:"2-digit",minute:"2-digit",hour12:false});
    const kpis=[
      {label:"ENTREGAS PENDIENTES",value:totalDeliveries,range:"A4:D4",valueRange:"A5:D6",numFmt:"0"},
      {label:"PESO PENDIENTE (TN)",value:totalTN,range:"E4:H4",valueRange:"E5:H6",numFmt:"#,##0.00"},
      {label:"DOCUMENTOS DE COMPRA",value:totalDocs,range:"I4:L4",valueRange:"I5:L6",numFmt:"0"}
    ];
    for(const k of kpis){
      const p=XLSX.utils.decode_range(k.range);
      const vp=XLSX.utils.decode_range(k.valueRange);
      dashData[p.s.r][p.s.c]=k.label;
      dashData[vp.s.r][vp.s.c]=k.value;
    }
    dashData[7][0]="DISTRIBUCIÓN POR MOTIVO";
    dashData[7][7]="LECTURA OPERATIVA";
    ["Motivo","Entregas","Peso TN","% del peso","Líneas"].forEach((v,i)=>dashData[8][i]=v);
    reasonStats.forEach((r,i)=>{
      dashData[9+i][0]=r.Motivo;
      dashData[9+i][1]=r.Entregas;
      dashData[9+i][2]=r["Peso TN"];
      dashData[9+i][3]=r["Participación peso"];
      dashData[9+i][4]=r.Líneas;
    });
    const falta=reasonStats.find(x=>x.Motivo==="Falta de Unidad");
    const consolidacion=reasonStats.find(x=>x.Motivo==="Por consolidación");
    const noPrioritario=reasonStats.find(x=>x.Motivo==="No prioritario");
    const mayorCentro=byCenter[0], mayorDestino=byDest[0], mayorRuta=routeRows[0];
    const observations=[
      (totalTN?falta["Peso TN"]/totalTN*100:0).toFixed(1)+"% del peso está clasificado como Falta de Unidad.",
      fmt(consolidacion["Peso TN"])+" TN requieren consolidación.",
      fmt(noPrioritario["Peso TN"])+" TN corresponden a No prioritario.",
      mayorCentro?"Centro con mayor peso: "+mayorCentro["Centro nombre"]+" ("+fmt(mayorCentro["Peso total TN"])+" TN).":"Sin datos de centros.",
      mayorDestino?"Destino con mayor peso: "+mayorDestino["Destino nombre"]+" ("+fmt(mayorDestino["Peso total TN"])+" TN).":"Sin datos de destinos.",
      mayorRuta?"Ruta con mayor Falta de Unidad: "+mayorRuta.Ruta+" ("+fmt(mayorRuta["Falta de Unidad TN"])+" TN).":"Sin datos de rutas."
    ];
    observations.forEach((s,i)=>dashData[8+i][7]="• "+s);
    dashData[15][0]="Base: "+valid.length.toLocaleString("en-US")+" líneas válidas VL06F | "+totalDeliveries+" entregas distintas | "+totalDocs+" documentos de compra | "+(vlRows.length-valid.length)+" filas sin identificadores excluidas.";
    dashData[16][0]="KPIs calculados desde líneas válidas, excluyendo filas sin Entrega/Centro/Destino. Incluye rutas origen=destino; el Cuadro General las excluye.";
    const wsDash=makeSheet(dashData);
    merge(wsDash,["A1:L1","A2:L2","A4:D4","A5:D6","E4:H4","E5:H6","I4:L4","I5:L6","A8:E8","H8:L8","A16:L16","A17:L17"]);
    for(let r=9;r<=14;r++) merge(wsDash,["H"+r+":L"+r]);
    paint(wsDash,1,1,1,12,{fill:fill(navy)});
    setStyle(wsDash,"A1",{font:{name:"Aptos Display",sz:20,bold:true,color:{rgb:"FFFFFF"}},alignment:{vertical:"center"}});
    setStyle(wsDash,"A2",{font:{sz:10,italic:true,color:{rgb:"666666"}}});
    for(const k of kpis){
      paint(wsDash,...(()=>{const x=XLSX.utils.decode_range(k.range);return [x.s.r+1,x.s.c+1,x.e.r+1,x.e.c+1]})(),{fill:fill(navy)});
      setStyle(wsDash,k.range.split(":")[0],{font:{bold:true,sz:9,color:{rgb:"FFFFFF"}},alignment:{horizontal:"center",vertical:"center"}});
      const vr=XLSX.utils.decode_range(k.valueRange);
      paint(wsDash,vr.s.r+1,vr.s.c+1,vr.e.r+1,vr.e.c+1,{fill:fill(lightBlue)});
      setStyle(wsDash,k.valueRange.split(":")[0],{font:{bold:true,sz:19,color:{rgb:navy}},alignment:{horizontal:"center",vertical:"center"},numFmt:k.numFmt});
    }
    paint(wsDash,8,1,8,5,{fill:fill(navy)});
    paint(wsDash,8,8,8,12,{fill:fill(navy)});
    setStyle(wsDash,"A8",{font:{bold:true,color:{rgb:"FFFFFF"}}});
    setStyle(wsDash,"H8",{font:{bold:true,color:{rgb:"FFFFFF"}}});
    paint(wsDash,9,1,9,5,{fill:fill(blue)});
    paint(wsDash,9,8,14,12,{});
    for(let c=1;c<=5;c++) setStyle(wsDash,XLSX.utils.encode_cell({r:8,c:c-1}),{font:{bold:true,color:{rgb:"FFFFFF"}},alignment:{horizontal:"center",wrapText:true}});
    for(let r=10;r<=12;r++){
      paint(wsDash,r,1,r,5,{border:borderBottom});
      setStyle(wsDash,"C"+r,{numFmt:"#,##0.00"});
      setStyle(wsDash,"D"+r,{numFmt:"0.00%"});
    }
    for(let r=9;r<=14;r++){
      paint(wsDash,r,8,r,12,{border:borderBottom});
      setStyle(wsDash,"H"+r,{alignment:{wrapText:true,vertical:"center",horizontal:"left"}});
    }
    setStyle(wsDash,"A16",{font:{italic:true,color:{rgb:"666666"},sz:9},alignment:{wrapText:true,vertical:"center"}});
    setStyle(wsDash,"A17",{font:{italic:true,color:{rgb:"666666"},sz:9},alignment:{wrapText:true,vertical:"center"}});
    // Anchos pensados para que el dashboard sea legible incluso en visores
    // que no respetan correctamente las celdas combinadas.
    wsDash["!cols"]=Array.from({length:12},(_,i)=>({wch:i===0?24:15}));
    wsDash["!rows"]=[
      {hpt:38},{hpt:24},{hpt:10},{hpt:26},{hpt:30},{hpt:24},{hpt:10},
      {hpt:26},{hpt:30},{hpt:34},{hpt:34},{hpt:34},{hpt:34},{hpt:34},
      {hpt:8},{hpt:30},{hpt:30}
    ];
    wsDash["!freeze"]={xSplit:0,ySplit:8,topLeftCell:"A9",activePane:"bottomLeft",state:"frozen"};
    wsDash["!printArea"]="A1:L17";
    wsDash["!views"]=[{showGridLines:false}];
    XLSX.utils.book_append_sheet(book,wsDash,"Dashboard Ejecutivo");

    // 2. Fuente Cuadro: hoja auxiliar oculta que alimenta el cuadro cruzado.
    const sourceRows=[["Centro → Destino","Motivo","Peso TN"]];
    const filteredSummary=summary.filter(s=>{
      if(!clean(s.Centro)||!clean(s["Destinatario mcía."])||!clean(s.Motivo)) return false;
      const a=names[s.Centro]||s.Centro, b=names[s["Destinatario mcía."]]||s["Destinatario mcía."];
      return s.Centro!==s["Destinatario mcía."] && a.trim().toLocaleLowerCase()!==b.trim().toLocaleLowerCase();
    });
    for(const s of filteredSummary){
      const a=names[s.Centro]||s.Centro, b=names[s["Destinatario mcía."]]||s["Destinatario mcía."];
      sourceRows.push([a+" → "+b,s.Motivo,s["Peso pendiente TN"]]);
    }
    const wsSource=makeSheet(sourceRows);
    wsSource["!cols"]=[{wch:28},{wch:24},{wch:14}];
    wsSource["!autofilter"]={ref:"A1:C"+sourceRows.length};
    XLSX.utils.book_append_sheet(book,wsSource,"Fuente Cuadro");

    // 3. VL06F Clasificado: conserva todas las columnas originales y Motivo al final.
    const vlHeaders=[...Object.keys(classified[0]||{}).filter(h=>h!=="Motivo"),"Motivo"];
    const vlData=[vlHeaders,...classified.map(r=>vlHeaders.map(h=>r[h]??""))];
    const wsVL=makeSheet(vlData);
    const weightCol=vlHeaders.indexOf("Peso total");
    if(weightCol>=0) for(let r=1;r<vlData.length;r++){
      const a=XLSX.utils.encode_cell({r,c:weightCol});
      if(wsVL[a]) wsVL[a].z="#,##0.00;[Red]-#,##0.00;-";
    }
    // La hoja VL06F original conserva el diseño plano de exportación, sin autofiltro ni anchos personalizados.
    XLSX.utils.book_append_sheet(book,wsVL,"VL06F Clasificado");

    // 4. Resumen: una fila por Centro-Destino y una fila final de totales.
    const summaryHeaders=["Centro","Destinatario mcía.","Peso pendiente TN","Peso contemplado RECO TN","Cobertura RECO (%)","Motivo"];
    // El original no agrega una fila de total manual en Resumen. La fila sin Centro/Destino,
    // si viene en VL06F, permanece como grupo propio y queda clasificada como No prioritario.
    const summaryData=[summaryHeaders,...summary.map(s=>summaryHeaders.map(h=>s[h]??""))];
    const wsSummary=makeSheet(summaryData);
    [2,3,4].forEach(idx=>{
      for(let r=1;r<summaryData.length;r++){
        const a=XLSX.utils.encode_cell({r,c:idx});
        if(wsSummary[a]) wsSummary[a].z="#,##0.00;[Red]-#,##0.00;-";
      }
    });
    XLSX.utils.book_append_sheet(book,wsSummary,"Resumen");

    // 5. Cuadro General: conserva los motivos y el diseño de tabla cruzada del reporte.
    const reasonCols=["Falta de Unidad","No prioritario","Por consolidación"];
    const generalRows=filteredSummary.map(s=>{
      const a=names[s.Centro]||s.Centro, b=names[s["Destinatario mcía."]]||s["Destinatario mcía."];
      const route=a+" → "+b;
      return [route,
        s.Motivo==="Falta de Unidad"?s["Peso pendiente TN"]:0,
        s.Motivo==="No prioritario"?s["Peso pendiente TN"]:0,
        s.Motivo==="Por consolidación"?s["Peso pendiente TN"]:0,
        s["Peso pendiente TN"]];
    });
    const totals=[0,0,0,0];
    for(const row of generalRows) for(let i=1;i<=4;i++) totals[i-1]+=Number(row[i]||0);
    const generalData=[
      ["CUADRO GENERAL DE ENTREGAS PENDIENTES","","","",""],
      ["Toneladas por ruta y motivo. Fuente: pestaña Resumen; pesos expresados a dos decimales.","","","",""],
      ["","","","",""],
      ["Total TN","Motivo","","",""],
      ["Centro → Destino",...reasonCols,"Total general"],
      ...generalRows,
      ["Total general",round(totals[0],2),round(totals[1],2),round(totals[2],2),round(totals[3],2)]
    ];
    const wsGeneral=makeSheet(generalData);
    merge(wsGeneral,["A1:E1","A2:E2","B4:D4"]);
    const lastGeneral=generalData.length;
    paint(wsGeneral,5,1,5,5,{fill:fill("4F81BD"),font:{bold:true,color:{rgb:"000000"}},alignment:{horizontal:"center",vertical:"center",wrapText:true}});
    paint(wsGeneral,6,1,lastGeneral,1,{fill:fill("4F81BD"),font:whiteFont});
    paint(wsGeneral,6,2,lastGeneral,4,{fill:fill("4F81BD"),font:whiteFont});
    paint(wsGeneral,6,5,lastGeneral,5,{fill:fill("B9CDE5"),font:{bold:true,color:{rgb:"000000"}}});
    paint(wsGeneral,lastGeneral,1,lastGeneral,5,{font:{bold:true},border:{top:{style:"thin",color:{rgb:"8EAADB"}}}});
    setStyle(wsGeneral,"A1",{font:{bold:true,sz:16,color:{rgb:"000000"}}});
    setStyle(wsGeneral,"A2",{font:{sz:9,color:{rgb:"666666"}}});
    paint(wsGeneral,4,1,4,5,{fill:fill("4F81BD"),font:{bold:true,color:{rgb:"000000"}}});
    wsGeneral["!cols"]=[{wch:31},{wch:19},{wch:19},{wch:21},{wch:18}];
    wsGeneral["!rows"]=[{hpt:27},{hpt:18},{hpt:8},{hpt:20},{hpt:30}];
    for(let r=5;r<lastGeneral;r++){
      for(let c=1;c<=5;c++){
        const a=XLSX.utils.encode_cell({r,c:c-1});
        if(wsGeneral[a] && c>=2) wsGeneral[a].z="#,##0.00;[Red]-#,##0.00;-";
      }
    }
    wsGeneral["!autofilter"]={ref:"A5:E"+(lastGeneral-1)};
    XLSX.utils.book_append_sheet(book,wsGeneral,"Cuadro General");

    const buildAnalysis=(name,rows,headers,title,note)=>{
      const aoa=[new Array(headers.length).fill(title),new Array(headers.length).fill(note),new Array(headers.length).fill(""),headers];
      for(const r of rows) aoa.push(headers.map(h=>r[h]??""));
      const ws=makeSheet(aoa);
      const last=Math.max(4,aoa.length);
      merge(ws,["A1:"+XLSX.utils.encode_col(headers.length-1)+"1","A2:"+XLSX.utils.encode_col(headers.length-1)+"2"]);
      paint(ws,1,1,1,headers.length,{fill:fill(navy)});
      setStyle(ws,"A1",{font:{sz:16,bold:true,color:{rgb:"FFFFFF"}},alignment:{vertical:"center"}});
      setStyle(ws,"A2",{font:{sz:9,italic:true,color:{rgb:"666666"}}});
      paint(ws,4,1,4,headers.length,{fill:fill(blue),font:whiteFont,alignment:{horizontal:"center",vertical:"center",wrapText:true}});
      if(rows.length){
        // TableStyleMedium2 del Excel original: filas alternadas azul pálido/blanco.
        for(let r=5;r<=last;r++){
          const rowFill=(r-5)%2===0?"DCE6F2":"FFFFFF";
          paint(ws,r,1,r,headers.length,{fill:fill(rowFill),border:borderBottom});
        }
        for(let c=1;c<=headers.length;c++){
          for(let r=4;r<last;r++){
            const a=XLSX.utils.encode_cell({r,c:c-1});
            if(ws[a] && r>3 && typeof ws[a].v==="number") ws[a].z="#,##0.00;[Red]-#,##0.00;-";
          }
        }
      }
      ws["!cols"]=headers.map((h,i)=>{
        const max=Math.max(String(h).length,...rows.slice(0,150).map(r=>String(r[h]??"").length));
        return {wch:Math.min(Math.max(max+2,13),34)};
      });
      ws["!rows"]=[{hpt:30},{hpt:20},{hpt:8},{hpt:34}];
      ws["!freeze"]={xSplit:0,ySplit:4,topLeftCell:"A5",activePane:"bottomLeft",state:"frozen"};
      ws["!autofilter"]={ref:"A4:"+XLSX.utils.encode_col(headers.length-1)+last};
      ws["!views"]=[{showGridLines:false}];
      XLSX.utils.book_append_sheet(book,ws,name);
    };
    const centerHeaders=["Centro","Centro nombre","Entregas","Documentos","Lineas","Peso total TN",...reasons.map(x=>x+" TN")];
    buildAnalysis("Análisis por Centro",byCenter,centerHeaders,
      "ANÁLISIS DE ENTREGAS POR CENTRO",
      "Incluye todas las líneas y rutas, incluso cuando el origen y destino son iguales.");
    const destHeaders=["Destinatario mcía.","Destino nombre","Entregas","Documentos","Lineas","Peso total TN",...reasons.map(x=>x+" TN")];
    buildAnalysis("Análisis por Destino",byDest,destHeaders,
      "ANÁLISIS DE ENTREGAS POR DESTINO",
      "Ranking de destinos por peso pendiente; los motivos se expresan en toneladas.");
    const routeHeaders=["Ruta","Centro","Destinatario mcía.","Entregas","Documentos","Lineas","Peso total TN",...reasons.map(x=>x+" TN"),"Mismo origen/destino"];
    buildAnalysis("Top Rutas Críticas",routeRows,routeHeaders,
      "RUTAS CRÍTICAS Y DEMANDA DE TRANSPORTE",
      "Ordenado por toneladas Falta de Unidad y luego por peso total. Las rutas iguales se identifican, no se eliminan.");

    book.Workbook=book.Workbook||{};
    book.Workbook.Sheets=book.SheetNames.map(n=>({name:n,Hidden:n==="Fuente Cuadro"?2:0}));
    return {wb:book,rows:classified.length,reco:recoValid.length,recoUnique:recoSet.size,valid:dash.length,summary:summary.length};
  }
  function round(n,d){const p=10**d;return Math.round((n+Number.EPSILON)*p)/p;}
  function processTTII(source){
    checkCols(source,["Centro","Destinatario mcía.","Peso total"],"TTII");
    const normalized=source.map(normalizeSapTotalRow);
    const data=normalized.filter(r=>clean(r.Centro)&&clean(r["Destinatario mcía."])).map(r=>{
      const x={...r};
      const weight=number(x["Peso total"]);
      x["Centro → Destino"]=clean(x.Centro)+" → "+clean(x["Destinatario mcía."]);
      x["Peso TN"]=weight/1000;
      delete x.Centro;
      delete x["Destinatario mcía."];
      return x;
    });
    if(!data.length) throw new Error("No existen registros válidos para generar el reporte TTII.");

    const routeMap=new Map();
    for(const r of data){
      const route=r["Centro → Destino"];
      routeMap.set(route,(routeMap.get(route)||0)+r["Peso TN"]);
    }
    const routes=[...routeMap.entries()].sort((a,b)=>a[0].localeCompare(b[0],"es"));

    const wb=XLSX.utils.book_new();
    const make=rows=>XLSX.utils.aoa_to_sheet(rows);
    const solid=rgb=>({patternType:"solid",fgColor:{rgb}});
    const edge={bottom:{style:"thin",color:{rgb:"B4C7E7"}}};
    const setCell=(ws,addr,style)=>{
      if(!ws[addr]) ws[addr]={t:"s",v:""};
      ws[addr].s=Object.assign({},ws[addr].s||{},style);
    };
    const paint=(ws,r1,c1,r2,c2,style)=>{
      for(let r=r1-1;r<r2;r++) for(let c=c1-1;c<c2;c++){
        const addr=XLSX.utils.encode_cell({r,c});
        if(!ws[addr]) ws[addr]={t:"s",v:""};
        ws[addr].s=Object.assign({},ws[addr].s||{},style);
      }
    };

    // Cuadro General: misma disposición visible que la tabla dinámica TTII original.
    const cuadroData=[
      ["REPORTE GENERAL DE TRASLADOS INTERNOS","",""],
      ["Sumatoria de peso por Centro y Destino - Por consolidación","",""],
      ["","",""],
      ["Centro → Destino","Por consolidación","Total general"],
      ...routes.map(([route,weight])=>[route,weight,weight])
    ];
    const wsCuadro=make(cuadroData);
    setCell(wsCuadro,"A1",{font:{bold:true,sz:16,color:{rgb:"000000"}}});
    setCell(wsCuadro,"A2",{font:{sz:11,color:{rgb:"000000"}}});
    paint(wsCuadro,4,1,4,3,{fill:solid("4F81BD"),font:{bold:true,color:{rgb:"000000"}},alignment:{vertical:"center"}});
    if(routes.length) paint(wsCuadro,5,1,4+routes.length,3,{fill:solid("4F81BD"),font:{bold:true,color:{rgb:"FFFFFF"}}});
    for(let r=5;r<=4+routes.length;r++){
      for(const col of ["B","C"]) setCell(wsCuadro,col+r,{numFmt:"#,##0.000;[Red]-#,##0.000;-"});
    }
    wsCuadro["!cols"]=[{wch:25},{wch:20},{wch:20}];
    wsCuadro["!rows"]=[{hpt:27}];
    XLSX.utils.book_append_sheet(wb,wsCuadro,"Cuadro General");

    // Datos TTII: mismas columnas, filtros, anchos y tres decimales del original.
    const headers=Object.keys(data[0]);
    const dataRows=[headers,...data.map(r=>headers.map(h=>r[h]??""))];
    const wsData=make(dataRows);
    paint(wsData,1,1,1,headers.length,{
      fill:solid("1F4E78"),
      font:{bold:true,color:{rgb:"FFFFFF"}},
      alignment:{vertical:"center",wrapText:true}
    });
    if(data.length){
      paint(wsData,2,1,2+data.length,headers.length,{border:edge});
      for(let r=2;r<=1+data.length;r++){
        const rowFill=(r-1)%2===0?"DCE6F2":"FFFFFF";
        paint(wsData,r,1,r,headers.length,{fill:solid(rowFill),border:edge});
      }
    }
    const weightCol=headers.indexOf("Peso TN");
    if(weightCol>=0){
      for(let r=1;r<dataRows.length;r++){
        const addr=XLSX.utils.encode_cell({r,c:weightCol});
        if(wsData[addr]) wsData[addr].z="#,##0.000;[Red]-#,##0.000;-";
      }
    }
    wsData["!cols"]=headers.map((h,c)=>{
      let max=String(h).length;
      for(const row of dataRows.slice(1)) max=Math.max(max,String(row[c]??"").length);
      return {wch:Math.min(max+3,35)};
    });
    wsData["!autofilter"]={ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:data.length,c:headers.length-1}})};
    wsData["!freeze"]={xSplit:0,ySplit:1,topLeftCell:"A2",activePane:"bottomLeft",state:"frozen"};
    XLSX.utils.book_append_sheet(wb,wsData,"Datos TTII");

    return {wb,rows:data.length,routes:routes.length};
  }
  async function runTTNN(){
    const btn=$("runTTNN");btn.disabled=true;btn.textContent="PROCESANDO…";
    setProgress(2,"Iniciando proceso TTNN","EJECUTANDO");
    try{
      log("Iniciando proceso de entregas pendientes TTNN.");
      await paintStep();
      setProgress(12,"Leyendo archivo VL06F");
      log("Abriendo y leyendo estructura del archivo VL06F…");
      const vl=await readExcel($("vl06fFile").files[0]);
      setProgress(28,"Leyendo archivo RECO");
      log("VL06F cargado: "+vl.length+" filas. Leyendo archivo RECO…");
      const reco=await readExcel($("recoFile").files[0]);
      setProgress(45,"Validando y cruzando pedidos");
      log("RECO cargado: "+reco.length+" filas. Validando columnas y cruzando pedidos…");
      await paintStep();
      const out=processTTNN(vl,reco);
      setProgress(78,"Generando hojas del reporte");
      log("Cruce y clasificación completados. Preparando libro Excel y sus hojas…");
      await paintStep();
      const now=new Date(), pad=n=>String(n).padStart(2,"0");
      const stamp=now.getFullYear()+pad(now.getMonth()+1)+pad(now.getDate())+"_"+pad(now.getHours())+pad(now.getMinutes())+pad(now.getSeconds());
      await download(out.wb,"Reporte_Entregas_Clasificado_"+stamp+".xlsx");
      setProgress(100,"Reporte exportado correctamente","COMPLETADO");
      $("ttnnStatus").textContent=out.rows+" filas VL06F · "+out.reco+" registros RECO considerados ("+out.recoUnique+" pedidos distintos) · "+out.valid+" líneas válidas";
      log("Proceso TTNN finalizado. Reporte exportado con 8 hojas.");
    }catch(e){
      setProgress(0,"Proceso detenido por error","ERROR");
      log(e.message,"error");$("ttnnStatus").textContent=e.message;alert(e.message);
    }finally{btn.disabled=false;btn.textContent="GENERAR REPORTE TTNN";}
  }
  async function runTTII(){
    const btn=$("runTTII");btn.disabled=true;btn.textContent="PROCESANDO…";
    setProgress(2,"Iniciando proceso TTII","EJECUTANDO");
    try{
      log("Iniciando proceso de traslados internos TTII.");
      await paintStep();
      setProgress(18,"Leyendo archivo de traslados");
      log("Abriendo y leyendo estructura del archivo Excel…");
      const rows=await readExcel($("ttiiFile").files[0]);
      setProgress(42,"Validando registros y columnas");
      log("Archivo cargado: "+rows.length+" filas. Validando información requerida…");
      await paintStep();
      setProgress(65,"Agrupando rutas y toneladas");
      const out=processTTII(rows);
      log("Registros válidos: "+out.rows+". Rutas consolidadas: "+out.routes+".");
      setProgress(82,"Construyendo libro Excel");
      await paintStep();
      const inputFile=$("ttiiFile").files[0];
      const baseName=inputFile.name.replace(/\.[^.]+$/,"");
      await download(out.wb,baseName+"_FINAL.xlsx");
      setProgress(100,"Reporte exportado correctamente","COMPLETADO");
      $("ttiiStatus").textContent=out.rows+" registros procesados";
      log("Proceso TTII finalizado. Se generaron Cuadro General y Datos TTII.");
    }catch(e){
      setProgress(0,"Proceso detenido por error","ERROR");
      log(e.message,"error");$("ttiiStatus").textContent=e.message;alert(e.message);
    }finally{btn.disabled=false;btn.textContent="GENERAR REPORTE TTII";}
  }
  document.addEventListener("DOMContentLoaded",()=>{
    $("runTTNN")?.addEventListener("click",runTTNN);
    $("runTTII")?.addEventListener("click",runTTII);
    $("clearLogs")?.addEventListener("click",()=>{$("logs").textContent="CT> Consola limpia. Esperando una tarea…";setProgress(0,"Esperando ejecución","SISTEMA EN ESPERA");});
    ["vl06fFile","recoFile","ttiiFile"].forEach(id=>$(id)?.addEventListener("change",e=>{
      const el=$(id+"Name");if(el)el.textContent=e.target.files[0]?.name||"Ningún archivo seleccionado";
    }));
  });
})();