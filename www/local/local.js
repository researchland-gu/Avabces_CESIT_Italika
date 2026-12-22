"use strict";
(() => {
  const id = x => document.getElementById(x);
  const roles=["estatus","entrevistas","codificacion","dashboard","clientes"];
  const reports=["BDD CESIT Acumulada","Carga Portal ITALIKA","BDD CESIT Codificada","Consolidado Dashboard","Mapa ITALIKA"];
  const meses=["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"];
  const metas=[...document.querySelectorAll("[data-marca]")];
  let worker=null, listo=false, ocupado=false, resultado=null, zip=null, urlBlob=null, reloj=null;

  function descartarZIP(){zip=null;if(urlBlob){URL.revokeObjectURL(urlBlob);urlBlob=null;}}
  function textoDetalle(lineas, estado=""){
    id("detalle").className="execution-box "+estado;
    id("detalle").replaceChildren(...lineas.map(texto => {const p=document.createElement("p");p.textContent=texto;return p;}));
  }
  function controles(){
    const habilitado=listo&&!ocupado;
    roles.forEach(r=>{id(r).disabled=!habilitado;document.querySelector(`[data-elegir="${r}"]`).disabled=!habilitado;});
    metas.forEach(m=>m.disabled=!habilitado);
    id("detectar").disabled=id("generar").disabled=!habilitado||roles.some(r=>id(r).files.length!==1);
    id("preparar").disabled=!!worker;
    id("preparar").hidden=!!worker;
    id("preparacion").hidden=listo;
    id("motor_badge").textContent=listo?"MOTOR LOCAL LISTO":ocupado?"PREPARANDO MOTOR":"MOTOR NO INICIADO";
    id("descargar").disabled=!zip||ocupado;
  }
  function dibujar(r){
    resultado=r;
    const estado=r?.estado||"espera", c=r?.corte, n=Object.keys(r?.reportes||{}).length;
    id("periodo").textContent=c?meses[c.mes-1]+" "+c.anio:"Periodo del corte";
    id("ola").textContent=c?c.ola:"—";id("semana").textContent=c?c.semana:"—";
    id("conteo").textContent=r?.entrevistas??"—";
    const rotulos={espera:"Sin detectar",procesando:"Procesando",detectado:"Detectado",completado:"Validado",parcial:"Parcial",error:"Error"};
    id("rotulo").textContent=rotulos[estado]||estado;
    id("rotulo").className="status-pill "+(["completado","detectado"].includes(estado)?"ok":(["parcial","error"].includes(estado)?"warn":"idle"));
    const textos={espera:"En espera",procesando:"Procesando en este equipo…",detectado:"Corte detectado",error:"Error de procesamiento",completado:"Procesamiento finalizado",parcial:"Procesamiento parcial"};
    id("progreso_texto").textContent=textos[estado]||estado;
    id("porcentaje").textContent=estado==="procesando"?"En curso":n*20+"%";
    if(estado==="procesando")id("progreso").removeAttribute("value");else id("progreso").value=n*20;
    id("progress-label").className="progress-label "+(estado==="completado"?"success":(["parcial","error"].includes(estado)?"warning":""));
    id("cantidad").textContent=n+" de 5";
    id("lista").replaceChildren(...reports.map(nombre=>{
      const fila=document.createElement("div"),texto=document.createElement("span"),st=document.createElement("span");
      fila.className="report-row";
      texto.textContent=nombre+(nombre==="BDD CESIT Codificada"?" (previa)":"");
      const generado=Object.hasOwn(r?.reportes||{},nombre);
      st.textContent=generado?"Generado":estado==="parcial"?"No generado":"Pendiente";
      st.className="report-state "+(generado?"ok":estado==="parcial"?"warn":"idle");
      fila.append(texto,st);return fila;
    }));
    const lineas=[r?.mensaje||"Preparando motor de procesamiento."];
    if(["completado","parcial"].includes(estado)){
      lineas.push("Entrevistas acumuladas: "+r.entrevistas+" · Semanales: "+r.semanales);
      lineas.push("Dashboard: "+r.historicas+" anteriores + "+r.nuevas+" nuevas = "+r.total+" totales");
      lineas.push(estado==="completado"?"Mapa ITALIKA: "+r.mapa+" entrevistas con CP válido.":"Mapa ITALIKA omitido. "+(r.sin_cp?"Sin C.P.: "+r.sin_cp+". ":"")+(r.motivo_mapa||""));
      lineas.push("Documentos generados: "+n+" de 5. Codificada: vista previa. Sin envíos reales.");
      if(!r.metas_proporcionadas)lineas.push("Metas no capturadas: se dejan en blanco.");
    }
    textoDetalle(lineas,estado);controles();
  }
  function reset(message="Sesión limpiada. Prepara el motor para comenzar de nuevo."){
    clearTimeout(reloj);reloj=null;
    if(worker)worker.terminate();worker=null;listo=false;ocupado=false;
    roles.forEach(r=>{id(r).value="";document.querySelector(`[data-nombre="${r}"]`).textContent="Sin archivo";});metas.forEach(m=>m.value="");
    descartarZIP();id("estado_motor").textContent=message;
    dibujar({estado:"espera",mensaje:message});
  }
  function iniciar(){
    if(worker)return;
    descartarZIP();ocupado=true;controles();id("estado_motor").textContent="Preparando motor…";
    try {
      worker=new Worker("worker.js",{type:"module"});
      worker.onmessage=e=>{
        const m=e.data;
        if(m.tipo==="progreso"){
          if(!listo)id("estado_motor").textContent=m.texto;else textoDetalle([m.texto],"procesando");
        }else if(m.tipo==="listo"){
          clearTimeout(reloj);listo=true;ocupado=false;
          id("estado_motor").textContent="Motor preparado · openpyxl "+m.version+". Selecciona las cinco bases para continuar.";
          controles();
        }else if(m.tipo==="fallo_inicio"){reset(m.texto);}
        else if(m.tipo==="resultado"){
          clearTimeout(reloj);ocupado=false;descartarZIP();
          if(m.buffer)zip=new Blob([m.buffer],{type:"application/zip"});
          dibujar(m.resultado);
        }
      };
      worker.onerror=()=>reset("El navegador no pudo ejecutar el motor. Revisa la compatibilidad o usa la aplicación de escritorio.");
      worker.postMessage({tipo:"iniciar"});
      reloj=setTimeout(()=>reset("El motor no inició en 3 minutos. Revisa la conexión y vuelve a preparar."),180000);
      controles();
    }catch(e){reset("No se pudo iniciar el motor local.");}
  }
  function lanzar(accion){
    if(!listo||ocupado)return;
    const archivos=roles.map(rol=>({rol,file:id(rol).files[0]}));
    if(archivos.some(a=>!a.file))return;
    const values={};
    if(metas.some(x=>x.value!=="")){
      if(metas.some(x=>x.value===""||!x.checkValidity()||!Number.isInteger(Number(x.value)))) {
        textoDetalle(["Completa las cuatro metas con números enteros válidos."],"error");return;
      }metas.forEach(x=>values[x.dataset.marca]=Number(x.value));
    }
    descartarZIP();ocupado=true;
    dibujar({estado:"procesando",mensaje:"Preparando los archivos dentro de tu equipo…"});
    worker.postMessage({tipo:"procesar",accion,archivos,metas:values});
    reloj=setTimeout(()=>reset("Se excedió el tiempo de 15 minutos. El navegador canceló la ejecución; intenta con un equipo de mayor capacidad."),900000);
  }
  function cambio(){
    if(ocupado)return;descartarZIP();dibujar({estado:"espera",mensaje:"Entradas modificadas. Detecta o genera el corte de nuevo."});
  }
  id("preparar").addEventListener("click",iniciar);
  id("detectar").addEventListener("click",()=>lanzar("detectar"));
  id("generar").addEventListener("click",()=>lanzar("generar"));
  roles.forEach(r=>{
    document.querySelector(`[data-elegir="${r}"]`).addEventListener("click",()=>id(r).click());
    id(r).addEventListener("change",()=>{
      const nombre=document.querySelector(`[data-nombre="${r}"]`);
      nombre.textContent=id(r).files[0]?.name||"Sin archivo";
      nombre.title=nombre.textContent;
      cambio();
    });
  });metas.forEach(m=>m.addEventListener("change",cambio));
  id("limpiar").addEventListener("click",()=>{reset(); iniciar();});
  id("tema").addEventListener("click",()=>{const root=id("cesit-root");const light=root.dataset.theme==="light";root.dataset.theme=light?"dark":"light";id("tema").textContent=light?"Modo claro":"Modo oscuro";});
  id("descargar").addEventListener("click",()=>{
    if(!zip||!resultado?.corte)return;
    const c=resultado.corte, d=new Date(), pad=n=>String(n).padStart(2,"0"), fecha=d.getFullYear()+pad(d.getMonth()+1)+pad(d.getDate())+"_"+pad(d.getHours())+pad(d.getMinutes())+pad(d.getSeconds())+"_"+String(d.getMilliseconds()).padStart(3,"0");
    if(urlBlob)URL.revokeObjectURL(urlBlob);urlBlob=URL.createObjectURL(zip);
    const a=document.createElement("a");a.href=urlBlob;a.download="Avances_CESIT_"+c.anio+"-"+String(c.mes).padStart(2,"0")+"_S"+c.semana+"_"+fecha+".zip";
    document.body.append(a);a.click();a.remove();
  });
  window.addEventListener("pagehide",()=>{if(worker)worker.terminate();descartarZIP();});
  dibujar(null);
  iniciar();
})();
