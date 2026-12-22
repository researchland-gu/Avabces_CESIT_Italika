"use strict";
(() => {
  const id = x => document.getElementById(x);
  const roles=["estatus","entrevistas","codificacion","dashboard","clientes"];
  const {clasificar,candidatosCarpeta,combinar,nombreCorte,guardarResultados}=CESITCarpetas;
  let candidatos=[], manuales={}, directorioResultados=null, guardando=false, nombreCarpeta="", guardado=null;
  const reports=["BDD CESIT Acumulada","Carga Portal ITALIKA","BDD CESIT Codificada","Consolidado Dashboard","Mapa ITALIKA"];
  const meses=["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"];
  const metas=[...document.querySelectorAll("[data-marca]")];
  let worker=null, listo=false, ocupado=false, resultado=null, zip=null, urlBlob=null, reloj=null;

  function descartarZIP(){zip=null;if(urlBlob){URL.revokeObjectURL(urlBlob);urlBlob=null;}}
  function textoDetalle(lineas, estado=""){
    id("detalle").className="execution-box "+estado;
    id("detalle").replaceChildren(...lineas.map(texto => {const p=document.createElement("p");p.textContent=texto;return p;}));
  }
  function archivosElegidos(){return combinar(candidatos,manuales);}
  function actualizarTarjetas(seleccion={}){
    const archivos=archivosElegidos();
    id("nombre_bases").textContent=nombreCarpeta?nombreCarpeta+" · "+candidatos.filter(x=>["estatus","entrevistas","codificacion"].includes(x.rol)).length+" archivos de bases":"Seleccionar";
    for(const rol of ["dashboard","clientes"]){
      const posibles=archivos.filter(x=>x.rol===rol);
      id("nombre_"+rol).textContent=manuales[rol]?.name||seleccion[rol]||(posibles.length===1?posibles[0].file.name:posibles.length>1?posibles.length+" candidatos · por detectar":"Seleccionar");
    }
    id("nombre_resultados").textContent=directorioResultados?(guardado?directorioResultados.name+" / "+guardado.nombre:directorioResultados.name):"Seleccionar";
    }
    function controles(){
    const habilitado=listo&&!ocupado&&!guardando;
    ["bases","dashboard","clientes"].forEach(r=>{id(r).disabled=!habilitado;id("elegir_"+r).disabled=!habilitado;});
    id("elegir_resultados").disabled=!habilitado;
    metas.forEach(m=>m.disabled=!habilitado);
    const presentes=new Set(archivosElegidos().map(a=>a.rol));
    id("detectar").disabled=id("generar").disabled=!habilitado||roles.some(r=>!presentes.has(r));
    id("preparar").disabled=!!worker;
    id("preparar").hidden=!!worker;
    id("preparacion").hidden=listo;
    id("descargar").disabled=!zip||ocupado||guardando;
    id("limpiar").disabled=guardando;
  }
  async function guardarEnCarpeta(){
    if(!directorioResultados||!zip||!resultado?.corte||guardando)return;
    guardando=true;controles();
    id("progreso_texto").textContent="Guardando archivos en la carpeta de resultados…";
    try{
      guardado=await guardarResultados(directorioResultados,zip,resultado);
      const p=document.createElement("p");p.textContent="Se guardaron "+guardado.escritos+" archivos Excel en "+guardado.nombre+".";id("detalle").append(p);
    }catch(e){
      const p=document.createElement("p");p.textContent="No se completó la escritura en la carpeta: "+(e.message||e)+". El ZIP sigue disponible.";id("detalle").append(p);
    }finally{
      guardando=false;
      id("progreso_texto").textContent=resultado.estado==="parcial"?"Procesamiento parcial":"Procesamiento finalizado";
      actualizarTarjetas(resultado.archivos_seleccionados);controles();
    }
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
    textoDetalle(lineas,estado);actualizarTarjetas(r?.archivos_seleccionados);controles();
  }
  function reset(message="Sesión limpiada. Prepara el motor para comenzar de nuevo."){
    clearTimeout(reloj);reloj=null;
    if(worker)worker.terminate();worker=null;listo=false;ocupado=false;
    ["bases","dashboard","clientes"].forEach(r=>id(r).value="");candidatos=[];manuales={};nombreCarpeta="";directorioResultados=null;guardado=null;metas.forEach(m=>m.value="");
    descartarZIP();id("estado_motor").textContent=message;
    dibujar({estado:"espera",mensaje:message});
  }
  function iniciar(){
    if(worker)return;
    descartarZIP();ocupado=true;controles();id("estado_motor").textContent="Preparando motor…";
    try {
      worker=new Worker("worker.js",{type:"module"});
      worker.onmessage=async e=>{
        const m=e.data;
        if(m.tipo==="progreso"){
          if(!listo)id("estado_motor").textContent=m.texto;else textoDetalle([m.texto],"procesando");
        }else if(m.tipo==="listo"){
          clearTimeout(reloj);listo=true;ocupado=false;
          id("estado_motor").textContent="Motor preparado · openpyxl "+m.version+". Selecciona la carpeta de bases para continuar.";
          controles();
        }else if(m.tipo==="fallo_inicio"){reset(m.texto);}
        else if(m.tipo==="resultado"){
          clearTimeout(reloj);ocupado=false;descartarZIP();
          if(m.buffer)zip=new Blob([m.buffer],{type:"application/zip"});
          guardado=null;dibujar(m.resultado);
          if(zip&&directorioResultados)await guardarEnCarpeta();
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
    const archivos=archivosElegidos();
    if(roles.some(rol=>!archivos.some(a=>a.rol===rol)))return;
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
    if(ocupado||guardando)return;descartarZIP();guardado=null;
    const faltan=roles.filter(r=>!archivosElegidos().some(a=>a.rol===r));
    const nombres={estatus:"BDD con estatus",entrevistas:"BDD de entrevistas",codificacion:"COD BDD IPN",dashboard:"Consolidado Dashboard",clientes:"Base de clientes"};
    dibujar({estado:"espera",mensaje:faltan.length?"Faltan: "+faltan.map(r=>nombres[r]).join(", ")+".":"Bases localizadas. Detecta o genera el corte."});
  }
  id("preparar").addEventListener("click",iniciar);
  id("detectar").addEventListener("click",()=>lanzar("detectar"));
  id("generar").addEventListener("click",()=>lanzar("generar"));
  id("elegir_bases").addEventListener("click",()=>id("bases").click());
  id("bases").addEventListener("change",()=>{
    const files=Array.from(id("bases").files);
    nombreCarpeta=files[0]?.webkitRelativePath?.split("/")[0]||"Carpeta seleccionada";
    candidatos=candidatosCarpeta(files);
    // Una nueva carpeta inicia una selección independiente: evita mezclar
    // el consolidado o catálogo manual de un corte anterior por accidente.
    manuales={};id("dashboard").value="";id("clientes").value="";
    cambio();
  });
  for(const rol of ["dashboard","clientes"]){
    id("elegir_"+rol).addEventListener("click",()=>id(rol).click());
    id(rol).addEventListener("change",()=>{
      const file=id(rol).files[0];if(!file)return;
      if(clasificar(file.name)!==rol){
        id(rol).value="";
        textoDetalle(["El archivo seleccionado no corresponde a "+(rol==="dashboard"?"Consolidado Dashboard":"Base de clientes")+". Conserva el nombre original."],"error");return;
      }
      manuales[rol]=file;cambio();
    });
  }
  id("elegir_resultados").addEventListener("click",async()=>{
    if(ocupado||guardando)return;
    if(typeof window.showDirectoryPicker!=="function"){
      textoDetalle(["Tu navegador no permite seleccionar una carpeta de escritura. Puedes utilizar Descargar resultados ZIP."],"error");return;
    }
    try{
      directorioResultados=await window.showDirectoryPicker({mode:"readwrite"});
      guardado=null;actualizarTarjetas(resultado?.archivos_seleccionados);
      if(zip)await guardarEnCarpeta();
    }catch(e){
      if(e.name==="AbortError")return;
      textoDetalle(["No se pudo acceder a la carpeta de resultados. Puedes descargar el ZIP."],"error");
    }
  });
  metas.forEach(m=>m.addEventListener("change",cambio));
  id("limpiar").addEventListener("click",()=>{reset(); iniciar();});
  id("tema").addEventListener("click",()=>{const root=id("cesit-root");const light=root.dataset.theme==="light";root.dataset.theme=light?"dark":"light";id("tema").textContent=light?"Modo claro":"Modo oscuro";});
  id("descargar").addEventListener("click",()=>{
    if(!zip||!resultado?.corte)return;
    const c=resultado.corte;
    if(urlBlob)URL.revokeObjectURL(urlBlob);urlBlob=URL.createObjectURL(zip);
    const a=document.createElement("a");a.href=urlBlob;a.download=nombreCorte(c)+".zip";
    document.body.append(a);a.click();a.remove();
  });
  window.addEventListener("pagehide",()=>{if(worker)worker.terminate();descartarZIP();});
  dibujar(null);
  iniciar();
})();
