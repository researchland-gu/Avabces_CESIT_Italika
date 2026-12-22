"use strict";
// Funciones locales para identificar candidatos y guardar los XLSX producidos
// por el propio motor (ZIP_STORED). Nunca realizan solicitudes de red.
(() => {
  const prefijos = {estatus:"bdd con estatus",entrevistas:"bdd de entrevistas",codificacion:"cod bdd ipn"};
  function clasificar(nombre) {
    if(typeof nombre!=="string" || !/\.xlsx$/i.test(nombre) || nombre.startsWith("~$") || nombre.startsWith("."))return null;
    const n=nombre.slice(0,-5).toLowerCase().replace(/[_-]+/g," ").replace(/\s+/g," ").trim();
    for(const [rol,p] of Object.entries(prefijos)) if(n===p||n.startsWith(p+" "))return rol;
    if((n.startsWith("consolidado cesit dashboard")||n.startsWith("consolidado dashboard"))&&!n.includes("formulado"))return "dashboard";
    if(n.startsWith("base de clientes"))return "clientes";
    return null;
  }
  function candidatosCarpeta(files){
    return Array.from(files).filter(f=>{
      // Reproduce el glob de la carpeta de escritorio: no busca en subcarpetas.
      const ruta=f.webkitRelativePath||"";
      return (!ruta||ruta.split("/").length===2)&&clasificar(f.name);
    }).map(file=>({rol:clasificar(file.name),file}));
  }
  function combinar(candidatos,manuales){
    return [...candidatos.filter(x=>!manuales[x.rol]),...Object.entries(manuales).filter(([,file])=>file).map(([rol,file])=>({rol,file}))];
  }
  function nombreSeguro(n){
    return typeof n==="string"&&/^[^<>:"/\\|?*\x00-\x1f\x7f]{1,195}\.xlsx$/i.test(n)&&!n.startsWith(".")&&!n.startsWith("~$");
  }
  async function entradasZip(blob, reportes){
    const esperados=new Set(Object.values(reportes));
    const vistos=new Set(), entradas=[];
    let pos=0, central=false;
    while(pos+4<=blob.size){
      const h=new DataView(await blob.slice(pos,Math.min(pos+30,blob.size)).arrayBuffer());
      const firma=h.getUint32(0,true);
      if(firma===0x02014b50){central=true;break;}
      if(firma!==0x04034b50||h.byteLength<30)throw Error("Estructura del ZIP inesperada.");
      const flags=h.getUint16(6,true), metodo=h.getUint16(8,true), comprimido=h.getUint32(18,true), original=h.getUint32(22,true);
      if((flags&9)||metodo!==0||comprimido!==original||comprimido===0||comprimido===0xffffffff)throw Error("El ZIP no permite extraer los Excel directamente.");
      const nombreLen=h.getUint16(26,true), extraLen=h.getUint16(28,true);
      const inicio=pos+30+nombreLen+extraLen, fin=inicio+comprimido;
      if(fin>blob.size||nombreLen===0)throw Error("ZIP incompleto.");
      const n=new TextDecoder("utf-8",{fatal:true}).decode(await blob.slice(pos+30,pos+30+nombreLen).arrayBuffer());
      if(!nombreSeguro(n)||!esperados.has(n)||vistos.has(n))throw Error("Nombre de resultado no válido o duplicado.");
      vistos.add(n);entradas.push({nombre:n,datos:blob.slice(inicio,fin,"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")});pos=fin;
      if(entradas.length>esperados.size)throw Error("Cantidad de archivos inesperada.");
    }
    if(!central||entradas.length!==esperados.size)throw Error("El ZIP no contiene todos los reportes esperados.");
    return entradas;
  }
  function nombreCorte(c){
    const d=new Date(),pad=n=>String(n).padStart(2,"0");
    const fecha=d.getFullYear()+pad(d.getMonth()+1)+pad(d.getDate())+"_"+pad(d.getHours())+pad(d.getMinutes())+pad(d.getSeconds())+"_"+String(d.getMilliseconds()).padStart(3,"0");
    return "Avances_CESIT_"+c.anio+"-"+pad(c.mes)+"_S"+c.semana+"_"+fecha;
  }
  async function guardarResultados(dir,blob,r){
    const entradas=await entradasZip(blob,r.reportes);
    // Un identificador aleatorio evita reutilizar carpetas de otros cortes.
    const nombre=nombreCorte(r.corte)+"_"+crypto.randomUUID().slice(0,8);
    try {await dir.getDirectoryHandle(nombre);throw Error("Ya existe esa carpeta; no se sobrescribió nada.");}
    catch(e){if(e.name!=="NotFoundError")throw e;}
    const sub=await dir.getDirectoryHandle(nombre,{create:true});
    let escritos=0;
    try{
      for(const {nombre,datos} of entradas){
        try {await sub.getFileHandle(nombre);throw Error("El archivo ya existe.");}
        catch(e){if(e.name!=="NotFoundError")throw e;}
        const fichero=await sub.getFileHandle(nombre,{create:true});
        const w=await fichero.createWritable();
        try{await w.write(datos);await w.close();}catch(e){try{await w.abort()}catch(_){}throw e;}
        escritos++;
      }
    }catch(e){throw Error("Guardados "+escritos+" de "+entradas.length+" en "+nombre+". "+(e.message||e));}
    return {nombre,escritos};
  }
  globalThis.CESITCarpetas={clasificar,candidatosCarpeta,combinar,entradasZip,nombreCorte,guardarResultados};
})();
