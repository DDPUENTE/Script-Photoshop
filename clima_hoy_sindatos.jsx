/** ===== CLIMA HOY (template nuevo) — iconos exactos + VIAJERO/MAPA/TARDE ajustados ===== */
(function(){
// ---- CARGA DATOS ----
var scriptFile = File($.fileName);
var scriptFolder = scriptFile.parent;
$.evalFile(File(scriptFolder + "/datosDelDia.jsx"));
if (!String.prototype.trim){ String.prototype.trim = function(){ return (this + "").replace(/^\s+|\s+$/g,""); }; }

// ================== CONFIG ==================
var ROOT_ARTBOARD = "Mesa de trabajo 1";
var SOLO_SECCIONES = null; // p.ej. ["HOY"]

var FONDOS = { grupo:"FONDOS", fondoPrincipal:"FONDO 1", fondoRegiones:"FONDO REGIONES" };

var HOY_CFG = {
  textos:{
    alta:"HOY/INFORMACIÓN/ALTA",
    baja:"HOY/INFORMACIÓN/BAJA",
    extra:"HOY/INFORMACIÓN/EXTRA",
    precip:"HOY/INFORMACIÓN/INFO PRECIPITACION",
    viento:"HOY/INFORMACIÓN/INFO VIENTO"
  },
  iconosCarpeta:"HOY/ICONOS"
};
var HORAS_CFG = [
  { tempPath:"PRÓXIMAS HORAS/INFORMACIÓN/8 AM/TEMPERATURA",  iconFolder:"PRÓXIMAS HORAS/ICONOS/8 AM"  },
  { tempPath:"PRÓXIMAS HORAS/INFORMACIÓN/10 AM/TEMPERATURA", iconFolder:"PRÓXIMAS HORAS/ICONOS/10 AM" },
  { tempPath:"PRÓXIMAS HORAS/INFORMACIÓN/12 PM/TEMPERATURA", iconFolder:"PRÓXIMAS HORAS/ICONOS/12 PM" }
];
var DIAS_CFG = [
  { base:"PRÓXIMOS DÍAS/INFORMACIÓN/DIA 1", nombre:"DIA 1 NOMBRE", iconFolder:"ICONOS DIA 1" },
  { base:"PRÓXIMOS DÍAS/INFORMACIÓN/DIA 2", nombre:"DIA 2 NOMBRE", iconFolder:"ICONOS DIA 2" },
  { base:"PRÓXIMOS DÍAS/INFORMACIÓN/DIA 3", nombre:"DIA 3 NOMBRE", iconFolder:"ICONOS DIA 3" }
];

// Regiones esperadas (nombres de carpetas top-level)
var REGIONES = ["NORTE","CARBONIFERA","CENTRO","LAGUNA","SURESTE"];

// ================== UTILS ==================
function full(p){ return ROOT_ARTBOARD ? (ROOT_ARTBOARD + "/" + p) : p; }
function _trim(s){ return (s==null?"":(s+"")).replace(/^\s+|\s+$/g,""); }

// normalizador (mayúsculas, sin acentos/puntos/espacios)
function normalizeKey(s){
  var n = _trim(s+"").toUpperCase();
  // reemplazo de acentos y Ñ
  var from = "ÁÉÍÓÚÜÑ.", to = "AEIOUUNX ";
  for (var i=0;i<from.length;i++){ n = n.replace(new RegExp(from[i],"g"), to[i]); }
  n = n.replace(/[^\w]/g,""); // quita espacios y símbolos
  return n;
}

function getByPath(path){
  var parts=path.split("/"), cur=app.activeDocument;
  for (var i=0;i<parts.length;i++){
    var name=parts[i], found=null;
    for (var a=0;a<cur.layerSets.length;a++) if (cur.layerSets[a].name===name){ found=cur.layerSets[a]; break; }
    if (!found && cur.artLayers) for (var b=0;b<cur.artLayers.length;b++) if (cur.artLayers[b].name===name){ found=cur.artLayers[b]; break; }
    if (!found) throw new Error("No se encontró: " + path);
    cur = found;
  }
  return cur;
}
function getOrNull(path){ try{ return getByPath(path); }catch(e){ return null; } }
function setTexto(path, txt){ var l=getByPath(full(path)); if(!l.textItem) throw new Error("No es texto: "+path); l.textItem.contents=txt; }

// --------- ICONOS: match EXACTO con tolerancia de “copia” al final ---------
function canonicalIcon(name){
  var n = normalizeKey(name);
  // quita COPIA opcional al final
  n = n.replace(/COPIA(\d+)?$/,"");
  return n;
}
function mapIcono(s){
  var n = normalizeKey(s);
  if (n==="SOLEADO"||n==="SOL") return "SOL";
  if (n==="LLUVIA") return "LLUVIA";
  if (n==="NUBLADOPARCIALMENTE"||n==="PARCIALMENTENUBLADO") return "PARCIALMENTE NUBLADO";
  if (n==="NUBLADO") return "NUBLADO";
  if (n==="TORMENTAELECTRICA"||n==="TORMENTAELÉCTRICA"||n==="TORMENTAELCTRICA") return "RAYOS";
  if (n==="LLUVIACONNIEVE") return "LLUVIA CON NIEVE";
  if (n==="NIEVE"||n==="NEVADA") return "NEVADA";
  if (n==="NUBESYCLAROS") return "NUBES Y CLAROS";
  return s+""; // fallback
}
function activarUnicoIconoEnCarpeta(carpetaPath, nombreIcono){
  var grupo = getOrNull(full(carpetaPath));
  if (!grupo) return;
  var target = canonicalIcon(mapIcono(nombreIcono));
  function rec(container){
    container.visible = true; // carpeta madre encendida
    for (var i=0;i<container.artLayers.length;i++){
      var lyr = container.artLayers[i];
      var isTarget = (canonicalIcon(lyr.name) === target);
      lyr.visible = isTarget;
    }
    for (var j=0;j<container.layerSets.length;j++) rec(container.layerSets[j]);
  }
  rec(grupo);
}

// buscar subcarpeta de ciudad por “mejor aproximación”
function findCityFolder(parentSet, cityName){
  if (!parentSet) return null;
  var want = normalizeKey(cityName);
  var best = null, bestScore = -1;
  for (var i=0;i<parentSet.layerSets.length;i++){
    var ls = parentSet.layerSets[i];
    var key = normalizeKey(ls.name);
    var score = 0;
    if (key === want) score = 3;
    else if (key.indexOf(want)===0 || want.indexOf(key)===0) score = 2; // prefijo
    else if (key.indexOf(want)>=0 || want.indexOf(key)>=0) score = 1;   // contiene
    if (score > bestScore){ bestScore = score; best = ls; if (score===3) break; }
  }
  return best;
}

// ---- visibilidad top-level (rápida) ----
function hideTopLevel(){
  var root=getByPath(ROOT_ARTBOARD);
  for (var i=0;i<root.artLayers.length;i++) root.artLayers[i].visible=false;
  for (var j=0;j<root.layerSets.length;j++) root.layerSets[j].visible=false;
}
function arrHas(arr,val){ for (var i=0;i<arr.length;i++){ if(arr[i]===val) return true; } return false; }
function showOnlyTopLevel(names){
  hideTopLevel();
  var root=getByPath(ROOT_ARTBOARD);
  for (var j=0;j<root.layerSets.length;j++){
    var ls=root.layerSets[j];
    if (arrHas(names, ls.name)) ls.visible=true;
  }
}

// ---- EXPORT PNG ----
function exportarPNG(name, folder){
  var f=new File(folder + "/" + name + ".png");
  var o=new ExportOptionsSaveForWeb();
  o.format=SaveDocumentType.PNG; o.PNG8=false; o.transparency=true; o.quality=100;
  app.activeDocument.exportDocument(f, ExportType.SAVEFORWEB, o);
}

// ================== RELLENO ==================
function rellenarHOY(){
  setTexto(HOY_CFG.textos.alta, hoyAlta);
  setTexto(HOY_CFG.textos.baja, hoyBaja);
  setTexto(HOY_CFG.textos.extra, hoyExtra);
  setTexto(HOY_CFG.textos.precip, hoyPrecipitacion);
  setTexto(HOY_CFG.textos.viento, hoyViento);
  activarUnicoIconoEnCarpeta(HOY_CFG.iconosCarpeta, hoyIcono);
}

function rellenarHoras(){
  for (var i=0;i<HORAS_CFG.length && i<horas.length;i++){
    setTexto(HORAS_CFG[i].tempPath, horas[i].temp);
    activarUnicoIconoEnCarpeta(HORAS_CFG[i].iconFolder, horas[i].icono);
  }
}

function rellenarDias(){
  for (var i=0;i<DIAS_CFG.length && i<dias.length;i++){
    var b=DIAS_CFG[i].base, d=dias[i];
    setTexto(b+"/"+DIAS_CFG[i].nombre, d.nombre);
    setTexto(b+"/ALTA", d.alta);
    setTexto(b+"/BAJA", d.baja);
    var ex=getOrNull(full(b+"/EXTRA")); if (ex && ex.textItem) ex.textItem.contents=(d.extra||"");
    activarUnicoIconoEnCarpeta(b+"/"+DIAS_CFG[i].iconFolder, d.icono);
  }
}

// VIAJERO (VIAJERO/<CIUDAD>/ICONOS <CIUDAD>)
function rellenarViajero(){
  if (typeof viajero==="undefined" || !viajero) return;
  var raiz = getByPath(full("VIAJERO"));
  for (var i=0;i<viajero.length;i++){
    var v = viajero[i];
    // carpeta ciudad (normalmente mayúsculas, p.ej. DURANGO)
    var citySet = findCityFolder(raiz, v.ciudad);
    if (!citySet) continue;
    var alta = getOrNull(citySet.parent.name ? full("VIAJERO/"+citySet.name+"/ALTA") : null) || getOrNull(citySet + "/ALTA");
    var baja = getOrNull(full("VIAJERO/"+citySet.name+"/BAJA"));
    if (alta && alta.textItem) alta.textItem.contents = v.alta;
    if (baja && baja.textItem) baja.textItem.contents = v.baja;

    // etiqueta con nombre “Durango/Monterrey” dentro de la carpeta de ciudad
    var cityLabel = getOrNull(full("VIAJERO/"+citySet.name+"/"+v.ciudad));
    if (cityLabel && cityLabel.textItem) cityLabel.textItem.contents = v.ciudad;

    // iconos: "ICONOS <CIUDAD>"
    var iconsParent = getOrNull(full("VIAJERO/"+citySet.name+"/ICONOS " + normalizeKey(citySet.name)));
    if (!iconsParent){ // intenta exacto con nombre visual
      iconsParent = getOrNull(full("VIAJERO/"+citySet.name+"/ICONOS " + normalizeKey(v.ciudad)));
    }
    if (!iconsParent){
      // busca cualquier "ICONOS *" y matchea
      var cityFolder = getByPath(full("VIAJERO/"+citySet.name));
      for (var c=0;c<cityFolder.layerSets.length;c++){
        var cand = cityFolder.layerSets[c];
        if (normalizeKey(cand.name).indexOf("ICONOS")===0){ iconsParent=cand; break; }
      }
    }
    if (iconsParent) activarUnicoIconoEnCarpeta("VIAJERO/"+citySet.name+"/"+iconsParent.name, v.icono);
  }
}

// MAPA — INFO <CIUDAD> / ICONOS <CIUDAD>
function rellenarRegion_MAPA(regionName, arr){
  var regSet = getByPath(full("MAPA/"+regionName));
  for (var i=0;i<arr.length;i++){
    var c = arr[i];
    // INFO <CIUDAD>
    var infoParent = findCityFolder(regSet, "INFO " + c.ciudad);
    if (!infoParent){ // si no encuentra “INFO <CIUDAD>”, buscar carpeta “INFO *” y luego subcarpeta por ciudad
      // fallback: “INFO <CIUDAD>” puede venir como carpeta con nombre completo
      var tryName = "INFO " + normalizeKey(c.ciudad);
      for (var x=0;x<regSet.layerSets.length;x++){
        var cand = regSet.layerSets[x];
        if (normalizeKey(cand.name)===normalizeKey(tryName)){ infoParent=cand; break; }
      }
    }
    // si infoParent realmente es "INFO <CIUDAD>" la ALTA/BAJA están adentro
    var alta = infoParent ? getOrNull(full("MAPA/"+regionName+"/"+infoParent.name+"/ALTA")) : null;
    var baja = infoParent ? getOrNull(full("MAPA/"+regionName+"/"+infoParent.name+"/BAJA")) : null;

    // fallback a estructura vieja: <CIUDAD>/INFORMACIÓN
    if (!alta || !baja){
      var old = findCityFolder(regSet, c.ciudad);
      if (old){
        var a2 = getOrNull(full("MAPA/"+regionName+"/"+old.name+"/INFORMACIÓN/ALTA"));
        var b2 = getOrNull(full("MAPA/"+regionName+"/"+old.name+"/INFORMACIÓN/BAJA"));
        if (a2) alta=a2; if (b2) baja=b2;
      }
    }
    if (alta && alta.textItem) alta.textItem.contents = c.alta;
    if (baja && baja.textItem) baja.textItem.contents = c.baja;

    // ICONOS <CIUDAD>
    var iconsParent = findCityFolder(regSet, "ICONOS " + c.ciudad);
    if (!iconsParent){
      // fallback vieja: <CIUDAD>/ICONOS
      var oldCity = findCityFolder(regSet, c.ciudad);
      if (oldCity) iconsParent = getOrNull(full("MAPA/"+regionName+"/"+oldCity.name+"/ICONOS"));
    }
    if (iconsParent) activarUnicoIconoEnCarpeta("MAPA/"+regionName+"/"+iconsParent.name, c.icono);
  }
}

// TARDE REGIONES — INFORMACIÓN/<CIUDAD> y ICONOS/<CIUDAD>
function rellenarRegion_TARDE(regionName, arr){
  var baseSet = getByPath(full("TARDE REGIONES/"+regionName));
  var infoSet = getOrNull(full("TARDE REGIONES/"+regionName+"/INFORMACIÓN"));
  var iconSet = getOrNull(full("TARDE REGIONES/"+regionName+"/ICONOS"));
  for (var i=0;i<arr.length;i++){
    var c = arr[i];
    var infoCity = findCityFolder(infoSet, c.ciudad);
    if (infoCity){
      var a = getOrNull(full("TARDE REGIONES/"+regionName+"/INFORMACIÓN/"+infoCity.name+"/ALTA"));
      var b = getOrNull(full("TARDE REGIONES/"+regionName+"/INFORMACIÓN/"+infoCity.name+"/BAJA"));
      if (a && a.textItem) a.textItem.contents = c.alta;
      if (b && b.textItem) b.textItem.contents = c.baja;
    }
    var iconsCity = findCityFolder(iconSet, c.ciudad);
    if (iconsCity){
      activarUnicoIconoEnCarpeta("TARDE REGIONES/"+regionName+"/ICONOS/"+iconsCity.name, c.icono);
    }

    // Caso plano alternativo CENTRO/Monclova (si existe)
    if (regionName==="CENTRO" && normalizeKey(c.ciudad)===normalizeKey("MONCLOVA")){
      var a2=getOrNull(full("TARDE REGIONES/CENTRO/ALTA")); if(a2&&a2.textItem) a2.textItem.contents=c.alta;
      var b2=getOrNull(full("TARDE REGIONES/CENTRO/BAJA")); if(b2&&b2.textItem) b2.textItem.contents=c.baja;
      activarUnicoIconoEnCarpeta("TARDE REGIONES/CENTRO/ICONOS", c.icono);
    }
  }
}

// ================== EXPORTS ==================
function exportGrupoConFondo(grupoTop, fileName, usaFondo1, folder){
  showOnlyTopLevel([grupoTop, FONDOS.grupo]);
  var f1=getOrNull(full(FONDOS.grupo+"/"+FONDOS.fondoPrincipal));
  var fr=getOrNull(full(FONDOS.grupo+"/"+FONDOS.fondoRegiones));
  if (f1) f1.visible=!!usaFondo1;
  if (fr) fr.visible=!usaFondo1;
  exportarPNG(fileName, folder);
}
function exportMapaRegionConFondo(regionName, fileName, folder){
  showOnlyTopLevel(["MAPA"]);
  var mapaRoot=getByPath(full("MAPA"));
  for (var i=0;i<mapaRoot.layerSets.length;i++){
    var ls=mapaRoot.layerSets[i];
    ls.visible = (ls.name===regionName || ls.name==="MAPA Y FONDO");
  }
  exportarPNG(fileName, folder);
}
function exportTardeRegion(regionName, fileName, folder){
  showOnlyTopLevel(["TARDE REGIONES"]);
  var tardeRoot=getByPath(full("TARDE REGIONES"));
  for (var i=0;i<tardeRoot.layerSets.length;i++){
    var ls=tardeRoot.layerSets[i];
    ls.visible = (ls.name===regionName);
  }
  exportarPNG(fileName, folder);
}
function exportGrupoSinFondo(grupoTop, fileName, folder){
  showOnlyTopLevel([grupoTop]);
  exportarPNG(fileName, folder);
}

// plan
var EXPORTS = {
  conFondo: [
    { grupo:"HOY",            nombre:"HOY",            fondo1:true  },
    { grupo:"PRÓXIMAS HORAS", nombre:"PROXIMAS_HORAS", fondo1:true  },
    { grupo:"PRÓXIMOS DÍAS",  nombre:"PROXIMOS_DIAS",  fondo1:true  },
    { mapaRegion:"NORTE",       nombre:"NORTE"       },
    { mapaRegion:"CARBONIFERA", nombre:"CARBONIFERA" },
    { mapaRegion:"CENTRO",      nombre:"CENTRO"      },
    { mapaRegion:"LAGUNA",      nombre:"LAGUNA"      },
    { mapaRegion:"SURESTE",     nombre:"SURESTE"     },
    { grupo:"VIAJERO",          nombre:"VIAJERO",     fondo1:true  }
  ],
  sinFondo: [
    { grupo:"HOY",            nombre:"HOY"            },
    { grupo:"PRÓXIMAS HORAS", nombre:"PROXIMAS_HORAS" },
    { grupo:"PRÓXIMOS DÍAS",  nombre:"PROXIMOS_DIAS"  },
    { grupo:"VIAJERO",        nombre:"VIAJERO"        }
  ],
  tarde: [
    { region:"NORTE",       nombre:"TARDE_NORTE"       },
    { region:"CARBONIFERA", nombre:"TARDE_CARBONIFERA" },
    { region:"CENTRO",      nombre:"TARDE_CENTRO"      },
    { region:"LAGUNA",      nombre:"TARDE_LAGUNA"      },
    { region:"SURESTE",     nombre:"TARDE_SURESTE"     }
  ]
};

// ================== MAIN ==================
try{
  var carpetaConFondo = Folder.selectDialog("Selecciona carpeta: EXPORTS CON FONDO");
  var carpetaSinFondo = Folder.selectDialog("Selecciona carpeta: EXPORTS SIN FONDO");
  if(!carpetaConFondo || !carpetaSinFondo){ alert("No se seleccionaron ambas carpetas. Cancelado."); return; }

  // RELLENO
  if(!SOLO_SECCIONES || SOLO_SECCIONES.indexOf("HOY")>-1) rellenarHOY();
  if(!SOLO_SECCIONES || SOLO_SECCIONES.indexOf("PRÓXIMAS HORAS")>-1) rellenarHoras();
  if(!SOLO_SECCIONES || SOLO_SECCIONES.indexOf("PRÓXIMOS DÍAS")>-1) rellenarDias();
  if (typeof viajero !== "undefined" && (!SOLO_SECCIONES || SOLO_SECCIONES.indexOf("VIAJERO")>-1)) rellenarViajero();

  // MAPA
  if(!SOLO_SECCIONES || SOLO_SECCIONES.indexOf("MAPA")>-1){
    if (typeof norte   !== "undefined")   rellenarRegion_MAPA("NORTE", norte);
    if (typeof carbono !== "undefined")   rellenarRegion_MAPA("CARBONIFERA", carbono);
    if (typeof centro  !== "undefined")   rellenarRegion_MAPA("CENTRO", centro);
    if (typeof laguna  !== "undefined")   rellenarRegion_MAPA("LAGUNA", laguna);
    if (typeof sureste !== "undefined")   rellenarRegion_MAPA("SURESTE", sureste);
  }

  // TARDE
  if(!SOLO_SECCIONES || SOLO_SECCIONES.indexOf("TARDE REGIONES")>-1){
    if (typeof norte   !== "undefined")   rellenarRegion_TARDE("NORTE", norte);
    if (typeof carbono !== "undefined")   rellenarRegion_TARDE("CARBONIFERA", carbono);
    if (typeof centro  !== "undefined")   rellenarRegion_TARDE("CENTRO", centro);
    if (typeof laguna  !== "undefined")   rellenarRegion_TARDE("LAGUNA", laguna);
    if (typeof sureste !== "undefined")   rellenarRegion_TARDE("SURESTE", sureste);
  }

  // EXPORTS
  for (var i=0;i<EXPORTS.conFondo.length;i++){
    var it=EXPORTS.conFondo[i];
    if (it.mapaRegion) exportMapaRegionConFondo(it.mapaRegion, it.nombre, carpetaConFondo);
    else exportGrupoConFondo(it.grupo, it.nombre, it.fondo1, carpetaConFondo);
  }
  for (var j=0;j<EXPORTS.sinFondo.length;j++){
    var it2=EXPORTS.sinFondo[j];
    exportGrupoSinFondo(it2.grupo, it2.nombre, carpetaSinFondo);
  }
  for (var k=0;k<EXPORTS.tarde.length;k++){
    var tr=EXPORTS.tarde[k];
    exportTardeRegion(tr.region, tr.nombre, carpetaSinFondo);
  }

  alert("Exportación completada con éxito.");
}catch(e){ alert("Error en exportación: " + e.message); }

})(); // fin IIFE
