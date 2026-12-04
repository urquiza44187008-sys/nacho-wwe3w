[index.html (2).html](https://github.com/user-attachments/files/35884822/index.html.2.html)












<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Bowl’s – Panel de pedidos</title>
<link href="https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@700&family=Inter:wght@400;600;700&display=swap" rel="stylesheet">
<script src="https://cdn.sheetjs.com/xlsx-0.20.1/package/dist/xlsx.full.min.js"></script>
<style>
:root{--bg:#eef0f6;--card:#fff;--navy:#262f5e;--yellow:#f9d949;--green:#7cc243;--ink:#1d2140;--mut:#6b7090;--line:#cfd3e3}
*{box-sizing:border-box}
body{margin:0;padding:12px;background:var(--bg);color:var(--ink);font:15px/1.4 Inter,system-ui,sans-serif}
.wrap{max-width:1100px;margin:auto}
header{display:flex;align-items:center;gap:14px;flex-wrap:wrap;margin-bottom:14px}
.logo{background:var(--green);color:#fff;border-radius:12px;padding:8px 12px;text-align:center;line-height:1.1}
.logo b{display:block;font:italic 700 26px Georgia,serif}
.logo small{font-size:9px;font-weight:600}
h1{font:700 34px 'Barlow Condensed',Impact,sans-serif;letter-spacing:.04em;margin:0;text-transform:uppercase}
#estado{margin-left:auto;font-size:13px;color:var(--mut)}
#estado::before{content:"";display:inline-block;width:9px;height:9px;border-radius:50%;background:#aaa;margin-right:6px}
#estado.ok::before{background:#2e9d4a}#estado.err::before{background:#c62828}
.card{background:var(--card);border:1.5px dashed var(--line);border-radius:14px;padding:16px;margin-bottom:14px}
.card h3{margin:0 0 10px;font-size:15px}
.hint{font-size:13px;color:var(--mut);margin:0 0 10px}
textarea,input,select{font:inherit;color:inherit;border:1px solid var(--line);border-radius:10px;padding:8px 10px;background:#fff;max-width:100%}
textarea{width:100%;height:90px;resize:vertical}
button{font:600 14px Inter,sans-serif;border:1px solid var(--navy);background:var(--navy);color:#fff;border-radius:10px;padding:9px 16px;cursor:pointer}
button:disabled{background:#9a9fb8;border-color:#9a9fb8;cursor:default}
button.w{background:#fff;color:var(--navy);border-color:var(--line)}
button.y{background:var(--yellow);border-color:var(--yellow);color:var(--ink)}
button.x{background:#fff;color:#c62828;border-color:#e7c3c3;padding:5px 9px}
button:focus-visible,input:focus-visible,select:focus-visible,textarea:focus-visible{outline:2px solid var(--navy);outline-offset:1px}
.row{display:flex;flex-wrap:wrap;gap:10px;align-items:center;margin-bottom:10px}
.chips{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:12px}
.chip{background:#fff;border:1px solid var(--line);border-radius:20px;padding:3px 6px 3px 12px;font-size:13px}
.chip button{border:0;background:none;color:var(--mut);padding:0 6px;font-size:15px}
.tw{overflow-x:auto;background:#fff;border-radius:12px;border:1px solid var(--line)}
table{border-collapse:collapse;width:100%;min-width:960px;font-size:14px}
th,td{padding:4px;border-bottom:1px solid #e6e8f2;text-align:left}
th{padding:9px 6px;background:var(--navy);color:#fff;font-weight:600;white-space:nowrap}
td input,td select{width:100%;border-color:transparent;background:transparent;padding:6px}
td input:hover,td select:hover{border-color:var(--line)}
tr.ent{background:#f1f8ec}
.tot{font-weight:700;padding:10px 4px}
.cerrado{display:flex;justify-content:space-between;align-items:center;gap:10px;padding:10px 0;border-bottom:1px solid #e6e8f2;flex-wrap:wrap}
</style>
</head>
<body>
<div class="wrap">
<header>
  <div class="logo"><b>Bowl’s</b><small>VIANDAS SALUDABLES</small></div>
  <h1>Panel de pedidos</h1>
  <div id="estado">Conectando…</div>
</header>

<section class="card">
  <h3>Panel de notas</h3>
  <textarea id="notas" placeholder="Hacé clic acá para escribir una nota…"></textarea>
  <div class="row" style="margin:10px 0 0"><button id="gNotas" disabled>Guardar cambios</button></div>
</section>

<section class="card">
  <h3>Cargar pedidos desde Excel</h3>
  <p class="hint">Subí un .xlsx, .xls o .csv con las columnas <b>cliente, pedido, guarnicion, precio, cadete, inicio, fin, nota</b> (la nota es opcional). Los pedidos entran en la fecha elegida abajo.</p>
  <div class="row"><input type="file" id="archivo" accept=".xlsx,.xls,.csv"></div>
  <div class="row"><button id="cargar">Cargar a la lista</button><button class="w" id="modelo">Descargar planilla modelo</button></div>
</section>

<div class="row">
  <input type="date" id="fecha" aria-label="Fecha de entrega">
  <select id="fCadete" aria-label="Filtrar por cadete"></select>
  <select id="fEstado" aria-label="Filtrar por estado">
    <option value="">Todos</option><option>Pendiente</option><option>Entregado</option>
  </select>
</div>
<div class="row">
  <button class="y" id="nuevo">+ Pedido</button>
  <button class="w" id="excelDia">Excel del día</button>
  <button id="cerrar">Cerrar el día</button>
</div>
<div class="row">
  <input id="nomCadete" placeholder="Nombre del cadete" style="width:190px">
  <button class="w" id="addCadete">+ Cadete</button>
</div>
<div class="chips" id="chips"></div>

<div class="tw">
<table>
  <thead><tr><th>Cliente</th><th>Pedido</th><th>Guarnición</th><th>Precio</th><th>Cadete</th><th>Inicio</th><th>Fin</th><th>Nota</th><th>Estado</th><th></th></tr></thead>
  <tbody id="tbody"></tbody>
</table>
</div>
<div class="tot" id="total"></div>

<section class="card" style="margin-top:18px">
  <h3>Días cerrados</h3>
  <div id="cerrados">Cargando historial…</div>
</section>
</div>

<script type="module">
import {initializeApp} from "https://www.gstatic.com/firebasejs/10.12.0/firebase-app.js";
import {getFirestore,doc,collection,addDoc,updateDoc,deleteDoc,onSnapshot,setDoc,query,where,arrayUnion,arrayRemove} from "https://www.gstatic.com/firebasejs/10.12.0/firebase-firestore.js";

const db=getFirestore(initializeApp({
  apiKey:"AIzaSyD5Y-IYxUA3be0l4k2cZpChBQ_fpFT38hg",
  authDomain:"bowls-viandas.firebaseapp.com",
  projectId:"bowls-viandas",
  storageBucket:"bowls-viandas.firebasestorage.app",
  messagingSenderId:"994279662334",
  appId:"1:994279662334:web:2814992a14f4811e453baf"
}));

const $=id=>document.getElementById(id);
const CAMPOS=["cliente","pedido","guarnicion","precio","cadete","inicio","fin","nota"];
let fecha=new Date().toLocaleDateString("en-CA"); // YYYY-MM-DD, hora local
let pedidos=[],cadetes=[],unsub=null,pendiente=false,notasSrv="";
$("fecha").value=fecha;

const ok=()=>{$("estado").textContent="En vivo";$("estado").className="ok"};
const fallo=e=>{console.error(e);$("estado").textContent="Sin conexión: revisá Firestore y sus reglas";$("estado").className="err"};
const num=v=>{let s=String(v||"").replace(/[^\d.,-]/g,"");if(s.includes(","))s=s.replace(/\./g,"").replace(",",".");else if(/^\d{1,3}(\.\d{3})+$/.test(s))s=s.replace(/\./g,"");return parseFloat(s)||0};
const peso=n=>"$"+n.toLocaleString("es-AR");

/* Notas */
const btnNotas=()=>{$("gNotas").disabled=$("notas").value===notasSrv};
onSnapshot(doc(db,"config","notas"),s=>{
  ok();notasSrv=s.exists()?s.data().texto||"":"";
  if(document.activeElement!==$("notas"))$("notas").value=notasSrv;
  btnNotas();
},fallo);
$("notas").oninput=btnNotas;
$("gNotas").onclick=async()=>{await setDoc(doc(db,"config","notas"),{texto:$("notas").value});};

/* Cadetes */
onSnapshot(doc(db,"config","cadetes"),s=>{
  cadetes=s.exists()?s.data().lista||[]:[];
  const sel=$("fCadete"),v=sel.value;
  sel.innerHTML="";
  sel.add(new Option("Todos los cadetes",""));
  cadetes.forEach(c=>sel.add(new Option(c,c)));
  sel.value=cadetes.includes(v)?v:"";
  $("chips").innerHTML="";
  cadetes.forEach(c=>{
    const d=document.createElement("span");d.className="chip";d.textContent=c;
    const b=document.createElement("button");b.textContent="×";b.title="Quitar cadete";
    b.onclick=()=>confirm("¿Quitar a "+c+" de la lista?")&&setDoc(doc(db,"config","cadetes"),{lista:arrayRemove(c)},{merge:true});
    d.appendChild(b);$("chips").appendChild(d);
  });
  render();
},fallo);
$("addCadete").onclick=async()=>{
  const n=$("nomCadete").value.trim();if(!n)return;
  await setDoc(doc(db,"config","cadetes"),{lista:arrayUnion(n)},{merge:true});
  $("nomCadete").value="";
};

/* Pedidos del día */
function escuchar(){
  unsub&&unsub();
  unsub=onSnapshot(query(collection(db,"pedidos"),where("fecha","==",fecha)),s=>{
    pedidos=s.docs.map(d=>({id:d.id,...d.data()})).sort((a,b)=>(a.creado||0)-(b.creado||0));
    render();
  },fallo);
}
$("fecha").onchange=()=>{if($("fecha").value){fecha=$("fecha").value;escuchar();}};
$("fCadete").onchange=$("fEstado").onchange=()=>render();

function filtrados(){
  const c=$("fCadete").value,e=$("fEstado").value;
  return pedidos.filter(p=>(!c||p.cadete===c)&&(!e||(p.estado||"Pendiente")===e));
}
function celda(p,campo){
  const td=document.createElement("td");
  let el;
  if(campo==="cadete"){
    el=document.createElement("select");
    const lista=[...new Set(["",...cadetes,p.cadete||""])];
    lista.forEach(c=>el.add(new Option(c||"—",c)));
    el.value=p.cadete||"";
  }else if(campo==="estado"){
    el=document.createElement("select");
    ["Pendiente","Entregado"].forEach(c=>el.add(new Option(c,c)));
    el.value=p.estado||"Pendiente";
  }else{
    el=document.createElement("input");el.value=p[campo]||"";
    if(campo==="precio")el.inputMode="decimal";
  }
  el.setAttribute("aria-label",campo);
  el.onchange=()=>updateDoc(doc(db,"pedidos",p.id),{[campo]:el.value});
  td.appendChild(el);return td;
}
function render(){
  const tb=$("tbody");
  if(tb.contains(document.activeElement)){pendiente=true;return;} // no pisar lo que se está escribiendo
  pendiente=false;
  const lista=filtrados();
  tb.innerHTML="";
  if(!lista.length){
    tb.innerHTML='<tr><td colspan="10" style="padding:16px;color:#6b7090">No hay pedidos para mostrar. Cargá un Excel o tocá “+ Pedido”.</td></tr>';
  }
  lista.forEach(p=>{
    const tr=document.createElement("tr");
    if(p.estado==="Entregado")tr.className="ent";
    [...CAMPOS,"estado"].forEach(c=>tr.appendChild(celda(p,c)));
    const td=document.createElement("td");
    const b=document.createElement("button");b.className="x";b.textContent="Borrar";
    b.onclick=()=>confirm("¿Eliminar este pedido?")&&deleteDoc(doc(db,"pedidos",p.id));
    td.appendChild(b);tr.appendChild(td);tb.appendChild(tr);
  });
  const ent=lista.filter(p=>p.estado==="Entregado").length;
  $("total").textContent=lista.length+" pedidos · "+ent+" entregados · Total "+peso(lista.reduce((s,p)=>s+num(p.precio),0));
}
$("tbody").addEventListener("focusout",()=>setTimeout(()=>{if(pendiente&&!$("tbody").contains(document.activeElement))render();},50));

const base=(extra={})=>({fecha,creado:Date.now(),estado:"Pendiente",...Object.fromEntries(CAMPOS.map(c=>[c,""])),...extra});
$("nuevo").onclick=()=>addDoc(collection(db,"pedidos"),base({cliente:"Nuevo cliente"}));

/* Excel */
const sinAcento=s=>s.toLowerCase().trim().normalize("NFD").replace(/[\u0300-\u036f]/g,"");
$("cargar").onclick=()=>{
  const f=$("archivo").files[0];
  if(!f)return alert("Primero elegí un archivo.");
  const r=new FileReader();
  r.onload=async e=>{
    const wb=XLSX.read(new Uint8Array(e.target.result),{type:"array"});
    const filas=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
    await Promise.all(filas.map((fila,i)=>{
      const n={};Object.keys(fila).forEach(k=>n[sinAcento(k)]=String(fila[k]));
      return addDoc(collection(db,"pedidos"),base({creado:Date.now()+i,...Object.fromEntries(CAMPOS.map(c=>[c,n[c]||""]))}));
    }));
    $("archivo").value="";
    alert("Se cargaron "+filas.length+" pedidos en la fecha "+fecha+".");
  };
  r.readAsArrayBuffer(f);
};
function bajar(filas,nombre){
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(filas),"Pedidos");
  XLSX.writeFile(wb,nombre);
}
const limpio=p=>({cliente:p.cliente,pedido:p.pedido,guarnicion:p.guarnicion,precio:p.precio,cadete:p.cadete,inicio:p.inicio,fin:p.fin,nota:p.nota,estado:p.estado||"Pendiente"});
$("modelo").onclick=()=>bajar([{cliente:"Ana Pérez",pedido:"Bowl de pollo",guarnicion:"Arroz integral",precio:7500,cadete:"Juan",inicio:"12:00",fin:"13:00",nota:"Sin sal"}],"planilla_modelo.xlsx");
$("excelDia").onclick=()=>pedidos.length?bajar(pedidos.map(limpio),"Pedidos_"+fecha+".xlsx"):alert("No hay pedidos en esta fecha.");

/* Cerrar día */
$("cerrar").onclick=async()=>{
  if(!pedidos.length)return alert("No hay pedidos para cerrar en esta fecha.");
  if(!confirm("¿Cerrar el día "+fecha+" con "+pedidos.length+" pedidos?"))return;
  await setDoc(doc(db,"dias_cerrados",fecha),{
    fecha,cantidad:pedidos.length,
    total:pedidos.reduce((s,p)=>s+num(p.precio),0),
    pedidos:pedidos.map(limpio),
    cerradoEn:new Date().toLocaleString("es-AR")
  });
  alert("Día cerrado y guardado en el historial.");
};
onSnapshot(collection(db,"dias_cerrados"),s=>{
  const box=$("cerrados");box.innerHTML="";
  if(s.empty){box.textContent="Todavía no hay días cerrados.";return;}
  s.docs.map(d=>d.data()).sort((a,b)=>b.fecha.localeCompare(a.fecha)).forEach(d=>{
    const row=document.createElement("div");row.className="cerrado";
    const t=document.createElement("span");
    t.textContent=d.fecha+": "+d.cantidad+" pedidos, total "+peso(d.total||0)+" (cerrado "+d.cerradoEn+")";
    const b=document.createElement("button");b.className="w";b.textContent="Descargar Excel";
    b.onclick=()=>bajar(d.pedidos,"Pedidos_"+d.fecha+".xlsx");
    row.append(t,b);box.appendChild(row);
  });
},fallo);

escuchar();
</script>
</body>
</html>
