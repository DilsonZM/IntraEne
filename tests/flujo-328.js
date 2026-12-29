// Sin acceso a la red. Ejecutar desde la raíz con node tests/flujo-328.js
const assert=require('node:assert/strict'), path=require('node:path');
const fs=require('node:fs'), vm=require('node:vm');
const mov='BomMovimientosBombas', asg='BomAsignacionesBombas', id='5000328', antiguo='MOVUI-20261228161700-5000328';
const auth={puedeGestionarMontajeYDesmontaje:true,escrituraGlobal:true,disponible:true};
function preparar(modo='normal'){
 const db={BomActivos:[{Id:1,Title:'BOMBA-5000328',Bomba:id,TieneEstacion:true,ModeloBomba:'XH200 E'}],BomEstaciones:[],
 [asg]:[{Id:34,Title:id,Bomba:id,DestinoTipo:'Taller',DestinoDetalle:'MTTO BOMBAS',CondicionActual:'En revisión',MovimientoVigenteId:antiguo,FechaEfectiva:'2026-12-28T16:17:00Z',Version:'',__metadata:{etag:'"4"'}}],
 [mov]:[{Id:6,Title:antiguo,TipoOperacion:'Traslado',BombaInstalada:id,Resultado:'Completado',DestinoTipo:'Taller',DestinoDetalle:'MTTO BOMBAS',FechaEfectiva:'2026-12-28T16:17:00Z'}]};
 const writes=[], reads=[];
 const SPApi={
 async getListItemsResiliente(l,select){
   reads.push(l);if(modo==='lectura')throw Error('HTTP 403');
   return db[l].map(r=>Object.fromEntries(Object.entries(structuredClone(r)).filter(([k])=>select.includes(k)||k==='__metadata')));
 },
 async crearItemBombeo(l,data){
   writes.push(['POST',l]);if(modo==='rechazo')throw Error('HTTP 400');
   const r={...data,Id:100+db[l].length,__metadata:{etag:'"1"'}};db[l].push(r);return {Id:r.Id,Title:r.Title};
 },
 async actualizarItemBombeo(l,key,data,tag){
   writes.push(['MERGE',l,tag]);const r=db[l].find(x=>x.Id===key);
   if((l===asg&&modo==='concurrente')||tag&&tag!=='*'&&tag!==r.__metadata.etag)throw Error('HTTP 412');
   if(l===mov&&modo==='cierre')throw Error('HTTP 503');
   if(l===mov&&modo==='sinCambio')return {Id:key};
   Object.assign(r,data);r.__metadata.etag='"7"';
   if(l===asg&&modo==='referencia')r.MovimientoVigenteId='OTRO';
   return {Id:key};
 }};
 const ctx=vm.createContext({SPApi,CONFIG:{},navigator:{onLine:true},console});
 for (const file of ['situacion-equipo','movimiento-comandos']) vm.runInContext(fs.readFileSync(path.join(__dirname,'..','js',file+'.js'),'utf8'),ctx,{filename:file+'.js'});
 return {ctx,db,reads,writes,MC:ctx.MovimientoComandos,SE:ctx.SituacionEquipo};
}
function comando(op='movimiento_fisico',cat='bodega',detalle='MATERIALES',fecha='2026-12-29T13:25:00Z'){
 return {bomba:id,operacion:op,fechaEfectiva:fecha,usuario:'Prueba local',destinoCategoria:cat,destinoDatos:{detalle},destinoDetalle:cat==='bodega'?'Bodega · '+detalle:detalle};
}
async function limitar(p){
 let timer;try{return await Promise.race([p,new Promise(resolve=>{timer=setTimeout(()=>resolve({agotado:true}),300)})])}finally{clearTimeout(timer)}
}
async function reproducir(){
 for(const op of ['movimiento_fisico','asignacion_inicial','repuesto']){
   const {db,writes,reads,MC}=preparar();const c=comando(op);
   if(op==='asignacion_inicial'){db[asg]=[];db[mov]=[]}
   if(op==='repuesto'){c.posicionReferencia='POS-12';c.destinoCategoria='estacion';c.destinoDatos={tajo:'TABACO',linea:'LIN-3-B1',nivel:'-180 N',clavePosicion:'POS-12',estacionBombeo:'ESTA-DEMO'};db.BomEstaciones.push({Id:12,ClavePosicion:'POS-12',EstacionBombeo:'ESTA-DEMO'})}
   const pv=await MC.previsualizar(c);const r=await limitar(MC.confirmar(c,auth));
   console.log(op,{valido:pv.ok,resultado:r,lecturas:reads.length,escrituras:writes.length,enVuelo:MC._enVuelo().length});
 }
}
if(require.main===module)reproducir().catch(e=>{console.error(e);process.exitCode=1});
module.exports={preparar,comando,limitar,auth,mov,asg,id,antiguo};
