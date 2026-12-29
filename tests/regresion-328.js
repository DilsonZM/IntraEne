'use strict';
const {preparar,comando,limitar,auth,mov,asg,id,antiguo}=require('./flujo-328');
const assert=require('node:assert/strict');
let pass=0;
async function run(name,fn) {
 await fn(); pass++;console.log('PASS',name);
}
async function confirmar(f,c=comando(),p=auth){
 const r=await limitar(f.MC.confirmar(c,p));
 assert.ok(!r.agotado,'El comando quedó en espera');
 assert.equal(f.MC._enVuelo().length,0);
 return r;
}
(async()=>{
 await run('MTTO BOMBAS → Bodega · MATERIALES con doble clic y reintento',async()=>{
 const f=preparar(), c=comando();const pv=await f.MC.previsualizar(c);assert.equal(pv.ok,true);
 const a=f.MC.confirmar(c,auth), b=f.MC.confirmar({...c},auth);
 assert.strictEqual(a,b);const r=await limitar(a);assert.ok(r.confirmado);
 assert.equal(f.db[mov].length,2);assert.equal(f.db[mov][0].Title,antiguo);
 assert.equal(f.db[mov][1].Resultado,'Completado');
 assert.equal(f.db[asg][0].MovimientoVigenteId,r.movimientoId);assert.equal(f.db[asg][0].CondicionActual,'En revisión');
 const sit=await f.SE.resolver(id);assert.equal(sit.ubicacionTexto,'Bodega · MATERIALES');assert.equal(sit.hayMontaje,false);assert.equal(sit.pendiente,null);
 assert.equal(sit.ultimoConfirmado.Title,r.movimientoId);
 assert.ok((await confirmar(f,c)).repetido);assert.deepEqual(f.writes,[['POST',mov],['MERGE',asg,'"4"'],['MERGE',mov,'"1"']]);
 });
 await run('Asignación inicial',async()=>{
 const f=preparar();f.db[asg]=[];f.db[mov]=[];
 assert.ok((await confirmar(f,comando('asignacion_inicial'))).confirmado);
 assert.equal(f.db[asg].length,1);assert.equal(f.db[mov].length,1);
 });
 await run('Repuesto en estación sin modificar al titular',async()=>{
 const f=preparar();f.db.BomEstaciones.push({Id:42,ClavePosicion:'POS-12',BombaInstalada:'5000333',EstacionBombeo:'ESTA-DEMO',Estado:'operativo'});
 const antes=JSON.stringify(f.db.BomEstaciones);let c=comando('repuesto','estacion','POS-12');
 c.destinoDatos={tajo:'TABACO',linea:'LIN-3-B1',nivel:'-180 N',clavePosicion:'POS-12',estacionBombeo:'ESTA-DEMO'};
 c.posicionReferencia='POS-12';assert.ok((await confirmar(f,c)).confirmado);
 assert.equal(JSON.stringify(f.db.BomEstaciones),antes);const sit=await f.SE.resolver(id);
 assert.equal(sit.situacion,'libre_ubicada');assert.match(sit.ubicacionTexto,/POS-12/);assert.equal(sit.asignacion.posicionClave,'');
 });
 await run('Taller → reconstrucción → patio → bodega → mina',async()=>{
 const f=preparar();
 for(const [i,cat,detalle] of [[1,'taller-recon','RECONSTRUCCION'],[2,'patio','PATIO PRESERVACION'],[3,'bodega','MATERIALES'],[4,'mina','RAMPA DEMO']]){
 const c=comando('movimiento_fisico',cat,detalle,'2026-12-29T1'+i+':00:00Z');
 if(cat==='mina') c.destinoDatos={tajo:'TABACO',referencia:detalle};
 assert.ok((await confirmar(f,c)).confirmado);const sit=await f.SE.resolver(id);
 assert.ok(sit.ubicacionTexto.includes(detalle));assert.ok(!sit.hayMontaje&&!sit.pendiente);
 if(cat==='mina')assert.ok(sit.ubicacionTexto.includes('TABACO'));
 }assert.equal(f.db[mov].length,5);assert.equal(f.db[asg].length,1);
 });
 for(const [label,mut] of [
 ['Mismo destino normalizado',(f,c)=>Object.assign(c,comando('movimiento_fisico','taller-bombas',' mtto   bombas '))],
 ['Destino vacío',(f,c)=>{c.destinoDatos.detalle=''}],
 ['Montada',(f)=>{f.db[asg]=[];f.db.BomEstaciones.push({Id:1,BombaInstalada:id,ClavePosicion:'POS-1'})}],
 ['Pendiente previo',f=>f.db[mov][0].Resultado='Pendiente'],
 ['Asignaciones duplicadas',f=>f.db[asg].push({...f.db[asg][0],Id:35})],
 ['Reserva ajena',f=>f.db[asg][0].Version='RESERVA|OTRO'],
 ['Falta ETag',f=>delete f.db[asg][0].__metadata],
 ['Origen cambió desde la revisión',(f,c)=>c.origenRevisado='ANTERIOR'],
 ['Solo lectura',(f,c,p)=>p.soloVista=true],
 ['Repuesto con destino bodega',(f,c)=>c.operacion='repuesto']
 ])await run('Bloqueo · '+label,async()=>{
 const f=preparar(),c=comando(),p={...auth};mut(f,c,p);
 assert.equal((await confirmar(f,c,p)).ok,false);assert.equal(f.writes.length,0);
 });
 for(const [modo,n] of [['lectura',0],['rechazo',1],['concurrente',2],['referencia',2],['cierre',3],['sinCambio',3]])await run('Sin éxito falso · '+modo,async()=>{
 const f=preparar(modo);const r=await confirmar(f);
 assert.equal(r.ok,false);assert.equal(f.writes.length,n);
 if(n>=2){assert.equal(f.db[mov][1].Resultado,'Pendiente');assert.equal((await confirmar(f)).ok,false);assert.equal(f.writes.length,n)}
 if(n===3)assert.equal(r.codigo,'HISTORICO_SIN_CERRAR');
 });
 /* ---- Conciliación de movimientos de UBICACIÓN FÍSICA (v17.60) ----
    MovimientoComandos escribe TipoOperacion MovimientoFisico / Incorporacion /
    Repuesto con BombaRetirada = bomba (BombaInstalada vacía). El conciliador
    debe reconocerlas como traslado físico y localizar la bomba por ese campo. */
 const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
 const CC=(()=>{const c=vm.createContext({CONFIG:{},console});vm.runInContext(
   fs.readFileSync(path.join(__dirname,'..','js','conciliacion-movimientos.js'),'utf8'),c,
   {filename:'conciliacion-movimientos.js'});return c.ConciliacionMovimientos;})();
 const MOVF_BASE={Id:11,Title:'MOVF-20261229132500-5000328-UXREH8',TipoOperacion:'MovimientoFisico',
   BombaInstalada:'',BombaRetirada:id,DestinoTipo:'Almacen',DestinoDetalle:'Bodega · MATERIALES',
   Resultado:'Pendiente',FechaEfectiva:'2026-12-29T13:25:00Z',FechaRegistro:'2026-12-29T13:25:04Z',
   PosicionClave:'',PosicionDestinoClave:'',EstacionBombeo:''};
 const ASIG_BASE={Id:34,Bomba:id,PosicionClave:'',EstacionBombeo:'',DestinoTipo:'Almacen',
   DestinoDetalle:'Bodega · MATERIALES',MovimientoVigenteId:MOVF_BASE.Title,Version:'',
   FechaEfectiva:'2026-12-29T13:25:00Z'};
 await run('MOVF pendiente con asignación aplicada se concilia como traslado físico',async()=>{
  const d=CC.diagnosticar(MOVF_BASE,{movimientos:[MOVF_BASE],asignaciones:[ASIG_BASE],estaciones:[],activos:[]});
  assert.ok(d,'Sin diagnóstico');assert.equal(d.diagnostico,'pendiente_asignacion_aplicada');
  assert.equal(d.bomba,id);assert.equal(d.aplicada,true);
  assert.equal(CC.esTrasladoFisico({TipoOperacion:'Incorporacion'}),true);
  assert.equal(CC.esTrasladoFisico({TipoOperacion:'Repuesto'}),true);
  assert.equal(CC.esTrasladoFisico({TipoOperacion:'Traslado'}),true);
  assert.equal(CC.esTrasladoFisico({TipoOperacion:'Montaje'}),false);
 });
 await run('MOVF con el destino cambiado NO se concilia',async()=>{
  const malo=Object.assign({},ASIG_BASE,{DestinoDetalle:'Taller · MTTO BOMBAS'});
  const d=CC.diagnosticar(MOVF_BASE,{movimientos:[MOVF_BASE],asignaciones:[malo],estaciones:[],activos:[]});
  assert.equal(d.aplicada,false);assert.equal(d.diagnostico,'pendiente_parcial');
 });
 await run('MOVF con la asignación apuntando a otro movimiento NO se concilia',async()=>{
  const otra=Object.assign({},ASIG_BASE,{MovimientoVigenteId:'MOVF-OTRO'});
  const d=CC.diagnosticar(MOVF_BASE,{movimientos:[MOVF_BASE],asignaciones:[otra],estaciones:[],activos:[]});
  assert.equal(d.aplicada,false);
 });
 await run('MOVF con bomba montada queda contradictorio',async()=>{
  const est=[{Id:12,ClavePosicion:'POS-12',BombaInstalada:id,EstacionBombeo:'ESTA149'}];
  const d=CC.diagnosticar(MOVF_BASE,{movimientos:[MOVF_BASE],asignaciones:[ASIG_BASE],estaciones:est,activos:[]});
  assert.equal(d.aplicada,false);assert.equal(d.diagnostico,'pendiente_contradictorio');
 });
 console.log('RESULTADO:',pass,'PASS / 0 FAIL');
})().catch(e=>{console.error('FALLO tras',pass,e);process.exitCode=1});
