'use strict';
const {preparar,auth,mov,asg,id}=require('./flujo-328');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm'),assert=require('node:assert/strict');
const paso=()=>new Promise(r=>setImmediate(r));
async function caso(modo){
 const f=preparar(modo),ctx=f.ctx,dom={};
 const el=k=>dom['#rm-'+k];
 for(const k of ['dlg','dlg-confirmar','dlg-cancelar','dlg-editar','dlg-cerrar','dlg-msg','fecha','inst-bodega','dlg-route','dlg-tit','dlg-sub','dlg-efectos','aviso','revisar']){
  dom['#rm-'+k]={value:'',hidden:false,disabled:false,attrs:{},on:{},addEventListener(key,fn){this.on[key]=fn},setAttribute(k,v){this.attrs[k]=v},removeAttribute(k){delete this.attrs[k]},showModal(){this.open=true},close(){this.open=false}};
 }
 ctx.document={readyState:'complete',querySelector:s=>dom[s]||null,querySelectorAll:()=>[]};
 Object.assign(ctx,{setTimeout,clearTimeout,UbicacionFisica:{getCatalogos:async()=>({})}});
 ctx.SPApi.getPermisosBombeo=async()=>({...auth,usuario:{Title:'Prueba local'}});
 vm.runInContext(fs.readFileSync(path.join(__dirname,'../js/reportar-movimiento.js'),'utf8'),ctx);
 await paso();
 const rm=ctx.ReportarMovimiento,ui=rm._ui();
 await rm.seleccionarEquipo(id);
 rm.seleccionarAccion('movimiento_fisico');rm.seleccionarCategoria('bodega');
 el('inst-bodega').value='MATERIALES';el('fecha').value='2026-12-29T08:25';
 rm.refrescar();el('revisar').on.click();await paso();
 assert.ok(el('dlg').open,'Falta diálogo');assert.ok(el('dlg-route').innerHTML.includes('MATERIALES'));
 const b=el('dlg-confirmar');b.on.click();b.on.click();
 assert.equal(b.disabled,true);assert.equal(b.attrs['aria-busy'],'true');
 await paso();await paso();
 assert.equal(ui.guardando,false,'Botón atascado');assert.equal(b.attrs['aria-busy'],undefined);
 assert.equal(f.writes.length,3);assert.equal(f.db[mov].length,2);
 if(modo==='normal'){
 assert.equal(el('dlg').open,false);assert.equal(b.disabled,false);assert.equal(ui.equipo.ubicacionTexto,'Bodega · MATERIALES');
 }else{
 assert.equal(el('dlg').open,true);assert.equal(el('dlg-cancelar').disabled,false);
 assert.ok(el('dlg-msg').textContent.includes('histórico sin verificar'));assert.equal(b.disabled,true);
 }
 console.log('PASS Diálogo, DOM simulado · '+modo);
}
caso('normal').then(()=>caso('cierre')).catch(e=>{console.error(e);process.exitCode=1});
