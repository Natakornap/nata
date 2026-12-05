// ทดสอบ GraphStore กับ Microsoft Graph จำลอง:  node tests/graph-store.test.js
// Mock Microsoft Graph Excel table, exercise GraphStore
const fs=require('fs'), vm=require('vm'), assert=require('assert');
global.window=global; global.btoa=(s)=>Buffer.from(s,'binary').toString('base64');
vm.runInThisContext(fs.readFileSync(require('path').join(__dirname,'..','web')+'/js/compute.js','utf8'));
vm.runInThisContext(fs.readFileSync(require('path').join(__dirname,'..','web')+'/js/store-graph.js','utf8'));
const schema=JSON.parse(fs.readFileSync(require('path').join(__dirname,'..','web')+'/schema.json','utf8'));
const headers=schema.fields.map(f=>f.header); const W=headers.length;
let startRow=2; let body=[Array(W).fill('')]; // empty table has 1 blank row
const {colToNum,numToCol}=GraphUtil; const calls=[];
global.fetch=async(url,opt={})=>{
  const m=opt.method||'GET'; const u=decodeURIComponent(url.replace('https://graph.microsoft.com/v1.0',''));
  calls.push(m+' '+u);
  const ok=(j)=>({ok:true,status:200,json:async()=>j,headers:{get:()=>null}});
  if(m==='GET'&&u.startsWith('/me/drive/root:')) return ok({id:'ITEM'});
  if(u.endsWith('/tables/Projects?$select=name')) return ok({name:'Projects'});
  if(u.endsWith('headerRowRange?$select=values')) return ok({values:[headers]});
  if(u.endsWith('dataBodyRange?$select=address,values')) return ok({address:`Data!A${startRow}:${numToCol(W)}${startRow+body.length-1}`,values:body.map(r=>r.slice())});
  let mm=/range\(address='([A-Z]+)(\d+):([A-Z]+)(\d+)'\)(\/delete)?$/.exec(u);
  if(mm){ const r=+mm[2]-startRow; assert.equal(colToNum(mm[1]),1); assert.equal(colToNum(mm[3]),W);
    if(mm[5]){ body.splice(r,1); return ok({}); }
    const b=JSON.parse(opt.body); if(b.values){ assert.equal(b.values[0].length,W); body[r]=b.values[0]; } return ok({}); }
  if(m==='POST'&&u.endsWith('/rows/add')){ body.push(JSON.parse(opt.body).values[0]); return ok({index:body.length-1}); }
  throw new Error('unexpected '+m+' '+u);
};
(async()=>{
  const st=new GraphStore({schema,settings:{filePath:'/x/db.xlsx',tableName:'Projects',worksheet:'Data'},getToken:async()=>'T'});
  assert(await st.connect());
  assert.deepEqual(await st.list(),[]);
  const a={id:'A',store_no:5093,store_name:'Trad',sf_ric_a:'2026-05-21',progress_actual:0.45,go_t:'N/A',remark:'=HACK()',updated_at:'2026-12-05T01:00:00'};
  Compute.computeAll(a); await st.add(a);
  assert.equal(body.length,1,'reused blank row');
  const b={id:'B',store_no:'New 1',store_name:'Mae Rim',updated_at:'t1'}; await st.add(b);
  assert.equal(body.length,2);
  let l=await st.list(); assert.equal(l.length,2);
  assert.equal(l[0].sf_ric_a,'2026-05-21'); assert.equal(l[0].final_layout_t,'2026-06-20'); assert.equal(l[0].go_t,'N/A');
  assert.equal(l[0].progress_actual,0.45); assert.equal(l[0].remark,"'=HACK()");
  const iSf=headers.indexOf('SF RIC Approved - Actual'); assert.equal(body[0][iSf],46163); // Excel serial for 2026-05-21
  // update with conflict detection
  const b2={...l[1],scope:'Renovate',updated_at:'t2'}; await st.update(b2,'t1');
  await assert.rejects(st.update({...b2,updated_at:'t3'},'t1'),e=>e.conflict&&e.conflict.updated_at==='t2');
  l=await st.list(); assert.equal(l[1].scope,'Renovate');
  await st.remove('A'); l=await st.list(); assert.equal(l.length,1); assert.equal(l[0].id,'B');
  await st.remove('B'); assert.equal(body.length,1); assert.deepEqual(await st.list(),[]);
  console.log('ALL GRAPH TESTS PASSED;', calls.length,'calls');
  console.log(GraphUtil.shareId('https://1drv.ms/x/s!AbC?e=1'));
})().catch(e=>{console.error(e);process.exit(1)});
