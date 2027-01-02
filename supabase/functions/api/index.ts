import postgres from 'npm:postgres@3.4.4';
import T from './tables.js';
import {execute,norm} from './loader.js';

const db=postgres(Deno.env.get('SUPABASE_DB_URL'),{prepare:false,max:2});
const SECRET=Deno.env.get('SESSION_SECRET');
const CORS={'Access-Control-Allow-Origin':Deno.env.get('ALLOWED_ORIGIN')||'*','Access-Control-Allow-Headers':'content-type, x-session'};
const enc=s=>new TextEncoder().encode(s);
async function sign(s){const k=await crypto.subtle.importKey('raw',enc(SECRET),{name:'HMAC',hash:'SHA-256'},false,['sign']);
  return btoa(String.fromCharCode(...new Uint8Array(await crypto.subtle.sign('HMAC',k,enc(s)))));}

const ADMIN=/Admin$|SemuaOPD|^getAdminDashboardData$|^get(Trenr|TrenR)/;
const OPD_ARG=['generateKodeRisiko','getUrusanOPD','salinTargetTahunSebelumnya','salinTargetTahunSebelumnyaKS','loadData','getDaftarTahunOPD','getDaftarKomunikasi','getDaftarPemantauan','getDaftarRisiko','getRisikoUntukCarryOver','jalankanCarryOver','getRisikoMangkrak','getMaturitasOPD','diagnostikGenerateKode','importProgramDariMaster','cekMasterTersedia'];
const ROLE_ARG=['loadData','getDaftarTahunOPD','getDaftarRisiko','getRisikoMangkrak'];
const strings=v=>typeof v==='string'?[v]:v&&typeof v==='object'?Object.values(v).flatMap(strings):[];

async function save(q,sheets){
  for(const [name,[table,cols]] of Object.entries(T)){
    const s=sheets[name];
    if(!s)continue;
    if(s.deleted.length)await q`delete from ${q(table)} where row_id in ${q(s.deleted)}`;
    for(const r of s.rows){
      if(r.id!=null&&!r.dirty)continue;
      const o=Object.fromEntries(cols.map((c,i)=>[c,r.cells[i]]));
      if(r.id==null)await q`insert into ${q(table)} ${q(o)}`;
      else await q`update ${q(table)} set ${q(o)} where row_id=${r.id}`;}}}
async function docx(blocks){
  const D=await import('npm:docx@8.5.0'); // hanya dimuat saat membuat laporan
  const par=(b,fill)=>new D.Paragraph({alignment:b.align,children:b.text.split('\n').map((t,i)=>new D.TextRun({text:t,break:i?1:0,...b.style}))});
  const children=blocks.map(b=>b.pageBreak?new D.Paragraph({children:[new D.PageBreak()]}):b.rows?new D.Table({width:{size:100,type:'pct'},rows:b.rows.map(r=>new D.TableRow({children:r.map(c=>new D.TableCell({shading:c.fill?{fill:c.fill}:undefined,children:[par(c)]}))}))}):par(b));
  return await D.Packer.toBase64String(new D.Document({sections:[{children}]}));}

const ALLOWED=new Set(["generateKodeRisiko", "getUrusanOPD", "loginUser", "gantiPassword", "getDaftarPenggunaAdmin", "tambahPenggunaAdmin", "ubahPenggunaAdmin", "resetPasswordAdmin", "hapusPenggunaAdmin", "getDaftarOPD", "getAdminDashboardData", "getKomunikasiPemantauanSemuaOPD", "getKonteksSemuaOPDAdmin", "getEvaluasiSemuaOPDAdmin", "salinTargetTahunSebelumnya", "salinTargetTahunSebelumnyaKS", "simpanProgram", "hapusProgram", "simpanKegiatan", "hapusKegiatan", "simpanSubKeg", "hapusSubKeg", "simpanKonteks", "simpanRisiko", "loadData", "getDaftarTahunOPD", "simpanKomunikasi", "getDaftarKomunikasi", "hapusEvaluasi", "hapusKomunikasi", "simpanPemantauan", "getDaftarPemantauan", "hapusPemantauan", "getDaftarRisiko", "getRisikoUntukCarryOver", "jalankanCarryOver", "updateMonitoring", "updateKejadianRTP", "updatePenanggungJawabRTP", "getRiwayatLintasTahun", "simpanEvaluasiRR", "updateStatusEval", "hapusRisiko", "getRisikoMangkrak", "getMaturitasOPD", "getMaturitasSemuaOPD", "importProgramDariMaster", "diagnostikGenerateKode", "migrasiStrukturKeTargetTahunan", "generateLaporanSemesterAdmin"]);
const gagal=new Map(); // pembatas percobaan login (per instance server)

async function handle(fn,args,token){
  if(!ALLOWED.has(fn)||!Array.isArray(args))throw new Error('Permintaan tidak dikenal.');
  if(fn==='loginUser'){
    const [u,pw]=args.map(x=>String(x??'').trim());
    const f=gagal.get(u);
    if(f&&f.n>=5&&Date.now()<f.sampai)return {result:{ok:false,msg:'Terlalu banyak percobaan. Coba lagi 15 menit lagi.'}};
    const [r]=await db`select username,nama_opd,role from mr_users where username=${u} and password=extensions.crypt(${pw},password)`;
    if(!r){gagal.set(u,{n:f&&Date.now()<f.sampai?f.n+1:1,sampai:Date.now()+9e5});return {result:{ok:false,msg:'Username atau password salah.'}};}
    gagal.delete(u);
    const body=btoa(encodeURIComponent(JSON.stringify({u:r.username,exp:Date.now()+12*36e5})));
    return {result:{ok:true,username:r.username,opd:r.nama_opd,role:r.role},token:body+'.'+await sign(body)};}
  const [body,sig]=String(token).split('.');
  const s=body&&sig===await sign(body)?JSON.parse(decodeURIComponent(atob(body))):null;
  const [me]=s&&s.exp>Date.now()?await db`select username,nama_opd,role from mr_users where username=${s.u}`:[];
  if(!me)throw new Error('SESI_HABIS');
  const admin=me.role==='Admin';
  if(!admin&&ADMIN.test(fn))throw new Error('Khusus Admin.');
  if(fn==='gantiPassword'){
    const [,lama,baru]=args.map(x=>String(x??''));
    if(baru.length<5||baru===lama)return {result:{ok:false,msg:'Password baru minimal 5 karakter dan harus berbeda.'}};
    const r=await db`update mr_users set password=${baru} where username=${me.username} and password=extensions.crypt(${lama},password) returning 1`;
    return {result:r.length?{ok:true,msg:'Password berhasil diganti.'}:{ok:false,msg:'Password lama salah.'}};}
  if(fn==='hapusPenggunaAdmin')args[1]=me.username;
  if(!admin){
    if(OPD_ARG.includes(fn))args[0]=me.nama_opd;
    if(ROLE_ARG.includes(fn))args[1]=me.role;
    for(const a of args)if(a&&typeof a==='object'&&!Array.isArray(a))a.opd=me.nama_opd;}
  const write=!/^(get|load|cek|diagnostik|generate)/.test(fn);
  let doc,result;
  const work=async q=>{
    if(write)await q`select pg_advisory_xact_lock(2026)`; // pengganti LockService
    if(!admin){ // OPD tidak boleh menyentuh data OPD lain lewat ID
      const ids=strings(args).filter(x=>/^(RSK|MON|EVL|KOM|PMT|PRG|KEG|SUB|KS|TGT|TGTKS)-/.test(x));
      if(ids.length)for(const [table,cols] of Object.values(T)){
        if(cols[0]!=='id')continue;
        const rows=await q`select nama_opd from ${q(table)} where id in ${q(ids)}`;
        if(rows.some(r=>norm(r.nama_opd)!==norm(me.nama_opd)))throw new Error('Akses ditolak: data milik OPD lain.');}}
    const out=await execute((text,params)=>q.unsafe(text,params),fn,args,{opd:admin?null:me.nama_opd});
    result=out.result;doc=out.doc;
    if(write&&result?.ok!==false)await save(q,out.sheets);}; // gagal = tidak ada yang disimpan
  if(write)await db.begin(work);else await work(db); // baca data tanpa transaksi
  if(doc&&result?.ok)result.base64=await docx(doc.blocks);
  return {result};}

Deno.serve(async req=>{
  if(req.method!=='POST')return new Response('ok',{headers:CORS}); // preflight & pemanasan
  try{
    if(!SECRET)throw new Error('SESSION_SECRET belum diatur.');
    const {fn,args=[]}=await req.json();
    return Response.json(await handle(fn,args,req.headers.get('x-session')),{headers:CORS});
  }catch(e){console.error(e);return Response.json({error:e.message},{status:e.message==='SESI_HABIS'?401:400,headers:CORS});}});
