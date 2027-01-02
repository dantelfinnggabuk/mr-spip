// Hanya mengambil tabel yang dipakai fungsi, disaring per OPD dan tahun
import T from './tables.js';
import {run,sheet} from './engine.js';
const learned={}; // fungsi -> tabel yang dipakainya
// Daftar awal: server yang baru menyala langsung mengambil semuanya sekali jalan
const SEED={
  loadData:'Konteks Target_Tahunan_KS Program Kegiatan SubKeg Target_Tahunan Master Monitoring Evaluasi',
  getAdminDashboardData:'Users Master Monitoring',
  getDaftarTahunOPD:'Master', getDaftarOPD:'Users',
  getDaftarRisiko:'Master Monitoring',
  getDaftarKomunikasi:'Komunikasi', getDaftarPemantauan:'Pemantauan'};
const YEAR_ARG={loadData:2,getAdminDashboardData:0,getKomunikasiPemantauanSemuaOPD:0,getEvaluasiSemuaOPDAdmin:0,getMaturitasSemuaOPD:0,getMaturitasOPD:1,getRisikoMangkrak:2,generateLaporanSemesterAdmin:0};
const NEEDED='id nama_opd tahun jenis skor warna tingkat status_siklus'.split(' ');
export const norm=s=>String(s).replace(/\s+/g,' ').trim().toLowerCase();
const N=c=>`lower(trim(regexp_replace(${c},'\\s+',' ','g')))`;

export function buildQuery(names,{opd,year}){
  const params=[],idx={};
  const p=(k,v)=>idx[k]??(params.push(v),idx[k]=`$${params.length}::text`);
  const parts=names.map(name=>{
    const [table,cols]=T[name],where=[];let select='*';
    const match=()=>`(tahun=${p('y',year)} or status_siklus like 'Diterima%')`;
    if(opd&&name!=='MR_Users'){
      let w=`${N('nama_opd')}=${p('o',norm(opd))}`;
      if(name==='MR_Master')w=`(${w} or upper(kode_risiko) like 'RSP%')`; // urutan kode RSP dipakai bersama
      where.push(w);}
    if(year){
      if(name==='MR_Master')select='row_id,'+cols.map(c=>NEEDED.includes(c)?c:`case when ${match()} then ${c} else '' end as ${c}`).join(',');
      if(name==='MR_Monitoring'||name==='MR_Evaluasi')where.push(`id_risiko in (select id from mr_master where ${match()})`);
      if(name==='MR_Komunikasi'||name==='MR_Pemantauan')where.push(`tahun=${p('y',year)}`);}
    const inner=`select ${select} from ${table}${where.length?' where '+where.join(' and '):''}`;
    return `(select coalesce(json_agg(x order by x.row_id),'[]') from (${inner}) x) as "${name}"`;});
  return ['select '+parts.join(','),params];
}
export async function execute(query,fn,args,filter){
  const year=fn in YEAR_ARG?String(args[YEAR_ARG[fn]]??''):'';
  const need=learned[fn]??=new Set((SEED[fn]?.split(' ')??[]).map(n=>'MR_'+n)),data={};
  for(let i=0;i<=Object.keys(T).length;i++){
    const fetch=[...need].filter(n=>!data[n]);
    if(fetch.length){const [text,params]=buildQuery(fetch,{...filter,year});Object.assign(data,(await query(text,params))[0]);}
    const sheets={},missing=new Set();
    const proxy=new Proxy({},{get(_,n){
      if(!Object.hasOwn(T,n))return undefined;
      if(!data[n])missing.add(n);
      const cols=T[n][1];
      return sheets[n]??=sheet(cols,(data[n]??[]).map(r=>({id:r.row_id,cells:cols.map(c=>r[c])})));}});
    const app=run(proxy);
    if(!Object.hasOwn(app.fns,fn))throw new Error('Fitur ini tidak tersedia: '+fn);
    let result,error;
    try{result=app.fns[fn](...structuredClone(args));}catch(e){error=e;}
    if(!missing.size){if(error)throw error;return {result,doc:app.state.doc,sheets};}
    missing.forEach(n=>need.add(n)); // ambil tabel yang kurang, lalu ulangi
  }
  throw new Error('Gagal memuat data.');
}
