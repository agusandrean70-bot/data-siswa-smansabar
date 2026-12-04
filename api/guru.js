export default async function handler(req,res){
  if(req.method!=='POST') return res.status(405).json({success:false,message:'Method not allowed'});
  const gasUrl=process.env.GAS_WEB_APP_URL, secret=process.env.API_SHARED_SECRET;
  if(!gasUrl || !secret) return res.status(500).json({success:false,message:'Environment variables belum lengkap'});
  try {
    const {action,args}=req.body||{};
    const allowed=['getAvailableSheets','getSpreadsheetUrl','initDatabase','getDataSiswa','saveSiswa','deleteSiswa','importBatchData','getAllDataForExport','getDashboardStats','getKartuPelajarData','getPengaturan','simpanPengaturan','catatPresensi','getRekapPresensi','catatKetidakhadiran','alpaSemuaBelum','getMonitoringPresensi','getLaporanMonitoringRentang','getLaporanBulanan','getLaporanIndividu'];
    if(!allowed.includes(action)||!Array.isArray(args)) return res.status(400).json({success:false,message:'Aksi atau argumen tidak valid'});
    const upstream=await fetch(gasUrl,{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({action,args,token:secret}),redirect:'follow'});
    const payload=await upstream.json();
    if(!upstream.ok || !payload.success) return res.status(502).json({success:false,message:payload.message||'Backend Apps Script gagal'});
    return res.status(200).json({success:true,data:payload.data});
  } catch(e){ return res.status(502).json({success:false,message:e.message||'Gagal menghubungi backend'}); }
}
