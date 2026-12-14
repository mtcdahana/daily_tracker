const APP = { SHEETS: { team:'Master_Tim', tasks:'Master_Pekerjaan', logs:'Log_Harian' }, HEADERS: { team:['Email','PIN','Nama_PIC','Role','Streak_Hari','Last_Update_Date'], tasks:['ID_Task','Nama_Pekerjaan','Kategori','Vendor','PIC','Target_Selesai','Progress_Persen','Status','Last_Note','Last_Update_Date','Last_Photo_URL','Bulan','Mulai_Kerja','No_Urut'], logs:['Log_ID','Timestamp','Tanggal','ID_Task','Nama_Pekerjaan','Pelapor','Status','Progress_Persen','Catatan','Link_Foto_Drive','Caption_Foto'] }, CATEGORIES:['Pemeliharaan','Perbaikan','Project','Dokumen'], STATUSES:['On Progress','Tidak ada kegiatan','Kendala','Selesai'] };
function jsonOutput_(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function doGet(e){
  const action = (e && e.parameter && e.parameter.action) || 'health';
  if (action === 'health') {
    return jsonOutput_({
      success: true,
      service: 'Maintenance Daily Tracker API',
      status: 'ok',
      timestamp: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss')
    });
  }
  return jsonOutput_({ success: false, error: 'Gunakan POST untuk memanggil API.' });
}
function doPost(e){
  try {
    const raw = (e && e.postData && e.postData.contents) || '{}';
    const req = JSON.parse(raw);
    const fn = String(req.fn || '').trim();
    const args = Array.isArray(req.args) ? req.args : (req.payload !== undefined ? [req.payload] : []);
    const handlers = {
      loginUser: loginUser,
      getInitialData: getInitialData,
      getTaskHistory: getTaskHistory,
      submitDailyUpdate: submitDailyUpdate,
      createNewTask: createNewTask,
      updateTask: updateTask,
      deleteTask: deleteTask,
      copyTasksFromMonth: copyTasksFromMonth,
      deleteProgressLog: deleteProgressLog,
      getAdminUsers: getAdminUsers,
      saveAdminUser: saveAdminUser,
      deleteAdminUser: deleteAdminUser,
      getReportLogs: getReportLogs,
      getDriveImageBase64: getDriveImageBase64
    };
    if (!fn || !Object.prototype.hasOwnProperty.call(handlers, fn)) {
      return jsonOutput_({ success: false, error: 'Aksi API tidak dikenal: ' + fn });
    }
    const result = handlers[fn].apply(null, args);
    return jsonOutput_(result);
  } catch (err) {
    return jsonOutput_({
      success: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}
function setupDatabase(spreadsheetId){
  const props=PropertiesService.getScriptProperties(),active=SpreadsheetApp.getActiveSpreadsheet(),requested=String(spreadsheetId||'').trim(),id=requested||(active?active.getId():props.getProperty('SPREADSHEET_ID'));let ss=active&&(!requested||requested===active.getId())?active:null;
  if(!ss&&id){try{ss=SpreadsheetApp.openById(id);}catch(e){ss=null;}}
  if(!ss)ss=SpreadsheetApp.create('Maintenance Daily Tracker');
  props.setProperty('SPREADSHEET_ID',ss.getId());
  const defs=[['team',APP.HEADERS.team],['tasks',APP.HEADERS.tasks],['logs',APP.HEADERS.logs]];
  defs.forEach(([k,h])=>{let sh=ss.getSheetByName(APP.SHEETS[k]);if(!sh)sh=ss.insertSheet(APP.SHEETS[k]);if(sh.getLastRow()===0)sh.getRange(1,1,1,h.length).setValues([h]);sh.setFrozenRows(1);sh.getRange(1,1,1,h.length).setFontWeight('bold').setBackground('#e7f0ec');});
  const team=ss.getSheetByName(APP.SHEETS.team);team.getRange('B:B').setNumberFormat('@');team.getRange('F:F').setNumberFormat('@');
  if(team.getLastRow()===1){const rows=[['hafidh.ef@dahana.id','1234','Hafidh','PIC',0,''],['rizal.uh@dahana.id','1234','Rizal Umar','PIC',0,''],['kalbar.mihad@dahana.id','1234','Kalbar','PIC',0,''],['tono.h@dahana.id','1234','Tono','PIC',0,''],['yayan.supyana@dahana.id','1234','Yayan','PIC',0,''],['m.naufal@dahana.id','1234','Naufal','PIC',0,''],['anugrah.ramadhan@dahana.id','1234','Anugrah','PIC',0,''],['edi.supriatna@dahana.id','1234','Edi Supriatna','Manager',0,''],['syahrizal@dahana.id','1234','Syahrizal','Manager',0,'']];team.getRange(2,1,rows.length,6).setNumberFormat('@');team.getRange(2,1,rows.length,6).setValues(rows);}
  const folder=rootFolder_();
  return {success:true,spreadsheetUrl:ss.getUrl(),rootFolderId:folder.getId(),message:'Database siap.'};
}
let dbCache_=null;
function db_(){if(dbCache_)return dbCache_;const id=PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');if(!id)throw Error('Jalankan setupDatabase() dahulu dari Apps Script Editor.');dbCache_=SpreadsheetApp.openById(id);return dbCache_;}
function rows_(name){const sh=db_().getSheetByName(name),v=sh.getDataRange().getValues();if(v.length<2)return [];const headers=v[0];return v.slice(1).filter(r=>r.some(x=>x!==''&&x!==null)).map(r=>Object.fromEntries(headers.map((h,i)=>[h,r[i]])));}
function writeRows_(name,headers,rows){const sh=db_().getSheetByName(name);if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,headers.length).clearContent();if(rows.length)sh.getRange(2,1,rows.length,headers.length).setValues(rows.map(o=>headers.map(h=>o[h]??'')));}
function today_(){return Utilities.formatDate(new Date(),'Asia/Jakarta','yyyy-MM-dd');}
function strDate_(d){if(!d)return '';if(d instanceof Date)return Utilities.formatDate(d,'Asia/Jakarta','yyyy-MM-dd');return String(d).slice(0,10);}
function monthKey_(d){return strDate_(d).slice(0,7);}
function rootFolder_(){const props=PropertiesService.getScriptProperties(),id=props.getProperty('ROOT_FOLDER_ID'),name='FOTO_UPDATE_MTC_VSC';let folder=null;if(id){try{const saved=DriveApp.getFolderById(id);if(saved.getName()===name)folder=saved;}catch(e){}}if(!folder){folder=DriveApp.createFolder(name);props.setProperty('ROOT_FOLDER_ID',folder.getId());}return folder;}
function setupPhotoStorage(){const folder=rootFolder_();return {success:true,name:folder.getName(),url:folder.getUrl(),id:folder.getId()};}
function jsonSafe_(o){return JSON.parse(JSON.stringify(o,(k,v)=>v instanceof Date?Utilities.formatDate(v,'Asia/Jakarta','yyyy-MM-dd HH:mm:ss'):v));}
