"""Persistent XLSX and photo storage for the localhost demo."""
import base64, calendar, json, os, re, sys
from datetime import datetime, date, timezone, timedelta
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

BASE = os.path.dirname(os.path.abspath(__file__))
BOOK = os.path.join(BASE, 'Maintenance_Tracker_Dummy.xlsx')
PHOTO_DIR = os.path.join(BASE, 'uploads')
TZ = timezone(timedelta(hours=7), 'WIB')
HEADERS = {
 'Master_Tim':['Email','PIN','Nama_PIC','Role','Streak_Hari','Last_Update_Date'],
 'Master_Pekerjaan':['ID_Task','Nama_Pekerjaan','Kategori','Vendor','PIC','Target_Selesai','Progress_Persen','Status','Last_Note','Last_Update_Date','Last_Photo_URL','Bulan','Mulai_Kerja','No_Urut'],
 'Log_Harian':['Log_ID','Timestamp','Tanggal','ID_Task','Nama_Pekerjaan','Pelapor','Status','Progress_Persen','Catatan','Link_Foto_Drive','Caption_Foto']}
USERS=[('hafidh.ef@dahana.id','1234','Hafidh','PIC'),('rizal.uh@dahana.id','1234','Rizal Umar','PIC'),('kalbar.mihad@dahana.id','1234','Kalbar','PIC'),('tono.h@dahana.id','1234','Tono','PIC'),('yayan.supyana@dahana.id','1234','Yayan','PIC'),('m.naufal@dahana.id','1234','Naufal','PIC'),('anugrah.ramadhan@dahana.id','1234','Anugrah','PIC'),('edi.supriatna@dahana.id','1234','Edi Supriatna','Manager'),('syahrizal@dahana.id','1234','Syahrizal','Manager')]
TODAY=lambda: datetime.now(TZ).strftime('%Y-%m-%d')
def init():
 os.makedirs(PHOTO_DIR,exist_ok=True)
 if os.path.exists(BOOK): return
 wb=Workbook(); wb.remove(wb.active)
 for name,headers in HEADERS.items():
  ws=wb.create_sheet(name);ws.append(headers);ws.freeze_panes='A2';ws.auto_filter.ref=ws.dimensions
  for c in ws[1]: c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor='176B50');c.alignment=Alignment(vertical='center')
  ws.row_dimensions[1].height=24
 ws=wb['Master_Tim']
 for e,p,n,r in USERS:ws.append([e,p,n,r,0,''])
 month=TODAY()[:7]
 for row in [
  ['TSK-001','Inspeksi berkala kompresor','Pemeliharaan','Internal','Hafidh, Rizal Umar','',35,'On Progress','Pemeriksaan filter dan tekanan.','', '',month,month+'-01',1],
  ['TSK-002','Perbaikan pompa pendingin','Perbaikan','Workshop','Kalbar, Tono',month+'-22',55,'Kendala','Menunggu seal pengganti.','', '',month,month+'-05',2],
  ['TSK-003','Pembaruan dokumen inspeksi','Dokumen','-','Yayan, Naufal',month+'-28',0,'On Progress','Belum ada update harian.','', '',month,month+'-01',3]]:wb['Master_Pekerjaan'].append(row)
 for ws in wb.worksheets:
  ws.sheet_view.showGridLines=False
  for col in ws.columns:
   letter=col[0].column_letter; longest=max((len(str(c.value or '')) for c in col),default=8)
   ws.column_dimensions[letter].width=min(max(longest+2,12),36)
 wb.save(BOOK)
def rows(wb,name):
 ws=wb[name]; hs=[c.value for c in ws[1]]
 return [dict(zip(hs,r)) for r in ws.iter_rows(min_row=2,values_only=True) if any(v is not None for v in r)]
def put(wb,name,items):
 ws=wb[name]; hs=HEADERS[name]
 if ws.max_row>1:ws.delete_rows(2,ws.max_row-1)
 for item in items:ws.append([item.get(h,'') for h in hs])
 ws.auto_filter.ref=ws.dimensions
def token(u):
 import hashlib
 return hashlib.sha256(f"{u['Email'].lower()}:{u['PIN']}:local-demo-secret".encode()).hexdigest()[:24]
def get_user(wb,email,tok):
 u=next((x for x in rows(wb,'Master_Tim') if str(x['Email']).lower()==str(email).lower()),None)
 if not u or token(u)!=str(tok):raise ValueError('Sesi lokal tidak valid. Silakan masuk kembali.')
 return u
def safe_task(t):
 if not t:return None
 t=dict(t);t['Progress_Persen']=int(t.get('Progress_Persen') or 0);t['No_Urut']=int(t.get('No_Urut') or 0)
 for k in ('Target_Selesai','Mulai_Kerja','Last_Update_Date'):
  if isinstance(t.get(k),(datetime,date)):t[k]=t[k].strftime('%Y-%m-%d')
 return t
def clean(x):
 if isinstance(x,(datetime,date)):return x.strftime('%Y-%m-%d')
 return x
def initial(wb,u):
 all_tasks=[safe_task(t) for t in rows(wb,'Master_Pekerjaan')]
 mine=[t for t in all_tasks if u['Role']=='Manager' or u['Nama_PIC'] in [p.strip() for p in str(t.get('PIC') or '').split(',')]]
 users=[x for x in rows(wb,'Master_Tim') if x['Role']=='PIC']
 logs=rows(wb,'Log_Harian');photos=[]
 for l in logs:
  if clean(l.get('Tanggal'))==TODAY():
   urls=str(l.get('Link_Foto_Drive') or '').split(' | ');caps=str(l.get('Caption_Foto') or '').split(' | ')
   photos += [{'url':url,'caption':caps[i] if i<len(caps) else '', 'task':l['Nama_Pekerjaan'],'pic':l['Pelapor'],'date':clean(l['Tanggal'])} for i,url in enumerate(urls) if url]
 return {'success':True,'user':{'Email':u['Email'],'Nama_PIC':u['Nama_PIC'],'Role':u['Role'],'Streak_Hari':int(u.get('Streak_Hari') or 0)},'tasks':mine,'allTasks':all_tasks,'teamStatus':[{'name':x['Nama_PIC'],'active':clean(x.get('Last_Update_Date'))==TODAY()} for x in users],'todayPhotos':photos,'isShowingRecentFallback':False,'serverDate':TODAY()}
def photo_save(data,task,pic,i):
 raw=base64.b64decode(str(data).split(',',1)[-1]);ext='jpg';slug=lambda s:re.sub(r'[^A-Za-z0-9_-]+','_',s).strip('_')[:28]
 name=f"{TODAY().replace('-','')}_{slug(task)}_{slug(pic)}_{datetime.now(TZ).strftime('%H%M%S')}_{i+1}.{ext}"
 with open(os.path.join(PHOTO_DIR,name),'wb') as f:f.write(raw)
 return '/uploads/'+name
def api(req):
 init(); wb=load_workbook(BOOK); fn=req['fn']; args=req.get('args',[]);p=args[0] if args else {}
 if fn=='init':return {'success':True,'workbook':BOOK,'photoFolder':PHOTO_DIR}
 if fn=='loginUser':
  email,pin=args;u=next((x for x in rows(wb,'Master_Tim') if str(x['Email']).lower()==str(email).lower() and str(x['PIN'])==str(pin)),None)
  if not u:return {'success':False,'message':'Email atau PIN tidak cocok.'}
  return {'success':True,'sessionToken':token(u),'user':{'Email':u['Email'],'Nama_PIC':u['Nama_PIC'],'Role':u['Role'],'Streak_Hari':int(u.get('Streak_Hari') or 0)},'initialData':initial(wb,u)}
 if fn=='getInitialData':return initial(wb,get_user(wb,args[0],args[1]))
 if fn=='getTaskHistory':
  u=get_user(wb,args[1],args[2]);t=next((x for x in rows(wb,'Master_Pekerjaan') if x['ID_Task']==args[0]),None)
  if not t:raise ValueError('Tugas tidak ditemukan.')
  hs=[x for x in rows(wb,'Log_Harian') if x['ID_Task']==args[0]];hs.sort(key=lambda x:str(x.get('Timestamp')),reverse=True)
  for x in hs:
   for k in ('Timestamp','Tanggal'):x[k]=clean(x.get(k))
  return {'success':True,'task':safe_task(t),'history':hs}
 if fn in ('getAdminUsers','getReportLogs'):
  u=get_user(wb,args[0],args[1])
  if u['Role']!='Manager':raise ValueError('Akses manager diperlukan.')
  if fn=='getAdminUsers':return {'success':True,'users':rows(wb,'Master_Tim')}
  logs=rows(wb,'Log_Harian')
  for x in logs:
   for k in ('Timestamp','Tanggal'):x[k]=clean(x.get(k))
  return {'success':True,'logs':logs,'tasks':[safe_task(x) for x in rows(wb,'Master_Pekerjaan')]}
 if fn=='getDriveImageBase64':
  get_user(wb,args[1],args[2]);return ''
 email=p.get('email') or p.get('requestorEmail'); tok=p.get('token') or (args[1] if len(args)>1 else '')
 u=get_user(wb,email,tok)
 def manager():
  if u['Role']!='Manager':raise ValueError('Akses manager diperlukan.')
 if fn in ('saveAdminUser','deleteAdminUser'):
  manager();us=rows(wb,'Master_Tim')
  if fn=='saveAdminUser':
   old=next((x for x in us if str(x['Email']).lower()==str(p.get('originalEmail','')).lower()),None)
   if old:old.update({'Email':p['email'].lower(),'PIN':str(p['pin']),'Nama_PIC':p['nama'],'Role':p['role']})
   else:us.append({'Email':p['email'].lower(),'PIN':str(p['pin']),'Nama_PIC':p['nama'],'Role':p['role'],'Streak_Hari':0,'Last_Update_Date':''})
  else:
   if str(p['email']).lower()==str(u['Email']).lower():raise ValueError('Akun yang sedang digunakan tidak dapat dihapus.')
   us=[x for x in us if str(x['Email']).lower()!=str(p['email']).lower()]
  put(wb,'Master_Tim',us);wb.save(BOOK);return {'success':True,'users':us}
 if fn in ('createNewTask','updateTask','deleteTask','copyTasksFromMonth'):
  manager();ts=rows(wb,'Master_Pekerjaan')
  if fn=='createNewTask':
   n=max([int(re.sub(r'\D','',str(t['ID_Task'])) or 0) for t in ts] or [0])+1
   max_no=max([int(x.get('No_Urut') or 0) for x in ts if x.get('Bulan')==p['bulan']] or [0]);t={'ID_Task':f'TSK-{n:03d}','Nama_Pekerjaan':p['namaPekerjaan'],'Kategori':p['kategori'],'Vendor':p.get('vendor') or '-', 'PIC':', '.join(p.get('picList',[])),'Target_Selesai':p.get('targetSelesai') or '', 'Progress_Persen':0,'Status':'On Progress','Last_Note':'Belum ada update harian.','Last_Update_Date':'','Last_Photo_URL':'','Bulan':p['bulan'],'Mulai_Kerja':p.get('mulaiKerja') or '', 'No_Urut':int(p.get('noUrut') or max_no+1)};ts.append(t);put(wb,'Master_Pekerjaan',ts);wb.save(BOOK);return {'success':True,'newTask':safe_task(t)}
  if fn=='updateTask':
   t=next(x for x in ts if x['ID_Task']==p['idTask']);t.update({'Nama_Pekerjaan':p['namaPekerjaan'],'Kategori':p['kategori'],'Vendor':p.get('vendor') or '-', 'PIC':', '.join(p.get('picList',[])),'Target_Selesai':p.get('targetSelesai') or '', 'Bulan':p['bulan'],'Mulai_Kerja':p.get('mulaiKerja') or '', 'No_Urut':int(p.get('noUrut') or 1)});put(wb,'Master_Pekerjaan',ts);wb.save(BOOK);return {'success':True,'updatedTask':safe_task(t)}
  if fn=='deleteTask':
   ls=rows(wb,'Log_Harian');gone=[x for x in ls if x['ID_Task']==p['idTask']]
   for l in gone:
    for url in str(l.get('Link_Foto_Drive') or '').split(' | '):delete_photo_url(url)
   put(wb,'Log_Harian',[x for x in ls if x['ID_Task']!=p['idTask']]);put(wb,'Master_Pekerjaan',[x for x in ts if x['ID_Task']!=p['idTask']]);wb.save(BOOK);return {'success':True,'idTask':p['idTask'],'deletedLogs':len(gone)}
  src=[x for x in ts if x['ID_Task'] in p.get('taskIds',[])];start=max([int(t.get('No_Urut') or 0) for t in ts if t['Bulan']==p['targetMonth']] or [0]);copies=[]
  for i,t in enumerate(src):
   new=dict(t);next_number=max([int(re.sub(r'\D','',str(x['ID_Task'])) or 0) for x in ts+copies] or [0])+1;new['ID_Task']='TSK-'+str(next_number).zfill(3);target_day=calendar.monthrange(int(p['targetMonth'][:4]),int(p['targetMonth'][5:7]))[1];new.update({'Bulan':p['targetMonth'],'Mulai_Kerja':p['targetMonth']+'-01','Target_Selesai':p['targetMonth']+'-'+str(target_day).zfill(2) if t.get('Target_Selesai') else '', 'Progress_Persen':0,'Status':'On Progress','Last_Note':'Belum ada update harian.','Last_Update_Date':'','Last_Photo_URL':'','No_Urut':start+i+1});copies.append(new)
  put(wb,'Master_Pekerjaan',ts+copies);wb.save(BOOK);return {'success':True,'copiedTasks':copies}
 if fn=='submitDailyUpdate':
  t=next((x for x in rows(wb,'Master_Pekerjaan') if x['ID_Task']==p['idTask']),None)
  if not t:raise ValueError('Tugas tidak ditemukan.')
  if u['Role']=='PIC' and u['Nama_PIC'] not in [x.strip() for x in str(t['PIC']).split(',')]:raise ValueError('Tugas ini bukan penugasan Anda.')
  status=p.get('status','On Progress');progress=int(t.get('Progress_Persen') or 0)
  if status=='Selesai':progress=100
  elif status in ('On Progress','Kendala') and clean(t.get('Last_Update_Date'))!=TODAY():
   start=str(clean(t.get('Mulai_Kerja') or '') or (str(t.get('Bulan') or TODAY()[:7])+'-01'));target=clean(t.get('Target_Selesai') or '')
   step=5
   if target:
    try:
     days=max(1,(datetime.strptime(target,'%Y-%m-%d')-datetime.strptime(start,'%Y-%m-%d')).days+1);step=max(1,int(100/days+0.5))
    except Exception:step=5
   progress=min(99,progress+step)
  pics=[]
  for i,data in enumerate(p.get('photosBase64') or []):pics.append(photo_save(data,t['Nama_Pekerjaan'],u['Nama_PIC'],i))
  timestamp=datetime.now(TZ).strftime('%Y-%m-%d %H:%M:%S');logid='LOG-'+datetime.now(TZ).strftime('%Y%m%d-%H%M%S')+'-'+str(os.getpid())
  ls=rows(wb,'Log_Harian');ls.append({'Log_ID':logid,'Timestamp':timestamp,'Tanggal':TODAY(),'ID_Task':t['ID_Task'],'Nama_Pekerjaan':t['Nama_Pekerjaan'],'Pelapor':u['Nama_PIC'],'Status':status,'Progress_Persen':progress,'Catatan':p.get('catatan',''),'Link_Foto_Drive':' | '.join(pics),'Caption_Foto':' | '.join(str(x).replace('|','-') for x in (p.get('photoCaptions') or []))});put(wb,'Log_Harian',ls)
  ts=rows(wb,'Master_Pekerjaan');t=next(x for x in ts if x['ID_Task']==p['idTask']);t.update({'Progress_Persen':progress,'Status':status,'Last_Note':p.get('catatan',''),'Last_Update_Date':TODAY(),'Last_Photo_URL':pics[0] if pics else t.get('Last_Photo_URL','')});put(wb,'Master_Pekerjaan',ts)
  us=rows(wb,'Master_Tim');who=next(x for x in us if x['Email'].lower()==u['Email'].lower())
  if clean(who.get('Last_Update_Date'))!=TODAY():who['Streak_Hari']=int(who.get('Streak_Hari') or 0)+1;who['Last_Update_Date']=TODAY()
  put(wb,'Master_Tim',us);wb.save(BOOK);return {'success':True,'newStreak':who['Streak_Hari'],'photoUrl':pics[0] if pics else '', 'photoUrls':pics,'photoCaptions':p.get('photoCaptions',[]),'serverDate':TODAY(),'updatedTask':safe_task(t),'message':'Update tersimpan ke workbook lokal.'}
 if fn=='deleteProgressLog':
  logs=rows(wb,'Log_Harian');l=next((x for x in logs if x['Log_ID']==p['logId']),None)
  if not l:raise ValueError('Log tidak ditemukan.')
  if u['Role']!='Manager' and l['Pelapor']!=u['Nama_PIC']:raise ValueError('Tidak dapat menghapus laporan pengguna lain.')
  delete_photo_url(l.get('Link_Foto_Drive',''));logs=[x for x in logs if x['Log_ID']!=p['logId']];put(wb,'Log_Harian',logs)
  ts=rows(wb,'Master_Pekerjaan');t=next(x for x in ts if x['ID_Task']==p['idTask']);remain=[x for x in logs if x['ID_Task']==p['idTask']];remain.sort(key=lambda x:str(x.get('Timestamp')),reverse=True)
  if remain:
   l=remain[0];t.update({'Progress_Persen':l['Progress_Persen'],'Status':l['Status'],'Last_Note':l['Catatan'],'Last_Update_Date':clean(l['Tanggal']),'Last_Photo_URL':str(l.get('Link_Foto_Drive') or '').split(' | ')[0]})
  else:t.update({'Progress_Persen':0,'Status':'On Progress','Last_Note':'Belum ada update harian.','Last_Update_Date':'','Last_Photo_URL':''})
  put(wb,'Master_Pekerjaan',ts);wb.save(BOOK);return {'success':True,'history':remain,'updatedTask':safe_task(t)}
 raise ValueError(f'Endpoint {fn} belum tersedia.')
def delete_photo_url(url):
 name=os.path.basename(str(url).split('?',1)[0]);path=os.path.join(PHOTO_DIR,name)
 if name and os.path.isfile(path):os.remove(path)
if __name__=='__main__':
 try:
  payload=json.load(sys.stdin);print(json.dumps(api(payload),ensure_ascii=False,default=clean))
 except Exception as exc:print(json.dumps({'error':str(exc)},ensure_ascii=False));sys.exit(1)
