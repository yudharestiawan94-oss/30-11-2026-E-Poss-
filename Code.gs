/**
 * JAYA WARNA ePOS — Google Apps Script backend
 * Compatible with YUDA_ePOS_Database_Terintegrasi_v6 workbook.
 * Header row: 4. Existing business sheets and formulas are preserved.
 * New optional sheet: AUDIT_LOG (created automatically if absent).
 */
const JW_HEADER_ROW = 4;
const JW_SHEETS = {
  cat: 'STOK_CAT', noncat: 'STOK_NON_CAT', tinta: 'STOK_TINTA',
  tintaLog: 'LOG_MUTASI_TINTA', sales: 'PENJUALAN_NOTA',
  detail: 'DETAIL_ITEM_TERJUAL', audit: 'AUDIT_LOG'
};

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const p = (e && e.parameter) || {};
    const action = String(p.action || 'sync').toLowerCase();
    if (action === 'ping' || action === 'health') {
      return jwJson_({status:'ok', message:'Jaya Warna ePOS backend online', spreadsheet:ss.getName(), timestamp:new Date().toISOString()});
    }
    if (action === 'audit') {
      const role = String(p.role || '').toLowerCase();
      if (role !== 'owner') return jwJson_({status:'error', message:'Akses audit hanya untuk Owner.'});
      return jwJson_({status:'ok', auditLog:jwReadAudit_(ss, Number(p.limit)||200)});
    }
    if (action === 'report') {
      const role = String(p.role || '').toLowerCase();
      if (role !== 'admin' && role !== 'owner') return jwJson_({status:'error', message:'Laporan hanya untuk Admin dan Owner.'});
      return jwJson_({status:'ok', report:jwBuildReport_(ss, p)});
    }
    return jwJson_({
      status:'ok',
      masterStok:jwReadCat_(ss.getSheetByName(JW_SHEETS.cat)),
      masterNonCat:jwReadNonCat_(ss.getSheetByName(JW_SHEETS.noncat)),
      masterTinta:jwReadTinta_(ss.getSheetByName(JW_SHEETS.tinta)),
      tintaLog:jwReadObjects_(ss.getSheetByName(JW_SHEETS.tintaLog)),
      salesLog:jwReadSales_(ss.getSheetByName(JW_SHEETS.sales), ss.getSheetByName(JW_SHEETS.detail))
    });
  } catch (err) { return jwJson_({status:'error', message:String(err && err.message || err)}); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let auditRow = 0;
  let auditSheet = null;
  let eventId = '';
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = String(req.action || '').trim().toUpperCase();
    const d = req.data || {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const user = String(req.user || 'Unknown').trim();
    const role = String(req.role || 'unknown').toLowerCase().trim();
    eventId = String(req.eventId || ('JW-' + Utilities.getUuid())).trim();

    jwAuthorize_(role, action);
    auditSheet = jwEnsureAuditSheet_(ss);
    const existing = jwFindAuditEvent_(auditSheet, eventId);
    if (existing && String(existing.status).toUpperCase() === 'SUCCESS') {
      return jwJson_({status:'ok', duplicate:true, message:'Event sudah pernah diproses.', eventId:eventId});
    }
    if (existing && String(existing.status).toUpperCase() === 'PROCESSING') {
      return jwJson_({status:'error', pending:true, message:'Event sedang/sempat diproses. Periksa AUDIT_LOG sebelum mengirim ulang.', eventId:eventId});
    }
    auditRow = jwStartAudit_(auditSheet, {eventId, user, role, action, ref:jwRef_(action,d), detail:JSON.stringify(d).slice(0,1500)});

    let result = {};
    switch (action) {
      case 'STOK_CAT_BARU': result = jwUpsertCat_(ss, d, 'new'); break;
      case 'STOK_CAT_EDIT': result = jwUpsertCat_(ss, d, 'edit'); break;
      case 'STOK_CAT_RESTOCK': result = jwUpsertCat_(ss, d, 'restock'); break;
      case 'HAPUS_STOK_CAT': result = jwDeleteComposite_(ss.getSheetByName(JW_SHEETS.cat), d, ['Nama Produk Cat','Base','Packaging']); break;
      case 'NON_CAT_BARU': result = jwUpsertNonCat_(ss, d, 'new'); break;
      case 'NON_CAT_EDIT': result = jwUpsertNonCat_(ss, d, 'edit'); break;
      case 'NON_CAT_RESTOCK': result = jwUpsertNonCat_(ss, d, 'restock'); break;
      case 'HAPUS_NON_CAT': result = jwDeleteComposite_(ss.getSheetByName(JW_SHEETS.noncat), d, ['Nama Barang Non Cat','Kategori','Satuan']); break;
      case 'MUTASI_TINTA': result = jwWriteTintaMutation_(ss, d, eventId); break;
      case 'HAPUS_MUTASI_TINTA': result = jwDeleteTintaMutation_(ss, d); break;
      case 'TRANSAKSI_BARU': result = jwWriteSale_(ss, d); break;
      case 'AUDIT_EVENT': result = {logged:true, event:d.event||'USER_EVENT'}; break;
      case 'HAPUS_TRANSAKSI': result = jwDeleteSale_(ss, d); break;
      default: throw new Error('Aksi tidak dikenal: ' + action);
    }
    jwFinishAudit_(auditSheet, auditRow, 'SUCCESS', JSON.stringify(result).slice(0,1500));
    return jwJson_({status:'ok', action:action, eventId:eventId, result:result});
  } catch (err) {
    if (auditSheet && auditRow) jwFinishAudit_(auditSheet, auditRow, 'FAILED', String(err && err.message || err));
    return jwJson_({status:'error', message:String(err && err.message || err), eventId:eventId});
  } finally { lock.releaseLock(); }
}

function jwAuthorize_(role, action) {
  const ownerOnly = ['HAPUS_TRANSAKSI'];
  const stockActions = ['STOK_CAT_BARU','STOK_CAT_EDIT','STOK_CAT_RESTOCK','HAPUS_STOK_CAT','NON_CAT_BARU','NON_CAT_EDIT','NON_CAT_RESTOCK','HAPUS_NON_CAT','MUTASI_TINTA','HAPUS_MUTASI_TINTA'];
  if (ownerOnly.indexOf(action) >= 0 && role !== 'owner') throw new Error('Aksi ini hanya boleh dilakukan Owner.');
  if (stockActions.indexOf(action) >= 0 && role !== 'admin' && role !== 'owner') throw new Error('Aksi stok hanya boleh dilakukan Admin atau Owner.');
  if (action === 'TRANSAKSI_BARU' && ['kasir','admin','owner'].indexOf(role) < 0) throw new Error('Role tidak diizinkan membuat transaksi.');
}
function jwJson_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function jwNorm_(s) { return String(s == null ? '' : s).trim().toLowerCase().replace(/[^a-z0-9]/g,''); }
function jwHeaders_(sh) { if (!sh) throw new Error('Sheet tidak ditemukan.'); const n=sh.getLastColumn(); if (!n) throw new Error('Header sheet kosong: '+sh.getName()); return sh.getRange(JW_HEADER_ROW,1,1,n).getDisplayValues()[0].map(x=>String(x).trim()); }
function jwCol_(headers, aliases) { const a=(Array.isArray(aliases)?aliases:[aliases]).map(jwNorm_); return headers.findIndex(h=>a.indexOf(jwNorm_(h))>=0); }
function jwRows_(sh) { if (!sh || sh.getLastRow() <= JW_HEADER_ROW) return []; const h=jwHeaders_(sh); return sh.getRange(JW_HEADER_ROW+1,1,sh.getLastRow()-JW_HEADER_ROW,h.length).getValues().filter(r=>r.some(v=>v!==''&&v!=null)).map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i]);return o;}); }
function jwReadObjects_(sh) { return jwRows_(sh); }
function jwValue_(o, aliases, fallback) { const keys=Object.keys(o||{}); for (let i=0;i<aliases.length;i++){const k=keys.find(x=>jwNorm_(x)===jwNorm_(aliases[i]));if(k!==undefined&&o[k]!==''&&o[k]!=null)return o[k];}return fallback; }
function jwNextEmptyRow_(sh, keyAliases) { const h=jwHeaders_(sh); const c=jwCol_(h,Array.isArray(keyAliases)?keyAliases:[keyAliases]); if(c<0) throw new Error('Kolom kunci tidak ditemukan pada '+sh.getName()); const last=Math.max(sh.getLastRow(),JW_HEADER_ROW); if(last>JW_HEADER_ROW){const vals=sh.getRange(JW_HEADER_ROW+1,c+1,last-JW_HEADER_ROW,1).getDisplayValues().flat();const i=vals.findIndex(v=>String(v).trim()==='');if(i>=0)return JW_HEADER_ROW+1+i;} const next=last+1; if(next>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),1); if(last>JW_HEADER_ROW){const src=sh.getRange(last,1,1,h.length),dst=sh.getRange(next,1,1,h.length);src.copyTo(dst,{contentsOnly:false});} return next; }
function jwAppendMapped_(sh, obj, map) { const h=jwHeaders_(sh); const keyAlias=Object.keys(map).length?map[Object.keys(map)[0]]:h[0]; const rowIndex=jwNextEmptyRow_(sh,keyAlias); const row=h.map(head=>{for(const key in map){if(map[key].some(a=>jwNorm_(a)===jwNorm_(head)) && obj[key]!==undefined)return obj[key];} const direct=Object.keys(obj).find(k=>jwNorm_(k)===jwNorm_(head));return direct===undefined?'':obj[direct];}); sh.getRange(rowIndex,1,1,h.length).setValues([row]); return rowIndex; }
function jwSetFields_(sh,row,fields){const h=jwHeaders_(sh);Object.keys(fields).forEach(k=>{const c=jwCol_(h,[k]);if(c>=0)sh.getRange(row,c+1).setValue(fields[k]);});}
function jwEnsureAuditSheet_(ss) {
  let sh=ss.getSheetByName(JW_SHEETS.audit);
  if(!sh){sh=ss.insertSheet(JW_SHEETS.audit);sh.getRange(1,1,1,1).setValue('JAYA WARNA — AUDIT LOG');sh.getRange(2,1,1,1).setValue('Jejak aktivitas sistem. Jangan menghapus baris audit.');sh.getRange(4,1,1,8).setValues([['Timestamp','User','Role','Action','Reference','Status','Detail','Event ID']]);sh.setFrozenRows(4);}
  return sh;
}
function jwFindAuditEvent_(sh,id){if(sh.getLastRow()<=JW_HEADER_ROW)return null;const h=jwHeaders_(sh),c=jwCol_(h,['Event ID']);if(c<0)return null;const vals=sh.getRange(JW_HEADER_ROW+1,c+1,sh.getLastRow()-JW_HEADER_ROW,1).getDisplayValues().flat();const i=vals.findIndex(v=>String(v)===id);if(i<0)return null;const row=sh.getRange(JW_HEADER_ROW+1+i,1,1,h.length).getValues()[0];return {row:JW_HEADER_ROW+1+i,status:row[jwCol_(h,['Status'])]};}
function jwStartAudit_(sh,o){const row=sh.getLastRow()+1;sh.getRange(row,1,1,8).setValues([[new Date(),o.user,o.role,o.action,o.ref,'PROCESSING',o.detail,o.eventId]]);return row;}
function jwFinishAudit_(sh,row,status,detail){const h=jwHeaders_(sh),s=jwCol_(h,['Status']),d=jwCol_(h,['Detail']);if(s>=0)sh.getRange(row,s+1).setValue(status);if(d>=0)sh.getRange(row,d+1).setValue(String(detail||'').slice(0,1500));}
function jwRef_(a,d){return String(d.noNota||d.id||d.kode||d.barang||d.nama||d.noNota||a);}
function jwReadCat_(sh){return jwRows_(sh).map(r=>({id:'STK-'+[r['Nama Produk Cat'],r.Base,r.Packaging].map(x=>String(x||'')).join('|'),barang:r['Nama Produk Cat']||'',base:r.Base||'',packaging:r.Packaging||'',stok:Number(r['Sisa Stok']||0),hargaBeli:Number(r['Harga Beli Satuan']||0),subtotalBeli:Number(r['Subtotal Harga Beli']||0),ket:r['Keterangan Barang']||''}));}
function jwReadNonCat_(sh){return jwRows_(sh).map(r=>({id:'NC-'+[r['Nama Barang Non Cat'],r.Kategori,r.Satuan].map(x=>String(x||'')).join('|'),nama:r['Nama Barang Non Cat']||'',kategori:r.Kategori||'',satuan:r.Satuan||'',stok:Number(r['Sisa Stok (Auto)']||r['Sisa Stok']||0),hargaBeli:Number(r['Harga Modal (Rp)']||0),hargaJual:Number(r['Harga Jual Default (Rp)']||0),ket:r['Keterangan / Lokasi']||''}));}
function jwReadTinta_(sh){return jwRows_(sh).map(r=>({kode:r['Kode Tinta']||'',nama:r['Nama Warna Colourant']||'',stok:Number(r['Sisa Stok Tinta']||0),harga:Number(r['Harga Beli Satuan']||0)}));}
function jwFindComposite_(sh, aliases, vals){const h=jwHeaders_(sh);const cols=aliases.map(a=>jwCol_(h,[a]));if(cols.some(c=>c<0))throw new Error('Kolom kunci tidak ditemukan pada '+sh.getName());for(let r=JW_HEADER_ROW+1;r<=sh.getLastRow();r++){const row=sh.getRange(r,1,1,h.length).getValues()[0];if(cols.every((c,i)=>jwNorm_(row[c])===jwNorm_(vals[i])))return {row:r,headers:h,values:row,cols};}return null;}
function jwUpsertCat_(ss,d,mode){const sh=ss.getSheetByName(JW_SHEETS.cat);const key=[d.barang,d.base,d.packaging];if(!key[0])throw new Error('Nama Produk Cat wajib diisi.');let f=jwFindComposite_(sh,['Nama Produk Cat','Base','Packaging'],key);let oldKey=null;if(!f&&mode==='edit'&&String(d.id||'').indexOf('STK-')===0&&String(d.id).indexOf('|')>=0){oldKey=String(d.id).slice(4).split('|');if(oldKey.length===3){f=jwFindComposite_(sh,['Nama Produk Cat','Base','Packaging'],oldKey);if(f)jwRenameCatDetailRefs_(ss,oldKey,key);}}const h=jwHeaders_(sh);const c=(a)=>jwCol_(h,[a])+1;const qty=Math.max(0,Number(d.stok)||0);const price=Math.max(0,Number(d.hargaBeli)||0);if(!f){if(mode==='edit')throw new Error('Varian cat yang akan diedit tidak ditemukan.');const nr=jwNextEmptyRow_(sh,['Nama Produk Cat']);jwSetFields_(sh,nr,{'Nama Produk Cat':key[0],'Base':key[1],'Packaging':key[2],'Stok Awal / Masuk':qty,'Harga Beli Satuan':price,'Keterangan Barang':d.ket||'','Terakhir Update':new Date()});return {created:true};}
  const sold=jwSoldCatQty_(ss,key);const currentRemaining=Number(f.values[jwCol_(h,['Sisa Stok'])]||0);let opening=Number(f.values[jwCol_(h,['Stok Awal / Masuk'])]||0);if(mode==='restock')opening+=Math.max(0,qty-currentRemaining);else if(mode==='edit')opening=qty+sold;else opening=qty;if(mode==='edit'){sh.getRange(f.row,c('Nama Produk Cat')).setValue(key[0]);sh.getRange(f.row,c('Base')).setValue(key[1]);sh.getRange(f.row,c('Packaging')).setValue(key[2]);}sh.getRange(f.row,c('Stok Awal / Masuk')).setValue(opening);sh.getRange(f.row,c('Harga Beli Satuan')).setValue(price);if(c('Keterangan Barang'))sh.getRange(f.row,c('Keterangan Barang')).setValue(d.ket||'');if(c('Terakhir Update'))sh.getRange(f.row,c('Terakhir Update')).setValue(new Date());return {updated:true,openingStock:opening};}
function jwRenameCatDetailRefs_(ss,oldKey,newKey){const sh=ss.getSheetByName(JW_SHEETS.detail);if(!sh)return;const h=jwHeaders_(sh),a=jwCol_(h,['Nama Produk Cat']),b=jwCol_(h,['Base']),c=jwCol_(h,['Packaging']),g=jwCol_(h,['Kode Warna']);jwRows_(sh).forEach((r,i)=>{if(jwNorm_(r[h[a]])===jwNorm_(oldKey[0])&&jwNorm_(r[h[b]])===jwNorm_(oldKey[1])&&jwNorm_(r[h[c]])===jwNorm_(oldKey[2])&&jwNorm_(r[h[g]])!=='noncat'){const rr=JW_HEADER_ROW+1+i;sh.getRange(rr,a+1).setValue(newKey[0]);sh.getRange(rr,b+1).setValue(newKey[1]);sh.getRange(rr,c+1).setValue(newKey[2]);}});}
function jwRenameNonCatDetailRefs_(ss,oldKey,newKey){const sh=ss.getSheetByName(JW_SHEETS.detail);if(!sh)return;const h=jwHeaders_(sh),a=jwCol_(h,['Nama Produk Cat']),b=jwCol_(h,['Base']),c=jwCol_(h,['Packaging']),g=jwCol_(h,['Kode Warna']);jwRows_(sh).forEach((r,i)=>{if(jwNorm_(r[h[a]])===jwNorm_(oldKey[0])&&jwNorm_(r[h[c]])===jwNorm_(oldKey[2])&&jwNorm_(r[h[g]])==='noncat'){const rr=JW_HEADER_ROW+1+i;sh.getRange(rr,a+1).setValue(newKey[0]);if(b>=0)sh.getRange(rr,b+1).setValue(newKey[1]);sh.getRange(rr,c+1).setValue(newKey[2]);}});}
function jwSoldCatQty_(ss,key){const sh=ss.getSheetByName(JW_SHEETS.detail);if(!sh)return 0;const h=jwHeaders_(sh),c1=jwCol_(h,['Nama Produk Cat']),c2=jwCol_(h,['Base']),c3=jwCol_(h,['Packaging']),cq=jwCol_(h,['Qty Beli']);if([c1,c2,c3,cq].some(x=>x<0))return 0;return jwRows_(sh).filter(r=>jwNorm_(r[h[c1]])===jwNorm_(key[0])&&jwNorm_(r[h[c2]])===jwNorm_(key[1])&&jwNorm_(r[h[c3]])===jwNorm_(key[2])).reduce((s,r)=>s+(Number(r[h[cq]])||0),0);}
function jwUpsertNonCat_(ss,d,mode){const sh=ss.getSheetByName(JW_SHEETS.noncat);const key=[d.nama,d.kategori,d.satuan];if(!key[0])throw new Error('Nama Barang Non Cat wajib diisi.');let f=jwFindComposite_(sh,['Nama Barang Non Cat','Kategori','Satuan'],key);let oldKey=null;if(!f&&mode==='edit'&&String(d.id||'').indexOf('NC-')===0&&String(d.id).indexOf('|')>=0){oldKey=String(d.id).slice(3).split('|');if(oldKey.length===3){f=jwFindComposite_(sh,['Nama Barang Non Cat','Kategori','Satuan'],oldKey);if(f)jwRenameNonCatDetailRefs_(ss,oldKey,key);}}const h=jwHeaders_(sh),c=a=>jwCol_(h,[a])+1;const qty=Math.max(0,Number(d.stok)||0);if(!f){if(mode==='edit')throw new Error('Barang non-cat tidak ditemukan.');const nr=jwNextEmptyRow_(sh,['Nama Barang Non Cat']);jwSetFields_(sh,nr,{'Nama Barang Non Cat':key[0],'Kategori':key[1],'Satuan':key[2],'Stok Awal / Masuk':qty,'Harga Modal (Rp)':Number(d.hargaBeli)||0,'Harga Jual Default (Rp)':Number(d.hargaJual)||0,'Keterangan / Lokasi':d.ket||''});return {created:true};}const sold=jwSoldNonCatQty_(ss,key);const currentRemaining=Number(f.values[jwCol_(h,['Sisa Stok (Auto)'])]||0);let opening=Number(f.values[jwCol_(h,['Stok Awal / Masuk'])]||0);if(mode==='restock')opening+=Math.max(0,qty-currentRemaining);else if(mode==='edit')opening=qty+sold;if(mode==='edit'){sh.getRange(f.row,c('Nama Barang Non Cat')).setValue(key[0]);sh.getRange(f.row,c('Kategori')).setValue(key[1]);sh.getRange(f.row,c('Satuan')).setValue(key[2]);}sh.getRange(f.row,c('Stok Awal / Masuk')).setValue(opening);sh.getRange(f.row,c('Harga Modal (Rp)')).setValue(Number(d.hargaBeli)||0);sh.getRange(f.row,c('Harga Jual Default (Rp)')).setValue(Number(d.hargaJual)||0);sh.getRange(f.row,c('Keterangan / Lokasi')).setValue(d.ket||'');return {updated:true,openingStock:opening};}
function jwSoldNonCatQty_(ss,key){const sh=ss.getSheetByName(JW_SHEETS.detail);if(!sh)return 0;const h=jwHeaders_(sh),n=jwCol_(h,['Nama Produk Cat']),u=jwCol_(h,['Packaging']),g=jwCol_(h,['Kode Warna']),q=jwCol_(h,['Qty Beli']);if([n,u,g,q].some(x=>x<0))return 0;return jwRows_(sh).filter(r=>jwNorm_(r[h[n]])===jwNorm_(key[0])&&jwNorm_(r[h[u]])===jwNorm_(key[2])&&jwNorm_(r[h[g]])==='noncat').reduce((s,r)=>s+(Number(r[h[q]])||0),0);}
function jwWriteTintaMutation_(ss,d,eventId){const sh=ss.getSheetByName(JW_SHEETS.tintaLog);if(!sh)throw new Error('Sheet LOG_MUTASI_TINTA tidak ditemukan.');const marker='[#'+eventId+']';const existing=jwRows_(sh).some(r=>String(r['Keterangan / Operator']||'').indexOf(marker)>=0);if(existing)return {duplicate:true};const note=(d.catatan||'Mutasi tinta')+' [ID='+String(d.id||'')+'] '+marker;const map={tanggal:['Tanggal'],kode:['Kode Tinta'],nama:['Nama Warna (Otomatis)','Nama Warna'],jenis:['Jenis Mutasi'],qtyMasuk:['Jumlah (Qty)','Qty Masuk'],qtyKeluar:['Jumlah Keluar'],harga:['Harga Tinta Satuan'],totalNilai:['Subtotal Harga'],catatan:['Keterangan / Operator']};const jenis=String(d.jenis||'').toLowerCase();const rowObj={tanggal:d.tanggal||new Date(),kode:d.kode,nama:d.nama,jenis:jenis==='masuk'?'Masuk':'Keluar',qtyMasuk:(jenis==='masuk'?Number(d.qtyMasuk)||0:Number(d.qtyKeluar)||0),qtyKeluar:0,harga:Number(d.harga)||0,totalNilai:Number(d.totalNilai)||0,catatan:note};const rr=jwNextEmptyRow_(sh,['Tanggal']);jwSetFields_(sh,rr,{'Tanggal':rowObj.tanggal,'Kode Tinta':rowObj.kode,'Jenis Mutasi':rowObj.jenis,'Jumlah (Qty)':rowObj.qtyMasuk,'Harga Tinta Satuan':rowObj.harga,'Keterangan / Operator':rowObj.catatan});const master=ss.getSheetByName(JW_SHEETS.tinta);if(master){const h=jwHeaders_(master),ck=jwCol_(h,['Kode Tinta']),cp=jwCol_(h,['Harga Beli Satuan']);for(let r=JW_HEADER_ROW+1;r<=master.getLastRow();r++){if(String(master.getRange(r,ck+1).getValue())===String(d.kode)){if(cp>=0)master.getRange(r,cp+1).setValue(Number(d.harga)||0);break;}}}return {written:true};}
function jwDeleteTintaMutation_(ss,d){const sh=ss.getSheetByName(JW_SHEETS.tintaLog);if(!sh)throw new Error('Sheet LOG_MUTASI_TINTA tidak ditemukan.');const id=String(d.id||'');if(!id)throw new Error('ID mutasi wajib diisi.');const h=jwHeaders_(sh),c=jwCol_(h,['Keterangan / Operator']);for(let r=sh.getLastRow();r>JW_HEADER_ROW;r--){const note=String(sh.getRange(r,c+1).getValue()||'');if(note.indexOf('[ID='+id+']')>=0){sh.deleteRow(r);return {deleted:true,id:id};}}const code=jwCol_(h,['Kode Tinta']),date=jwCol_(h,['Tanggal']),kind=jwCol_(h,['Jenis Mutasi']),qty=jwCol_(h,['Jumlah (Qty)']);for(let r=sh.getLastRow();r>JW_HEADER_ROW;r--){const v=sh.getRange(r,1,1,h.length).getValues()[0];const q=String(d.jenis||'').toLowerCase()==='masuk'?Number(d.qtyMasuk)||0:Number(d.qtyKeluar)||0;if(String(v[code])===String(d.kode)&&String(v[date])===String(d.tanggal)&&jwNorm_(v[kind])===jwNorm_(d.jenis)&&Number(v[qty])===q){sh.deleteRow(r);return {deleted:true,id:id,legacyMatch:true};}}throw new Error('Mutasi tinta tidak ditemukan atau tidak cocok secara unik.');}
function jwWriteSale_(ss,t){
  const nota=ss.getSheetByName(JW_SHEETS.sales),detail=ss.getSheetByName(JW_SHEETS.detail);
  if(!nota||!detail)throw new Error('Sheet penjualan tidak lengkap.');
  if(!t.noNota)throw new Error('Nomor nota wajib diisi.');
  const nh=jwHeaders_(nota),nc=jwCol_(nh,['No. Nota']);
  if(nc<0)throw new Error('Kolom No. Nota tidak ditemukan.');
  if(jwRows_(nota).some(r=>String(r[nh[nc]])===String(t.noNota)))return {duplicate:true,noNota:t.noNota};
  if(!Array.isArray(t.items)||!t.items.length)throw new Error('Transaksi tidak memiliki item.');
  const nr=jwNextEmptyRow_(nota,['No. Nota']);
  const nFields={ 'No. Nota':t.noNota, 'Tanggal':t.tanggal||'', 'Waktu':t.waktu||'', 'Nama Kasir':t.kasir||'', 'Nama Pelanggan':t.pelanggan||'Pelanggan Umum', 'No. WhatsApp':t.wa||'', 'Metode Bayar':t.metode||'Tunai', 'Diskon (Rp)':Number(t.diskon)||0, 'Uang Diterima':Number(t.tunai)||0 };
  Object.keys(nFields).forEach(k=>{const c=jwCol_(nh,[k]);if(c>=0)nota.getRange(nr,c+1).setValue(nFields[k]);});
  const dh=jwHeaders_(detail); let dr=jwNextEmptyRow_(detail,['No. Nota']);
  const dFields=t.items.map(it=>({ 'No. Nota':t.noNota, 'Nama Produk Cat':it.barang||'', 'Base':it.base||'', 'Packaging':it.packaging||'', 'Kode Warna':it.tipe==='noncat'?'NON-CAT':(it.kodeWarna||'-'), 'Harga Jual Satuan':Number(it.harga)||0, 'Qty Beli':Number(it.qty)||0 }));
  try {
    const inputCols=['No. Nota','Nama Produk Cat','Base','Packaging','Kode Warna','Harga Jual Satuan','Qty Beli'];
    for(let i=0;i<dFields.length;i++){const row=dr+i;if(row>detail.getMaxRows())detail.insertRowsAfter(detail.getMaxRows(),row-detail.getMaxRows());inputCols.forEach(k=>{const c=jwCol_(dh,[k]);if(c>=0)detail.getRange(row,c+1).setValue(dFields[i][k]);});}
  } catch(err) { // Roll back the note row; detail entries already written are removed too.
    for(let r=dr+dFields.length-1;r>=dr;r--){if(r<=detail.getLastRow())['No. Nota','Nama Produk Cat','Base','Packaging','Kode Warna','Harga Jual Satuan','Qty Beli'].forEach(k=>{const c=jwCol_(dh,[k]);if(c>=0)detail.getRange(r,c+1).clearContent();});}
    ['No. Nota','Tanggal','Waktu','Nama Kasir','Nama Pelanggan','No. WhatsApp','Metode Bayar','Diskon (Rp)','Uang Diterima'].forEach(k=>{const c=jwCol_(nh,[k]);if(c>=0)nota.getRange(nr,c+1).clearContent();}); throw err;
  }
  return {saved:true,noNota:t.noNota,itemCount:dFields.length};
}
function jwReadSales_(nota,detail){const ns=jwRows_(nota),ds=jwRows_(detail);return ns.map(x=>{const no=x['No. Nota'];const items=ds.filter(y=>String(y['No. Nota'])===String(no)).map(y=>({barang:y['Nama Produk Cat'],base:y.Base,packaging:y.Packaging,kodeWarna:y['Kode Warna'],harga:Number(y['Harga Jual Satuan'])||0,qty:Number(y['Qty Beli'])||0,modalBeli:Number(y['Modal Beli Satuan'])||0,subtotal:Number(y['Subtotal Jual'])||0,tipe:String(y['Kode Warna'])==='NON-CAT'?'noncat':'cat'}));return {id:x.ID||('TRX-'+no),noNota:no,tanggal:x.Tanggal,waktu:x.Waktu,kasir:x['Nama Kasir'],pelanggan:x['Nama Pelanggan'],wa:x['No. WhatsApp'],metode:x['Metode Bayar'],subtotalBelanja:Number(x['Subtotal Belanja'])||0,diskon:Number(x['Diskon (Rp)'])||0,grandTotal:Number(x['Grand Total'])||0,tunai:Number(x['Uang Diterima'])||0,kembalian:Number(x.Kembalian)||0,items};});}
function jwDeleteSale_(ss,d){const no=String(d.noNota||d.id||'');if(!no)throw new Error('Nomor nota wajib diisi.');const n=ss.getSheetByName(JW_SHEETS.sales),dt=ss.getSheetByName(JW_SHEETS.detail);const h=jwHeaders_(n),c=jwCol_(h,['No. Nota']);let removed=0;for(let r=n.getLastRow();r>JW_HEADER_ROW;r--){if(String(n.getRange(r,c+1).getValue())===no){n.deleteRow(r);removed++;}}const hd=jwHeaders_(dt),cd=jwCol_(hd,['No. Nota']);for(let r=dt.getLastRow();r>JW_HEADER_ROW;r--){if(String(dt.getRange(r,cd+1).getValue())===no){dt.deleteRow(r);removed++;}}if(!removed)throw new Error('Nota tidak ditemukan.');return {deleted:true,noNota:no,rows:removed};}
function jwDeleteComposite_(sh,d,aliases){if(!sh)throw new Error('Sheet tidak ditemukan.');const h=jwHeaders_(sh);const vals=aliases.map(a=>d[a]||d[{ 'Nama Produk Cat':'barang','Nama Barang Non Cat':'nama','Base':'base','Packaging':'packaging','Kategori':'kategori','Satuan':'satuan'}[a] ]||'');const cols=aliases.map(a=>jwCol_(h,[a]));for(let r=sh.getLastRow();r>JW_HEADER_ROW;r--){const row=sh.getRange(r,1,1,h.length).getValues()[0];if(cols.every((c,i)=>c>=0&&jwNorm_(row[c])===jwNorm_(vals[i]))){sh.deleteRow(r);return {deleted:true};}}throw new Error('Data stok tidak ditemukan.');}
function jwReadAudit_(ss,limit){const sh=ss.getSheetByName(JW_SHEETS.audit);const rows=jwRows_(sh);return rows.slice(-Math.max(1,Math.min(limit||200,1000))).reverse();}
function jwDateKey_(v){if(v instanceof Date)return Utilities.formatDate(v,Session.getScriptTimeZone()||'Asia/Jakarta','yyyy-MM-dd');const s=String(v||'');return s.length>=10?s.slice(0,10):s;}
function jwBuildReport_(ss,p){const sales=jwReadSales_(ss.getSheetByName(JW_SHEETS.sales),ss.getSheetByName(JW_SHEETS.detail));const from=String(p.from||''),to=String(p.to||'');const list=sales.filter(t=>{const day=jwDateKey_(t.tanggal);return(!from||day>=from)&&(!to||day<=to);});let omzet=0,subtotal=0,diskon=0,modal=0,qty=0;const daily={},products={};list.forEach(t=>{omzet+=Number(t.grandTotal)||0;subtotal+=Number(t.subtotalBelanja)||0;diskon+=Number(t.diskon)||0;(t.items||[]).forEach(i=>{const q=Number(i.qty)||0;qty+=q;modal+=(Number(i.modalBeli)||0)*q;products[i.barang]=(products[i.barang]||0)+q;});const day=jwDateKey_(t.tanggal)||'Tanpa tanggal';daily[day]=(daily[day]||0)+(Number(t.grandTotal)||0);});return {from,to,transactions:list.length,qty,subtotal,diskon,omzet,modal,profitKotor:omzet-modal,averageTicket:list.length?omzet/list.length:0,daily:Object.keys(daily).sort().map(date=>({date,omzet:daily[date]})),topProducts:Object.keys(products).map(name=>({name,qty:products[name]})).sort((a,b)=>b.qty-a.qty).slice(0,10)};}
