/** SMART LEARNING – BÀI 21: WHILE
 * Google Apps Script backend. Bind a Google Sheet, set Script Properties:
 * SPREADSHEET_ID, ADMIN_PIN. Deploy as Web App: Execute as Me; access per school policy.
 */
const CATALOG_BUILD = 'SMART21-CATALOG-2026-12-17-R24';
const APP_TZ = 'Asia/Ho_Chi_Minh';
const SHEETS = {
  config:'CAU_HINH', students:'DANH_SACH_HOC_SINH', forms:'DANH_MUC_PHIEU',
  submissions:'KET_QUA_NOP_BAI', summary:'TONG_HOP_HOC_SINH', stats:'THONG_KE_LOP', log:'NHAT_KY_HE_THONG', progress:'TIEN_DO_HOC_TAP', drafts:'BAN_NHAP_HOC_TAP'
};
const HEADERS = {
  CAU_HINH:['Khoa','Gia_tri'],
  DANH_SACH_HOC_SINH:['Ma_hoc_sinh','Ho_ten','Lop','Nhom_doi_tuong','Ghi_chu'],
  DANH_MUC_PHIEU:['Ma_phieu','Ten_phieu','Hoat_dong','Muc_tieu','Doi_tuong','Thoi_gian_phut','Trang_thai'],
  KET_QUA_NOP_BAI:['Ma_lan_nop','Thoi_gian_nop','Ma_hoc_sinh','Ho_ten','Lop','Nhom_doi_tuong','Ma_phieu','Ten_phieu','Hoat_dong','Noi_dung_tra_loi','Diem_khach_quan','Muc_do_hoan_thanh','Tu_danh_gia','Su_dung_AI','Ghi_chu','Trang_thai_luu'],
  TONG_HOP_HOC_SINH:['Ma_hoc_sinh','Ho_ten','Lop','Nhom_doi_tuong','So_luot_nop','Phieu_da_nop','Cap_nhat_cuoi'],
  THONG_KE_LOP:['Thoi_gian_cap_nhat','Lop','Tong_hoc_sinh','So_luot_nop','So_hoc_sinh_da_nop','Ty_le_nop'],
  NHAT_KY_HE_THONG:['Thoi_gian','Cap_do','Su_kien','Chi_tiet'],
  TIEN_DO_HOC_TAP:['Ma_su_kien','Thoi_gian','Ma_hoc_sinh','Ho_ten','Lop','Nhom_doi_tuong','Ma_phieu','Loai_su_kien'],
  BAN_NHAP_HOC_TAP:['Khoa_ban_nhap','Ma_hoc_sinh','Ho_ten','Lop','Nhom_doi_tuong','Ma_phieu','Du_lieu_JSON','Phien_ban','Cap_nhat_cuoi']
};
const FORM_META = [
 ['P01','Thám tử vòng lặp While','Hoạt động 2.1','Nhận diện cú pháp, điều kiện lặp, điều kiện dừng và cập nhật biến','Thông thường',10],
 ['P02','Thử thách tích lũy chạm mốc 100','Hoạt động 2.1','Mô phỏng nhập 40 và 60; thử 70 và 30; giải thích điều kiện dừng','Thông thường',8],
 ['P03','Giải mã lỗi lặp vô hạn cùng AI','Hoạt động 2.1','Nhận diện lỗi, hỏi AI, đánh giá và tự giải thích cách sửa','Thông thường',10],
 ['P04','Điều khiển vòng lặp với break','Hoạt động 2.2','Phân tích ba cấu trúc và chức năng break','Thông thường',8],
 ['P05','Nhà thiết kế trò chơi đoán số','Hoạt động 3 – Luyện tập','Vận dụng while, if, break và kiểm thử số 3, 9, 7','Thông thường',12],
 ['P06','Nhà phân tích tài chính thông minh','Hoạt động 4 – Vận dụng','Tính số tháng gửi tiết kiệm đạt mục tiêu bằng while','Thông thường',15],
 ['HN01','Em nhận biết vòng lặp While','Hoạt động 1 và 2.1','Nhận diện while, điều kiện đúng/sai và khối lệnh','Hòa nhập',6],
 ['HN02','Em thực hành tích lũy đến 100','Hoạt động 2.1','Mở tệp mẫu, chạy F5, nhập 40 và 60; thử 70 và 30','Hòa nhập',8],
 ['HN03','Em biết dừng vòng lặp đúng lúc','Hoạt động 2.2','Mở tệp mẫu, chạy F5 và nhận biết break','Hòa nhập',5],
 ['HN04','Em vui chơi cùng trò chơi đoán số','Hoạt động 3','Chơi thử số 3, 9, 7 và đọc thông báo','Hòa nhập',8],
 ['HN05','Em hoàn thành bài toán tiết kiệm','Hoạt động 4','Thay ba giá trị trong tệp mẫu, chạy và đọc kết quả','Hòa nhập',10]
];
function doGet(e) {
  const view = (e && e.parameter && e.parameter.view === 'teacher') ? 'Teacher' : 'Student';
  const t = HtmlService.createTemplateFromFile(view);
  t.webAppUrl = ScriptApp.getService().getUrl();
  const lm=lessonMeta_();t.lessonTitle=lm.lesson;t.topLine=lm.topLine;/*R10*/
  return t.evaluate().setTitle(lm.fileTitle)/*R10*/.addMetaTag('viewport','width=device-width, initial-scale=1');
}
function include(filename){ return HtmlService.createHtmlOutputFromFile(filename).getContent(); }
function db_(){
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if(!id) throw new Error('Chưa cấu hình SPREADSHEET_ID trong Script Properties.');
  return SpreadsheetApp.openById(id);
}

/**
 * Bổ sung các phiếu mặc định còn thiếu theo mã phiếu.
 * Không xóa, không ghi đè nội dung/ trạng thái các phiếu đã có.
 * Chỉ tạo dữ liệu khi danh mục trống hoặc bổ sung mã mặc định bị thiếu.
 */
function ensureFormCatalog_(){
  const ss=db_();
  let sh=ss.getSheetByName(SHEETS.forms);
  if(!sh) sh=ss.insertSheet(SHEETS.forms);
  if(sh.getLastRow()===0){
    sh.getRange(1,1,1,HEADERS.DANH_MUC_PHIEU.length)
      .setValues([HEADERS.DANH_MUC_PHIEU]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const values=sh.getDataRange().getValues();
  const header=values[0]||[];
  const hm=headerIndexMap_(header);
  const idCol=findHeaderIndex_(hm,['Ma_phieu','Mã phiếu','Mã_phiếu','id']);
  const titleCol=findHeaderIndex_(hm,['Ten_phieu','Tên phiếu','Tên_phiếu','title']);
  const audienceCol=findHeaderIndex_(hm,['Doi_tuong','Đối tượng','audience']);
  const statusCol=findHeaderIndex_(hm,['Trang_thai','Trạng thái','status']);
  if(idCol<0||titleCol<0||audienceCol<0||statusCol<0){
    throw new Error('DANH_MUC_PHIEU sai cấu trúc. Cần có các cột Mã_phiếu, Tên_phiếu, Đối_tượng và Trạng_thái. Hệ thống không tự ghi đè tiêu đề hiện có.');
  }
  const existing=new Set(values.slice(1).map(r=>String(r[idCol]||'').normalize('NFKC').trim()).filter(Boolean));
  const defaultIds=new Set(FORM_META.map(f=>String(f[0]).trim()));
  const hasAnyDefault=[...existing].some(id=>defaultIds.has(id));
  // Danh mục trống: khởi tạo đủ 11 phiếu. Danh mục đã có mã mặc định:
  // chỉ bổ sung các mã mặc định còn thiếu. Danh mục chỉ có phiếu tự tạo
  // thì giữ nguyên, không tự chèn bộ mẫu vào dữ liệu riêng của giáo viên.
  const missing=(existing.size===0||hasAnyDefault)
    ? FORM_META.filter(f=>!existing.has(String(f[0]).trim()))
    : [];
  if(missing.length){
    const rows=missing.map(f=>{
      const row=new Array(Math.max(header.length,HEADERS.DANH_MUC_PHIEU.length)).fill('');
      const keys=['Ma_phieu','Ten_phieu','Hoat_dong','Muc_tieu','Doi_tuong','Thoi_gian_phut','Trang_thai'];
      const vals=[f[0],f[1],f[2],f[3],f[4],f[5],'TRUE'];
      keys.forEach((k,i)=>{const ix=findHeaderIndex_(hm,[k]);if(ix>=0)row[ix]=vals[i];});
      return row;
    });
    const width=rows[0].length;
    const normalized=rows.map(r=>r.length===width?r:r.concat(new Array(width-r.length).fill('')).slice(0,width));
    sh.getRange(sh.getLastRow()+1,1,normalized.length,width).setValues(normalized);
    log_('WARN','CATALOG_BOOTSTRAP','Đã bổ sung '+missing.length+' phiếu mặc định còn thiếu vào DANH_MUC_PHIEU.');
  }
  return {sheet:sh,added:missing.length,total:Math.max(0,sh.getLastRow()-1)};
}

function setupDatabase(){
  const ss=db_();
  Object.keys(HEADERS).forEach(name=>{
    let sh=ss.getSheetByName(name)||ss.insertSheet(name);
    if(sh.getLastRow()===0) sh.getRange(1,1,1,HEADERS[name].length).setValues([HEADERS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const conf=ss.getSheetByName(SHEETS.config);
  if(conf.getLastRow()===1){
    conf.getRange(2,1,8,2).setValues([
      ['TEN_BAI','Bài 21: Câu lệnh lặp While'],['MON_HOC','Tin học 10'],['CHU_DE','Chủ đề 5 – Giải quyết vấn đề với sự trợ giúp của máy tính'],
      ['CAC_LOP','10A01,10A02,10A06,10A07,10A16'],['TUAN','19, 20'],['THOI_GIAN','11/01/2027 – 18/01/2027'],['CHO_PHEP_NOP_LAI','TRUE'],['HAN_NOP','']
    ]);
  }
  ensureQSheet_(ss);/*R9*/
  ensureFormCatalog_();
  log_('INFO','SETUP','Khởi tạo cấu trúc dữ liệu hoàn tất');
  return {ok:true,spreadsheetUrl:ss.getUrl(),sheets:Object.keys(HEADERS)};
}
const DEFAULT_STUDENT_CLASSES = ['10A01','10A02','10A06','10A07','10A16'];
function parseClassList_(value){
  const raw=Array.isArray(value)?value.join(','):String(value==null?'':value);
  return [...new Set(raw.split(/[,;\n\r]+/).map(x=>String(x).trim()).filter(Boolean))];
}
function normalizeHeaderKey_(value){
  return String(value==null?'':value).normalize('NFKC').trim().toLocaleLowerCase('vi')
    .normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d').replace(/[\s_\-]+/g,'');
}
function headerIndexMap_(headers){
  const map={};(headers||[]).forEach((h,i)=>{const k=normalizeHeaderKey_(h);if(k&&!Object.prototype.hasOwnProperty.call(map,k))map[k]=i;});return map;
}
function findHeaderIndex_(map,names){
  for(const name of names){const k=normalizeHeaderKey_(name);if(Object.prototype.hasOwnProperty.call(map,k))return map[k];}return -1;
}
function normalizeAudience_(value){
  const k=normalizeHeaderKey_(value);
  if(['thongthuong','hocsinhthongthuong','hsbinhthuong','binhthuong','regular'].includes(k))return 'Thông thường';
  if(['hoanhap','hocsinhhoanhap','hshoanhap','inclusive'].includes(k))return 'Hòa nhập';
  return '';
}
function isReleased_(value){
  if(value===true)return true;if(value===false||value==null)return false;
  const k=normalizeHeaderKey_(value);
  return ['true','1','yes','co','bat','on','active','enabled','x','phathanh','daphathanh','daduyet','approved','published'].includes(k);
}
/**
 * google.script.run chỉ truyền được kiểu dữ liệu thuần (chuỗi, số, boolean, mảng, đối tượng).
 * Nếu kết quả có chứa Date (ví dụ ô HAN_NOP hoặc Thoi_gian_phut bị Google Sheets đổi sang kiểu
 * ngày/giờ) thì trình duyệt nhận null và giao diện sẽ tưởng danh mục rỗng. Hàm này ép mọi
 * kết quả về dữ liệu thuần trước khi trả về.
 */
function toClientSafe_(value){return JSON.parse(JSON.stringify(value===undefined?null:value));}
function cellText_(value){
  if(value==null||(typeof value==='number'&&!isFinite(value)))return '';
  if(value instanceof Date){
    if(isNaN(value.getTime()))return '';
    try{return Utilities.formatDate(value,Session.getScriptTimeZone(),'dd/MM/yyyy HH:mm');}catch(e){return value.toISOString();}
  }
  return String(value).trim();
}
function minutesValue_(value){
  if(value instanceof Date){const m=value.getHours()*60+value.getMinutes();return m>0?m:'';}
  if(typeof value==='number')return isFinite(value)?value:'';
  const n=Number(String(value==null?'':value).replace(',','.'));
  return String(value==null?'':value).trim()!==''&&isFinite(n)?n:cellText_(value);
}

/**
 * HẠN NỘP – phân tích an toàn, mọi so sánh đều theo múi giờ Việt Nam (APP_TZ).
 * Trả về số dạng yyyyMMddHHmm (so sánh được như số) hoặc null nếu không có hạn / không hiểu được giá trị.
 * - Ô kiểu Date (Google Sheets tự đổi chuỗi ngày thành Date): lấy theo APP_TZ.
 * - "2026-12-07T10:00", "2026-12-07 10:00", "07/12/2026 10:00": đúng giờ đã ghi.
 * - Chỉ có ngày ("2026-12-07", "07/12/2026", hoặc Date lúc 00:00): hạn là hết ngày 23:59 (không chặn học sinh từ 07:00 sáng như lỗi cũ do UTC).
 * - Giá trị không hiểu được: coi như KHÔNG có hạn (không bao giờ chặn học sinh vì cấu hình sai).
 */
function stampNow_(){return Number(Utilities.formatDate(new Date(),APP_TZ,'yyyyMMddHHmm'));}
function stampFromParts_(y,mo,d,h,mi,dateOnly){
  y=Number(y);mo=Number(mo);d=Number(d);h=Number(h||0);mi=Number(mi||0);
  if(!(y>=2000&&y<=2100&&mo>=1&&mo<=12&&d>=1&&d<=31&&h>=0&&h<=23&&mi>=0&&mi<=59))return null;
  if(dateOnly){h=23;mi=59;}
  return ((((y*100+mo)*100+d)*100+h)*100+mi);
}
function parseDeadline_(value){
  if(value==null||value==='')return null;
  if(value instanceof Date){
    if(isNaN(value.getTime()))return null;
    const t=Utilities.formatDate(value,APP_TZ,'yyyy-MM-dd HH:mm').match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})$/);
    if(!t)return null;
    return stampFromParts_(t[1],t[2],t[3],t[4],t[5],t[4]==='00'&&t[5]==='00');
  }
  if(typeof value==='number')return null;
  const str=String(value).normalize('NFKC').trim();
  if(!str)return null;
  let m=str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s]+(\d{1,2}):(\d{2})(?::\d{2}(?:\.\d+)?)?)?\s*(Z|[+-]\d{2}:?\d{2})?$/);
  if(m){
    if(m[6]&&m[4]!==undefined){ // có múi giờ tường minh → đổi sang APP_TZ
      const dt=new Date(str);if(isNaN(dt.getTime()))return null;return parseDeadline_(dt);
    }
    return stampFromParts_(m[1],m[2],m[3],m[4],m[5],m[4]===undefined);
  }
  m=str.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})(?:[T\s]+(\d{1,2})[:hH](\d{2}))?$/);
  if(m)return stampFromParts_(m[3],m[2],m[1],m[4],m[5],m[4]===undefined);
  return null;
}
function formatStamp_(n){const t=String(n);return t.slice(6,8)+'/'+t.slice(4,6)+'/'+t.slice(0,4)+' '+t.slice(8,10)+':'+t.slice(10,12);}
function checkDeadline_(cfg){
  const dl=parseDeadline_(cfg&&cfg.HAN_NOP);
  if(dl===null){
    if(cfg&&cfg.HAN_NOP!==''&&cfg.HAN_NOP!=null&&!(typeof cfg.HAN_NOP==='number'))log_('WARN','DEADLINE','Giá trị HAN_NOP không hiểu được, bỏ qua: '+cellText_(cfg.HAN_NOP));
    return {open:true,deadline:null};
  }
  const now=stampNow_();
  return {open:now<=dl,deadline:dl,now:now};
}
function getBackendInfo(){return {ok:true,build:CATALOG_BUILD};}
function getStudentConfig(){return toClientSafe_(buildStudentConfig_());}
function buildStudentConfig_(){
  const bootstrap=ensureFormCatalog_();
  const ss=db_(), conf=readConfig_(ss), formSheet=ss.getSheetByName(SHEETS.forms);
  if(!formSheet)throw new Error('Không tìm thấy trang tính DANH_MUC_PHIEU. Giáo viên cần kiểm tra đúng tên trang tính.');
  const formRows=formSheet.getDataRange().getValues();
  if(!formRows.length)throw new Error('Trang tính DANH_MUC_PHIEU chưa có hàng tiêu đề.');
  const hm=headerIndexMap_(formRows[0]);
  const ix={id:findHeaderIndex_(hm,['Ma_phieu','Mã phiếu','Mã_phiếu','id']),title:findHeaderIndex_(hm,['Ten_phieu','Tên phiếu','Tên_phiếu','title']),activity:findHeaderIndex_(hm,['Hoat_dong','Hoạt động','activity']),objective:findHeaderIndex_(hm,['Muc_tieu','Mục tiêu','objective']),audience:findHeaderIndex_(hm,['Doi_tuong','Đối tượng','audience']),minutes:findHeaderIndex_(hm,['Thoi_gian_phut','Thời gian phút','minutes']),status:findHeaderIndex_(hm,['Trang_thai','Trạng thái','status'])};
  const missing=Object.keys(ix).filter(k=>ix[k]<0);
  if(missing.length)throw new Error('Cấu trúc DANH_MUC_PHIEU chưa đúng. Thiếu cột: '+missing.join(', ')+'. Không tự ý xóa hoặc đổi tên các cột tiêu đề.');
  const rows=formRows.slice(1);
  let releasedRows=0,validRows=0,blankRows=0,unpublishedRows=0;
  const rowDiagnostics=[];
  const formsAll=rows.map((r,index)=>{/*R10*/
    const id=String(r[ix.id]||'').trim();
    const title=String(r[ix.title]||'').trim();
    const rawAudience=String(r[ix.audience]||'').trim();
    const rawStatus=r[ix.status];
    if(!id&&!title&&!rawAudience&&!String(rawStatus||'').trim()){blankRows++;return null;}
    const released=isReleased_(rawStatus);
    if(!released){unpublishedRows++;rowDiagnostics.push({row:index+2,id,title,status:String(rawStatus??''),audience:rawAudience,result:'NOT_RELEASED'});return null;}
    releasedRows++;
    const audience=normalizeAudience_(rawAudience);
    if(!id||!title||!audience){
      rowDiagnostics.push({row:index+2,id,title,status:String(rawStatus??''),audience:rawAudience,result:'INVALID_RELEASED_ROW'});
      return null;
    }
    validRows++;
    rowDiagnostics.push({row:index+2,id,title,status:String(rawStatus??''),audience,result:'AVAILABLE'});
    return {id,title,activity:String(r[ix.activity]||'').trim(),objective:String(r[ix.objective]||'').trim(),audience,minutes:minutesValue_(r[ix.minutes])};
  }).filter(Boolean);
  const forms=filterFormsByLesson_(formsAll,conf,ss);/*R10*/
  const rosterSheet=ss.getSheetByName(SHEETS.students);
  const rosterRows=rosterSheet && rosterSheet.getLastRow()>1 ? rosterSheet.getDataRange().getValues().slice(1) : [];
  const validRoster=rosterRows.filter(r=>String(r[0]||'').trim() && String(r[1]||'').trim() && String(r[2]||'').trim());
  const rosterClasses=[...new Set(validRoster.map(r=>String(r[2]).trim()))];
  // Ưu tiên cấu hình lớp; nếu khóa CAC_LOP bị thiếu/rỗng thì dùng lớp mặc định
  // của ứng dụng, không để giao diện học sinh chỉ còn lựa chọn placeholder.
  const configuredClasses=parseClassList_(conf.CAC_LOP);
  const sourceClasses=configuredClasses.length?configuredClasses:(rosterClasses.length?rosterClasses:DEFAULT_STUDENT_CLASSES);
  const classes=[...new Set(sourceClasses)].sort((a,b)=>a.localeCompare(b,'vi',{numeric:true}));
  const hasRoster=validRoster.length>0;
  return {ok:true,hasRoster,lesson:cellText_(conf.TEN_BAI)||'Bài 21: Câu lệnh lặp While',subject:cellText_(conf.MON_HOC)||'Tin học 10',classes,classesSource:configuredClasses.length?'CAU_HINH.CAC_LOP':(rosterClasses.length?'DANH_SACH_HOC_SINH':'DEFAULT_STUDENT_CLASSES'),forms,catalogDiagnostics:{build:CATALOG_BUILD,scriptIdSuffix:typeof ScriptApp!=='undefined'?String(ScriptApp.getScriptId()||'').slice(-8):'TEST-MOCK',spreadsheetIdSuffix:(typeof PropertiesService!=='undefined'&&typeof PropertiesService.getScriptProperties==='function')?String(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')||'').slice(-8):'TEST-MOCK',webAppUrl:typeof ScriptApp!=='undefined'?ScriptApp.getService().getUrl():'',bootstrapAdded:bootstrap.added,bootstrapTotal:bootstrap.total,spreadsheetUrl:typeof ss.getUrl==='function'?ss.getUrl():'',spreadsheetName:typeof ss.getName==='function'?ss.getName():'TEST-SPREADSHEET',sheetName:typeof formSheet.getName==='function'?formSheet.getName():SHEETS.forms,lastRow:typeof formSheet.getLastRow==='function'?formSheet.getLastRow():rows.length+1,totalRows:rows.length,blankRows,releasedRows,validRows,unpublishedRows,invalidReleasedRows:releasedRows-validRows,availableByAudience:{regular:forms.filter(f=>f.audience==='Thông thường').length,inclusive:forms.filter(f=>f.audience==='Hòa nhập').length},rows:rowDiagnostics},allowResubmit:String(conf.CHO_PHEP_NOP_LAI||'TRUE').toUpperCase()==='TRUE',deadline:(function(){const d=parseDeadline_(conf.HAN_NOP);return d===null?'':formatStamp_(d);})()};
}

function getStudentNamesByClass(className){
  const cls=String(className||'').trim();
  if(!cls)throw new Error('Vui lòng chọn lớp trước.');
  const ss=db_(),sh=ss.getSheetByName(SHEETS.students);
  if(!sh||sh.getLastRow()<=1)throw new Error('Giáo viên chưa nạp danh sách học sinh.');
  // Chỉ trả về họ tên thuộc lớp được yêu cầu; không gửi toàn bộ roster về trình duyệt.
  const names=sh.getDataRange().getValues().slice(1)
    .filter(r=>String(r[2]||'').trim()===cls&&String(r[0]||'').trim()&&String(r[1]||'').trim())
    .map(r=>String(r[1]).trim());
  return [...new Set(names)].sort((a,b)=>a.localeCompare(b,'vi'));
}

function normalizeStudentField_(value){
  return String(value==null?'':value).normalize('NFKC').replace(/\s+/g,' ').trim();
}
function resolveStudentGroup(studentId,name,className){
  const started=Date.now();
  const id=normalizeStudentField_(studentId);
  const fullName=normalizeStudentField_(name);
  const cls=normalizeStudentField_(className);
  if(!id||!fullName||!cls)throw new Error('Cần chọn lớp, chọn họ tên và nhập mã học sinh.');
  try{
    const ss=db_();
    const sh=ss.getSheetByName(SHEETS.students);
    if(!sh)throw new Error('Không tìm thấy trang tính DANH_SACH_HOC_SINH.');
    const last=sh.getLastRow();
    if(last<=1)throw new Error('Giáo viên chưa nạp danh sách học sinh.');
    // Chỉ đọc bốn cột cần xác thực, tránh getDataRange() kéo theo cột/dữ liệu thừa.
    const rows=sh.getRange(2,1,last-1,4).getValues();
    const idKey=id.toLocaleUpperCase('vi');
    const nameKey=fullName.toLocaleLowerCase('vi');
    const classKey=cls.toLocaleUpperCase('vi');
    let matched=null;
    for(let i=0;i<rows.length;i++){
      const r=rows[i];
      if(normalizeStudentField_(r[0]).toLocaleUpperCase('vi')!==idKey)continue;
      if(normalizeStudentField_(r[1]).toLocaleLowerCase('vi')!==nameKey)continue;
      if(normalizeStudentField_(r[2]).toLocaleUpperCase('vi')!==classKey)continue;
      matched=r;break;
    }
    if(!matched){
      Logger.log('[AUTH] Không khớp mã/họ tên/lớp; class='+cls+'; elapsedMs='+(Date.now()-started));
      return {assigned:false,hasRoster:true,code:'STUDENT_NOT_MATCHED'};
    }
    const group=normalizeAudience_(matched[3]||'Thông thường');
    if(!group)throw new Error('Nhóm đối tượng trong danh sách giáo viên không hợp lệ. Hãy dùng “Thông thường” hoặc “Hòa nhập”.');
    Logger.log('[AUTH] Xác thực thành công; class='+cls+'; elapsedMs='+(Date.now()-started));
    return {assigned:true,hasRoster:true,group:group};
  }catch(err){
    Logger.log('[AUTH_ERROR] '+(err&&err.stack?err.stack:err));
    throw new Error('Lỗi xác thực trên máy chủ: '+(err&&err.message?err.message:String(err)));
  }
}

function teacherLogin(pin){
  const expected=PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  if(!expected) throw new Error('Chưa thiết lập ADMIN_PIN trong Script Properties.');
  if(String(pin)!==String(expected)) throw new Error('Mã quản trị không chính xác.');
  const token=Utilities.getUuid(); CacheService.getScriptCache().put('teacher:'+token,'1',21600);
  return {ok:true,token,config:getTeacherDashboard(token)};
}
function assertTeacher_(token){if(!token||CacheService.getScriptCache().get('teacher:'+token)!=='1') throw new Error('Phiên quản trị hết hạn. Vui lòng đăng nhập lại.');}
function getTeacherDashboard(token){
  assertTeacher_(token);
  ensureFormCatalog_();
  const ss=db_(), cfg=readConfig_(ss), formData=ss.getSheetByName(SHEETS.forms).getDataRange().getValues(), formMap=headerIndexMap_(formData[0]||[]), forms=formData.slice(1).map(r=>({id:r[findHeaderIndex_(formMap,['Ma_phieu','Mã phiếu'])],title:r[findHeaderIndex_(formMap,['Ten_phieu','Tên phiếu'])],activity:r[findHeaderIndex_(formMap,['Hoat_dong','Hoạt động','activity'])],objective:r[findHeaderIndex_(formMap,['Muc_tieu','Mục tiêu','objective'])],audience:normalizeAudience_(r[findHeaderIndex_(formMap,['Doi_tuong','Đối tượng','audience'])]),minutes:minutesValue_(r[findHeaderIndex_(formMap,['Thoi_gian_phut','Thời gian phút','minutes'])]),enabled:isReleased_(r[findHeaderIndex_(formMap,['Trang_thai','Trạng thái','status'])])}));
  const rows=ss.getSheetByName(SHEETS.submissions).getDataRange().getValues();
  const submissions=rows.length>1?rows.slice(1).map(r=>({id:r[0],time:(r[1] instanceof Date ? Utilities.formatDate(r[1],Session.getScriptTimeZone(),"yyyy-MM-dd'T'HH:mm:ss") : r[1]),studentId:r[2],name:r[3],className:r[4],group:r[5],formId:r[6],formName:r[7],activity:r[8],answers:r[9],score:r[10],completion:r[11],selfRating:r[12],ai:r[13],note:r[14],status:r[15]})):[];
  const students=ss.getSheetByName(SHEETS.students).getDataRange().getValues();
  const roster=students.length>1?students.slice(1).filter(r=>r[0]||r[1]).map(r=>({id:r[0],name:r[1],className:r[2],group:r[3]})):[];
  const ps=ss.getSheetByName(SHEETS.progress).getDataRange().getValues();
  const progress=ps.length>1?ps.slice(1).map(r=>({id:r[0],time:r[1] instanceof Date?Utilities.formatDate(r[1],Session.getScriptTimeZone(),"yyyy-MM-dd'T'HH:mm:ss"):r[1],studentId:r[2],name:r[3],className:r[4],group:r[5],formId:r[6],eventType:r[7]})):[];
  const lessonView=dashboardLesson_(cfg,ss,forms.filter(f=>f.id&&f.title),submissions,progress);/*R10*/
  return toClientSafe_({lesson:cellText_(cfg.TEN_BAI)||DEFAULT_LESSON,subject:lessonView.subject,topic:lessonView.topic,lessons:lessonView.lessons,build:CATALOG_BUILD,classes:String(cfg.CAC_LOP||'10A01,10A02,10A06,10A07,10A16').split(',').map(x=>x.trim()).filter(Boolean),forms:lessonView.forms,dyn:dynForTeacher_(ss),/*R9*/scores:scoresForDashboard_(ss,cfg),/*R17*/submissions:lessonView.submissions,roster,progress:lessonView.progress,updated:new Date().toISOString(),sheetUrl:ss.getUrl()});/*R10*/
}

function diagnoseFormCatalog(token){
  assertTeacher_(token);
  const result=buildStudentConfig_();
  const d=result.catalogDiagnostics||{};
  return toClientSafe_({ok:true,build:d.build,scriptIdSuffix:d.scriptIdSuffix,spreadsheetIdSuffix:d.spreadsheetIdSuffix,webAppUrl:d.webAppUrl,bootstrapAdded:d.bootstrapAdded,bootstrapTotal:d.bootstrapTotal,spreadsheetName:d.spreadsheetName,spreadsheetUrl:d.spreadsheetUrl,sheetName:d.sheetName,lastRow:d.lastRow,totalRows:d.totalRows,blankRows:d.blankRows,releasedRows:d.releasedRows,validRows:d.validRows,unpublishedRows:d.unpublishedRows,invalidReleasedRows:d.invalidReleasedRows,availableByAudience:d.availableByAudience,rows:d.rows});
}

function saveTeacherSettings(token,settings){
  assertTeacher_(token); ensureFormCatalog_(); const ss=db_(), sh=ss.getSheetByName(SHEETS.config), vals=sh.getDataRange().getValues(), map={};
  vals.slice(1).forEach((r,i)=>map[String(r[0])]=i+2);
  const cfgIn=Object.assign({},settings.config||{});/*R14*/
  if(cfgIn.CHU_DE!==undefined){const curRow=vals.find(r=>String(r[0])==='TEN_BAI');const curL=String(cfgIn.TEN_BAI!==undefined?cfgIn.TEN_BAI:(curRow?curRow[1]:DEFAULT_LESSON)||'').trim();if(setLessonTopic_(ss,curL,cfgIn.CHU_DE))delete cfgIn.CHU_DE;}/*R14*/
  Object.keys(cfgIn).forEach(k=>{if(map[k])sh.getRange(map[k],2).setValue(String(cfgIn[k]));else sh.appendRow([k,String(cfgIn[k])]);});/*R14*/
  const fm=ss.getSheetByName(SHEETS.forms), data=fm.getDataRange().getValues(), hm=headerIndexMap_(data[0]||[]), idCol=findHeaderIndex_(hm,['Ma_phieu','Mã phiếu']), statusCol=findHeaderIndex_(hm,['Trang_thai','Trạng thái','status']);
  if(idCol<0||statusCol<0)throw new Error('Không thể cập nhật phát hành: thiếu cột Mã phiếu hoặc Trạng thái trong DANH_MUC_PHIEU.');
  (settings.forms||[]).forEach(f=>{const formId=String(f&&f.id||'').normalize('NFKC').trim();if(!formId)return;for(let i=1;i<data.length;i++)if(String(data[i][idCol]||'').normalize('NFKC').trim()===formId)fm.getRange(i+1,statusCol+1).setValue(f.enabled?'TRUE':'FALSE');});
  log_('INFO','SETTINGS','Giáo viên cập nhật cấu hình/phát hành phiếu'); return getTeacherDashboard(token);
}
function parseCsv_(text,delim){delim=delim||',';/*R9*/
  const rows=[]; let row=[], field='', quoted=false;
  const src=String(text||'').replace(/^\uFEFF/,'');
  for(let i=0;i<src.length;i++){const c=src[i],n=src[i+1];
    if(quoted){if(c==='"'&&n==='"'){field+='"';i++;}else if(c==='"'){quoted=false;}else field+=c;}
    else if(c==='"'&&field==='')quoted=true;
    else if(c===delim){row.push(field.trim());field='';}/*R9*/
    else if(c==='\n'){row.push(field.trim());if(row.some(x=>x!==''))rows.push(row);row=[];field='';}
    else if(c==='\r'){}
    else field+=c;
  }
  if(quoted)throw new Error('CSV có dấu ngoặc kép chưa đóng.');
  row.push(field.trim());if(row.some(x=>x!==''))rows.push(row);return rows;
}
function saveRoster(token, csvText){
  assertTeacher_(token);
  const rows=parseCsv_(csvText);
  if(!rows.length)throw new Error('Tệp CSV không có dữ liệu.');
  const first=rows[0].map(x=>x.toLowerCase());
  const headerLike=first.some(x=>/ma.?hoc.?sinh|mahs|ho.?ten|hoten|lop|nhom.?doi.?tuong/.test(x));
  const data=headerLike?rows.slice(1):rows;
  if(!data.length)throw new Error('CSV chỉ có dòng tiêu đề, chưa có học sinh.');
  const allowed=(readConfig_(db_()).CAC_LOP||'').split(',').map(x=>x.trim()).filter(Boolean);
  const seen=new Set(), parsed=[], errors=[], newClasses=[];/*R18*/
  data.forEach((a,i)=>{
    const line=i+(headerLike?2:1),id=String(a[0]||'').trim(),name=String(a[1]||'').trim(),cls=String(a[2]||'').trim();
    const group=String(a[3]||'Thông thường').trim()||'Thông thường',note=String(a[4]||'').trim();
    if(a.length<3){errors.push('Dòng '+line+': cần ít nhất 3 cột Mã học sinh, Họ tên, Lớp.');return;}
    if(!id||!name||!cls){errors.push('Dòng '+line+': thiếu mã học sinh, họ tên hoặc lớp.');return;}
    if(!['Thông thường','Hòa nhập'].includes(group)){errors.push('Dòng '+line+': nhóm phải là “Thông thường” hoặc “Hòa nhập”.');return;}
    if(allowed.length&&!allowed.includes(cls)&&!newClasses.includes(cls))newClasses.push(cls);/*R18*/
    if(seen.has(id)){errors.push('Dòng '+line+': mã học sinh '+id+' bị trùng trong tệp.');return;}
    seen.add(id); parsed.push([id,name,cls,group,note]);
  });
  if(errors.length)throw new Error('Không nhập dữ liệu vì CSV có '+errors.length+' lỗi:\n'+errors.slice(0,20).join('\n')+(errors.length>20?'\n…':'')+'\nHãy sửa tệp rồi nạp lại.');

  // Upsert theo mã học sinh, tuyệt đối không xóa vùng dữ liệu cũ.
  // Ghi các dòng mới trước; sau đó cập nhật các mã đã tồn tại. Nếu một thao tác lỗi,
  // roster cũ vẫn còn nguyên và lần nạp lặp lại vẫn an toàn (idempotent theo mã).
  const ss=db_(),sh=ss.getSheetByName(SHEETS.students),lock=LockService.getScriptLock();
  if(!sh)throw new Error('Không tìm thấy trang tính DANH_SACH_HOC_SINH.');
  lock.waitLock(20000);
  try{
    const oldLast=sh.getLastRow();
    const oldRows=oldLast>1?sh.getRange(2,1,oldLast-1,5).getValues():[];
    const rowById=new Map();
    oldRows.forEach((row,i)=>{const id=String(row[0]||'').trim();if(id&&!rowById.has(id))rowById.set(id,i+2);});
    const toAdd=[],toUpdate=[];
    parsed.forEach(row=>{
      const rowNumber=rowById.get(row[0]);
      if(rowNumber)toUpdate.push({rowNumber,row}); else toAdd.push(row);
    });
    if(toAdd.length){
      const start=sh.getLastRow()+1;
      sh.getRange(start,1,toAdd.length,5).setValues(toAdd);
    }
    toUpdate.forEach(item=>sh.getRange(item.rowNumber,1,1,5).setValues([item.row]));
    const totalIds=new Set(oldRows.map(r=>String(r[0]||'').trim()).filter(Boolean));
    parsed.forEach(r=>totalIds.add(r[0]));
    log_('INFO','ROSTER','Đã gộp danh sách: '+parsed.length+' dòng CSV; thêm '+toAdd.length+', cập nhật '+toUpdate.length+'; tổng mã học sinh '+totalIds.size);
    if(newClasses.length){saveConfigKey_(ss,'CAC_LOP',allowed.concat(newClasses).join(','));log_('INFO','ROSTER','Thêm lớp mới vào cấu hình: '+newClasses.join(', '));}/*R18*/
    return {count:parsed.length,total:totalIds.size,updated:toUpdate.length,added:toAdd.length,validated:true,mode:'UPSERT',newClasses};/*R18*/
  }finally{lock.releaseLock();}
}

function saveStudentDraft(payload, expectedVersion){
  if(!payload||!payload.formId||!payload.className||!payload.name)throw new Error('Thiếu thông tin để lưu bản nháp.');
  if(!/^(P\d{2,3}|HN\d{2,3})$/.test(payload.formId))/*R9*/throw new Error('Mã phiếu không hợp lệ.');
  const ss=db_(), sh=ss.getSheetByName(SHEETS.drafts); if(!sh)throw new Error('Chưa có trang tính BAN_NHAP_HOC_TAP. Giáo viên cần chạy setupDatabase().');
  const studentId=String(payload.studentId||'').trim(), name=String(payload.name).trim().slice(0,100), cls=String(payload.className).trim();
  const roster=ss.getSheetByName(SHEETS.students), rosterRows=roster.getLastRow()>1?roster.getDataRange().getValues().slice(1):[];
  if(!rosterRows.length)throw new Error('Để lưu bản nháp dùng trên nhiều thiết bị, giáo viên cần nạp danh sách học sinh có mã học sinh.');
  const r=rosterRows.find(x=>x[2]===cls&&String(x[0])===studentId&&String(x[1]).trim().toLowerCase()===name.toLowerCase());
  if(!studentId||!r)throw new Error('Không xác thực được đồng thời mã học sinh, họ tên và lớp trong danh sách giáo viên.');
  let group=r[3]||String(payload.group||'Thông thường');
  const formRows=ss.getSheetByName(SHEETS.forms).getDataRange().getValues();const form=formRows.slice(1).find(x=>x[0]===payload.formId&&String(x[6]).toUpperCase()==='TRUE');if(!form)throw new Error('Phiếu chưa được giáo viên phát hành.');if(String(form[4])!==String(r[3]||'Thông thường'))throw new Error('Phiếu không thuộc nhóm đối tượng của học sinh.');
  if(!['Thông thường','Hòa nhập'].includes(group))throw new Error('Nhóm học sinh không hợp lệ.');
  const allowed=(readConfig_(ss).CAC_LOP||'').split(',').map(x=>x.trim());if(allowed.length&&!allowed.includes(cls))throw new Error('Lớp không hợp lệ.');
  const data={answers:payload.answers||{},self:payload.self||'',ai:payload.ai||'Không sử dụng',note:String(payload.note||'').slice(0,2000)};
  if(JSON.stringify(data).length>30000)throw new Error('Bản nháp vượt dung lượng cho phép.');
  const key=[studentId||name.toLowerCase(),cls,payload.formId].join('|'), lock=LockService.getScriptLock();lock.waitLock(10000);
  try{const vals=sh.getDataRange().getValues(),idx=vals.findIndex((r,i)=>i>0&&r[0]===key),currentVersion=idx>0?Number(vals[idx][7]||0):0,expected=Number(expectedVersion||0);if(currentVersion!==expected)throw new Error('Bản nháp đã được cập nhật ở thiết bị khác. Hãy quay lại danh sách phiếu, mở lại phiếu để tải phiên bản mới nhất trước khi lưu tiếp.');const version=currentVersion+1,row=[key,studentId,name,cls,group,payload.formId,JSON.stringify(data),version,new Date()];
    if(idx>0)sh.getRange(idx+1,1,1,row.length).setValues([row]);else sh.appendRow(row);
    return {ok:true,version,savedAt:row[8].toISOString()};
  }finally{lock.releaseLock();}
}
function getStudentDraft(payload){
  if(!payload||!payload.formId||!payload.className||!payload.name||!payload.studentId)return {found:false};
  const sh=db_().getSheetByName(SHEETS.drafts);if(!sh||sh.getLastRow()<2)return {found:false};
  const id=String(payload.studentId||'').trim(),name=String(payload.name).trim().toLowerCase(),cls=String(payload.className).trim(),key=[id||name,cls,payload.formId].join('|');
  const roster=db_().getSheetByName(SHEETS.students), rosterRows=roster.getLastRow()>1?roster.getDataRange().getValues().slice(1):[];const verified=rosterRows.some(x=>String(x[0])===id&&String(x[1]).trim().toLowerCase()===name&&String(x[2])===cls);if(!verified)return {found:false};
  const rows=sh.getDataRange().getValues();const r=rows.slice(1).find(x=>x[0]===key&&String(x[3])===cls&&String(x[2]).trim().toLowerCase()===name);if(!r)return {found:false};
  let data={};try{data=JSON.parse(r[6]||'{}')}catch(e){throw new Error('Bản nháp trên máy chủ bị lỗi định dạng.');}
  return {found:true,data,version:r[7],savedAt:r[8] instanceof Date?r[8].toISOString():r[8]};
}

function trackStudentEvent(event){
  if(!event||!['accessed','selected','in_progress'].includes(event.eventType))throw new Error('Loại sự kiện không hợp lệ.');
  const id=String(event.studentId||'').trim(),name=String(event.name||'').trim(),cls=String(event.className||'').trim();
  if(!id||!name||!cls)throw new Error('Thiếu thông tin học sinh để ghi nhận tiến độ.');
  const ss=db_(),allowed=(readConfig_(ss).CAC_LOP||'').split(',').map(x=>x.trim()).filter(Boolean);
  if(allowed.length&&!allowed.includes(cls))throw new Error('Lớp không nằm trong cấu hình bài học.');
  const roster=ss.getSheetByName(SHEETS.students),rows=roster&&roster.getLastRow()>1?roster.getDataRange().getValues().slice(1):[];
  const student=rows.find(r=>String(r[0]).trim()===id&&String(r[1]).trim().toLocaleLowerCase('vi')===name.toLocaleLowerCase('vi')&&String(r[2]).trim()===cls);
  if(!student)throw new Error('Không xác thực được học sinh trong danh sách giáo viên.');
  const group=String(student[3]||'Thông thường').trim();
  if(event.formId){
    const forms=ss.getSheetByName(SHEETS.forms).getDataRange().getValues().slice(1);
    const form=forms.find(r=>r[0]===event.formId&&String(r[6]).toUpperCase()==='TRUE');
    if(!form)throw new Error('Phiếu chưa được giáo viên phát hành.');
    if(String(form[4])!==group)throw new Error('Phiếu không thuộc nhóm đối tượng của học sinh.');
  }
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{ss.getSheetByName(SHEETS.progress).appendRow([Utilities.getUuid(),new Date(),id,name.slice(0,100),cls.slice(0,20),group,event.formId||'',event.eventType]);return {ok:true};}
  finally{lock.releaseLock();}
}

function submitWorksheet(payload){
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    validateSubmission_(payload);
    const ss=db_(), cfg=readConfig_(ss), formRows=ss.getSheetByName(SHEETS.forms).getDataRange().getValues();
    const sh=ss.getSheetByName(SHEETS.submissions);
    const allowedClasses=(cfg.CAC_LOP||'').split(',').map(x=>x.trim());if(allowedClasses.length&&!allowedClasses.includes(payload.className))throw new Error('Lớp không nằm trong cấu hình bài học.');
    const rosterSheet=ss.getSheetByName(SHEETS.students);
    const rosterRows=rosterSheet&&rosterSheet.getLastRow()>1?rosterSheet.getDataRange().getValues().slice(1):[];
    if(!rosterRows.length)throw new Error('Giáo viên chưa nạp danh sách học sinh. Học sinh chưa thể vào làm và nộp phiếu.');
    const student=rosterRows.find(r=>String(r[0]).trim()===String(payload.studentId||'').trim()&&String(r[1]).trim().toLocaleLowerCase('vi')===String(payload.name).trim().toLocaleLowerCase('vi')&&String(r[2]).trim()===String(payload.className).trim());
    if(!student)throw new Error('Không xác thực được mã học sinh, họ tên và lớp trong danh sách giáo viên.');
    // Nhóm đối tượng luôn lấy từ roster phía máy chủ, không tin giá trị gửi từ trình duyệt.
    payload.group=String(student[3]||'Thông thường').trim();
    const form=formRows.slice(1).find(r=>r[0]===payload.formId && String(r[6]).toUpperCase()==='TRUE');
    if(!form) throw new Error('Phiếu này chưa được giáo viên phát hành.');
    const expectedGroup = String(form[4])==='Hòa nhập' ? 'Hòa nhập' : 'Thông thường';
    if(payload.group!==expectedGroup) throw new Error('Phiếu không thuộc nhóm đối tượng đã chọn.');
    if(String(cfg.CHO_PHEP_NOP_LAI||'TRUE').toUpperCase()!=='TRUE' && sh.getLastRow()>1){
      const old=sh.getDataRange().getValues().slice(1).some(r=>r[4]===payload.className && r[6]===payload.formId && ((payload.studentId && r[2]===payload.studentId) || (!payload.studentId && r[3]===payload.name)));
      if(old) throw new Error('Giáo viên không cho phép nộp lại phiếu này.');
    }
    const dlState=checkDeadline_(cfg);
    if(!dlState.open) throw new Error('Đã quá hạn nhận bài ('+formatStamp_(dlState.deadline)+'). Em báo giáo viên nếu cần gia hạn.');
    const key=String(payload.requestId||'');
    if(key && sh.getLastRow()>1){const ids=sh.getRange(2,1,sh.getLastRow()-1,1).getValues().flat();if(ids.includes(key))return {ok:true,duplicate:true,receipt:key,message:'Phiếu này đã được ghi nhận trước đó.'};}
    const id=key||Utilities.getUuid(), now=new Date();
    sh.appendRow([id,now,payload.studentId||'',payload.name.trim(),payload.className,payload.group,form[0],form[1],form[2],JSON.stringify(answersWithMeta_(payload)),(payload.group==='Hòa nhập' ? '' : calculateScore_(payload.formId,payload.answers)),payload.completion||'Chưa xác định',payload.selfRating||'',payload.aiUse||'',payload.note||'','ĐÃ LƯU']);
    try{recordScores_(ss,cfg,id,now,payload,form);}catch(e){log_('ERROR','SCORE',String(e));}/*R17*/
    refreshAggregates_(ss); log_('INFO','SUBMIT',id+' – '+payload.name+' – '+form[0]);
    let report=null;try{report=studentReport_(ss,cfg,payload);}catch(e){log_('ERROR','REPORT',String(e));}/*R22*/
    return {ok:true,duplicate:false,receipt:id,time:now.toISOString(),message:'Đã lưu phiếu học tập thành công.',report};/*R22*/
  }catch(err){log_('ERROR','SUBMIT',String(err));throw err;}finally{lock.releaseLock();}
}

/** Gắn siêu dữ liệu giờ làm bài (_meta) vào JSON trả lời. Chỉ nhận số giây hợp lệ 0..12 giờ; không ảnh hưởng chấm điểm. */
function answersWithMeta_(payload){
  const out=Object.assign({},payload.answers||{});delete out._meta;
  const m=payload.meta;
  if(m&&typeof m==='object'){
    const d=Number(m.durationSec),st=new Date(m.startedAt);
    if(Number.isFinite(d)&&d>=0&&d<=12*3600)out._meta={durationSec:Math.round(d),startedAt:isNaN(st.getTime())?'':st.toISOString()};
  }
  return out;
}
function validateSubmission_(p){
  if(!p||typeof p!=='object')throw new Error('Dữ liệu gửi lên không hợp lệ.');
  ['name','className','group','formId'].forEach(k=>{if(!String(p[k]||'').trim())throw new Error('Vui lòng nhập đầy đủ thông tin bắt buộc.');});
  if(String(p.name).length>100||String(p.note||'').length>2000)throw new Error('Dữ liệu vượt giới hạn cho phép.');
  if(!['Thông thường','Hòa nhập'].includes(p.group))throw new Error('Nhóm đối tượng không hợp lệ.');
  if(!p.answers||typeof p.answers!=='object')throw new Error('Chưa có nội dung trả lời.');
  const dynReq=dynRequired_(p.formId,p.answers);/*R9*/
  const required={P01:['a','b','c','d','syntax','cond','change','stop','why'],P02:['s1','s2','reason'],P03:['cause','yesno','ai','check','privacy'],P04:['seq','looptype','structures','break','result','explain','order'],P05:['small','large','equal','loop','count','breakwhy','test','valid'],P06:['principal','rate','target','monthly','condition','months','safety'],HN01:['word','false','syntax','true','check'],HN02:['open','run','sum1','sum2','read'],HN03:['open','seq','break','done'],HN04:['g3','g9','g7','played'],HN05:['principal','rate','target','run','read']};
  if(!required[p.formId]&&!dynReq)throw new Error('Mã phiếu không hợp lệ.');/*R9*/
  (dynReq||required[p.formId]).forEach(/*R9*/k=>{const v=p.answers[k];if(v===undefined||v===null||v===''||(Array.isArray(v)&&!v.length))throw new Error('Thiếu câu trả lời bắt buộc: '+k);});
  Object.keys(p.answers).forEach(k=>{const v=p.answers[k];if(typeof v==='string'&&v.length>5000)throw new Error('Câu trả lời quá dài.');});
  if(JSON.stringify(p.answers).length>30000)throw new Error('Dữ liệu phiếu vượt giới hạn cho phép.');
}

function calculateScore_(formId, answers){
  const dynScore=dynScore_(formId,answers);if(dynScore!==undefined)return dynScore;/*R9*/
  const answerKey=answerKeyOf_(formId,answers);/*R22*/
  const ids=Object.keys(answerKey); if(!ids.length)return '';
  let correct=0,attempted=0; ids.forEach(k=>{const v=answers[k];if(v!==undefined&&v!==''&&v!==null){attempted++;if(String(v)===answerKey[k])correct++;}});
  return attempted?Math.round(correct/ids.length*100):0;
}

function refreshAggregates_(ss){
  const sh=ss.getSheetByName(SHEETS.submissions), rows=sh.getDataRange().getValues().slice(1), map={};
  rows.forEach(r=>{const k=[r[2],r[4],r[5]].join('|');if(!map[k])map[k]={id:r[2],name:r[3],cls:r[4],group:r[5],count:0,forms:new Set(),last:r[1]};map[k].count++;map[k].forms.add(r[6]);map[k].last=r[1];});
  const out=Object.values(map).map(x=>[x.id,x.name,x.cls,x.group,x.count,[...x.forms].join(', '),x.last]);
  const dest=ss.getSheetByName(SHEETS.summary);if(dest.getLastRow()>1)dest.getRange(2,1,dest.getLastRow()-1,7).clearContent();if(out.length)dest.getRange(2,1,out.length,7).setValues(out);
  const stats=ss.getSheetByName(SHEETS.stats);if(stats.getLastRow()>1)stats.getRange(2,1,stats.getLastRow()-1,6).clearContent();
  const cfg=readConfig_(ss), roster=ss.getSheetByName(SHEETS.students).getDataRange().getValues().slice(1);
  const classes=(cfg.CAC_LOP||'').split(',').map(x=>x.trim()).filter(Boolean);
  const statRows=classes.map(c=>{const total=roster.filter(r=>r[2]===c).length, subs=rows.filter(r=>r[4]===c), done=new Set(subs.map(r=>r[2]||r[3]));return [new Date(),c,total,subs.length,done.size,total?done.size/total:0];});
  if(statRows.length)stats.getRange(2,1,statRows.length,6).setValues(statRows);
}
function readConfig_(ss){const sh=ss.getSheetByName(SHEETS.config);if(!sh||sh.getLastRow()<2)return {};const a=sh.getDataRange().getValues(),o={};a.slice(1).forEach(r=>{const key=String(r[0]||'').trim().toUpperCase();if(key)o[key]=r[1];});return o;}
function log_(level,event,detail){try{const sh=db_().getSheetByName(SHEETS.log);sh.appendRow([new Date(),level,event,String(detail).slice(0,4000)]);}catch(e){}}

function exportXlsx(token){
  assertTeacher_(token);
  const data=getExportRows(token), temp=SpreadsheetApp.create('SMART_LEARNING_EXPORT_'+Date.now());
  try{
    const sh=temp.getSheets()[0]; sh.setName('KET_QUA_NOP_BAI');
    const headers=HEADERS.KET_QUA_NOP_BAI; sh.getRange(1,1,1,headers.length).setValues([headers]);
    const rows=data.submissions.map(s=>[s.id,s.time,s.studentId,s.name,s.className,s.group,s.formId,s.formName,s.activity,s.answers,s.score,s.completion,s.selfRating,s.ai,s.note,s.status]);
    if(rows.length) sh.getRange(2,1,rows.length,headers.length).setValues(rows);
    sh.setFrozenRows(1); sh.getRange(1,1,1,headers.length).setFontWeight('bold'); sh.autoResizeColumns(1,headers.length);
    const studentMap={};data.submissions.forEach(s=>{const k=[s.studentId,s.name,s.className,s.group].join('|');if(!studentMap[k])studentMap[k]={id:s.studentId,name:s.name,cls:s.className,group:s.group,count:0,forms:new Set(),last:s.time};studentMap[k].count++;studentMap[k].forms.add(s.formId);studentMap[k].last=s.time;});
    const sh2=temp.insertSheet('TONG_HOP_HOC_SINH'),h2=HEADERS.TONG_HOP_HOC_SINH;sh2.getRange(1,1,1,h2.length).setValues([h2]);const r2=Object.values(studentMap).map(x=>[x.id,x.name,x.cls,x.group,x.count,[...x.forms].join(', '),x.last]);if(r2.length)sh2.getRange(2,1,r2.length,h2.length).setValues(r2);sh2.setFrozenRows(1);sh2.getRange(1,1,1,h2.length).setFontWeight('bold');sh2.autoResizeColumns(1,h2.length);
    const formMap={};data.submissions.forEach(s=>{if(!formMap[s.formId])formMap[s.formId]={id:s.formId,title:s.formName,activity:s.activity,count:0,students:new Set()};formMap[s.formId].count++;formMap[s.formId].students.add(s.className+'|'+(s.studentId||s.name));});
    const sh3=temp.insertSheet('THONG_KE_PHIEU'),h3=['Ma_phieu','Ten_phieu','Hoat_dong','So_luot_nop','So_hoc_sinh'];sh3.getRange(1,1,1,h3.length).setValues([h3]);const r3=Object.values(formMap).map(x=>[x.id,x.title,x.activity,x.count,x.students.size]);if(r3.length)sh3.getRange(2,1,r3.length,h3.length).setValues(r3);sh3.setFrozenRows(1);sh3.getRange(1,1,1,h3.length).setFontWeight('bold');sh3.autoResizeColumns(1,h3.length);
    SpreadsheetApp.flush();
    const url='https://www.googleapis.com/drive/v3/files/'+temp.getId()+'/export?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    const response=UrlFetchApp.fetch(url,{headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},muteHttpExceptions:true});
    if(response.getResponseCode()!==200) throw new Error('Google Drive không xuất được XLSX. HTTP '+response.getResponseCode());
    const blob=response.getBlob().setName(lessonMeta_().fileTitle.replace(/^SMART LEARNING\s*[–-]\s*/,'')+' – Bao cao.xlsx');/*R17*/
    return {filename:blob.getName(),mimeType:blob.getContentType(),base64:Utilities.base64Encode(blob.getBytes())};
  }finally{DriveApp.getFileById(temp.getId()).setTrashed(true);}
}

function getExportRows(token){assertTeacher_(token);const d=getTeacherDashboard(token);return {lesson:d.lesson,submissions:d.submissions,roster:d.roster,forms:d.forms};}

/*R9-BEGIN*/
// ===== R9: NẠP PHIẾU HỌC TẬP TỪ TỆP CSV =====
// Mỗi dòng tệp = một câu hỏi. Loại: TL (tự luận, luôn là câu mở), TN (trắc nghiệm 4 lựa chọn A–D),
// DS (đúng/sai chùm: Noi_dung = bối cảnh chung, cột A–D = 4 ý, Dap_an = 4 giá trị Đ/S).
// Đáp án để trống = câu mở (không chấm tự động). Nhóm đối tượng suy ra từ mã phiếu: P.. = Thông thường, HN.. = Hòa nhập.
const QSHEET='CAU_HOI_PHIEU';
const QHEADERS=['Ma_phieu','STT','Loai','Noi_dung','A','B','C','D','Dap_an','Bai_hoc','Chu_de'];/*R14*/
const WS_MAX_Q=60, WS_MAX_LEN=2000, WS_MAX_FORMS=20;
function ensureQSheet_(ss){
  let sh=ss.getSheetByName(QSHEET);
  if(!sh){sh=ss.insertSheet(QSHEET);}
  if(sh.getLastRow()===0){sh.getRange(1,1,1,QHEADERS.length).setValues([QHEADERS]).setFontWeight('bold');sh.setFrozenRows(1);}
  else if(String(sh.getRange(1,10,1,1).getValues()[0][0]||'').trim()!=='Bai_hoc'){sh.getRange(1,10,1,1).setValues([['Bai_hoc']]).setFontWeight('bold');}/*R10*/
  if(String(sh.getRange(1,11,1,1).getValues()[0][0]||'').trim()!=='Chu_de'){sh.getRange(1,11,1,1).setValues([['Chu_de']]).setFontWeight('bold');}/*R14*/
  return sh;
}
function wsAscii_(v){return String(v==null?'':v).normalize('NFKC').trim().toLocaleLowerCase('vi').normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/đ/g,'d').replace(/[^a-z0-9]+/g,'');}
function wsType_(v){
  const k=wsAscii_(v);
  if(k==='tl'||k.indexOf('tu')===0)return 'TL';
  if(k==='tn'||k.indexOf('trac')===0)return 'TN';
  if(k==='ds'||k.indexOf('dung')===0)return 'DS';
  return '';
}
function wsTf_(v){
  const k=wsAscii_(v);
  if(!k)return '';
  if(['d','dung','t','true','1'].includes(k))return 'Đúng';
  if(['s','sai','f','false','0'].includes(k))return 'Sai';
  return null;
}
function wsFormAudience_(id){return /^P\d{2,3}$/.test(id)?'Thông thường':(/^HN\d{2,3}$/.test(id)?'Hòa nhập':'');}
function wsBuiltin_(id){return FORM_META.some(f=>String(f[0]).trim()===id);}
function wsSplitKey_(raw){
  const t=String(raw==null?'':raw).trim();
  if(!t)return [];
  if(/[,;|]/.test(t))return t.split(/[,;|]/).map(x=>x.trim());
  return t.split(/[\s]+/);
}
/** Đọc và kiểm tra tệp CSV; không ghi gì. Trả {forms,errors,warnings}. */
/** R13: bỏ mọi dòng hướng dẫn nằm phía trên hàng tiêu đề (hàng có cả Ma_phieu và Loai). */ /*R13*/
function stripWsGuide_(text){/*R13*/
  const lines=String(text||'').replace(/^\uFEFF/,'').split(/\r?\n/);/*R13*/
  const has=(l,re)=>re.test(l);/*R13*/
  for(let i=0;i<lines.length&&i<40;i++){/*R13*/
    if(has(lines[i],/(^|[,;\t"])\s*(ma_phieu|mã phiếu)\s*([,;\t"]|$)/i)&&has(lines[i],/[,;\t"]\s*loai\s*([,;\t"]|$)/i))return {text:lines.slice(i).join('\n'),skip:i};/*R13*/
  }/*R13*/
  return {text:String(text||''),skip:0};/*R13*/
}/*R13*/
function parseWorksheetCsv_(text){
  const errors=[],warnings=[];let rows;
  const g13=stripWsGuide_(text);text=g13.text;const SKIP=g13.skip;/*R13*/
  const first=String(text||'').replace(/^\uFEFF/,'').split(/\r?\n/)[0]||'';
  const nC=first.split(',').length,nS=first.split(';').length,nT=first.split('\t').length;
  const delim=(nS>nC&&nS>=nT)?';':(nT>nC?'\t':',');// Excel tiếng Việt thường lưu CSV bằng dấu chấm phẩy
  try{rows=parseCsv_(text,delim);}catch(e){return {forms:[],errors:[e.message],warnings};}
  if(rows.length<2)return {forms:[],errors:['Tệp chưa có dữ liệu. Cần hàng tiêu đề và ít nhất một câu hỏi.'],warnings};
  const hm=headerIndexMap_(rows[0]);
  const ix={id:findHeaderIndex_(hm,['Ma_phieu','Mã phiếu']),title:findHeaderIndex_(hm,['Ten_phieu','Tên phiếu']),topic:findHeaderIndex_(hm,['Ten_chu_de','Tên chủ đề','Chu_de','Chủ đề']),/*R13*/lesson:findHeaderIndex_(hm,['Ten_bai','Tên bài học','Bai_hoc','Bài học']),activity:findHeaderIndex_(hm,['Hoat_dong','Hoạt động']),minutes:findHeaderIndex_(hm,['Thoi_gian_phut','Thời gian phút','Thoi_gian']),type:findHeaderIndex_(hm,['Loai','Loại']),text:findHeaderIndex_(hm,['Noi_dung','Nội dung']),a:findHeaderIndex_(hm,['A']),b:findHeaderIndex_(hm,['B']),c:findHeaderIndex_(hm,['C']),d:findHeaderIndex_(hm,['D']),key:findHeaderIndex_(hm,['Dap_an','Đáp án'])};/*R10*/
  const need={id:'Ma_phieu',title:'Ten_phieu',type:'Loai',text:'Noi_dung',a:'A',b:'B',c:'C',d:'D',key:'Dap_an'};
  const miss=Object.keys(need).filter(k=>ix[k]<0).map(k=>need[k]);
  if(miss.length)return {forms:[],errors:['Thiếu cột bắt buộc: '+miss.join(', ')+'. Hãy dùng đúng tệp mẫu (nút TẢI MẪU PHIẾU).'],warnings};
  const cell=(r,i)=>i<0?'':String(r[i]==null?'':r[i]).trim();
  const order=[],byId={};
  rows.slice(1).forEach((r,n)=>{
    const line=n+2+SKIP/*R13*/,id=cell(r,ix.id).normalize('NFKC').toUpperCase().replace(/\s+/g,'');
    if(!id&&!cell(r,ix.text))return;
    if(!id){errors.push('Dòng '+line+': thiếu mã phiếu.');return;}
    const aud=wsFormAudience_(id);
    if(!aud){errors.push('Dòng '+line+': mã phiếu "'+id+'" sai quy ước. Phiếu học sinh thông thường dùng P + 2 chữ số (ví dụ P07); phiếu học sinh hòa nhập dùng HN + 2 chữ số (ví dụ HN06).');return;}
    if(!byId[id]){if(order.length>=WS_MAX_FORMS){errors.push('Tệp có quá nhiều phiếu (tối đa '+WS_MAX_FORMS+').');return;}byId[id]={id,title:'',lesson:'',topic:'',activity:'',minutes:'',audience:aud,qs:[],warnings:[]};order.push(id);}/*R10*//*R13*/
    const f=byId[id];
    const title=cell(r,ix.title).replace(/[<>]/g,'');if(title&&!f.title)f.title=title;else if(title&&f.title&&title!==f.title&&!f.warnings.some(w=>/Tên phiếu/.test(w)))f.warnings.push('Tên phiếu khác nhau giữa các dòng; dùng tên ở dòng đầu.');
    const les=cell(r,ix.lesson).replace(/[<>]/g,'');if(les&&!f.lesson)f.lesson=les.slice(0,150);/*R10*/
    const tp=cell(r,ix.topic).replace(/[<>]/g,'');if(tp&&!f.topic)f.topic=tp.slice(0,200);/*R13*/
    const act=cell(r,ix.activity).replace(/[<>]/g,'');if(act&&!f.activity)f.activity=act;
    const mins=cell(r,ix.minutes);if(mins&&!f.minutes)f.minutes=mins;
    const type=wsType_(cell(r,ix.type));
    if(!type){errors.push('Dòng '+line+' ('+id+'): loại câu hỏi "'+cell(r,ix.type)+'" không hợp lệ. Chỉ nhận TL, TN hoặc DS.');return;}
    const text=cell(r,ix.text);
    if(!text){errors.push('Dòng '+line+' ('+id+'): nội dung câu hỏi trống.');return;}
    const opts=[cell(r,ix.a),cell(r,ix.b),cell(r,ix.c),cell(r,ix.d)];
    const keyRaw=cell(r,ix.key);
    {const bad=[['Noi_dung',text],['A',opts[0]],['B',opts[1]],['C',opts[2]],['D',opts[3]]].find(x=>formulaErrorCell_(x[1]));if(bad){errors.push('Dòng '+line+' ('+id+'): ô '+bad[0]+' đang là lỗi công thức "'+bad[1]+'" (Excel/Google Sheets đã tự tính công thức thay vì giữ chữ). Hãy gõ dấu nháy đơn \' trước dấu = (ví dụ \'=IF(B2>=8;"Thưởng";"Không")) hoặc định dạng cột là Văn bản rồi lưu lại CSV.');return;}}/*R20*/
    if([text].concat(opts,[keyRaw]).some(x=>x.length>WS_MAX_LEN)){errors.push('Dòng '+line+' ('+id+'): có ô dài quá '+WS_MAX_LEN+' ký tự.');return;}
    if(type==='TL'){
      if(opts.some(Boolean))f.warnings.push('Dòng '+line+': câu tự luận không dùng cột A–D; nội dung các cột này bị bỏ qua.');
      f.qs.push({type,text,opts:['','','',''],key:keyRaw,line});/*R17*/
    }else if(type==='TN'){
      if(opts.some(o=>!o)){errors.push('Dòng '+line+' ('+id+'): câu trắc nghiệm cần đủ 4 lựa chọn A, B, C, D.');return;}
      let key='';
      if(keyRaw){const k=keyRaw.normalize('NFKC').toUpperCase().replace(/[^A-D]/g,'');if(k.length!==1){errors.push('Dòng '+line+' ('+id+'): đáp án trắc nghiệm phải là một chữ A, B, C hoặc D (hoặc để trống nếu là câu mở).');return;}key=k;}
      f.qs.push({type,text,opts,key,line});
    }else{
      if(opts.some(o=>!o)){errors.push('Dòng '+line+' ('+id+'): câu đúng/sai cần đủ 4 ý ở các cột A, B, C, D.');return;}
      let key=['','','',''];
      if(keyRaw){
        const tk=wsSplitKey_(keyRaw);
        if(tk.length!==4){errors.push('Dòng '+line+' ('+id+'): đáp án đúng/sai cần đúng 4 giá trị (ví dụ Đ,S,Đ,S) hoặc để trống nếu là câu mở.');return;}
        const conv=tk.map(wsTf_);
        if(conv.some(x=>x===null)){errors.push('Dòng '+line+' ('+id+'): đáp án đúng/sai chỉ nhận Đ (đúng) hoặc S (sai).');return;}
        key=conv;
      }
      f.qs.push({type,text,opts,key,line});
    }
  });
  const forms=order.map(id=>byId[id]);
  forms.forEach(f=>{
    if(!f.title)errors.push('Phiếu '+f.id+': thiếu tên phiếu.');
    if(!f.qs.length&&!errors.length)errors.push('Phiếu '+f.id+': chưa có câu hỏi hợp lệ.');
    if(f.qs.length>WS_MAX_Q)errors.push('Phiếu '+f.id+': có '+f.qs.length+' câu, vượt giới hạn '+WS_MAX_Q+' câu.');
    const m=f.minutes===''?NaN:Number(String(f.minutes).replace(',','.'));
    f.minutes=Number.isFinite(m)&&m>0&&m<=240?Math.round(m):(f.minutes===''?'':(f.warnings.push('Thời gian "'+f.minutes+'" không hợp lệ; bỏ trống.'),''));
    if(!f.activity)f.activity='Phiếu nạp từ tệp';
    const c={tl:0,tn:0,ds:0};f.qs.forEach(q=>c[q.type.toLowerCase()]++);f.counts=c;
    let keyed=0,open=0;f.qs.forEach(q=>{if(q.type==='TN'){q.key?keyed++:open++;}else if(q.type==='DS'){q.key.forEach(k=>k?keyed++:open++);}else open++;});
    f.keyedUnits=keyed;f.openUnits=open;
    if(f.audience==='Hòa nhập'&&keyed>0)f.warnings.push('Phiếu hòa nhập: hệ thống không chấm điểm khách quan cho nhóm hòa nhập; đáp án mẫu chỉ dùng để đánh dấu đúng/sai trong báo cáo.');
    if(!keyed)f.warnings.push('Phiếu chưa có đáp án mẫu nào: toàn bộ là câu mở, không có điểm khách quan.');
  });
  return {forms,errors,warnings};
}
/** Làm phẳng danh sách câu hỏi thành các mục có mã câu ổn định: q1, q2, q21a… */
function dynFlat_(qs){
  const out=[];
  qs.forEach((q,i)=>{
    const no=i+1,qid='q'+no;
    if(q.type==='DS')['a','b','c','d'].forEach((L,j)=>out.push({qid:qid+L,no,type:'ds-item',group:qid,ctx:q.text,text:q.opts[j],key:q.key[j]||'',label:L}));
    else out.push({qid,no,type:q.type==='TN'?'tn':'tl',text:q.text,opts:q.opts,key:q.key||''});
  });
  return out;
}
function dynFormsFromSheet_(ss){
  const sh=ss.getSheetByName(QSHEET),map={};
  if(!sh||sh.getLastRow()<2)return map;
  const rows=sh.getDataRange().getValues().slice(1);
  rows.forEach(r=>{
    const id=String(r[0]||'').trim();if(!id)return;
    const type=String(r[2]||'').trim().toUpperCase();if(!['TL','TN','DS'].includes(type))return;
    const keyRaw=unsafeCell_(r[8]).trim();/*R20*/
    const q={no:Number(r[1])||0,type,text:unsafeCell_(r[3]),opts:[4,5,6,7].map(i=>unsafeCell_(r[i])),key:''};/*R20*/
    if(type==='TN'||type==='TL')q.key=keyRaw;/*R17*/
    else if(type==='DS')q.key=[0,1,2,3].map(i=>{const t=keyRaw.split('|')[i]||'';return t==='Đúng'||t==='Sai'?t:'';});
    (map[id]=map[id]||[]).push(q);
  });
  Object.keys(map).forEach(id=>map[id].sort((a,b)=>a.no-b.no));
  return map;
}
function dynQuestions_(formId){
  if(wsBuiltin_(String(formId||'')))return null;
  const qs=dynFormsFromSheet_(db_())[String(formId||'')];
  return qs&&qs.length?qs:null;
}
function dynRequired_(formId,answers){
  const qs=dynQuestions_(formId);if(!qs)return null;
  const flat=dynFlat_(qs),ids=[];
  flat.forEach(it=>{
    ids.push(it.qid);
    const v=answers&&answers[it.qid];
    if(v===undefined||v===null||v==='')return;
    if(it.type==='tn'&&!['A','B','C','D'].includes(v))throw new Error('Đáp án trắc nghiệm không hợp lệ ở câu '+it.no+'.');
    if(it.type==='ds-item'&&!['Đúng','Sai'].includes(v))throw new Error('Đáp án đúng/sai không hợp lệ ở câu '+it.no+it.label+'.');
  });
  return ids;
}
function dynScore_(formId,answers){
  const qs=dynQuestions_(formId);if(!qs)return undefined;
  let keyed=0,correct=0;
  dynFlat_(qs).forEach(it=>{if(it.type==='tl'||!it.key)return;keyed++;if(answers&&answers[it.qid]===it.key)correct++;});
  return keyed?Math.round(correct/keyed*100):'';
}
/** Học sinh lấy câu hỏi của phiếu nạp (KHÔNG kèm đáp án). Chỉ trả khi phiếu đã phát hành. */
function getDynamicQuestions(formId){
  const id=String(formId||'').trim();
  if(!/^(P\d{2,3}|HN\d{2,3})$/.test(id))throw new Error('Mã phiếu không hợp lệ.');
  const ss=db_(),fd=ss.getSheetByName(SHEETS.forms).getDataRange().getValues(),hm=headerIndexMap_(fd[0]||[]);
  const ic=findHeaderIndex_(hm,['Ma_phieu','Mã phiếu']),sc=findHeaderIndex_(hm,['Trang_thai','Trạng thái','status']);
  const row=fd.slice(1).find(r=>String(r[ic]||'').trim()===id);
  if(!row||!isReleased_(row[sc]))throw new Error('Phiếu này chưa được giáo viên phát hành.');
  const qs=dynQuestions_(id);if(!qs)throw new Error('Phiếu này không có nội dung câu hỏi nạp từ tệp.');
  const items=[];
  qs.forEach((q,i)=>{
    const no=i+1,qid='q'+no;
    if(q.type==='TL')items.push({qid,no,type:'tl',text:q.text});
    else if(q.type==='TN')items.push({qid,no,type:'tn',text:q.text,opts:q.opts});
    else items.push({qid,no,type:'ds',text:q.text,parts:q.opts.map((t,j)=>({qid:qid+'abcd'[j],label:'abcd'[j],text:t}))});
  });
  return toClientSafe_({id,items});
}
/** Tiêu đề + đáp án mẫu cho giao diện giáo viên (báo cáo chi tiết, thống kê câu sai). */
function dynForTeacher_(ss){
  const map=dynFormsFromSheet_(ss),out={};
  Object.keys(map).forEach(id=>{
    const titles={},keys={};
    dynFlat_(map[id]).forEach(it=>{
      if(it.type==='tl')titles[it.qid]='Câu '+it.no+' (tự luận). '+it.text;
      else if(it.type==='tn'){titles[it.qid]='Câu '+it.no+' (trắc nghiệm). '+it.text+' — A. '+it.opts[0]+' | B. '+it.opts[1]+' | C. '+it.opts[2]+' | D. '+it.opts[3];if(it.key)keys[it.qid]=it.key;}
      else{titles[it.qid]='Câu '+it.no+it.label+' (đúng/sai) – '+it.text+'   [Bối cảnh: '+(it.ctx.length>120?it.ctx.slice(0,120)+'…':it.ctx)+']';if(it.key)keys[it.qid]=it.key;}
    });
    out[id]={titles,keys};
  });
  return out;
}
/**
 * Giáo viên nạp phiếu. commit=false: chỉ kiểm tra và xem trước. commit=true: ghi vào CAU_HOI_PHIEU và DANH_MUC_PHIEU
 * (phiếu mới ở trạng thái CHƯA phát hành). overwriteIds: các mã phiếu nạp trước đó được phép ghi đè.
 */
function importWorksheets(token,csvText,commit,overwriteIds,setLesson){/*R10*/
  assertTeacher_(token);
  const parsed=parseWorksheetCsv_(csvText),ss=db_();
  const curLesson=cellText_(readConfig_(ss).TEN_BAI)||DEFAULT_LESSON;parsed.forms.forEach(f=>{if(!f.lesson)f.lesson=curLesson;});/*R10*/
  ensureFormCatalog_();
  const fsh=ss.getSheetByName(SHEETS.forms),fd=fsh.getDataRange().getValues(),hm=headerIndexMap_(fd[0]||[]);
  const col={id:findHeaderIndex_(hm,['Ma_phieu','Mã phiếu']),title:findHeaderIndex_(hm,['Ten_phieu','Tên phiếu']),activity:findHeaderIndex_(hm,['Hoat_dong','Hoạt động']),objective:findHeaderIndex_(hm,['Muc_tieu','Mục tiêu']),audience:findHeaderIndex_(hm,['Doi_tuong','Đối tượng']),minutes:findHeaderIndex_(hm,['Thoi_gian_phut','Thời gian phút']),status:findHeaderIndex_(hm,['Trang_thai','Trạng thái'])};
  const rowOf={};fd.slice(1).forEach((r,i)=>{const id=String(r[col.id]||'').normalize('NFKC').trim();if(id)rowOf[id]=i+2;});
  const dyn=dynFormsFromSheet_(ss);
  const subSh=ss.getSheetByName(SHEETS.submissions),submitted=new Set();
  if(subSh&&subSh.getLastRow()>1)subSh.getDataRange().getValues().slice(1).forEach(r=>submitted.add(String(r[6]||'').trim()));
  const allow=new Set((overwriteIds||[]).map(x=>String(x).trim()));
  const preview=parsed.forms.map(f=>{
    let status='new',reason='';
    if(wsBuiltin_(f.id)){status='blocked';reason='Mã phiếu mặc định của bài học, không được ghi đè.';}
    else if(rowOf[f.id]&&!dyn[f.id]){status='blocked';reason='Mã này đã có trong DANH_MUC_PHIEU (không phải phiếu nạp từ tệp). Hãy dùng mã khác.';}
    else if(rowOf[f.id]){
      if(submitted.has(f.id)){status='blocked';reason='Phiếu đã có học sinh nộp bài; không được thay câu hỏi.';}
      else{status='replace';reason='Mã đã được nạp trước đó; cần xác nhận ghi đè.';}
    }
    return {id:f.id,title:f.title,lesson:f.lesson,audience:f.audience,activity:f.activity,/*R10*/minutes:f.minutes,counts:f.counts,keyedUnits:f.keyedUnits,openUnits:f.openUnits,status,reason,warnings:f.warnings};
  });
  const result={ok:true,committed:false,errors:parsed.errors,preview,currentLesson:curLesson};/*R10*/
  if(!commit)return toClientSafe_(result);
  if(parsed.errors.length)throw new Error('Tệp còn lỗi, chưa nạp gì cả: '+parsed.errors.slice(0,3).join(' | '));
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const saved=[],skipped=[],qsh=ensureQSheet_(ss);
    const toWrite=parsed.forms.filter((f,i)=>{
      const p=preview[i];
      if(p.status==='blocked'){skipped.push({id:f.id,reason:p.reason});return false;}
      if(p.status==='replace'&&!allow.has(f.id)){skipped.push({id:f.id,reason:'Chưa xác nhận ghi đè.'});return false;}
      return true;
    });
    const wantedLesson=String(setLesson||'').trim();/*R12*/
    const lessonForm=wantedLesson?parsed.forms.find(f=>sameLesson_(f.lesson,wantedLesson)):null;/*R12*/
    if(lessonForm){saveConfigKey_(ss,'TEN_BAI',lessonForm.lesson);result.lessonSet=true;const tpF=parsed.forms.find(f=>sameLesson_(f.lesson,wantedLesson)&&f.topic);if(tpF){result.topicSet=true;}}/*R14*/
    if(toWrite.length){
      const ids=new Set(toWrite.map(f=>f.id));
      const old=qsh.getLastRow()>1?qsh.getRange(2,1,qsh.getLastRow()-1,QHEADERS.length).getValues().filter(r=>!ids.has(String(r[0]||'').trim())):[];
      const fresh=[];
      toWrite.forEach(f=>f.qs.forEach((q,i)=>fresh.push([f.id,i+1,q.type,q.text,q.opts[0],q.opts[1],q.opts[2],q.opts[3],q.type==='DS'?q.key.join('|'):q.key/*R17*/,f.lesson,f.topic||((parsed.forms.find(g=>g.topic&&sameLesson_(g.lesson,f.lesson))||{}).topic)||''])/*R14*/));
      const all=old.concat(fresh);
      qsh.clearContents();
      qsh.getRange(1,1,1,QHEADERS.length).setValues([QHEADERS]).setFontWeight('bold');
      if(all.length){const rg=qsh.getRange(2,1,all.length,QHEADERS.length);rg.setNumberFormat('@');rg.setValues(all.map(r=>r.map(v=>typeof v==='number'?v:safeCell_(v))));}/*R20*/
      toWrite.forEach(f=>{
        const obj=f.counts.tl+' tự luận, '+f.counts.tn+' trắc nghiệm, '+f.counts.ds+' đúng/sai';
        const vals={id:f.id,title:f.title,activity:f.activity,objective:'Phiếu nạp từ tệp CSV: '+obj,audience:f.audience,minutes:f.minutes};
        if(rowOf[f.id]){['title','activity','objective','audience','minutes'].forEach(k=>{if(col[k]>=0)fsh.getRange(rowOf[f.id],col[k]+1).setValue(vals[k]);});}
        else{const row=new Array(Math.max((fd[0]||[]).length,HEADERS.DANH_MUC_PHIEU.length)).fill('');['id','title','activity','objective','audience','minutes'].forEach(k=>{if(col[k]>=0)row[col[k]]=vals[k];});if(col.status>=0)row[col.status]='FALSE';fsh.appendRow(row);}
        saved.push(f.id);
      });
      log_('INFO','IMPORT_WORKSHEETS','Nạp phiếu: '+saved.join(', '));
    }
    result.committed=true;result.saved=saved;result.skipped=skipped;result.lessonSet=!!result.lessonSet;/*R10*/
    return toClientSafe_(result);
  }finally{lock.releaseLock();}
}
/*R9-END*/

/*R10-BEGIN*/
// ===== R10: tên bài học/chủ đề không còn viết cứng; danh mục phiếu chỉ hiện phiếu của bài học đang dùng =====
const DEFAULT_LESSON='Bài 21: Câu lệnh lặp While';
function sameLesson_(a,b){const n=x=>normalizeHeaderKey_(x).replace(/[^a-z0-9]+/g,'');return !!n(a)&&n(a)===n(b);}
/** Ghi một khóa vào CAU_HINH (thêm dòng nếu chưa có). */
function saveConfigKey_(ss,key,value){
  const sh=ss.getSheetByName(SHEETS.config);if(!sh)return;
  const vals=sh.getDataRange().getValues();
  for(let i=1;i<vals.length;i++){if(String(vals[i][0]||'').trim().toUpperCase()===key){sh.getRange(i+1,2).setValue(String(value));return;}}
  sh.appendRow([key,String(value)]);
}
/** Tên tệp PDF/tab trình duyệt: bỏ ký tự mà trình duyệt/hệ điều hành đổi thành "_". */
function fileSafeTitle_(lesson){
  const t=String(lesson||'').replace(/\s*[:：]\s*/g,' – ').replace(/[\\/*?"<>|]+/g,' ').replace(/\s+/g,' ').trim();
  return t||'SMART LEARNING';
}
function topicOfLesson_(ss,lesson){/*R14*/
  const sh=ss&&ss.getSheetByName(QSHEET);if(!sh||sh.getLastRow()<2||!lesson)return '';/*R14*/
  const rows=sh.getDataRange().getValues().slice(1);/*R14*/
  for(const r of rows){const t=String(r[10]==null?'':r[10]).trim();if(t&&sameLesson_(r[9],lesson))return t;}/*R14*/
  return '';/*R14*/
}/*R14*/
function setLessonTopic_(ss,lesson,topic){/*R14*/
  const sh=ss&&ss.getSheetByName(QSHEET);if(!sh||sh.getLastRow()<2||!lesson)return false;/*R14*/
  const rows=sh.getDataRange().getValues();let hit=false;/*R14*/
  for(let i=1;i<rows.length;i++){if(String(rows[i][9]||'').trim()&&sameLesson_(rows[i][9],lesson)){sh.getRange(i+1,11,1,1).setValues([[String(topic==null?'':topic).replace(/[<>]/g,'').slice(0,200)]]);hit=true;}}/*R14*/
  return hit;/*R14*/
}/*R14*/
function lessonMeta_(){
  let conf={};try{conf=readConfig_(db_());}catch(e){conf={};}
  const lesson=cellText_(conf.TEN_BAI)||DEFAULT_LESSON,subject=cellText_(conf.MON_HOC)||'Tin học 10',topicFull=cellText_(conf.CHU_DE);
  let topicLes='';try{topicLes=topicOfLesson_(db_(),lesson);}catch(e){}/*R14*/
  const topic=topicLes||topicFull;/*R14*/
  const topLine=(subject+(topic?' · '+topic:'')).toLocaleUpperCase('vi');
  return {lesson,subject,topic:topic,topLine,fileTitle:fileSafeTitle_(lesson)};/*R14*/
}
/** Bài học của một phiếu: phiếu mặc định = bài 21; phiếu nạp = cột Bai_hoc; còn lại '' (hiện ở mọi bài học). */
function lessonOfForms_(ss){
  const out={};
  FORM_META.forEach(f=>{out[String(f[0]).trim()]=DEFAULT_LESSON;});
  const sh=ss.getSheetByName(QSHEET);
  if(sh&&sh.getLastRow()>1)sh.getDataRange().getValues().slice(1).forEach(r=>{const id=String(r[0]||'').trim(),l=String(r[9]==null?'':r[9]).trim();if(id&&l&&!(id in out&&FORM_META.some(f=>String(f[0]).trim()===id)))out[id]=l;});
  return out;
}
function filterFormsByLesson_(forms,conf,ss){
  const rawL=conf&&conf.TEN_BAI,cur=(typeof rawL==='string'&&rawL.trim())?rawL.trim():DEFAULT_LESSON,map=lessonOfForms_(ss);/*R15*/
  return forms.filter(f=>{const l=map[String(f.id||'').trim()]||DEFAULT_LESSON;return sameLesson_(l,cur);});/*R15*/// chỉ hiện đúng phiếu của bài đang chọn; phiếu không ghi bài thuộc bài mặc định
}
function dashboardLesson_(cfg,ss,forms,submissions,progress){
  const map=lessonOfForms_(ss),shown=filterFormsByLesson_(forms,cfg,ss),ids=new Set(shown.map(f=>String(f.id).trim()));
  const cur=cellText_(cfg.TEN_BAI)||DEFAULT_LESSON,lessons=[];
  const add=l=>{l=String(l||'').trim();if(l&&!lessons.some(x=>sameLesson_(x,l)))lessons.push(l);};
  add(cur);forms.forEach(f=>add(map[String(f.id||'').trim()]));
  const all=false;/*R15*/
  return {forms:shown,lessons,subject:cellText_(cfg.MON_HOC)||'Tin học 10',topic:topicOfLesson_(ss,cur)||cellText_(cfg.CHU_DE),/*R14*/
    submissions:all?submissions:submissions.filter(x=>ids.has(String(x.formId||'').trim())),
    progress:all?progress:progress.filter(x=>ids.has(String(x.formId||'').trim()))};
}
/*R10-END*/

/*R17-BEGIN*/
// Thang điểm & bảng điểm: TN / TL / Đúng-Sai (4 ý) của phiếu nạp từ tệp. Lưu vào DIEM_BAI_LAM và TONG_DIEM_HOC_SINH.
const SCORE_SHEET='DIEM_BAI_LAM',TOTAL_SHEET='TONG_DIEM_HOC_SINH';
const SCORE_HEADERS=['Ma_lan_nop','Thoi_gian_nop','Ma_hoc_sinh','Ho_ten','Lop','Nhom_doi_tuong','Ma_phieu','Ten_phieu','Bai_hoc','TN_so_cau_dung','TN_tong_cau','Diem_TN','TL_so_cau_dung','TL_tong_cau','Diem_TL','DS_so_y_dung','DS_so_cau','Diem_DS','Tong_diem_phieu','Diem_toi_da_phieu','Cau_mo_cho_GV_cham'];
const TOTAL_HEADERS=['Ma_hoc_sinh','Ho_ten','Lop','Nhom_doi_tuong','Bai_hoc','So_phieu','Diem_TN','Diem_TL','Diem_DS','Tong_diem_bai','Diem_toi_da','Cap_nhat_cuoi'];
const DEFAULT_SCALE={tn:0.25,tl:0.25,ds:[0,0.1,0.25,0.5,1]};
function round2_(x){return Math.round((Number(x)||0)*100+1e-9)/100;}
function numOr_(v,d){const n=Number(String(v==null?'':v).replace(',','.'));return (v!==''&&v!=null&&Number.isFinite(n)&&n>=0)?n:d;}
/** Thang điểm: mặc định theo yêu cầu; có thể đổi bằng các dòng DIEM_TN, DIEM_TL, DIEM_DS trong CAU_HINH (DIEM_DS: 5 số ứng với 0,1,2,3,4 ý đúng, cách nhau bằng ; hoặc |). */
function scaleOf_(cfg){
  const s={tn:numOr_(cfg&&cfg.DIEM_TN,DEFAULT_SCALE.tn),tl:numOr_(cfg&&cfg.DIEM_TL,DEFAULT_SCALE.tl),ds:DEFAULT_SCALE.ds.slice()};
  const raw=cfg&&cfg.DIEM_DS;
  if(raw!==undefined&&raw!==null&&raw!==''){const p=String(raw).split(/[;|\s]+/).filter(Boolean).map(x=>numOr_(x,NaN));if(p.length===5&&p.every(Number.isFinite))s.ds=p;}
  return s;
}
function normText_(s){return String(s==null?'':s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/đ/g,'d').replace(/[^a-z0-9]+/g,' ').trim();}
function tlMatch_(ans,key){const a=normText_(ans);if(!a)return false;return String(key||'').split('|').some(k=>{const n=normText_(k);return n&&n===a;});}
/** Chấm chi tiết một bài nộp của phiếu nạp. Trả về null nếu không phải phiếu nạp. */
function scoreDetail_(formId,answers,scale){
  const qs=dynQuestions_(formId);if(!qs)return null;
  const sc=scale||DEFAULT_SCALE,ans=answers||{},flat=dynFlat_(qs);
  const g={tn:{ok:0,n:0},tl:{ok:0,n:0},ds:{y:0,n:0,pts:0}};let open=0;
  const byGroup={};
  flat.forEach(it=>{
    if(it.type==='tn'){if(!it.key){open++;return;}g.tn.n++;if(ans[it.qid]===it.key)g.tn.ok++;}
    else if(it.type==='tl'){if(!it.key){open++;return;}g.tl.n++;if(tlMatch_(ans[it.qid],it.key))g.tl.ok++;}
    else if(it.type==='ds-item'){(byGroup[it.group]=byGroup[it.group]||[]).push(it);}
  });
  Object.keys(byGroup).forEach(k=>{const items=byGroup[k];if(items.length!==4||items.some(x=>!x.key)){open++;return;}
    const n=items.filter(x=>ans[x.qid]===x.key).length;g.ds.n++;g.ds.y+=n;g.ds.pts+=sc.ds[n];});
  const tn=round2_(g.tn.ok*sc.tn),tl=round2_(g.tl.ok*sc.tl),ds=round2_(g.ds.pts);
  const max=round2_(g.tn.n*sc.tn+g.tl.n*sc.tl+g.ds.n*sc.ds[4]);
  return {tn:{ok:g.tn.ok,n:g.tn.n,points:tn},tl:{ok:g.tl.ok,n:g.tl.n,points:tl},ds:{y:g.ds.y,n:g.ds.n,points:ds},open,total:round2_(tn+tl+ds),max};
}
function ensureScoreSheet_(ss,name,headers){
  let sh=ss.getSheetByName(name);
  if(!sh){sh=ss.insertSheet(name);}
  const cur=sh.getRange(1,1,1,headers.length).getValues()[0]||[];/*R17*/
  if(headers.some((h,i)=>String(cur[i]||'')!==h)){sh.getRange(1,1,1,headers.length).setValues([headers]);sh.getRange(1,1,1,headers.length).setFontWeight('bold');sh.setFrozenRows(1);}
  return sh;
}
function recordScores_(ss,cfg,id,now,payload,form){
  const d=scoreDetail_(payload.formId,payload.answers,scaleOf_(cfg));if(!d)return;
  const lesson=lessonOfForms_(ss)[String(payload.formId||'').trim()]||DEFAULT_LESSON;
  const sh=ensureScoreSheet_(ss,SCORE_SHEET,SCORE_HEADERS);
  sh.appendRow([id,now,payload.studentId||'',String(payload.name||'').trim(),payload.className,payload.group,form[0],form[1],lesson,d.tn.ok,d.tn.n,d.tn.points,d.tl.ok,d.tl.n,d.tl.points,d.ds.y,d.ds.n,d.ds.points,d.total,d.max,d.open]);
  rebuildTotals_(ss);
}
function studentKey_(id,name,cls){return (String(id||'').trim()||String(name||'').trim())+'|'+String(cls||'').trim();}
/** Tổng điểm mỗi học sinh theo bài học = cộng điểm lần nộp MỚI NHẤT của từng phiếu. */
function totalsFromRows_(rows){
  const latest={};
  rows.forEach(r=>{const k=studentKey_(r[2],r[3],r[4])+'||'+String(r[8]||'').trim()+'||'+String(r[6]||'').trim();latest[k]=r;});
  const per={};
  Object.keys(latest).forEach(k=>{const r=latest[k],pk=studentKey_(r[2],r[3],r[4])+'||'+String(r[8]||'').trim();
    const o=per[pk]=per[pk]||{id:r[2],name:r[3],cls:r[4],group:r[5],lesson:r[8],n:0,tn:0,tl:0,ds:0,max:0,last:r[1]};
    o.n++;o.tn+=Number(r[11])||0;o.tl+=Number(r[14])||0;o.ds+=Number(r[17])||0;o.max+=Number(r[19])||0;if(r[1]>o.last)o.last=r[1];});
  return Object.keys(per).map(k=>{const o=per[k];return [o.id,o.name,o.cls,o.group,o.lesson,o.n,round2_(o.tn),round2_(o.tl),round2_(o.ds),round2_(o.tn+o.tl+o.ds),round2_(o.max),o.last];});
}
function rebuildTotals_(ss){
  const src=ensureScoreSheet_(ss,SCORE_SHEET,SCORE_HEADERS),dst=ensureScoreSheet_(ss,TOTAL_SHEET,TOTAL_HEADERS);
  const rows=src.getLastRow()>1?src.getRange(2,1,src.getLastRow()-1,SCORE_HEADERS.length).getValues():[];
  const out=totalsFromRows_(rows);
  if(dst.getLastRow()>1)dst.getRange(2,1,dst.getLastRow()-1,TOTAL_HEADERS.length).clearContent();
  if(out.length)dst.getRange(2,1,out.length,TOTAL_HEADERS.length).setValues(out);
}
function scoresForDashboard_(ss,cfg){
  const cur=cellText_(cfg&&cfg.TEN_BAI)||DEFAULT_LESSON,sc=scaleOf_(cfg);
  const a=ss.getSheetByName(SCORE_SHEET),b=ss.getSheetByName(TOTAL_SHEET);
  const sub=(a&&a.getLastRow()>1?a.getRange(2,1,a.getLastRow()-1,SCORE_HEADERS.length).getValues():[]).filter(r=>sameLesson_(r[8],cur));
  const tot=(b&&b.getLastRow()>1?b.getRange(2,1,b.getLastRow()-1,TOTAL_HEADERS.length).getValues():[]).filter(r=>sameLesson_(r[4],cur));
  const fmt=v=>v instanceof Date?Utilities.formatDate(v,Session.getScriptTimeZone(),"yyyy-MM-dd'T'HH:mm:ss"):v;
  return {scale:sc,headers:{sub:SCORE_HEADERS,tot:TOTAL_HEADERS},sub:sub.map(r=>r.map(fmt)),tot:tot.map(r=>r.map(fmt))};
}
/*R17-END*/

/*R19-BEGIN*/
// Học sinh chọn mã học sinh từ danh sách lớp; giáo viên thêm / xóa học sinh, xóa cả lớp.
function getStudentCodesByClass(className){
  const cls=String(className||'').trim();
  if(!cls)throw new Error('Vui lòng chọn lớp trước.');
  const sh=db_().getSheetByName(SHEETS.students);
  if(!sh||sh.getLastRow()<=1)throw new Error('Giáo viên chưa nạp danh sách học sinh.');
  const list=sh.getDataRange().getValues().slice(1)
    .filter(r=>String(r[2]||'').trim()===cls&&String(r[0]||'').trim()&&String(r[1]||'').trim())
    .map(r=>({id:String(r[0]).trim(),name:String(r[1]).trim()}));
  return toClientSafe_(list);
}
/** Chuẩn hóa họ tên: mỗi từ viết hoa chữ cái đầu, còn lại viết thường (hỗ trợ tiếng Việt). */
function properName_(s){
  return String(s==null?'':s).replace(/\s+/g,' ').trim().split(' ').filter(Boolean)
    .map(w=>{const lo=w.toLocaleLowerCase('vi');return lo.charAt(0).toLocaleUpperCase('vi')+lo.slice(1);}).join(' ');
}
function addOneStudent(token,p){
  assertTeacher_(token);p=p||{};
  const id=String(p.id||'').trim().replace(/[<>]/g,''),name=properName_(String(p.name||'').replace(/[<>]/g,'')),cls=String(p.className||'').trim(),group=String(p.group||'').trim(),note=String(p.note||'').replace(/[<>]/g,'').trim().slice(0,300);
  if(!id||!name||!cls||!group)throw new Error('Cần nhập đủ Mã học sinh, Họ tên, Lớp và Đối tượng.');
  if(id.length>40||name.length>80)throw new Error('Mã học sinh hoặc họ tên quá dài.');
  if(!['Thông thường','Hòa nhập'].includes(group))throw new Error('Đối tượng phải là “Thông thường” hoặc “Hòa nhập”.');
  const ss=db_(),allowed=(readConfig_(ss).CAC_LOP||'').split(',').map(x=>x.trim()).filter(Boolean);
  if(allowed.length&&!allowed.includes(cls))throw new Error('Lớp '+cls+' không có trong danh sách lớp. Hãy thêm lớp ở mục Cài đặt lớp trước.');
  const sh=ss.getSheetByName(SHEETS.students);if(!sh)throw new Error('Không tìm thấy trang tính DANH_SACH_HOC_SINH.');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,5).getValues():[];
    if(rows.some(r=>String(r[0]||'').trim()===id))throw new Error('Mã học sinh '+id+' đã tồn tại. Nếu muốn sửa thông tin, hãy nạp CSV (gộp theo mã) hoặc xóa học sinh cũ trước.');
    sh.appendRow([id,name,cls,group,note]);
    log_('INFO','ROSTER','Thêm 1 học sinh: '+id+' – '+name+' – '+cls);
    return {ok:true,id,name,className:cls,group,total:rows.length+1};
  }finally{lock.releaseLock();}
}
function deleteStudentRows_(sh,predicate){
  const n=sh.getLastRow()>1?sh.getLastRow()-1:0,rows=n?sh.getRange(2,1,n,5).getValues():[];
  const hit=[];rows.forEach((r,i)=>{if(predicate(r))hit.push(i+2);});
  for(let k=hit.length-1;k>=0;k--)sh.deleteRow(hit[k]);
  return {count:hit.length,names:hit.map(rn=>String(rows[rn-2][1]||''))};
}
function deleteOneStudent(token,studentId){
  assertTeacher_(token);const id=String(studentId||'').trim();
  if(!id)throw new Error('Cần nhập Mã học sinh.');
  const sh=db_().getSheetByName(SHEETS.students);if(!sh)throw new Error('Không tìm thấy trang tính DANH_SACH_HOC_SINH.');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const r=deleteStudentRows_(sh,x=>String(x[0]||'').trim()===id);
    if(!r.count)throw new Error('Không tìm thấy học sinh có mã '+id+'.');
    log_('INFO','ROSTER','Xóa học sinh mã '+id+' ('+r.names.join(', ')+')');
    return {ok:true,deleted:r.count,names:r.names};
  }finally{lock.releaseLock();}
}
function deleteClassStudents(token,className){
  assertTeacher_(token);const cls=String(className||'').trim();
  if(!cls)throw new Error('Cần nhập Mã lớp.');
  const sh=db_().getSheetByName(SHEETS.students);if(!sh)throw new Error('Không tìm thấy trang tính DANH_SACH_HOC_SINH.');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const r=deleteStudentRows_(sh,x=>String(x[2]||'').trim()===cls);
    if(!r.count)throw new Error('Lớp '+cls+' không có học sinh nào trong danh sách.');
    log_('INFO','ROSTER','Xóa cả lớp '+cls+': '+r.count+' học sinh');
    return {ok:true,deleted:r.count,className:cls};
  }finally{lock.releaseLock();}
}
/*R19-END*/

/*R20-BEGIN*/
// ===== R20: chữ bắt đầu bằng = + - @ không bị Google Sheets tính thành công thức; sửa/xóa phiếu =====
const ZW_='\u200B';
function safeCell_(v){const t=String(v==null?'':v);return /^[=+\-@]/.test(t)?ZW_+t:t;}
function unsafeCell_(v){return String(v==null?'':v).replace(/^\u200B/,'');}
function formulaErrorCell_(v){return /^#(ERROR!|NAME\?|REF!|VALUE!|N\/A|DIV\/0!|NUM!|NULL!)$/i.test(String(v==null?'':v).trim());}
function formStatsRows_(ss,id){
  const sh=ss.getSheetByName(QSHEET);if(!sh||sh.getLastRow()<2)return [];
  return sh.getRange(2,1,sh.getLastRow()-1,QHEADERS.length).getValues().map((r,i)=>({r,row:i+2})).filter(x=>String(x.r[0]||'').trim()===id);
}
function hasSubmissions_(ss,id){
  const sh=ss.getSheetByName(SHEETS.submissions);if(!sh||sh.getLastRow()<2)return false;
  return sh.getDataRange().getValues().slice(1).some(r=>String(r[6]||'').trim()===id);
}
function catalogRowOf_(ss,id){
  const sh=ss.getSheetByName(SHEETS.forms);if(!sh)return {sh:null,row:0};
  const v=sh.getDataRange().getValues();
  for(let i=1;i<v.length;i++){if(String(v[i][0]||'').normalize('NFKC').trim()===id)return {sh,row:i+1,head:v[0],vals:v[i]};}
  return {sh,row:0};
}
/** Lấy nội dung phiếu nạp từ tệp để giáo viên sửa. */
function getWorksheetForEdit(token,formId){
  assertTeacher_(token);const ss=db_(),id=String(formId||'').trim();
  if(wsBuiltin_(id))throw new Error('Phiếu mặc định của bài học không sửa được ở đây.');
  const qs=dynFormsFromSheet_(ss)[id];if(!qs||!qs.length)throw new Error('Không tìm thấy phiếu '+id+' trong CAU_HOI_PHIEU.');
  const meta=formStatsRows_(ss,id)[0].r,cat=catalogRowOf_(ss,id);
  const hm=cat.row?headerIndexMap_(cat.head):{};
  const val=(names)=>{const i=findHeaderIndex_(hm,names);return i>=0&&cat.row?String(cat.vals[i]==null?'':cat.vals[i]):'';};
  return toClientSafe_({id,title:val(['Ten_phieu','Tên phiếu']),activity:val(['Hoat_dong','Hoạt động']),minutes:val(['Thoi_gian_phut','Thời gian']),lesson:String(meta[9]||''),topic:String(meta[10]||''),locked:hasSubmissions_(ss,id),
    qs:qs.map(q=>({type:q.type,text:q.text,opts:q.opts,key:q.type==='DS'?q.key.map(k=>k==='Đúng'?'Đ':(k==='Sai'?'S':'')).join(','):q.key}))});
}
function validateEditedQs_(qs){
  if(!Array.isArray(qs)||!qs.length)throw new Error('Phiếu phải có ít nhất một câu hỏi.');
  if(qs.length>WS_MAX_Q)throw new Error('Phiếu có quá nhiều câu (tối đa '+WS_MAX_Q+').');
  return qs.map((q,i)=>{
    const n='Câu '+(i+1),type=wsType_(q.type);if(!type)throw new Error(n+': loại câu hỏi không hợp lệ.');
    const clean=x=>String(x==null?'':x).trim();
    const text=clean(q.text);if(!text)throw new Error(n+': nội dung câu hỏi trống.');
    const opts=(q.opts||['','','','']).slice(0,4).map(clean);while(opts.length<4)opts.push('');
    const keyRaw=clean(q.key);
    if([text,keyRaw].concat(opts).some(x=>x.length>WS_MAX_LEN))throw new Error(n+': có ô dài quá '+WS_MAX_LEN+' ký tự.');
    [text].concat(opts).forEach(x=>{if(formulaErrorCell_(x))throw new Error(n+': ô đang là lỗi công thức "'+x+'". Hãy nhập lại chữ công thức.');});
    if(type==='TL')return {type,text,opts:['','','',''],key:keyRaw};
    if(opts.some(o=>!o))throw new Error(n+': cần đủ 4 lựa chọn/ý A, B, C, D.');
    if(type==='TN'){let key='';if(keyRaw){const k=keyRaw.normalize('NFKC').toUpperCase().replace(/[^A-D]/g,'');if(k.length!==1)throw new Error(n+': đáp án trắc nghiệm phải là một chữ A, B, C hoặc D.');key=k;}return {type,text,opts,key};}
    let key='';if(keyRaw){const tk=wsSplitKey_(keyRaw);if(tk.length!==4)throw new Error(n+': đáp án đúng/sai cần đúng 4 giá trị (ví dụ Đ,S,Đ,S).');const cv=tk.map(wsTf_);if(cv.some(x=>x===null))throw new Error(n+': đáp án đúng/sai chỉ nhận Đ hoặc S.');key=cv.join('|');}
    return {type,text,opts,key};
  });
}
/** Lưu phiếu đã sửa (thay toàn bộ câu hỏi của phiếu). Không cho sửa khi đã có học sinh nộp. */
function saveWorksheetEdit(token,formId,payload){
  assertTeacher_(token);const ss=db_(),id=String(formId||'').trim();
  if(wsBuiltin_(id))throw new Error('Phiếu mặc định của bài học không sửa được ở đây.');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    if(!dynFormsFromSheet_(ss)[id])throw new Error('Không tìm thấy phiếu '+id+'.');
    if(hasSubmissions_(ss,id))throw new Error('Phiếu đã có học sinh nộp bài; không được thay câu hỏi.');
    const title=String((payload&&payload.title)||'').replace(/[<>]/g,'').trim();if(!title)throw new Error('Tên phiếu không được trống.');
    const qs=validateEditedQs_(payload&&payload.qs);
    const qsh=ensureQSheet_(ss),old=formStatsRows_(ss,id),meta=old[0].r;
    const keep=qsh.getRange(2,1,qsh.getLastRow()-1,QHEADERS.length).getValues().filter(r=>String(r[0]||'').trim()!==id);
    const fresh=qs.map((q,i)=>[id,i+1,q.type,q.text,q.opts[0],q.opts[1],q.opts[2],q.opts[3],q.key,meta[9]||'',meta[10]||'']);
    const all=keep.concat(fresh);
    qsh.clearContents();qsh.getRange(1,1,1,QHEADERS.length).setValues([QHEADERS]).setFontWeight('bold');
    const rg=qsh.getRange(2,1,all.length,QHEADERS.length);rg.setNumberFormat('@');rg.setValues(all.map(r=>r.map(v=>typeof v==='number'?v:safeCell_(v))));
    const cat=catalogRowOf_(ss,id);
    if(cat.row){
      const hm=headerIndexMap_(cat.head),set=(names,v)=>{const i=findHeaderIndex_(hm,names);if(i>=0)cat.sh.getRange(cat.row,i+1).setValue(v);};
      set(['Ten_phieu','Tên phiếu'],title);
      {const m=Number(String((payload&&payload.minutes)||'').replace(',','.'));set(['Thoi_gian_phut','Thời gian'],Number.isFinite(m)&&m>0&&m<=240?Math.round(m):'');}
      const act=String((payload&&payload.activity)||'').replace(/[<>]/g,'').trim();if(act)set(['Hoat_dong','Hoạt động'],act);
      const c={TL:0,TN:0,DS:0};qs.forEach(q=>c[q.type]++);
      set(['Muc_tieu','Mục tiêu'],'Phiếu nạp từ tệp CSV: '+c.TL+' tự luận, '+c.TN+' trắc nghiệm, '+c.DS+' đúng/sai');
    }
    log_('INFO','EDIT_WORKSHEET','Sửa phiếu '+id+' ('+qs.length+' câu)');
    return {ok:true,id,count:qs.length};
  }finally{lock.releaseLock();}
}
/** Xóa phiếu nạp từ tệp: xóa câu hỏi và dòng trong DANH_MUC_PHIEU. Bài đã nộp được giữ nguyên nên cần force=true nếu đã có bài nộp. */
function deleteWorksheet(token,formId,force){
  assertTeacher_(token);const ss=db_(),id=String(formId||'').trim();
  if(wsBuiltin_(id))throw new Error('Phiếu mặc định của bài học không xóa được.');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const rows=formStatsRows_(ss,id);
    const cat=catalogRowOf_(ss,id);
    if(!rows.length&&!cat.row)throw new Error('Không tìm thấy phiếu '+id+'.');
    if(hasSubmissions_(ss,id)&&!force)throw new Error('Phiếu đã có học sinh nộp bài. Xóa phiếu không xóa bài đã nộp, nhưng cần xác nhận lại.');
    const qsh=ss.getSheetByName(QSHEET);
    rows.map(x=>x.row).sort((a,b)=>b-a).forEach(r=>qsh.deleteRow(r));
    if(cat.row)cat.sh.deleteRow(cat.row);
    log_('INFO','DELETE_WORKSHEET','Xóa phiếu '+id+' ('+rows.length+' câu)');
    return {ok:true,id,removed:rows.length};
  }finally{lock.releaseLock();}
}
/*R20-END*/

/*R22-BEGIN*/
// ===== R22: báo cáo chi tiết trả về cho học sinh ngay sau khi nộp =====
function answerKeyOf_(formId,answers){
  const keys={
    P01:{a:'điều kiện',b:'đúng',c:'sai',d:'khối lệnh',cond:'k < 100',change:'Tăng thêm 7',stop:'Khi k ≥ 100'},
    P02:{s1:'100',s2:'100',reason:'Vì điều kiện S < 100 trở thành sai'},
    P03:{cause:'Quên cập nhật biến làm điều kiện luôn đúng',check:'Đọc, kiểm tra logic và chạy thử',privacy:'Không chia sẻ thông tin cá nhân'},
    P04:{seq:'Thực hiện lần lượt từ trên xuống',looptype:'Thực hiện lại nhiều lần (for, while)',structures:'if',break:'Dừng ngay vòng lặp chứa nó',result:'1 2 3 4 Gặp số 5, dừng!',order:'Có'},
    P05:{small:'Số nhỏ hơn, hãy đoán lại!',large:'Số lớn hơn, hãy đoán lại!',equal:'Chúc mừng! Đoán đúng',loop:'Chưa đoán đúng số bí mật',count:'Đếm số lần đoán',breakwhy:'Lặp cho đến khi đoán đúng rồi chủ động thoát'},
    HN01:{word:'LẶP LẠI',false:'DỪNG',syntax:'điều kiện',true:'Thực hiện khối lệnh',check:'Trước khi thực hiện khối lệnh'},
    HN02:{sum1:'100',sum2:'100'},HN03:{seq:'1, 2, 3, 4',break:'Dừng ngay vòng lặp'},
    HN04:{g3:'Số nhỏ hơn',g9:'Số lớn hơn',g7:'Chúc mừng'}
  };
  const answerKey=keys[formId]||{};
  if(formId==='P06'){answerKey.monthly='(lãi suất năm / 100) / 12';answerKey.condition='tong_tien < tien_muc';const principal=Number(answers.principal),rate=Number(answers.rate),goal=Number(answers.target);if(Number.isFinite(principal)&&Number.isFinite(rate)&&Number.isFinite(goal)){if(principal>=goal)answerKey.months='0';else if(rate>0){let total=principal,n=0;while(total<goal&&n<12000){total+=total*((rate/100)/12);n++;}if(n<12000)answerKey.months=String(n);}}}
  return answerKey;
}
function studentReport_(ss,cfg,payload){
  const formId=payload.formId,ans=payload.answers||{},hn=payload.group==='Hòa nhập';
  const show=String(cfg.HS_XEM_DAP_AN==null||cfg.HS_XEM_DAP_AN===''?'TRUE':cfg.HS_XEM_DAP_AN).toUpperCase()!=='FALSE';
  const results={};let groups=null,total=null,max=null,percent=null,open=0;
  const qs=dynQuestions_(formId);
  if(qs){
    dynFlat_(qs).forEach(it=>{if(!it.key)return;const v=ans[it.qid];if(v===undefined||v===null||v==='')return;
      const ok=it.type==='tl'?tlMatch_(v,it.key):v===it.key;results[it.qid]={st:ok?'ok':'bad',exp:show?it.key:null};});
    const d=scoreDetail_(formId,ans,scaleOf_(cfg));
    if(d&&!hn){groups={tn:d.tn.points,tl:d.tl.points,ds:d.ds.points,dsY:d.ds.y};total=d.total;max=d.max;percent=max>0?Math.round(total/max*100):0;open=d.open;}
  }else{
    const key=answerKeyOf_(formId,ans);
    Object.keys(key).forEach(k=>{const v=ans[k];if(v===undefined||v===null||v==='')return;results[k]={st:String(v)===key[k]?'ok':'bad',exp:show?key[k]:null};});
    if(!hn){const p=calculateScore_(formId,ans);percent=(p===''||p===undefined)?null:Number(p);}
  }
  return {results,groups,total,max,percent,hn,open,showAnswers:show};
}
/*R22-END*/
