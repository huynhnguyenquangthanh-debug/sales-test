#!/usr/bin/env python3
import pathlib, re, json, datetime, shutil
SRC=pathlib.Path.home()/'workspace/build-apk-local/src/app/src/main/assets/www/index.html'
OUT=pathlib.Path(__file__).parent
s=SRC.read_text(encoding='utf-8')

# --- TEST patches on a copy; Android source untouched ---
s=s.replace('<title>SALES</title>','<title>SALES TEST</title>')
s=s.replace('<meta name="mobile-web-app-capable" content="yes">',
 '<meta name="mobile-web-app-capable" content="yes"><meta name="apple-mobile-web-app-capable" content="yes"><meta name="apple-mobile-web-app-status-bar-style" content="black-translucent"><meta name="apple-mobile-web-app-title" content="SALES TEST"><link rel="manifest" href="manifest.webmanifest">')
# remove user-specific CK lock seed
s=re.sub(r"const CK_LOCK_SEED=\[[^\]]*\];","const CK_LOCK_SEED=[];",s)
# promos parser for blank form (section 1) + fix undefined promos in impWb
s=s.replace("  const th=pz.findIndex(r=>r[0]==='Mức sàn')", "  (()=>{const hi3=pz.findIndex(r=>String(r[1]||'').trim()==='SẢN PHẨM');if(hi3<0)return;for(let i=hi3+1;i<hi3+20;i++){const r=pz[i]||[],p=String(r[1]||'').trim();if(!prods.includes(p))continue;for(let m=1;m<=12;m++){prices[m]=prices[m]||{};if(+r[2])prices[m][p]=+r[2]}}})();\n  const th=pz.findIndex(r=>r[0]==='Mức sàn')",1)
s=re.sub(r"const CKQ3_2026=\[.*?\];","const CKQ3_2026=[];",s,flags=re.S)
s=s.replace('HUỲNH NGUYỄN QUANG THÀNH','NGƯỜI TEST')
s=s.replace('VD: MINH CHÂU 100','VD: NHÀ THUỐC MẪU 100')
s=s.replace('LÊ HOÀNG','NGƯỜI TEST')
s=re.sub(r"const raceSeed=\(\)=>\[.*?\];","const raceSeed=()=>[];",s,flags=re.S)
s=s.replace('bottom:92px','bottom:calc(132px + env(safe-area-inset-bottom))')
# block cloud sync + B2 + apk update in TEST: neutralize entry points if present
for fn in ['sbSync','sbPush','sbPull','histFetch','sbLogin','sbRestoreCloud','histDaily','histRestore','sbFetch','b2Run','chkServer','sbMarkDirty']:
    s=re.sub(r'((?:async )?function '+fn+r'\([^)]*\)\{)',r'\1return;',s,count=1)
# settings: add form download + bug admin hint into excel card
s=s.replace("Chọn từ máy hoặc Google Drive</small></span></label>`)+'<div class=\"set-grp\">Đồng bộ &amp; sao lưu</div>'",
 "Chọn từ máy hoặc Google Drive</small></span></label><a href=\"form-trong.xlsx?v=3\" target=\"_blank\" rel=\"noopener\" download=\"FORM-TRONG-SALES-TEST.xlsx\" style=\"display:block;text-align:center;margin-top:10px;padding:13px;border-radius:12px;background:#ea580c;color:#fff;font-weight:900;text-decoration:none\">Tải form trống (.xlsx)</a><small style=\"margin-top:8px\">Form trống không có dữ liệu mẫu của chủ app. iPhone: mở file rồi Chia sẻ → Excel hoặc Lưu vào Tệp, nhập nhà thuốc/đơn của bạn rồi nạp lại file đó.</small>`)+'<div class=\"set-grp\">Đồng bộ &amp; sao lưu</div>'",1)

test_js=r'''
<script>
/* SALES TEST iOS/PWA: sample-only, no login, no real cloud/B2 */
(function(){
 const K='dh-test-nhathuoc-v1';
 const prods=['P10','P20','P40','NAT2','SIP 3M','GEL','LINIMEN','BBF-C','BBF-B','BBF-SC','FSA3','FSA5','JIKABARI','JETSPRAY'];
 const ex=[328650,267750,258300,544950,225435,39375,27825,110250,50925,50400,27300,43785,138600,189500];
 const vat=[339000,276000,266500,562500,232500,40500,28900,115000,52500,52000,28350,45465,145000,195500];
 const prices={};for(let m=1;m<=12;m++){prices[m]={};prods.forEach((p,i)=>prices[m][p]=ex[i])}
 const pharm=Array.from({length:12},(_,i)=>({n:'NHÀ THUỐC MẪU '+(i+1),a:(10+i)+' Đường Mẫu, Phường Mẫu',s:String(10+i),d:'Đường Mẫu',w:'Phường Mẫu',id:'M'+String(i+1).padStart(3,'0'),pm:String(90000+i),hc:'HC9'+String(100+i),qc:['S','A','B','C'][i%4],ck:['8%','7%','6%','5%'][i%4],gpp:'2024-01-01',gppExp:'',ad:{},src:'xl'}));
 const today=new Date(),iso=d=>d.toISOString().slice(0,10);
 const orders=pharm.slice(0,8).map((p,i)=>{const d=new Date(today);d.setDate(d.getDate()-i*3);return{id:'mau-'+(i+1),src:'xl',date:iso(d),name:p.n,q:{P10:2+i,P20:3,GEL:1},ck:'',note:i===0?'Đơn mẫu':''}});
 const seed={pharm,prods,prices,fp:vat,orders,promos:[{name:'MẪU: MUA 3 P10 TẶNG 2 GEL',from:iso(new Date(today.getFullYear(),0,1)),to:iso(new Date(today.getFullYear(),11,31)),prods:['P10'],mins:[3],kind:'Tặng GEL',gift:'GEL ×2',note:'Chương trình mẫu'}],promoDel:[],target:0,tiers:[{n:'Sàn',r:.035,th:0,qc:'D'},{n:'5%',r:.05,th:5e6,qc:'C'},{n:'6%',r:.06,th:1e7,qc:'B'},{n:'7%',r:.07,th:2e7,qc:'A'},{n:'8%',r:.08,th:4e7,qc:'S'}],mt:Array(12).fill(0),mtY:today.getFullYear(),targets:{},targetY:{},targetYKeep:{},yc:[],ycdl:{},ycShot:{},cktm:{},ctv:{},plan:[],ppt:null,ckTick:{},ckLock:{},kmLog:{name:'',group:'',cur:null,periods:[]}};
 try{if(!localStorage.getItem(K))localStorage.setItem(K,JSON.stringify(seed));
     ['dh-test-sb-auth','dh-test-sb-meta','dh-test-b2-key'].forEach(k=>localStorage.removeItem(k));}catch(e){}
 window.__TEST_SEED__=seed;
 const dl=(name,blob)=>{const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},800)};
 window.AndroidBridge={
  isSystemDark:()=>matchMedia('(prefers-color-scheme:dark)').matches,
  getAppVersion:()=>'TEST v3.69',
  setTheme:()=>{},ensureNoMedia:()=>{},consumePhotoTicks:()=>'[]',
  openUrl:u=>window.open(u,'_blank'),
  shareText:t=>{if(navigator.share)navigator.share({text:t}).catch(()=>{});else if(navigator.clipboard)navigator.clipboard.writeText(t)},
  saveBase64File:(name,b64,mime)=>{try{const bin=atob(b64),arr=new Uint8Array(bin.length);for(let i=0;i<bin.length;i++)arr[i]=bin.charCodeAt(i);dl(name,new Blob([arr],{type:mime||'application/octet-stream'}));return true}catch(e){return false}},
  saveBackupFile:(name,text)=>{dl(name,new Blob([text],{type:'application/json'}));return true},
  listBackupFiles:()=>'[]',readBackupFile:()=>'',
  b2LocalCount:()=>'{"count":0}',b2Sync:()=>{},cleanupStats:()=>'{}',cleanupRun:()=>{},
  ycCheckImages:()=>'{}',ycZipPick:()=>{},ycZipPickUpgrade:()=>{},ycZipCancel:()=>{},ycImgDelete:()=>{},ycEditExternal:()=>{},
  pptState:()=>'null',pptPick:()=>{},pptExcelPick:()=>{},pptExport:()=>{},pptShare:()=>{},pptOpen:()=>{},pptReplace:()=>{},pptReplaceFrom:()=>{},pptNewImage:()=>{},pptAddHouse:()=>{},pptAutoSwap:()=>{},pptAutoUndo:()=>{},pptSyncHouse:()=>{},pptRefresh:()=>{},pptB2:()=>{},pptExcelName:()=>'',
  ocrImage:()=>{},downloadApkUrl:()=>{},getDownloadedApk:()=>'',installDownloadedApk:()=>{},
  pinHomeWidget:()=>false,pinDailyReportWidget:()=>false,pinDiscountPhotoWidget:()=>false,pinPhotoCheckWidget:()=>false,
  updateWidgetSummary:()=>{},updateDailyReportWidget:()=>{},updateDiscountPhotoWidget:()=>{},updatePhotoCheckWidget:()=>{}
 };
 if('serviceWorker' in navigator)addEventListener('load',()=>navigator.serviceWorker.register('sw.js').catch(()=>{}));
})();
</script>
'''
bug_js=r'''
<script>
/* Bug report: tester no login; owner reads in admin.html via Supabase login */
(function(){
 const SB='https://gkchzzyaigmdwcawsbsu.supabase.co';
 const KEY='sb_publishable_UgsMeZkau7OHk2T-SdzgqQ_KQA_URPL';
 const css=document.createElement('style');css.textContent=`
 [data-acc="sb"],[data-acc="hist"],[data-acc="b2"]{display:none!important} #bugfab{position:fixed;right:14px;bottom:92px;z-index:9998;background:#ea580c;color:#fff;border:0;border-radius:999px;padding:12px 16px;font-weight:900;box-shadow:0 8px 24px rgba(0,0,0,.35)}
 #bugov{position:fixed;inset:0;z-index:9999;background:rgba(0,0,0,.65);display:none;align-items:flex-end;justify-content:center}
 #bugbox{background:#17171a;color:#fff;width:min(560px,100%);max-height:92vh;overflow:auto;border-radius:20px 20px 0 0;padding:18px;box-sizing:border-box;font-family:system-ui}
 #bugbox input,#bugbox textarea{width:100%;box-sizing:border-box;margin:6px 0 12px;padding:13px;border-radius:12px;border:1px solid #333;background:#0a0a0b;color:#fff;font-size:16px}
 #bugbox button{padding:13px;border-radius:12px;border:0;font-weight:900}
 #bugsend{background:#ea580c;color:#fff;flex:1}#bugclose{background:#26262b;color:#fff}
 #bugprev{max-width:100%;border-radius:12px;display:none;margin-bottom:12px}
 .testtag{display:block;width:fit-content;max-width:100%;margin:0 0 6px auto;background:#000;color:#fb923c;border:1px solid #ea580c;border-radius:999px;padding:2px 8px;font:800 10px/1.3 system-ui;white-space:nowrap;cursor:pointer;min-height:0;box-shadow:none}`;
 document.head.appendChild(css);
 const tag=document.createElement('button');tag.type='button';tag.className='testtag';tag.textContent='TEST';tag.title='Thông tin bản test';tag.setAttribute('aria-expanded','false');tag.onclick=()=>{const open=tag.getAttribute('aria-expanded')==='true';tag.textContent=open?'TEST':'SALES TEST · dữ liệu mẫu';tag.setAttribute('aria-expanded',String(!open))};
 const fab=document.createElement('button');fab.id='bugfab';fab.textContent='Báo lỗi';
 const ov=document.createElement('div');ov.id='bugov';
 ov.innerHTML=`<div id="bugbox"><h2 style="margin:0 0 4px">Báo lỗi</h2><div style="color:#aaa;margin-bottom:12px">Gửi kèm ảnh chụp màn hình để chủ app kiểm tra.</div>
 <label>Tên người test</label><input id="bugname" autocomplete="name" placeholder="Ví dụ: Anh Tuấn">
 <label>Lỗi gặp ở đâu, thao tác thế nào?</label><textarea id="bugdesc" rows="4" placeholder="Ví dụ: Lên đơn, bấm Lưu thì..."></textarea>
 <label>Ảnh chụp màn hình</label><input id="bugimg" type="file" accept="image/*"><img id="bugprev" alt="Ảnh xem trước">
 <div id="bugmsg" style="color:#fb923c;min-height:22px;margin-bottom:8px"></div>
 <div style="display:flex;gap:10px"><button id="bugclose">Đóng</button><button id="bugsend">Gửi báo lỗi</button></div></div>`;
 document.body.prepend(tag);document.body.append(fab,ov);
 const $=id=>document.getElementById(id);
 try{$('bugname').value=localStorage.getItem('sales-test-name')||''}catch(e){}
 fab.onclick=()=>{ov.style.display='flex'};
 $('bugclose').onclick=()=>{ov.style.display='none'};
 ov.addEventListener('click',e=>{if(e.target===ov)ov.style.display='none'});
 $('bugimg').onchange=()=>{const f=$('bugimg').files[0];if(f){$('bugprev').src=URL.createObjectURL(f);$('bugprev').style.display='block'}};
 $('bugsend').onclick=async()=>{
  const name=$('bugname').value.trim(),desc=$('bugdesc').value.trim(),file=$('bugimg').files[0],msg=$('bugmsg');
  if(!name)return msg.textContent='Nhập tên người test.';
  if(!desc)return msg.textContent='Ghi nội dung lỗi.';
  if(file&&file.size>8*1024*1024)return msg.textContent='Ảnh quá 8MB, chọn ảnh nhỏ hơn.';
  try{localStorage.setItem('sales-test-name',name)}catch(e){}
  $('bugsend').disabled=true;msg.textContent='Đang gửi…';
  try{
   let image_path=null;
   if(file){
    const ext=(file.name.split('.').pop()||'jpg').toLowerCase().replace(/[^a-z0-9]/g,'')||'jpg';
    image_path=Date.now()+'-'+Math.random().toString(36).slice(2,9)+'.'+ext;
    const up=await fetch(SB+'/storage/v1/object/bug-reports/'+image_path,{method:'POST',headers:{apikey:KEY,Authorization:'Bearer '+KEY,'Content-Type':file.type||'image/jpeg'},body:file});
    if(!up.ok)throw new Error('upload ảnh HTTP '+up.status);
   }
   const screen=(document.querySelector('h2')?.textContent||document.title||'').trim();
   const r=await fetch(SB+'/rest/v1/bug_reports',{method:'POST',headers:{apikey:KEY,Authorization:'Bearer '+KEY,'Content-Type':'application/json',Prefer:'return=minimal'},
    body:JSON.stringify({tester:name,description:desc,screen,app_version:'SALES TEST v3.69',device:navigator.userAgent,image_path})});
   if(!r.ok)throw new Error('gửi lỗi HTTP '+r.status);
   msg.textContent='Đã gửi báo lỗi. Cảm ơn bạn!';
   $('bugdesc').value='';$('bugimg').value='';$('bugprev').style.display='none';
   setTimeout(()=>ov.style.display='none',900);
  }catch(e){msg.textContent='Chưa gửi được ('+e.message+'). Kiểm tra mạng rồi gửi lại; nội dung vẫn giữ.'}
  finally{$('bugsend').disabled=false}
 };
})();
</script>
'''
s=s.replace('</head>',test_js+'</head>',1)
s=s.replace('</body>',bug_js+'</body>',1)
# namespace storage so TEST never shares laptop real data on same Pages origin
s=s.replace('dh-','dh-test-').replace('dh-test-test-','dh-test-')
s=s.replace('don-nha-thuoc-img','don-nha-thuoc-test-img')
assert 'HUỲNH NGUYỄN QUANG THÀNH' not in s
assert 'const CKQ3_2026=[];' in s and 'const CK_LOCK_SEED=[];' in s
assert "dh-test-nhathuoc-v1" in s
for d in ['ctv','cktm','fonts','js','css']:
    src=SRC.parent/d
    if src.exists():shutil.copytree(src,OUT/d,dirs_exist_ok=True)
(OUT/'index.html').write_text(s,encoding='utf-8')
print('index',len(s))
