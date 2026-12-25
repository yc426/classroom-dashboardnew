<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>班级动态桌面</title>
  <!-- Excel 读取组件；CSV 仍可在没有网络时使用 -->
  <script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>
  <!-- Firebase 云同步组件 -->
  <script src="https://www.gstatic.com/firebasejs/10.12.2/firebase-app-compat.js"></script>
  <script src="https://www.gstatic.com/firebasejs/10.12.2/firebase-auth-compat.js"></script>
  <script src="https://www.gstatic.com/firebasejs/10.12.2/firebase-database-compat.js"></script>
  <style>
    :root{
      --green:#2fa879;--green-dark:#167653;--mint:#eaf8f1;--blue:#3978e8;--blue-soft:#edf4ff;
      --orange:#eea42a;--orange-soft:#fff6df;--red:#e35a5a;--red-soft:#fff0f0;--purple:#8067cf;
      --ink:#25333c;--muted:#71808a;--line:#e5ecea;--paper:#fff;--bg:#eef4f2;
      --shadow:0 18px 45px rgba(39,88,73,.12);--radius:22px;
    }
    *{box-sizing:border-box}
    html,body{margin:0;min-height:100%;font-family:"Microsoft YaHei","PingFang SC",Arial,sans-serif;color:var(--ink);background:linear-gradient(135deg,#edf6f1 0%,#edf3ff 100%)}
    button,input,select,textarea{font:inherit}
    button{cursor:pointer;border:0}
    .hidden{display:none!important}
    .app-shell{min-height:100vh;padding:22px}
    .display-page{max-width:1560px;margin:0 auto;background:rgba(255,255,255,.84);border:1px solid rgba(255,255,255,.9);border-radius:28px;box-shadow:var(--shadow);overflow:hidden}
    .display-header{display:flex;align-items:center;justify-content:space-between;gap:22px;padding:22px 28px 18px;border-bottom:1px solid var(--line);background:rgba(255,255,255,.92)}
    .brand{display:flex;align-items:center;gap:15px;min-width:0}.brand-mark{width:50px;height:50px;border-radius:15px;display:grid;place-items:center;background:var(--green);color:#fff;font-size:26px;box-shadow:0 8px 16px rgba(47,168,121,.24)}
    .brand h1{font-size:29px;line-height:1.1;margin:0;letter-spacing:.5px}.brand p{margin:6px 0 0;color:var(--muted);font-size:14px}
    .header-info{display:flex;align-items:center;gap:22px}.date-box{text-align:right}.date-box .date{font-size:16px;font-weight:700}.date-box .time{font-size:34px;font-weight:800;color:var(--green-dark);letter-spacing:1px;margin-top:2px}.weather-pill{display:flex;align-items:center;gap:9px;padding:11px 15px;background:var(--blue-soft);border:1px solid #d9e6ff;border-radius:16px;color:#315ea8;white-space:nowrap}.weather-pill .weather-temp{font-size:22px;font-weight:800}.weather-pill small{display:block;color:#6580ab;margin-top:2px}
    .display-grid{display:grid;grid-template-columns:1fr 1.55fr 1fr;gap:16px;padding:18px}.column{display:flex;flex-direction:column;gap:16px;min-width:0}.card{background:var(--paper);border:1px solid var(--line);border-radius:var(--radius);padding:18px;box-shadow:0 7px 20px rgba(40,76,66,.05);min-width:0}.card-title{display:flex;align-items:center;gap:9px;font-size:17px;font-weight:800;margin-bottom:14px}.card-title .icon{width:30px;height:30px;border-radius:10px;display:grid;place-items:center;background:var(--mint);color:var(--green-dark);font-size:17px}.card-title small{margin-left:auto;color:var(--muted);font-size:12px;font-weight:500}
    .exam-card{background:linear-gradient(145deg,#36aa7d,#1c8962);color:#fff;border:0;min-height:230px;display:flex;flex-direction:column}.exam-card .card-title{color:#fff}.exam-card .card-title .icon{background:rgba(255,255,255,.2);color:#fff}.exam-name{font-size:23px;font-weight:800;margin-top:6px}.countdown{font-size:62px;font-weight:900;line-height:1;margin:16px 0 4px;letter-spacing:-2px}.countdown small{font-size:20px;letter-spacing:0}.exam-date{font-size:13px;color:rgba(255,255,255,.86)}
    .duty-list,.notice-list,.unsubmitted-list,.assignment-list,.schedule-list{display:flex;flex-direction:column;gap:10px}.duty-row{display:flex;align-items:center;gap:10px;padding:10px 11px;background:#f7fbf9;border-radius:12px}.avatar-dot{width:28px;height:28px;border-radius:50%;display:grid;place-items:center;background:#d8f2e6;color:var(--green-dark);font-weight:800;font-size:13px;flex:none}.duty-row b{font-size:14px}.duty-row span{margin-left:auto;color:var(--muted);font-size:12px}
    .assignment-item{padding:13px 14px;border-radius:14px;border-left:5px solid var(--blue);background:#f7faff}.assignment-item:nth-child(2n){border-left-color:var(--purple);background:#faf8ff}.assignment-item:nth-child(3n){border-left-color:var(--orange);background:#fffaf0}.assignment-item b{font-size:15px}.assignment-item p{margin:6px 0 0;line-height:1.55;font-size:14px;color:#3e4c55}.assignment-meta{display:flex;gap:12px;margin-top:7px;color:var(--muted);font-size:11px}
    .schedule-now{display:flex;justify-content:space-between;gap:10px;align-items:center;padding:12px 14px;border-radius:14px;background:var(--mint);color:var(--green-dark);margin-bottom:11px}.schedule-now b{font-size:15px}.schedule-now span{font-size:12px}.schedule-row{display:grid;grid-template-columns:58px 1fr auto;gap:10px;align-items:center;padding:10px 9px;border-bottom:1px dashed var(--line);font-size:13px}.schedule-row:last-child{border-bottom:0}.schedule-row.current{background:#eff9f4;border-radius:11px;color:var(--green-dark);font-weight:800}.schedule-time{color:var(--muted);font-size:11px;text-align:right}.notice-card{border:2px solid #ffd88a;background:linear-gradient(180deg,#fffaf0,#fff)}.notice-card.urgent{border-color:#ffb4b4;background:linear-gradient(180deg,#fff3f3,#fff)}.notice-card.info{border-color:#b7d1ff;background:linear-gradient(180deg,#f2f7ff,#fff)}.notice-item{padding:12px 13px;background:rgba(255,255,255,.72);border-radius:13px}.notice-item + .notice-item{margin-top:9px}.notice-item h4{margin:0;font-size:15px}.notice-item p{margin:6px 0 0;font-size:13px;line-height:1.55}.notice-item small{display:block;color:var(--muted);margin-top:6px;font-size:11px}.unsubmitted-item{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:9px 11px;border-radius:11px;background:var(--red-soft)}.unsubmitted-item b{font-size:13px;color:#a13939}.unsubmitted-item span{font-size:12px;color:#c06565}.empty{padding:17px 8px;text-align:center;color:#9aa8ad;font-size:13px}.display-footer{padding:12px 22px;background:#f8fbfa;border-top:1px solid var(--line);text-align:center;color:var(--muted);font-size:13px}.sync-note{display:inline-flex;align-items:center;gap:6px}.online-dot{width:7px;height:7px;background:var(--green);border-radius:50%;display:inline-block}
    .admin-page{max-width:1220px;margin:0 auto}.admin-top{display:flex;align-items:center;justify-content:space-between;gap:18px;margin-bottom:18px}.admin-top h1{margin:0;font-size:28px}.admin-top p{margin:6px 0 0;color:var(--muted);font-size:13px}.admin-actions{display:flex;gap:9px;flex-wrap:wrap}.btn{padding:10px 15px;border-radius:11px;background:#f0f4f3;color:var(--ink);font-weight:700;font-size:13px}.btn:hover{filter:brightness(.98)}.btn-primary{background:var(--green);color:#fff}.btn-blue{background:var(--blue);color:#fff}.btn-danger{background:#fff0f0;color:#c64b4b;border:1px solid #ffd0d0}.btn-small{padding:7px 10px;font-size:12px}.admin-layout{display:grid;grid-template-columns:205px 1fr;gap:16px}.admin-nav{background:#fff;border:1px solid var(--line);border-radius:18px;padding:10px;height:max-content;position:sticky;top:15px}.nav-btn{width:100%;text-align:left;padding:12px 13px;background:transparent;border-radius:11px;color:#607078;font-weight:700;font-size:13px}.nav-btn.active,.nav-btn:hover{background:var(--mint);color:var(--green-dark)}.admin-content{min-width:0}.admin-card{background:#fff;border:1px solid var(--line);border-radius:18px;padding:20px;margin-bottom:16px}.admin-card h2{font-size:19px;margin:0 0 5px}.admin-card .desc{color:var(--muted);font-size:13px;margin:0 0 17px}.form-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:13px}.form-grid.three{grid-template-columns:repeat(3,minmax(0,1fr))}.field{display:flex;flex-direction:column;gap:6px}.field.full{grid-column:1/-1}.field label{font-size:12px;color:#64737a;font-weight:700}.field input,.field select,.field textarea{width:100%;padding:10px 11px;border:1px solid #dbe6e2;border-radius:10px;background:#fbfdfc;color:var(--ink);outline:none}.field input:focus,.field select:focus,.field textarea:focus{border-color:#87cdb0;box-shadow:0 0 0 3px #eaf8f1}.field textarea{min-height:84px;resize:vertical}.form-actions{display:flex;gap:9px;flex-wrap:wrap;margin-top:14px}.data-table{width:100%;border-collapse:collapse;font-size:13px}.data-table th,.data-table td{text-align:left;padding:10px 8px;border-bottom:1px solid var(--line);vertical-align:top}.data-table th{color:var(--muted);font-weight:700;font-size:12px}.tag{display:inline-flex;padding:4px 8px;border-radius:999px;background:var(--mint);color:var(--green-dark);font-size:11px;font-weight:700}.tag.red{background:var(--red-soft);color:#b34a4a}.tag.orange{background:var(--orange-soft);color:#a86a11}.list-tools{display:flex;justify-content:space-between;align-items:center;gap:10px;margin:19px 0 8px}.list-tools h3{font-size:14px;margin:0}.tip{padding:12px 13px;border-radius:11px;background:#f6f9f8;color:#607078;font-size:12px;line-height:1.6;margin-bottom:14px}.login-wrap{min-height:70vh;display:grid;place-items:center}.login-card{width:min(420px,100%);background:#fff;border:1px solid var(--line);border-radius:22px;padding:28px;box-shadow:var(--shadow)}.login-card h1{margin:0 0 7px;font-size:25px}.login-card p{color:var(--muted);font-size:13px;margin:0 0 22px}.login-card .field{margin-bottom:13px}.login-error{color:#c44b4b;font-size:12px;margin-top:8px;min-height:17px}.toast{position:fixed;left:50%;bottom:25px;transform:translateX(-50%) translateY(20px);opacity:0;pointer-events:none;background:#26343c;color:#fff;padding:11px 18px;border-radius:999px;font-size:13px;transition:.25s;z-index:10}.toast.show{opacity:1;transform:translateX(-50%) translateY(0)}.import-label{display:inline-flex;align-items:center;justify-content:center}
    @media(max-width:1050px){.display-grid{grid-template-columns:1fr 1.3fr}.display-grid .column:last-child{grid-column:1/-1;display:grid;grid-template-columns:1fr 1fr}.header-info{gap:12px}.weather-pill{padding:9px 11px}.date-box .time{font-size:28px}}
    @media(max-width:760px){.app-shell{padding:10px}.display-page{border-radius:18px}.display-header{padding:15px;align-items:flex-start}.brand-mark{width:40px;height:40px;font-size:21px;border-radius:12px}.brand h1{font-size:20px}.brand p{font-size:11px}.header-info{display:block;text-align:right}.date-box .date{font-size:11px}.date-box .time{font-size:22px}.weather-pill{margin-top:6px;padding:6px 8px;justify-content:flex-end}.weather-pill .weather-temp{font-size:17px}.weather-pill small{font-size:9px}.display-grid{display:block;padding:10px}.column{gap:10px;margin-bottom:10px}.card{border-radius:16px;padding:14px}.exam-card{min-height:190px}.countdown{font-size:51px}.display-grid .column:last-child{display:flex}.display-footer{font-size:11px;padding:10px}.admin-top{display:block}.admin-actions{margin-top:12px}.admin-layout{display:block}.admin-nav{position:static;display:flex;gap:5px;overflow-x:auto;margin-bottom:12px}.nav-btn{white-space:nowrap;width:auto}.form-grid,.form-grid.three{grid-template-columns:1fr}.field.full{grid-column:auto}.admin-card{padding:15px}.data-table{display:block;overflow:auto;white-space:nowrap}.login-card{padding:22px}}
  </style>
</head>
<body>
  <div id="app" class="app-shell"></div>
  <div id="toast" class="toast"></div>

  <script>
  (() => {
    'use strict';

    const STORAGE_KEY = 'classroom_dashboard_local_v1';
    const LOGIN_KEY = 'classroom_dashboard_admin_login';
    // 云同步配置：创建 Firebase 项目后，把 Firebase 控制台提供的配置粘贴到这里。
    const CLOUD_CONFIG = {
      apiKey: '请填写 Firebase apiKey',
      authDomain: '请填写 Firebase authDomain',
      databaseURL: '请填写 Firebase Realtime Database URL',
      projectId: '请填写 Firebase projectId',
      storageBucket: '请填写 Firebase storageBucket',
      messagingSenderId: '请填写 Firebase messagingSenderId',
      appId: '请填写 Firebase appId'
    };
    const CLOUD_PATH = 'classroom/default';
    const isCloudConfigured = () => Boolean(window.firebase && CLOUD_CONFIG.apiKey && !CLOUD_CONFIG.apiKey.includes('请填写') && CLOUD_CONFIG.databaseURL && !CLOUD_CONFIG.databaseURL.includes('请填写'));
    const isCloudAdmin = () => Boolean(cloudUser && !cloudUser.isAnonymous);
    let cloudAuth = null, cloudDb = null, cloudRef = null, cloudUser = null, cloudReady = false, cloudApplying = false;
    const weekdays = ['星期日','星期一','星期二','星期三','星期四','星期五','星期六'];
    const dayKeys = ['sunday','monday','tuesday','wednesday','thursday','friday','saturday'];
    const cityOptions = [
      {name:'吉隆坡 Kuala Lumpur',lat:3.1390,lon:101.6869},{name:'布城 Putrajaya',lat:2.9264,lon:101.6964},
      {name:'莎阿南 Shah Alam',lat:3.0733,lon:101.5185},{name:'新山 Johor Bahru',lat:1.4927,lon:103.7414},
      {name:'槟城 George Town',lat:5.4141,lon:100.3288},{name:'怡保 Ipoh',lat:4.5975,lon:101.0901},
      {name:'马六甲 Melaka',lat:2.1896,lon:102.2501},{name:'亚庇 Kota Kinabalu',lat:5.9804,lon:116.0735},
      {name:'古晋 Kuching',lat:1.5533,lon:110.3592},{name:'瓜拉登嘉楼 Kuala Terengganu',lat:5.3302,lon:103.1408},
      {name:'哥打巴鲁 Kota Bharu',lat:6.1254,lon:102.2381}
    ];
    const weatherText = {0:'晴',1:'大部晴朗',2:'局部多云',3:'阴天',45:'雾',48:'雾凇',51:'小毛毛雨',53:'毛毛雨',55:'大毛毛雨',61:'小雨',63:'中雨',65:'大雨',71:'小雪',73:'中雪',75:'大雪',80:'阵雨',81:'中阵雨',82:'强阵雨',95:'雷雨',96:'雷雨伴冰雹',99:'雷雨伴冰雹'};

    const clone = obj => JSON.parse(JSON.stringify(obj));
    const todayKey = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`; };
    const uid = () => `${Date.now()}_${Math.random().toString(36).slice(2,8)}`;
    const escapeHtml = value => String(value ?? '').replace(/[&<>'"]/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;',"'":'&#39;','"':'&quot;'}[ch]));
    const formatDate = value => { if(!value) return ''; const d = new Date(value); return Number.isNaN(d.getTime()) ? value : `${d.getFullYear()}年${d.getMonth()+1}月${d.getDate()}日`; };
    const formatDateTime = value => { if(!value) return ''; const d = new Date(value); return Number.isNaN(d.getTime()) ? value : `${d.getMonth()+1}月${d.getDate()}日 ${String(d.getHours()).padStart(2,'0')}:${String(d.getMinutes()).padStart(2,'0')}`; };
    const nowIso = () => new Date().toISOString();
    const currentDayKey = () => dayKeys[new Date().getDay()];
    const normalizeDay = value => {
      const s = String(value ?? '').trim().toLowerCase();
      if(!s) return null;
      if(/^0$|星期日|周日|礼拜日|sunday|sun|minggu/.test(s)) return 'sunday';
      if(/^7$|星期天|周天|礼拜天/.test(s)) return 'sunday';
      if(/^1$|星期一|周一|礼拜一|monday|mon|isnin/.test(s)) return 'monday';
      if(/^2$|星期二|周二|礼拜二|tuesday|tue|selasa/.test(s)) return 'tuesday';
      if(/^3$|星期三|周三|礼拜三|wednesday|wed|rabu/.test(s)) return 'wednesday';
      if(/^4$|星期四|周四|礼拜四|thursday|thu|khamis/.test(s)) return 'thursday';
      if(/^5$|星期五|周五|礼拜五|friday|fri|jumaat|jumat/.test(s)) return 'friday';
      if(/^6$|星期六|周六|礼拜六|saturday|sat|sabtu/.test(s)) return 'saturday';
      return null;
    };
    const headerIndex = (headers, patterns) => headers.findIndex(h => patterns.some(p => String(h).toLowerCase().includes(p)));
    const splitCell = value => String(value ?? '').split(/[\n、,，;；]+/).map(x=>x.trim()).filter(Boolean);
    const parseNameTask = value => {
      const token = String(value ?? '').trim();
      const m = token.match(/^(.+?)\s*(?:\||：|:)\s*(.+)$/);
      return m ? {name:m[1].trim(),task:m[2].trim()} : {name:token,task:'值日'};
    };
    const parseTimeRange = value => {
      const m = String(value ?? '').match(/(\d{1,2}:\d{2})\s*(?:-|—|–|~|至|到)\s*(\d{1,2}:\d{2})/);
      return m ? {start:m[1].padStart(5,'0'),end:m[2].padStart(5,'0')} : null;
    };
    const removeTimeRange = value => String(value ?? '').replace(/\d{1,2}:\d{2}\s*(?:-|—|–|~|至|到)\s*\d{1,2}:\d{2}/,'').replace(/[()（）]/g,'').trim();
    const readTabularFile = file => new Promise((resolve,reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('文件读取失败'));
      reader.onload = () => {
        try {
          const lower = file.name.toLowerCase();
          if(lower.endsWith('.csv')){
            const text = new TextDecoder('utf-8').decode(reader.result);
            const rows = text.split(/\r?\n/).filter(x=>x.trim()).map(line=>line.split(/,(?=(?:[^\"]*\"[^\"]*\")*[^\"]*$)/).map(x=>x.replace(/^\"|\"$/g,'').trim()));
            resolve(rows); return;
          }
          if(!window.XLSX) throw new Error('Excel解析组件未加载，请先联网后刷新页面');
          const workbook = XLSX.read(reader.result,{type:'array'});
          const sheet = workbook.Sheets[workbook.SheetNames[0]];
          resolve(XLSX.utils.sheet_to_json(sheet,{header:1,defval:''}));
        } catch(err){ reject(err); }
      };
      if(file.name.toLowerCase().endsWith('.csv')) reader.readAsArrayBuffer(file); else reader.readAsArrayBuffer(file);
    });
    function parseDutiesWorkbook(rows){
      const result = {monday:[],tuesday:[],wednesday:[],thursday:[],friday:[],saturday:[],sunday:[]};
      const normalized = rows.filter(row=>Array.isArray(row)&&row.some(cell=>String(cell??'').trim()));
      if(!normalized.length) return result;
      let headerRow = -1, headers = [], dayCol = -1, nameCol = -1, taskCol = -1;
      for(let i=0;i<Math.min(5,normalized.length);i++){
        const hs = normalized[i].map(x=>String(x??'').trim());
        const d = headerIndex(hs,['星期','周','day','hari']), n = headerIndex(hs,['姓名','名字','值日生','学生','name','student']), t = headerIndex(hs,['任务','职责','工作','task']);
        if(d>=0 && n>=0){ headerRow=i; headers=hs; dayCol=d; nameCol=n; taskCol=t; break; }
      }
      if(dayCol>=0 && nameCol>=0){
        normalized.slice(headerRow+1).forEach(row=>{
          const day=normalizeDay(row[dayCol]); if(!day) return;
          const task=taskCol>=0?String(row[taskCol]??'').trim():'值日';
          splitCell(row[nameCol]).forEach(raw=>{const p=parseNameTask(raw);result[day].push({name:p.name,task:task==='值日'?p.task:task});});
        });
        return result;
      }
      let matrixHeader=-1, dayColumns=[];
      for(let i=0;i<Math.min(5,normalized.length);i++){
        const cols=normalized[i].map((v,idx)=>({day:normalizeDay(v),idx})).filter(x=>x.day);
        if(cols.length>=1){matrixHeader=i;dayColumns=cols;break;}
      }
      if(matrixHeader>=0){
        normalized.slice(matrixHeader+1).forEach(row=>dayColumns.forEach(({day,idx})=>splitCell(row[idx]).forEach(raw=>{const p=parseNameTask(raw);if(p.name)result[day].push(p);}))); 
      }
      return result;
    }
    function parseScheduleWorkbook(rows){
      const result = {monday:[],tuesday:[],wednesday:[],thursday:[],friday:[],saturday:[],sunday:[]};
      const normalized = rows.filter(row=>Array.isArray(row)&&row.some(cell=>String(cell??'').trim()));
      if(!normalized.length) return result;
      let headerRow=-1, headers=[], dayCol=-1, periodCol=-1, subjectCol=-1, startCol=-1, endCol=-1;
      for(let i=0;i<Math.min(5,normalized.length);i++){
        const hs=normalized[i].map(x=>String(x??'').trim());
        const d=headerIndex(hs,['星期','周','day','hari']), p=headerIndex(hs,['节次','课次','period','lesson']), s=headerIndex(hs,['科目','课程','科','subject','matapelajaran']), st=headerIndex(hs,['开始','上课时间','start']), en=headerIndex(hs,['结束','下课时间','end']);
        if(d>=0 && s>=0){headerRow=i;headers=hs;dayCol=d;periodCol=p;subjectCol=s;startCol=st;endCol=en;break;}
      }
      if(dayCol>=0 && subjectCol>=0){
        normalized.slice(headerRow+1).forEach((row,index)=>{
          const day=normalizeDay(row[dayCol]); if(!day) return;
          const period=String(periodCol>=0?row[periodCol]:`第${index+1}节`).trim();
          const rawSubject=String(row[subjectCol]??'').trim(); if(!rawSubject) return;
          const explicitStart=startCol>=0?String(row[startCol]??'').trim():''; const explicitEnd=endCol>=0?String(row[endCol]??'').trim():'';
          const times=parseTimeRange(`${period} ${rawSubject}`)||{start:explicitStart||'08:00',end:explicitEnd||'08:45'};
          result[day].push({id:uid(),period:removeTimeRange(period)||`第${index+1}节`,subject:removeTimeRange(rawSubject)||rawSubject,start:times.start||'08:00',end:times.end||'08:45'});
        });
        return result;
      }
      let matrixHeader=-1, dayColumns=[];
      for(let i=0;i<Math.min(5,normalized.length);i++){
        const cols=normalized[i].map((v,idx)=>({day:normalizeDay(v),idx})).filter(x=>x.day);
        if(cols.length>=1){matrixHeader=i;dayColumns=cols;break;}
      }
      if(matrixHeader>=0){
        normalized.slice(matrixHeader+1).forEach((row,index)=>{
          const label=String(row[0]??`第${index+1}节`).trim(); const rowTimes=parseTimeRange(label); const period=removeTimeRange(label)||`第${index+1}节`;
          dayColumns.forEach(({day,idx})=>{const raw=String(row[idx]??'').trim();if(!raw)return;const times=parseTimeRange(raw)||rowTimes||{start:'08:00',end:'08:45'};const subject=removeTimeRange(raw).replace(/^第\d+节\s*/,'').trim();if(subject)result[day].push({id:uid(),period,subject,start:times.start,end:times.end});});
        });
      }
      Object.keys(result).forEach(day=>result[day].sort((a,b)=>a.start.localeCompare(b.start)));
      return result;
    }
    const defaultData = () => {
      const today = todayKey();
      return {
        settings:{className:'七年级（3）班',subtitle:'每天进步一点点，做更好的自己',password:'123456',country:'马来西亚',city:'吉隆坡 Kuala Lumpur',lat:3.1390,lon:101.6869,footer:'请保持教室整洁，带齐学习用品，按时完成作业。'},
        duties:{monday:[{name:'张同学',task:'扫地'},{name:'李同学',task:'擦黑板'}],tuesday:[{name:'王同学',task:'整理讲台'}],wednesday:[],thursday:[],friday:[],saturday:[],sunday:[]},
        assignmentsByDate:{[today]:[{id:uid(),subject:'数学',content:'完成练习册第45页第1—8题',due:'今天放学前'}]},
        unsubmittedByDate:{[today]:[]},
        exams:[{id:uid(),name:'期末考试',date:new Date(Date.now()+30*86400000).toISOString().slice(0,10)}],
        schedules:{monday:[{id:uid(),period:'第1节',subject:'语文',start:'08:00',end:'08:45'},{id:uid(),period:'第2节',subject:'数学',start:'08:55',end:'09:40'},{id:uid(),period:'第3节',subject:'英语',start:'10:00',end:'10:45'},{id:uid(),period:'第4节',subject:'体育',start:'10:55',end:'11:40'}],tuesday:[],wednesday:[],thursday:[],friday:[],saturday:[],sunday:[]},
        notices:[{id:uid(),title:'温馨提示',content:'明天早读提前10分钟到教室，请同学们按时到校。',level:'orange',createdAt:nowIso(),expiresAt:'',pinned:true}],
        weather:{temperature:'--',description:'等待获取',high:'--',low:'--',updatedAt:'',city:'吉隆坡 Kuala Lumpur'},
        history:{assignments:[],notices:[]},updatedAt:nowIso()
      };
    };
    const mergeData = (base, saved) => {
      if(!saved || typeof saved !== 'object') return base;
      const result = {...base,...saved,settings:{...base.settings,...(saved.settings||{})},weather:{...base.weather,...(saved.weather||{})},history:{...base.history,...(saved.history||{})}};
      ['duties','assignmentsByDate','unsubmittedByDate','schedules'].forEach(k => result[k] = {...(base[k]||{}),...(saved[k]||{})});
      ['exams','notices'].forEach(k => result[k] = Array.isArray(saved[k]) ? saved[k] : base[k]);
      return result;
    };
    let data = loadData();
    if(!cityOptions.some(c=>c.name===data.settings.city)){
      data.settings.country='马来西亚';
      data.settings.city=cityOptions[0].name;
      data.settings.lat=cityOptions[0].lat;
      data.settings.lon=cityOptions[0].lon;
      saveData();
    }
    let displayTimer;
    let activeAdminTab = 'settings';

    function loadData(){
      try { const saved = JSON.parse(localStorage.getItem(STORAGE_KEY)||'null'); return mergeData(defaultData(), saved); }
      catch(e){ return defaultData(); }
    }
    function saveData(sync=true){
      data.updatedAt = nowIso();
      localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
      if(sync && cloudReady && isCloudAdmin() && cloudRef && !cloudApplying){
        cloudRef.set(clone(data)).catch(()=>showToast('云端同步失败，已保留本地数据'));
      }
    }
    function syncRemoteData(remote){
      if(!remote || typeof remote !== 'object') return;
      cloudApplying = true;
      data = mergeData(defaultData(), remote);
      localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
      cloudApplying = false;
      if(mode()==='display') updateDisplay();
      else if(document.querySelector('.admin-page')){
        const status = document.getElementById('cloud-status');
        if(status) status.textContent = '云端有新内容，已自动同步';
      }
    }
    function initCloud(){
      if(!isCloudConfigured()) return;
      try{
        firebase.initializeApp(CLOUD_CONFIG);
        cloudAuth = firebase.auth();
        cloudDb = firebase.database();
        cloudRef = cloudDb.ref(CLOUD_PATH);
        cloudReady = true;
        cloudRef.on('value', snapshot => {
          const remote = snapshot.val();
          if(remote) syncRemoteData(remote);
          else if(isCloudAdmin()) cloudRef.set(clone(data));
        });
        cloudAuth.onAuthStateChanged(user => {
          cloudUser = user;
          if(mode()==='admin' && user?.isAnonymous){ cloudAuth.signOut(); return; }
          if(isCloudAdmin()) sessionStorage.setItem(LOGIN_KEY,'1'); else sessionStorage.removeItem(LOGIN_KEY);
          if(isCloudAdmin()) cloudRef.once('value').then(snapshot=>{if(!snapshot.exists()) cloudRef.set(clone(data));});
          if(mode()==='display' && !user) cloudAuth.signInAnonymously().catch(()=>{});
          if(mode()==='admin') render();
        });
      }catch(err){
        cloudReady = false;
        console.warn('Firebase 初始化失败',err);
      }
    }
    function ensureToday(){
      const key = todayKey();
      let changed = false;
      if(!data.assignmentsByDate[key]){ data.assignmentsByDate[key] = []; changed = true; }
      if(!data.unsubmittedByDate[key]){ data.unsubmittedByDate[key] = []; changed = true; }
      if(changed) saveData();
    }
    function showToast(message){
      const el = document.getElementById('toast'); if(!el) return; el.textContent = message; el.classList.add('show');
      clearTimeout(showToast.timer); showToast.timer = setTimeout(()=>el.classList.remove('show'),2200);
    }
    function mode(){ return location.hash.toLowerCase()==='#admin' ? 'admin' : 'display'; }
    function goAdmin(){ location.hash = 'admin'; render(); }
    function goDisplay(){ location.hash = ''; render(); }
    function getActiveNotices(){
      const now = Date.now();
      return (data.notices||[]).filter(n => !n.expiresAt || new Date(n.expiresAt+'T23:59:59').getTime() >= now).sort((a,b)=>(Number(b.pinned)-Number(a.pinned)) || String(b.createdAt).localeCompare(String(a.createdAt)));
    }
    function activeExam(){
      return (data.exams||[]).filter(e => e.date).sort((a,b)=>new Date(a.date)-new Date(b.date)).find(e => new Date(e.date+'T23:59:59').getTime() >= Date.now()) || data.exams?.[0];
    }
    function countdownText(exam){
      if(!exam) return {number:'--',unit:'天',date:'暂无考试安排'};
      const target = new Date(exam.date+'T23:59:59'); const diff = target.getTime()-Date.now();
      if(diff < 0) return {number:'0',unit:'天',date:`${formatDate(exam.date)} · 考试已结束`};
      const days = Math.ceil(diff/86400000); return {number:String(days),unit:'天',date:formatDate(exam.date)};
    }
    function currentLesson(){
      const list = data.schedules[currentDayKey()]||[]; const mins = new Date().getHours()*60+new Date().getMinutes();
      return list.find(x => { const [sh,sm]=x.start.split(':').map(Number), [eh,em]=x.end.split(':').map(Number); return mins>=sh*60+sm && mins<=eh*60+em; });
    }
    function displayTemplate(){
      return `<div class="display-page">
        <header class="display-header">
          <div class="brand"><div class="brand-mark">📚</div><div><h1 id="d-class-name"></h1><p id="d-subtitle"></p></div></div>
          <div class="header-info"><div class="date-box"><div class="date" id="d-date"></div><div class="time" id="d-time"></div></div><div class="weather-pill"><span id="d-weather-icon">☀️</span><div><div class="weather-temp" id="d-temp">--℃</div><small id="d-weather-text">正在获取天气</small></div></div></div>
        </header>
        <main class="display-grid">
          <section class="column"><article class="card exam-card"><div class="card-title"><span class="icon">⏳</span>考试倒计时</div><div class="exam-name" id="d-exam-name">暂无考试</div><div class="countdown" id="d-countdown">--<small>天</small></div><div class="exam-date" id="d-exam-date"></div></article><article class="card"><div class="card-title"><span class="icon">🧹</span>今日值日<small id="d-duty-day"></small></div><div id="d-duties" class="duty-list"></div></article><article class="card"><div class="card-title"><span class="icon">🌡️</span>天气详情</div><div id="d-weather-detail" style="color:var(--muted);font-size:13px;line-height:1.8"></div></article></section>
          <section class="column"><article class="card"><div class="card-title"><span class="icon">📝</span>今日作业<small id="d-assignment-date"></small></div><div id="d-assignments" class="assignment-list"></div></article><article class="card"><div class="card-title"><span class="icon">🗓️</span>今日课程表<small id="d-course-day"></small></div><div id="d-now-lesson"></div><div id="d-schedule" class="schedule-list"></div></article></section>
          <section class="column"><article class="card notice-card" id="d-notice-card"><div class="card-title"><span class="icon">📣</span>紧急通知<small>老师发布</small></div><div id="d-notices" class="notice-list"></div></article><article class="card"><div class="card-title"><span class="icon">⚠️</span>未交作业提醒<small id="d-unsubmitted-count"></small></div><div id="d-unsubmitted" class="unsubmitted-list"></div></article></section>
        </main><footer class="display-footer"><span id="d-footer"></span><span style="margin:0 10px;color:#c6d1ce">·</span><span class="sync-note"><span class="online-dot"></span>本地数据已保存 · 更新于 <span id="d-updated"></span></span></footer>
      </div>`;
    }
    function renderDisplay(){
      document.getElementById('app').innerHTML = displayTemplate();
      updateDisplay();
      clearInterval(displayTimer); displayTimer = setInterval(updateDisplay,1000);
      if(!window.__weatherTimer){ window.__weatherTimer = setInterval(fetchWeather,30*60*1000); }
      fetchWeather();
    }
    function updateDisplay(){
      ensureToday(); const now = new Date(), today = todayKey(), day = new Date().getDay();
      const set = (id,val) => { const el=document.getElementById(id); if(el) el.textContent=val; };
      set('d-class-name',data.settings.className); set('d-subtitle',data.settings.subtitle); set('d-date',`${now.getFullYear()}年${now.getMonth()+1}月${now.getDate()}日 · ${weekdays[day]}`); set('d-time',`${String(now.getHours()).padStart(2,'0')}:${String(now.getMinutes()).padStart(2,'0')}`);
      set('d-temp',`${data.weather.temperature ?? '--'}℃`); set('d-weather-text',`马来西亚 · ${data.weather.city||data.settings.city} · ${data.weather.description||'等待获取'}`); set('d-footer',data.settings.footer); set('d-updated',data.updatedAt?formatDateTime(data.updatedAt):'刚刚');
      const exam=activeExam(), cd=countdownText(exam); set('d-exam-name',exam?.name||'暂无考试安排'); set('d-countdown',`${cd.number}`); const c=document.getElementById('d-countdown'); if(c) c.innerHTML=`${escapeHtml(cd.number)}<small>${escapeHtml(cd.unit)}</small>`; set('d-exam-date',cd.date);
      set('d-duty-day',weekdays[day]); set('d-course-day',weekdays[day]); set('d-assignment-date',`${now.getMonth()+1}月${now.getDate()}日`);
      const duties = data.duties[dayKeys[day]]||[]; document.getElementById('d-duties').innerHTML = duties.length ? duties.map(x=>`<div class="duty-row"><span class="avatar-dot">${escapeHtml((x.name||'?').slice(0,1))}</span><b>${escapeHtml(x.name)}</b><span>${escapeHtml(x.task||'值日')}</span></div>`).join('') : '<div class="empty">今天暂无值日安排</div>';
      const assignments=data.assignmentsByDate[today]||[]; document.getElementById('d-assignments').innerHTML=assignments.length?assignments.map(x=>`<div class="assignment-item"><b>${escapeHtml(x.subject)}</b><p>${escapeHtml(x.content)}</p><div class="assignment-meta"><span>截止：${escapeHtml(x.due||'老师通知')}</span></div></div>`).join(''):'<div class="empty">今天暂无作业</div>';
      const schedules=data.schedules[dayKeys[day]]||[], lesson=currentLesson(); document.getElementById('d-now-lesson').innerHTML=lesson?`<div class="schedule-now"><b>正在上课：${escapeHtml(lesson.subject)}</b><span>${escapeHtml(lesson.start)}—${escapeHtml(lesson.end)}</span></div>`:''; document.getElementById('d-schedule').innerHTML=schedules.length?schedules.map(x=>`<div class="schedule-row ${lesson&&lesson.id===x.id?'current':''}"><b>${escapeHtml(x.period)}</b><span>${escapeHtml(x.subject)}</span><span class="schedule-time">${escapeHtml(x.start)}<br>${escapeHtml(x.end)}</span></div>`).join(''):'<div class="empty">今天暂无课程表</div>';
      const notices=getActiveNotices(), noticeCard=document.getElementById('d-notice-card'); noticeCard.className='card notice-card '+(notices[0]?.level==='red'?'urgent':notices[0]?.level==='blue'?'info':''); document.getElementById('d-notices').innerHTML=notices.length?notices.slice(0,3).map(n=>`<div class="notice-item"><h4>${n.pinned?'📌 ':''}${escapeHtml(n.title)}</h4><p>${escapeHtml(n.content)}</p><small>发布于 ${formatDateTime(n.createdAt)}${n.expiresAt?' · 有效至 '+formatDate(n.expiresAt):''}</small></div>`).join(''):'<div class="empty">目前暂无紧急通知</div>';
      const unsubmitted=data.unsubmittedByDate[today]||[]; set('d-unsubmitted-count',unsubmitted.length?`${unsubmitted.length}条`: '0条'); document.getElementById('d-unsubmitted').innerHTML=unsubmitted.length?unsubmitted.map(x=>`<div class="unsubmitted-item"><b>${escapeHtml(x.student)}</b><span>${escapeHtml(x.subject)}</span></div>`).join(''):'<div class="empty">目前暂无未交作业</div>';
      const wd=data.weather; document.getElementById('d-weather-detail').innerHTML=`${escapeHtml(wd.description||'天气数据暂不可用')}<br>最高 ${escapeHtml(wd.high||'--')}℃　最低 ${escapeHtml(wd.low||'--')}℃<br><small>数据更新时间：${wd.updatedAt?escapeHtml(formatDateTime(wd.updatedAt)):'暂无'}</small>`;
    }
    async function fetchWeather(){
      const {lat,lon,city}=data.settings; if(!lat||!lon) return;
      try{
        const url=`https://api.open-meteo.com/v1/forecast?latitude=${lat}&longitude=${lon}&current=temperature_2m,weather_code&daily=temperature_2m_max,temperature_2m_min&timezone=auto&forecast_days=1`;
        const res=await fetch(url); if(!res.ok) throw new Error('weather'); const json=await res.json(); const code=json.current?.weather_code; data.weather={temperature:Math.round(json.current?.temperature_2m ?? 0),description:weatherText[code]||'天气',high:Math.round(json.daily?.temperature_2m_max?.[0] ?? 0),low:Math.round(json.daily?.temperature_2m_min?.[0] ?? 0),updatedAt:nowIso(),city}; saveData(); if(mode()==='display') updateDisplay();
      }catch(e){ data.weather.description='天气暂不可用'; data.weather.city=city; if(mode()==='display') updateDisplay(); }
    }

    function loginTemplate(){ return `<div class="login-wrap"><div class="login-card"><div class="brand" style="margin-bottom:18px"><div class="brand-mark">📚</div><div><h1>老师管理端</h1><p>登录后可以修改班级大屏内容</p></div></div><div class="field"><label>管理密码</label><input id="login-password" type="password" placeholder="请输入密码" autocomplete="current-password"></div><button class="btn btn-primary" id="login-btn" style="width:100%">登录管理端</button><div id="login-error" class="login-error"></div><div class="tip" style="margin-top:18px;margin-bottom:0">本地演示版：数据保存在当前浏览器中。默认密码是 <b>123456</b>，登录后可以在“班级设置”中修改。</div></div></div>`; }
    function cloudLoginTemplate(){ return `<div class='login-wrap'><div class='login-card'><div class='brand' style='margin-bottom:18px'><div class='brand-mark'>📚</div><div><h1>老师云端管理端</h1><p>登录后可用手机修改，教室大屏会自动同步</p></div></div><div class='field'><label>老师邮箱</label><input id='cloud-email' type='email' placeholder='请输入邮箱' autocomplete='username'></div><div class='field'><label>登录密码</label><input id='cloud-password' type='password' placeholder='请输入密码' autocomplete='current-password'></div><button class='btn btn-primary' id='login-btn' style='width:100%'>登录云端</button><button class='btn' id='register-btn' style='width:100%;margin-top:9px'>首次使用：创建老师账号</button><div id='login-error' class='login-error'></div><div class='tip' style='margin-top:18px;margin-bottom:0'>第一次使用请点击“创建老师账号”。同一个邮箱和密码可在手机、教室电脑登录。</div></div></div>`; }
    function adminTemplate(){
      return `<div class="admin-page"><div class="admin-top"><div><h1>📚 班级动态桌面 · 老师管理端</h1><p>当前班级：<b>${escapeHtml(data.settings.className)}</b>　·　数据保存在当前浏览器</p></div><div class="admin-actions"><button class="btn" id="back-display">查看大屏</button><button class="btn btn-danger" id="logout-btn">退出登录</button></div></div><div class="tip">提醒：这是本地演示版。电脑每天刷新或重启后，已保存内容会自动恢复；但手机和电脑暂时不会跨设备同步，正式远程控制需要下一步接入云端。</div><div class="admin-layout"><nav class="admin-nav">${[['settings','班级设置'],['duties','今日值日'],['assignments','今日作业'],['unsubmitted','未交作业'],['exams','考试倒计时'],['schedule','课程表'],['notices','紧急通知'],['history','历史与备份']].map(([id,label])=>`<button class="nav-btn ${activeAdminTab===id?'active':''}" data-tab="${id}">${label}</button>`).join('')}</nav><main class="admin-content">${adminSection(activeAdminTab)}</main></div></div>`;
    }
    function adminSection(tab){
      if(tab==='settings') return `<section class="admin-card"><h2>班级设置</h2><p class="desc">天气和气温已按马来西亚设置，可选择马来西亚城市。</p><div class="form-grid"><div class="field"><label>班级名称</label><input id="set-class" value="${escapeHtml(data.settings.className)}"></div><div class="field"><label>副标题</label><input id="set-subtitle" value="${escapeHtml(data.settings.subtitle)}"></div><div class="field"><label>马来西亚天气城市</label><select id="set-city">${cityOptions.map(c=>`<option value="${c.name}" ${c.name===data.settings.city?'selected':''} data-lat="${c.lat}" data-lon="${c.lon}">${c.name}</option>`).join('')}</select></div><div class="field"><label>新的管理密码</label><input id="set-password" type="password" placeholder="留空表示不修改"></div><div class="field full"><label>大屏底部提示</label><input id="set-footer" value="${escapeHtml(data.settings.footer)}"></div></div><div class="form-actions"><button class="btn btn-primary" id="save-settings">保存班级设置</button><button class="btn btn-blue" id="refresh-weather">立即更新马来西亚天气</button></div></section><section class="admin-card"><h2>本地演示说明</h2><p class="desc">你可以把这个 HTML 文件放在电脑桌面，双击打开大屏。刷新不会丢失已保存的数据。</p><div class="tip">大屏模式：打开文件后按 <b>Ctrl + Shift + M</b>，或在地址末尾加上 <b>#admin</b> 进入管理端。回到大屏可点击“查看大屏”。</div></section>`;
      if(tab==='duties') return `<section class="admin-card"><h2>值日安排</h2><p class="desc">设置每个星期的值日学生和任务。大屏每天会自动显示当天安排。</p><div class="form-grid"><div class="field"><label>选择星期</label><select id="duty-day">${dayKeys.map((d,i)=>`<option value="${d}" ${d===currentDayKey()?'selected':''}>${weekdays[i]}</option>`).join('')}</select></div><div class="field full"><label>值日名单（每行一人，格式：姓名 | 任务）</label><textarea id="duty-text" placeholder="例如：\n张同学 | 扫地\n李同学 | 擦黑板"></textarea></div></div><div class="form-actions"><button class="btn btn-primary" id="save-duties">保存值日安排</button></div></section>`;
      if(tab==='assignments') return `<section class="admin-card"><h2>今日作业</h2><p class="desc">今天是 ${formatDate(todayKey())}，保存后会立即显示在大屏。</p><div class="form-grid"><div class="field"><label>学科</label><input id="assignment-subject" placeholder="例如：数学"></div><div class="field"><label>截止时间</label><input id="assignment-due" placeholder="例如：明天早读前"></div><div class="field full"><label>作业内容</label><textarea id="assignment-content" placeholder="请输入作业内容"></textarea></div></div><div class="form-actions"><button class="btn btn-primary" id="add-assignment">添加作业</button><button class="btn btn-danger" id="clear-assignments">清空今日作业</button></div><div class="list-tools"><h3>今日已发布作业</h3><span class="tag">${(data.assignmentsByDate[todayKey()]||[]).length} 条</span></div>${assignmentTable()}</section>`;
      if(tab==='unsubmitted') return `<section class="admin-card"><h2>未交作业</h2><p class="desc">填写未交学生，大屏会显示提醒。</p><div class="form-grid"><div class="field"><label>学生姓名</label><input id="unsubmitted-student" placeholder="例如：张同学"></div><div class="field"><label>学科</label><input id="unsubmitted-subject" placeholder="例如：数学"></div></div><div class="form-actions"><button class="btn btn-primary" id="add-unsubmitted">添加提醒</button><button class="btn btn-danger" id="clear-unsubmitted">清空今日提醒</button></div><div class="list-tools"><h3>今日未交记录</h3><span class="tag red">${(data.unsubmittedByDate[todayKey()]||[]).length} 条</span></div>${unsubmittedTable()}</section>`;
      if(tab==='exams') return `<section class="admin-card"><h2>考试倒计时</h2><p class="desc">添加考试名称和日期，大屏自动显示最近一场考试的剩余天数。</p><div class="form-grid"><div class="field"><label>考试名称</label><input id="exam-name" placeholder="例如：期末考试"></div><div class="field"><label>考试日期</label><input id="exam-date" type="date"></div></div><div class="form-actions"><button class="btn btn-primary" id="add-exam">添加考试</button></div><div class="list-tools"><h3>考试列表</h3></div>${examTable()}</section>`;
      if(tab==='schedule') return `<section class="admin-card"><h2>上课时间表</h2><p class="desc">大屏会自动高亮当前正在上的课程。</p><div class="form-grid three"><div class="field"><label>星期</label><select id="schedule-day">${dayKeys.map((d,i)=>`<option value="${d}" ${d===currentDayKey()?'selected':''}>${weekdays[i]}</option>`).join('')}</select></div><div class="field"><label>节次</label><input id="schedule-period" placeholder="第1节"></div><div class="field"><label>科目</label><input id="schedule-subject" placeholder="数学"></div><div class="field"><label>开始时间</label><input id="schedule-start" type="time" value="08:00"></div><div class="field"><label>结束时间</label><input id="schedule-end" type="time" value="08:45"></div></div><div class="form-actions"><button class="btn btn-primary" id="add-schedule">添加课程</button></div><div class="list-tools"><h3>所选星期课程</h3></div><div id="schedule-table-wrap">${scheduleTable(currentDayKey())}</div></section>`;
      if(tab==='notices') return `<section class="admin-card"><h2>紧急通知</h2><p class="desc">通知不播放声音，可以设置颜色、置顶和过期日期。</p><div class="form-grid"><div class="field"><label>通知标题</label><input id="notice-title" placeholder="例如：明日到校提醒"></div><div class="field"><label>通知级别</label><select id="notice-level"><option value="orange">橙色提醒</option><option value="red">红色紧急</option><option value="blue">蓝色通知</option><option value="green">绿色提示</option></select></div><div class="field"><label>有效至（可不填）</label><input id="notice-expires" type="date"></div><div class="field" style="justify-content:end"><label style="display:flex;align-items:center;gap:8px"><input id="notice-pinned" type="checkbox" style="width:auto"> 置顶显示</label></div><div class="field full"><label>通知内容</label><textarea id="notice-content" placeholder="请输入通知内容"></textarea></div></div><div class="form-actions"><button class="btn btn-primary" id="add-notice">发布通知</button></div><div class="list-tools"><h3>已保存通知</h3><span class="tag orange">${data.notices.length} 条</span></div>${noticeTable()}</section>`;
      return `<section class="admin-card"><h2>历史记录与备份</h2><p class="desc">作业和通知会保存在本地。建议定期导出备份文件。</p><div class="form-actions"><button class="btn btn-blue" id="export-data">导出全部数据</button><label class="btn import-label">导入数据<input id="import-data" type="file" accept="application/json" hidden></label><button class="btn btn-danger" id="clear-history">清除历史记录</button></div><div class="list-tools"><h3>历史作业快照</h3></div>${historyAssignments()}<div class="list-tools"><h3>通知历史</h3></div>${noticeHistory()}`;
    }
    function assignmentTable(){ const list=data.assignmentsByDate[todayKey()]||[]; return list.length?`<table class="data-table"><thead><tr><th>学科</th><th>作业内容</th><th>截止时间</th><th>操作</th></tr></thead><tbody>${list.map(x=>`<tr><td><span class="tag">${escapeHtml(x.subject)}</span></td><td>${escapeHtml(x.content)}</td><td>${escapeHtml(x.due||'老师通知')}</td><td><button class="btn btn-small btn-danger" data-remove-assignment="${x.id}">删除</button></td></tr>`).join('')}</tbody></table>`:'<div class="empty">今天还没有作业</div>'; }
    function unsubmittedTable(){ const list=data.unsubmittedByDate[todayKey()]||[]; return list.length?`<table class="data-table"><thead><tr><th>学生</th><th>学科</th><th>操作</th></tr></thead><tbody>${list.map(x=>`<tr><td>${escapeHtml(x.student)}</td><td><span class="tag red">${escapeHtml(x.subject)}</span></td><td><button class="btn btn-small btn-danger" data-remove-unsubmitted="${x.id}">删除</button></td></tr>`).join('')}</tbody></table>`:'<div class="empty">今天没有未交记录</div>'; }
    function examTable(){ return data.exams.length?`<table class="data-table"><thead><tr><th>考试</th><th>日期</th><th>剩余</th><th>操作</th></tr></thead><tbody>${data.exams.map(x=>`<tr><td>${escapeHtml(x.name)}</td><td>${escapeHtml(formatDate(x.date))}</td><td>${countdownText(x).number} 天</td><td><button class="btn btn-small btn-danger" data-remove-exam="${x.id}">删除</button></td></tr>`).join('')}</tbody></table>`:'<div class="empty">还没有考试安排</div>'; }
    function scheduleTable(day){ const list=data.schedules[day]||[]; return list.length?`<table class="data-table"><thead><tr><th>节次</th><th>科目</th><th>时间</th><th>操作</th></tr></thead><tbody>${list.map(x=>`<tr><td>${escapeHtml(x.period)}</td><td><span class="tag">${escapeHtml(x.subject)}</span></td><td>${escapeHtml(x.start)}—${escapeHtml(x.end)}</td><td><button class="btn btn-small btn-danger" data-remove-schedule="${x.id}" data-schedule-day="${day}">删除</button></td></tr>`).join('')}</tbody></table>`:'<div class="empty">这个星期还没有课程</div>'; }
    function noticeTable(){ return data.notices.length?`<table class="data-table"><thead><tr><th>标题</th><th>内容</th><th>有效期</th><th>操作</th></tr></thead><tbody>${data.notices.map(x=>`<tr><td>${x.pinned?'📌 ':''}${escapeHtml(x.title)}<br><span class="tag ${x.level==='red'?'red':x.level==='orange'?'orange':''}">${x.level}</span></td><td>${escapeHtml(x.content)}</td><td>${x.expiresAt?escapeHtml(formatDate(x.expiresAt)):'长期'}</td><td><button class="btn btn-small btn-danger" data-remove-notice="${x.id}">删除</button></td></tr>`).join('')}</tbody></table>`:'<div class="empty">还没有通知</div>'; }
    function historyAssignments(){ const list=[...data.history.assignments].reverse().slice(0,20); return list.length?`<table class="data-table"><thead><tr><th>日期</th><th>作业数量</th><th>内容</th></tr></thead><tbody>${list.map(x=>`<tr><td>${escapeHtml(x.date)}</td><td>${x.items.length} 条</td><td>${escapeHtml(x.items.map(i=>`${i.subject}：${i.content}`).join('；'))}</td></tr>`).join('')}</tbody></table>`:'<div class="empty">还没有历史作业快照</div>'; }
    function noticeHistory(){ const list=[...data.history.notices].reverse().slice(0,20); return list.length?`<table class="data-table"><thead><tr><th>时间</th><th>标题</th><th>内容</th></tr></thead><tbody>${list.map(x=>`<tr><td>${escapeHtml(formatDateTime(x.createdAt))}</td><td>${escapeHtml(x.title)}</td><td>${escapeHtml(x.content)}</td></tr>`).join('')}</tbody></table>`:'<div class="empty">还没有通知历史</div>'; }

    function renderAdmin(){
      clearInterval(displayTimer);
      if(isCloudConfigured() && !isCloudAdmin()){ document.getElementById('app').innerHTML=cloudLoginTemplate(); bindLogin(); return; }
      if(!isCloudConfigured() && !sessionStorage.getItem(LOGIN_KEY)){ document.getElementById('app').innerHTML=loginTemplate(); bindLogin(); return; }
      document.getElementById('app').innerHTML=adminTemplate(); bindAdmin();
    }
    function bindLogin(){
      if(isCloudConfigured()){
        const email=document.getElementById('cloud-email'), password=document.getElementById('cloud-password'), btn=document.getElementById('login-btn'), register=document.getElementById('register-btn'), error=document.getElementById('login-error');
        const submit=async()=>{if(!email.value.trim()||!password.value){error.textContent='请输入邮箱和密码。';return;}try{await cloudAuth.signInWithEmailAndPassword(email.value.trim(),password.value);error.textContent='';}catch(err){error.textContent='登录失败，请检查邮箱、密码或网络。';}};
        const create=async()=>{if(!email.value.trim()||password.value.length<6){error.textContent='请输入邮箱，密码至少 6 位。';return;}try{await cloudAuth.createUserWithEmailAndPassword(email.value.trim(),password.value);error.textContent='账号已创建。';}catch(err){error.textContent=err.code==='auth/email-already-in-use'?'这个邮箱已经注册，请直接登录。':'账号创建失败，请检查网络。';}};
        btn.onclick=submit; register.onclick=create; password.onkeydown=e=>{if(e.key==='Enter')submit()}; return;
      }
      const input=document.getElementById('login-password'), btn=document.getElementById('login-btn'); const submit=()=>{ if(input.value===data.settings.password){sessionStorage.setItem(LOGIN_KEY,'1'); render();} else document.getElementById('login-error').textContent='密码不正确，请重试。'; }; btn.onclick=submit; input.onkeydown=e=>{if(e.key==='Enter') submit();};
    }
    function bindAdmin(){
      document.getElementById('back-display').onclick=goDisplay; document.getElementById('logout-btn').onclick=()=>{sessionStorage.removeItem(LOGIN_KEY);render();};
      document.querySelectorAll('[data-tab]').forEach(btn=>btn.onclick=()=>{activeAdminTab=btn.dataset.tab;render();});
      const q=id=>document.getElementById(id);
      const syncTip=document.querySelector('.admin-top')?.nextElementSibling;
      if(syncTip) syncTip.textContent=isCloudConfigured()?'云端同步已启用：手机发布后，教室大屏会自动更新。':'目前是本地模式：请先填写 Firebase 配置，才能跨设备同步。';
      if(isCloudConfigured()) document.getElementById('logout-btn').onclick=()=>cloudAuth.signOut();
      if(activeAdminTab==='duties'){
        document.querySelector('.admin-card').insertAdjacentHTML('beforeend',`<hr style="border:0;border-top:1px solid var(--line);margin:20px 0"><div class="field"><label>导入值日 Excel（支持 .xlsx、.xls、.csv）</label><input id="duty-excel" type="file" accept=".xlsx,.xls,.csv"></div><div class="tip" style="margin-top:12px;margin-bottom:0">推荐格式：第一行写“星期、姓名、任务”，下面每行填写“星期一、张同学、扫地”。也支持把星期一至星期五放在第一行、学生姓名放在对应列。</div><div class="form-actions"><button class="btn btn-blue" id="import-duties">导入并替换值日表</button></div>`);
        q('import-duties').onclick=async()=>{const file=q('duty-excel').files[0];if(!file){showToast('请先选择 Excel 文件');return;}try{const parsed=parseDutiesWorkbook(await readTabularFile(file));const count=Object.values(parsed).reduce((n,list)=>n+list.length,0);if(!count){showToast('没有识别到值日数据，请检查星期和姓名列');return;}if(!confirm(`识别到 ${count} 条值日记录，是否替换现有值日表？`))return;data.duties=parsed;saveData();render();showToast('值日 Excel 导入成功');}catch(err){showToast(err.message||'值日 Excel 导入失败');}};
      }
      if(activeAdminTab==='schedule'){
        document.querySelector('.admin-card').insertAdjacentHTML('beforeend',`<hr style="border:0;border-top:1px solid var(--line);margin:20px 0"><div class="field"><label>导入课程表 Excel（支持 .xlsx、.xls、.csv）</label><input id="schedule-excel" type="file" accept=".xlsx,.xls,.csv"></div><div class="tip" style="margin-top:12px;margin-bottom:0">推荐格式：第一行写“星期、节次、科目、开始时间、结束时间”。也支持第一行放星期，第一列写“第1节 08:00-08:45”，每格填写科目。</div><div class="form-actions"><button class="btn btn-blue" id="import-schedule">导入并替换课程表</button></div>`);
        q('import-schedule').onclick=async()=>{const file=q('schedule-excel').files[0];if(!file){showToast('请先选择 Excel 文件');return;}try{const parsed=parseScheduleWorkbook(await readTabularFile(file));const count=Object.values(parsed).reduce((n,list)=>n+list.length,0);if(!count){showToast('没有识别到课程数据，请检查星期和科目列');return;}if(!confirm(`识别到 ${count} 节课程，是否替换现有课程表？`))return;data.schedules=parsed;saveData();render();showToast('课程表 Excel 导入成功');}catch(err){showToast(err.message||'课程表 Excel 导入失败');}};
      }
      if(activeAdminTab==='settings'){
        q('save-settings').onclick=()=>{const opt=q('set-city').selectedOptions[0]; data.settings.className=q('set-class').value.trim()||'我的班级';data.settings.subtitle=q('set-subtitle').value.trim();data.settings.footer=q('set-footer').value.trim();data.settings.city=opt.value;data.settings.lat=Number(opt.dataset.lat);data.settings.lon=Number(opt.dataset.lon);if(q('set-password').value.trim())data.settings.password=q('set-password').value.trim();saveData();showToast('班级设置已保存');render();}; q('refresh-weather').onclick=async()=>{showToast('正在获取天气…');await fetchWeather();showToast('天气已更新');render();};
      }
      if(activeAdminTab==='duties'){ const day=q('duty-day'); const fill=()=>{q('duty-text').value=(data.duties[day.value]||[]).map(x=>`${x.name} | ${x.task}`).join('\n');};day.onchange=fill;fill();q('save-duties').onclick=()=>{data.duties[day.value]=q('duty-text').value.split('\n').map(x=>x.trim()).filter(Boolean).map(x=>{const parts=x.split('|');return {name:(parts[0]||'').trim(),task:(parts.slice(1).join('|')||'值日').trim()};});saveData();showToast('值日安排已保存');render();}; }
      if(activeAdminTab==='assignments'){ q('add-assignment').onclick=()=>{const subject=q('assignment-subject').value.trim(),content=q('assignment-content').value.trim();if(!subject||!content){showToast('请填写学科和作业内容');return;}const key=todayKey();data.assignmentsByDate[key].push({id:uid(),subject,content,due:q('assignment-due').value.trim()});recordAssignmentHistory();saveData();render();showToast('作业已添加');};q('clear-assignments').onclick=()=>{if(confirm('确定清空今天的全部作业吗？')){data.assignmentsByDate[todayKey()]=[];recordAssignmentHistory();saveData();render();}};document.querySelectorAll('[data-remove-assignment]').forEach(b=>b.onclick=()=>{data.assignmentsByDate[todayKey()]=data.assignmentsByDate[todayKey()].filter(x=>x.id!==b.dataset.removeAssignment);recordAssignmentHistory();saveData();render();}); }
      if(activeAdminTab==='unsubmitted'){ q('add-unsubmitted').onclick=()=>{const student=q('unsubmitted-student').value.trim(),subject=q('unsubmitted-subject').value.trim();if(!student||!subject){showToast('请填写学生姓名和学科');return;}data.unsubmittedByDate[todayKey()].push({id:uid(),student,subject});saveData();render();showToast('未交提醒已添加');};q('clear-unsubmitted').onclick=()=>{if(confirm('确定清空今天的未交作业吗？')){data.unsubmittedByDate[todayKey()]=[];saveData();render();}};document.querySelectorAll('[data-remove-unsubmitted]').forEach(b=>b.onclick=()=>{data.unsubmittedByDate[todayKey()]=data.unsubmittedByDate[todayKey()].filter(x=>x.id!==b.dataset.removeUnsubmitted);saveData();render();}); }
      if(activeAdminTab==='exams'){q('add-exam').onclick=()=>{const name=q('exam-name').value.trim(),date=q('exam-date').value;if(!name||!date){showToast('请填写考试名称和日期');return;}data.exams.push({id:uid(),name,date});saveData();render();showToast('考试已添加');};document.querySelectorAll('[data-remove-exam]').forEach(b=>b.onclick=()=>{data.exams=data.exams.filter(x=>x.id!==b.dataset.removeExam);saveData();render();}); }
      if(activeAdminTab==='schedule'){const day=q('schedule-day');const refresh=()=>{q('schedule-table-wrap').innerHTML=scheduleTable(day.value);document.querySelectorAll('[data-remove-schedule]').forEach(b=>b.onclick=()=>{data.schedules[b.dataset.scheduleDay]=data.schedules[b.dataset.scheduleDay].filter(x=>x.id!==b.dataset.removeSchedule);saveData();render();});};day.onchange=refresh;q('add-schedule').onclick=()=>{const period=q('schedule-period').value.trim(),subject=q('schedule-subject').value.trim();if(!period||!subject){showToast('请填写节次和科目');return;}data.schedules[day.value].push({id:uid(),period,subject,start:q('schedule-start').value||'08:00',end:q('schedule-end').value||'08:45'});data.schedules[day.value].sort((a,b)=>a.start.localeCompare(b.start));saveData();render();showToast('课程已添加');};refresh();}
      if(activeAdminTab==='notices'){q('add-notice').onclick=()=>{const title=q('notice-title').value.trim(),content=q('notice-content').value.trim();if(!title||!content){showToast('请填写通知标题和内容');return;}const notice={id:uid(),title,content,level:q('notice-level').value,expiresAt:q('notice-expires').value,pinned:q('notice-pinned').checked,createdAt:nowIso()};data.notices.push(notice);data.history.notices.push({...notice});saveData();render();showToast('通知已发布');};document.querySelectorAll('[data-remove-notice]').forEach(b=>b.onclick=()=>{data.notices=data.notices.filter(x=>x.id!==b.dataset.removeNotice);saveData();render();});}
      if(activeAdminTab==='history'){q('export-data').onclick=exportData;q('import-data').onchange=importData;q('clear-history').onclick=()=>{if(confirm('确定清除历史作业和通知记录吗？')){data.history={assignments:[],notices:[]};saveData();render();}};}
    }
    function recordAssignmentHistory(){const key=todayKey(),items=clone(data.assignmentsByDate[key]||[]);const old=data.history.assignments.findIndex(x=>x.date===key);const snapshot={date:key,items};if(old>=0)data.history.assignments[old]=snapshot;else data.history.assignments.push(snapshot);}
    function exportData(){const blob=new Blob([JSON.stringify(data,null,2)],{type:'application/json'}),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=`班级动态桌面备份-${todayKey()}.json`;a.click();URL.revokeObjectURL(url);}
    function importData(e){const file=e.target.files[0];if(!file)return;const reader=new FileReader();reader.onload=()=>{try{data=mergeData(defaultData(),JSON.parse(reader.result));saveData();render();showToast('数据恢复成功');}catch(err){showToast('备份文件格式不正确');}};reader.readAsText(file);}
    function render(){ ensureToday(); if(mode()==='admin') renderAdmin(); else renderDisplay(); }
    window.addEventListener('hashchange',render);
    document.addEventListener('keydown',e=>{if(e.ctrlKey&&e.shiftKey&&e.key.toLowerCase()==='m'){e.preventDefault();location.hash=mode()==='admin'?'':'admin';}});
    initCloud();
    render();
  })();
  </script>
</body>
</html>
