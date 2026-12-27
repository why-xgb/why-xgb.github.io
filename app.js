(function () {
'use strict';
let DATA = window.__DATA__;
const $ = id => document.getElementById(id);
const fmt = n => (n == null ? '-' : Number(n).toLocaleString('zh-CN'));
const STAGES = ['初中', '高中', '其他'];
const SCOLOR = { '初中': '#2f54eb', '高中': '#13c2c2', '其他': '#fa8c16' };
const GRADE_ORDER = ['1年级','2年级','3年级','4年级','5年级','6年级','7年级','8年级','9年级','高一','高二','高三','未知'];
const SUBJECTS = ['数学','英语','语文','物理','化学','生物','地理','历史','政治','科学','信息'];
const LI = ['数学','物理','化学','生物','科学','信息'];
const CATS = ['中考','高考','初中','高中','其他'];
const AV_COLORS = ['#2f54eb','#13c2c2','#722ed1','#fa8c16','#eb2f96','#52c41a','#1d39c4','#08979c','#d46b08','#c41d7f'];
/* 横向条形图柔色（避免大片纯色压迫） */
const SOFT={blue:'#7d9bff',purple:'#b48ce8',teal:'#5fc9c2'};
/* 地图两级视图：省视图显省名、藏市名；放大到城市视图后藏省名、显市名 */
const TOP_CITY_LABEL=30;
const todayStr = () => { const d = new Date(); return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0'); };

const state = {
  stage:'all', metric:'rec', includeTest:false, onlyValid:false, asOf:todayStr(),
  from:0, to:0, matrix:'product', mixMode:'stock', qaLib:'all', productCat:'all',
  modalLib:'all', drillCat:'all', drillSort:{key:'rec',dir:-1},
  qaSort:{key:'stu',dir:-1}, svSort:{key:'stu',dir:-1}, qaSubject:'all', qaSearch:'', qaTreeView:'card', qaFocus:null, qaOpen:{},
  growth:1, calcSubject:'all', calcSearch:'', calcSort:{key:'fillM',dir:1},
  agentMetric:'stu', agentSearch:'', agentSort:{key:'stu',dir:-1}, regionFilter:'all',
  agentProvSort:{key:'city',dir:1}, agentProvCity:'all', regionFocus:'all',
  regionMapFocus:'all', showPts:'plain', geoFocus:{type:'all'},
  regionFocusGeo:{type:'all'}, regionTableSort:{key:'stu',dir:-1}, regionTableProv:'all', regionTableCity:'all'
};
let LASTA = null;
let CUR_AG = null;
let LAST_REGION_A = null;
let REGION_HL = null;

/* 预期值手动覆盖（仅存预期，实际值始终由底表重算） */
const EXP_KEY='wz_exp_override';
function readExpOv(){try{return JSON.parse(localStorage.getItem(EXP_KEY)||'{}');}catch(e){return {};}}
function writeExpOv(ov){localStorage.setItem(EXP_KEY,JSON.stringify(ov));}
function expKey(subj,name){return subj+'|'+name;}

/* ===== 答疑时效（独立底表，每4个月一查，不跟随顶部月度筛选）===== */
const TIME_KEY='wz_qa_time';
/* 时效表简称 -> 底表答疑全名（仅理科带教树成员；文科简称忽略） */
const TIME_ALIAS={
  'Harry':'Harry武','Logan':'Logan王','Jeff':'Jeff冉','Yulia':'Yulia尹','Larry':'Larry唐',
  'Allen':'Allen陈','Bob':'Bob徐','Ryan':'Ryan刘','John':'John吴',
  '吴明飞':'Wu吴','高志锋':'Gao高','毛老师':'Mao毛','沈莉':'Shen沈','景旭':'Jing景',
  '思思':'Si思','王晓晨':'Wang晓晨','团子':'Tuan团','杨依依':'Ella杨','可乐':'Ke可',
  '王馨悦':'Wang馨悦','徐佳成':'Xu徐','木木':'Mu木','王泽俊':'Wang泽俊',
  '小鱼':'Xiao小鱼','小璇':'Xiao小璇','羊怀远':'Yang羊','雷宇扬':'Lei雷'
};
function readTime(){try{const v=localStorage.getItem(TIME_KEY);if(v!=null)return JSON.parse(v);}catch(e){}return window.__PRESET_TIME__||null;}
function writeTime(d){try{localStorage.setItem(TIME_KEY,JSON.stringify(d));}catch(e){}}
let TIME_DATA=readTime();
let TIME_SEG='all';
const TIME_SEG_LABEL={'1-4':'1–4月 · 平均答疑时长（分钟）','5-8':'5–8月 · 平均答疑时长（分钟）','9-12':'9–12月 · 平均答疑时长（分钟）','all':'1–8月合计 · 平均答疑时长（分钟）'};
/* 当前选中段的 teacherAvg；兼容旧版本地快照（顶层 teacherAvg）与新分段结构；9-12 段缺表返回 null */
function timeSegData(){
  if(!TIME_DATA)return null;
  if(TIME_DATA.segments)return TIME_DATA.segments[TIME_SEG]||null;
  return TIME_DATA;
}

/* ===== 答疑学员数（月度明细表，取上月最终取值；独立快照，不跟随顶部月度筛选）===== */
const STU_KEY='wz_qa_stu';
/* 明细表姓名 -> 底表答疑全名；在时效别名基础上补明细表真名（含图中同音/误写） */
const STU_ALIAS=Object.assign({},TIME_ALIAS,{
  '毛新发':'Mao毛','许宇思':'Si思','许家思':'Si思','张铎':'Ke可','张锋':'Ke可'
});
function readStu(){try{const v=localStorage.getItem(STU_KEY);if(v!=null)return JSON.parse(v);}catch(e){}return window.__PRESET_STU__||null;}
function writeStu(d){try{localStorage.setItem(STU_KEY,JSON.stringify(d));}catch(e){}}
let STU_DATA=readStu();

function parseStuWorkbook(buf,fileName){
  const wb=XLSX.read(buf,{type:'array',cellDates:true});
  const sheets=wb.SheetNames.filter(s=>s!=='操作说明');
  const teacherStu={};const unmatched=new Set();
  for(const sn of sheets){
    const ws=wb.Sheets[sn];if(!ws)continue;
    const rows=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:''});
    if(rows.length<2)continue;
    /* 表头多为两行：大标题(月份+答疑学员量)+子列(自查/审核/最终取值)，逐列拼接 */
    const hdr=rows[0].map((c,i)=>String(c||'').trim()+' '+String(rows[1]?rows[1][i]||'':'').trim());
    const nameCol=hdr.findIndex(h=>h.includes('姓名'));
    let valCols=hdr.map((h,i)=>({h,i})).filter(x=>x.h.includes('答疑学员')&&x.h.includes('最终'));
    if(!valCols.length)valCols=hdr.map((h,i)=>({h,i})).filter(x=>x.h.includes('最终取值'));
    if(nameCol<0||!valCols.length)continue;
    /* 口径：上月=11月；多档最终取值列时优先含「11月」的一列 */
    const m11=valCols.find(x=>x.h.includes('11月'));
    const valCol=m11?m11.i:valCols[0].i;
    for(let r=2;r<rows.length;r++){
      const nm=String(rows[r][nameCol]||'').trim();
      if(!nm)continue;
      const full=STU_ALIAS[nm];
      const v=rows[r][valCol];
      let num=null;
      if(typeof v==='number')num=v;
      else if(v!==''&&v!=null){const m=String(v).trim().match(/^(\d+)\+?$/);if(m)num=+m[1];}
      if(full==null){unmatched.add(nm);continue;}
      if(num==null)continue;
      teacherStu[full]=num;
    }
  }
  const count=Object.keys(teacherStu).length;
  if(!count)throw new Error('未解析到理科老师的有效答疑学员数');
  return {source:fileName,imported:new Date().toLocaleString('zh-CN',{hour12:false}),teacherStu,count,unmatched:[...unmatched]};
}

function parseTimeWorkbook(buf,fileName){
  const wb=XLSX.read(buf,{type:'array',cellDates:true});
  const sheets=wb.SheetNames.filter(s=>s!=='操作说明');
  const raw={};
  for(const sn of sheets){
    const ws=wb.Sheets[sn];if(!ws)continue;
    const rows=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:''});
    if(rows.length<2)continue;
    const hdr=rows[0].slice(1).map(c=>String(c).trim());
    for(let i=1;i<rows.length;i++){
      const lab=String(rows[i][0]||'').trim();
      if(!/^时效记录/.test(lab))continue;
      for(let c=0;c<hdr.length;c++){
        const name=hdr[c];if(!name||!(name in TIME_ALIAS))continue;
        const v=rows[i][c+1];
        let num=null;
        if(typeof v==='number') num=v;
        else if(v!==''&&v!=null){const m=String(v).trim().match(/^(\d+)\+?$/);if(m)num=+m[1];}
        if(num==null)continue; // 空值与文字备注剔除；0 计入平均；加号取前面数字
        (raw[name]=raw[name]||[]).push(num);
      }
    }
  }
  const teacherAvg={};let count=0;
  for(const alias in raw){
    const full=TIME_ALIAS[alias],vals=raw[alias];
    if(!vals.length)continue;
    teacherAvg[full]={avg:+(vals.reduce((x,y)=>x+y,0)/vals.length).toFixed(1),n:vals.length};count++;
  }
  if(!count)throw new Error('未解析到理科老师的有效时效记录');
  return {source:fileName,imported:new Date().toLocaleString('zh-CN',{hour12:false}),teacherAvg,count};
}
/* 老师等权：成员各自平均时长再求算术平均；无数据成员跳过 */
function timeAvgOf(names){
  const seg=timeSegData();
  const list=names.map(x=>seg&&seg.teacherAvg[x]).filter(Boolean);
  if(!list.length)return null;
  return +(list.reduce((s,x)=>s+x.avg,0)/list.length).toFixed(1);
}
function timeSquadRows(){
  return QA_TREE.leaders.map(l=>({name:l.name,v:timeAvgOf([l.name,...l.members])}))
    .filter(r=>r.v!=null).sort((a,b)=>a.v-b.v);
}
function timeLibRows(){
  return QA_GROUPS.map(g=>({name:g.name,v:timeAvgOf(qaGroupMembers(g.leaders))}))
    .filter(r=>r.v!=null).sort((a,b)=>a.v-b.v);
}
function hbarTime(id,rows){
  const c=chart(id);if(!c)return;
  c.setOption({
    tooltip:{trigger:'axis',axisPointer:{type:'shadow'},formatter:p=>{const r=rows[p[0].dataIndex];return `${r.name}<br/>平均答疑时长 ${r.v} 分钟`;}},
    grid:{...baseGrid,right:48,top:6,bottom:6,containLabel:true},
    xAxis:{type:'value',...axisStyle},
    yAxis:{type:'category',data:rows.map(r=>r.name),...axisStyle,axisLabel:{color:'#4a5168',fontSize:11},axisTick:{show:false},bandGap:'38%'},
    series:[{type:'bar',barMaxWidth:12,itemStyle:{color:'#2f54eb',borderRadius:[0,4,4,0]},
      data:rows.map(r=>r.v),label:{show:true,position:'right',color:'#9aa1b5',fontSize:10,formatter:p=>p.value+'′'}}]
  },true);
}
function renderQaTime(){
  const subS=$('subQaTimeSquad'),subL=$('subQaTimeLib');
  const seg=timeSegData();
  if(!seg||!seg.teacherAvg||!Object.keys(seg.teacherAvg).length){
    const tip=TIME_SEG==='9-12'?'9–12月时效表待导入':'数据待补充';
    subS.textContent=tip;subL.textContent=tip;
    qaPiePlaceholder('pieQaTimeSquad');qaPiePlaceholder('pieQaTimeLib');renderQaKpi();return;
  }
  const label=TIME_SEG_LABEL[TIME_SEG]||TIME_SEG_LABEL.all;
  subS.textContent=label;subL.textContent=label;
  hbarTime('pieQaTimeSquad',timeSquadRows());
  hbarTime('pieQaTimeLib',timeLibRows());
  renderQaKpi();
}

/* 登录门禁：前端静态校验，仅防普通访客；sessionStorage 记当次会话，关闭标签页重开需重登 */
const GATE_USER = '17269790613';
const GATE_PASS = 'im790613';
const GATE_KEY = 'wz_login';
function gatePassed(){ try{ return sessionStorage.getItem(GATE_KEY) === '1'; }catch(e){ return false; } }
function markGate(){ try{ sessionStorage.setItem(GATE_KEY, '1'); }catch(e){} }
function clearGate(){ try{ sessionStorage.removeItem(GATE_KEY); }catch(e){} }

function courseInfo(name){
  let stage='其他';
  if(/^(中考|初中)/.test(name)) stage='初中';
  else if(/^(高考|高中|初升高|艺考|职高)/.test(name)) stage='高中';
  let subject='其他';
  for(const s of SUBJECTS) if(name.includes(s)){subject=s;break;}
  if(/测试|勿动/.test(name)){stage='其他';subject='其他';}
  return {stage,subject};
}
function catOf(name){
  for(const c of ['中考','高考','初中','高中']) if(name.startsWith(c)) return c;
  return '其他';
}
function qaInfo(tag){
  const m=tag.match(/^(.*?)（(.+?)）$/);
  const person=m?m[1]:tag, inner=m?m[2]:'';
  let stage='其他';
  if(inner.startsWith('初中'))stage='初中'; else if(inner.startsWith('高中'))stage='高中';
  let subject='其他';
  for(const s of SUBJECTS) if(inner.includes(s)){subject=s;break;}
  return {person,stage,subject};
}
const svName=f=>f.replace(/-\d+-.*$/,'');
const svScope=f=>{const m=f.match(/-(文科|理科|全学科)$/);return m?m[1]:'';};
const isTest=(c,q,s)=>/测试|勿动/.test(c)||/^test/i.test(q)||s.startsWith('测试');
const isExpired=r=>!!r[9]&&r[9]<state.asOf;
function libOfSubjects(subs){
  const arr=[...subs].filter(s=>s!=='其他');
  if(!arr.length)return '文理兼';
  return arr.every(s=>LI.includes(s))?'理科':arr.every(s=>!LI.includes(s))?'文科':'文理兼';
}
/* 真实头像映射：看板标识 -> 头像文件名（存 assets/avatars/）；未配置的回退首字母彩色圆 */
const AVATAR_MAP={
  'Harry武':'Harry武.jpg','Logan王':'Logan王.jpg','Jeff冉':'Jeff冉.jpg','Yulia尹':'Yulia尹.jpg',
  'Larry唐':'Larry唐.jpg','Allen陈':'Allen陈.jpg','Bob徐':'Bob徐.jpg','Ryan刘':'Ryan刘.jpg','John吴':'John吴.jpg',
  'Wu吴':'Wu吴.jpg','Gao高':'Gao高.jpg','Mao毛':'Mao毛.jpg','Shen沈':'Shen沈.jpg','Jing景':'Jing景.jpg',
  'Si思':'Si思.jpg','Wang晓晨':'Wang晓晨.jpg','Tuan团':'Tuan团.jpg','Ella杨':'Ella杨.jpg','Ke可':'Ke可.jpg',
  'Wang馨悦':'Wang馨悦.jpg','Xu徐':'Xu徐.jpg','Mu木':'Mu木.jpg','Wang泽俊':'Wang泽俊.jpg','Xiao小鱼':'Xiao小鱼.jpg',
  'Xiao小璇':'Xiao小璇.jpg','Yang羊':'Yang羊.jpg','Lei雷':'Lei雷.jpg'
};
function avatar(name){
  const img=AVATAR_MAP[name];
  if(img)return `<img class="avatar" src="assets/avatars/${img}" alt="${name}">`;
  let h=0;for(const ch of name)h=(h*31+ch.charCodeAt(0))>>>0;
  const c=AV_COLORS[h%AV_COLORS.length];
  const ch=/^[A-Za-z]/.test(name)?name[0].toUpperCase():name[0];
  return `<span class="avatar" style="background:${c}">${ch}</span>`;
}

let mapNames=[];
/* 城市经纬度坐标：cityIdx -> [lng,lat]，来自本地市界 GeoJSON 的 center/centroid */
const cityCoord={};
function normProv(p){
  if(!p||p==='未知')return null;
  if(mapNames.includes(p))return p;
  const h=mapNames.find(n=>n.startsWith(p));if(h)return h;
  if(mapNames.includes(p+'省'))return p+'省';
  if(mapNames.includes(p+'市'))return p+'市';
  return null;
}
const CITY_SUFFIX=/市|地区|自治州|盟|壮族|回族|维吾尔|自治区|黎族|苗族|布依族|朝鲜族|哈尼族|傣族|景颇族|柯尔克孜|蒙古|彝族|藏族|侗族|瑶族|白族|土家族|哈萨克族|傈僳族|佤族|畲族|高山族|拉祜族|水族|东乡族|纳西族|彝族|布依族/g;
/* 从本地 __CITIES__ 提取各市坐标，按城市名匹配底表城市索引 */
function buildCityCoords(){
  Object.keys(cityCoord).forEach(k=>delete cityCoord[k]);
  const geo=window.__CITIES__||{};
  const gname={};
  for(const prov of Object.values(geo)){
    for(const f of (prov.features||[])){
      const nm=f.properties.name;const c=f.properties.center||f.properties.centroid;
      if(nm&&Array.isArray(c)&&c.length===2&&c[0]!=null)gname[nm]=[+c[0],+c[1]];
    }
  }
  const gNames=Object.keys(gname);
  for(let ci=0;ci<DATA.cities.length;ci++){
    const cn=DATA.cities[ci];if(!cn||cn==='未知')continue;
    if(gname[cn]){cityCoord[ci]=gname[cn];continue;}
    const cs=cn.replace(CITY_SUFFIX,'');let hit=null;
    for(const gn of gNames){
      const gs=gn.replace(CITY_SUFFIX,'');
      if(cn===gn||cs===gs||cn.startsWith(gs)||gn.startsWith(cs)){hit=gn;break;}
    }
    if(hit)cityCoord[ci]=gname[hit];
  }
}
function mapPaint(id,o){
  const el=$(id);
  if(!charts[id]&&(!el||el.offsetWidth===0||el.offsetHeight===0)){MAP_PENDING[id]=true;return;}
  const c=chart(id);if(!c)return;
  const hidden=!!o.hidePts;
  const series=[];
  if(o.cityPts&&o.cityPts.length){
    series.push({
      type:'scatter',coordinateSystem:'geo',geoIndex:0,z:2,
      itemStyle:hidden
        ?{color:'#3a3f4b',borderColor:'#fff',borderWidth:1,opacity:.7}
        :{borderColor:'#fff',borderWidth:1,opacity:.85},
      label:{show:false,fontSize:9,color:'#2b3140',position:'top',formatter:p=>p.data.name},
      data:o.cityPts.map(p=>{
        const cap=!!p.capital;
        const baseSize=5+Math.sqrt(Math.max(0,p.value[2]||0))/6;
        p.symbol=cap?'star':'circle';
        p.symbolSize=cap?(hidden?8:10):(hidden?1:baseSize);
        return {...p,label:{show:false}};
      })
    });
  }
  c.setOption({
    geo:{
      map:'china',roam:true,show:true,
      layoutCenter:['50%','52%'],layoutSize:'90%',
      label:{show:true,fontSize:10,color:'#5a6278'},
      emphasis:{label:{show:true,color:'#1d2433'},itemStyle:{areaColor:'#ffd666'}},
      itemStyle:{borderColor:'#8fa3c4',borderWidth:1.2,areaColor:o.dimColor||'#eee'},
      data:o.provData
    },
    axisPointer:{show:false},
    tooltip:{trigger:'item',formatter:o.tooltip},
    visualMap:{min:0,max:o.max,left:16,bottom:16,text:['高','低'],calculable:true,geoIndex:0,seriesIndex:hidden?[]:'all',inRange:{color:o.colors},textStyle:{color:'#7a8199'}},
    series
  },true);
}
/* 地图两级视图：省视图显省名藏市名；放大到城市视图后藏省名、显市名，避免两类标签混杂 */
const MAP_ZOOM_CITY=1.6;
const MAP_ZOOM_DEEP=2.2;
const MAP_ZOOM_CAP=1.3;
function syncMapLabels(c, cityPts){
  const opt=c.getOption();
  if(!opt||!opt.geo||!opt.geo[0])return;
  const zoom=opt.geo[0].zoom||1;
  const all=zoom>=MAP_ZOOM_CITY;
  const deep=zoom>=MAP_ZOOM_DEEP;
  // 字号弱缩放：平方根缓动，基准偏小、封顶后不再变大，避免放大后字暴涨
  const zf=Math.sqrt(Math.min(Math.max(zoom,1),2.0));
  const fsProv=Math.round(9*(0.85+0.15*zf));
  const fsCity=Math.round(8*(0.85+0.15*zf));
  const fsMinor=Math.round(7*(0.85+0.15*zf));
  // 标签层级：省名 → 首府（省会）→ 头部城市 → 其余城市；选中城市单独放大加粗高亮
  const gf=state.geoFocus;
  const selCity=gf.type==='city'?gf.ci:null;
  const data=cityPts.map(p=>{
    const isSel=selCity!=null&&p.ci===selCity;
    const show=p.capital?zoom>=MAP_ZOOM_CAP:(p.head?zoom>=MAP_ZOOM_CITY:deep);
    const fontSize=isSel?Math.round(fsCity+3):(p.capital?fsCity:(p.head?fsCity:fsMinor));
    const label={show:isSel?true:show,fontSize,position:'top',color:isSel?'#cf1322':'#2b3140',fontWeight:isSel?'bold':'normal'};
    const itemStyle=isSel?{color:'#cf1322',borderColor:'#fff',borderWidth:1.5,opacity:.95}:undefined;
    return {...p,label,itemStyle};
  });
  c.setOption({
    geo:[{label:{show:!all,fontSize:fsProv}}],
    series:[{data}]
  });
}

/* 大区划分（标准七大片区 + 港澳台；口径 A：按学员所在省归区） */
const REGIONS=[
  {name:'华东',provs:['上海市','江苏省','浙江省','安徽省','福建省','江西省','山东省']},
  {name:'华南',provs:['广东省','广西壮族自治区','海南省']},
  {name:'华中',provs:['河南省','湖北省','湖南省']},
  {name:'华北',provs:['北京市','天津市','河北省','山西省','内蒙古自治区']},
  {name:'西南',provs:['重庆市','四川省','贵州省','云南省','西藏自治区']},
  {name:'西北',provs:['陕西省','甘肃省','青海省','宁夏回族自治区','新疆维吾尔自治区']},
  {name:'东北',provs:['辽宁省','吉林省','黑龙江省']},
  {name:'港澳台',provs:['香港','澳门','台湾']},
];
const PROV2REGION={};REGIONS.forEach(r=>r.provs.forEach(p=>PROV2REGION[p]=r.name));
const regionOf=p=>(!p||p==='未知')?'未标注':(PROV2REGION[p]||'未标注');
/* 省会/首府城市：地图上用五角星单独标识，标签优先标注 */
const CAPITAL_CITIES=['北京市','天津市','上海市','重庆市','石家庄市','太原市','呼和浩特市','沈阳市','长春市','哈尔滨市','南京市','杭州市','合肥市','福州市','南昌市','济南市','郑州市','武汉市','长沙市','广州市','南宁市','海口市','成都市','贵阳市','昆明市','拉萨市','西安市','兰州市','西宁市','银川市','乌鲁木齐市','香港','澳门','台北市'];
const CAPITAL_SET=new Set(CAPITAL_CITIES.map(n=>n.replace(CITY_SUFFIX,'')));
const isCapital=name=>CAPITAL_SET.has((name||'').replace(CITY_SUFFIX,''));

let CINFO=[],QAINFO=[];
function rebuildMeta(){CINFO=DATA.courses.map(courseInfo);QAINFO=DATA.qas.map(qaInfo);}
function realMonths(){return DATA.months.map((m,i)=>({m,i})).filter(x=>x.m!=='未知');}
function filteredBase(){
  const unk=DATA.months.indexOf('未知');
  const full=state.from===0&&state.to===realMonths().length-1;
  const out=[];
  for(const r of DATA.recs){
    if(!state.includeTest&&r[8])continue;
    if(state.stage!=='all'&&CINFO[r[2]].stage!==state.stage)continue;
    if(r[1]===unk){if(!full)continue;}
    else if(r[1]<state.from||r[1]>state.to)continue;
    out.push(r);
  }
  return out;
}
function aggregate(){
  // 存量全集：仅剔测试与学段，不按月截断、不剔过期（对齐大网站服务中口径）
  const base=[];
  for(const r of DATA.recs){
    if(!state.includeTest&&r[8])continue;
    if(state.stage!=='all'&&CINFO[r[2]].stage!==state.stage)continue;
    base.push(r);
  }
  const expiredStu=new Set();let expiredRec=0;
  for(const r of base)if(isExpired(r)){expiredRec++;expiredStu.add(r[0]);}
  const recs=state.onlyValid?base.filter(r=>!isExpired(r)):base;
  const rm=realMonths();
  const months=rm.filter(x=>x.i>=state.from&&x.i<=state.to);
  const mPos={};months.forEach((x,k)=>mPos[x.i]=k);
  const nM=months.length;
  const A={recs,base,months,nM,expiredStu,expiredRec,
    students:new Set(),qaPersons:new Set(),svPersons:new Set(),provs:new Set(),cities:new Set(),
    monthRec:Array.from({length:nM},()=>({'初中':0,'高中':0,'其他':0})),
    monthNew:Array.from({length:nM},()=>({'初中':0,'高中':0,'其他':0})),
    monthReport:Array.from({length:nM},()=>new Set()),
    monthOldFlow:new Array(nM).fill(0), monthOldStock:new Array(nM).fill(0),
    firstMonth:new Map(),firstStage:new Map(),
    course:{},prov:{},city:{},grade:{},qa:{},sv:{},qaSubj:{},qaLib:{},agent:{},shop:{},
    region:{},provAgent:{},agentProv:{},agentCity:{}};
  const bucket=(o,k)=>o[k]||(o[k]={rec:0,stu:new Set()});
  const pAgg=(o,k)=>o[k]||(o[k]={rec:0,stu:new Set(),subjects:new Set(),stages:new Set(),mRec:new Array(nM).fill(0),mStu:Array.from({length:nM},()=>new Set())});
  for(const r of recs){
    const [sid,m,c,q,s,p,ci,g]=r;
    const stage=CINFO[c].stage,qa=QAINFO[q],svn=svName(DATA.svs[s]);
    A.students.add(sid);A.qaPersons.add(qa.person);A.svPersons.add(svn);
    if(DATA.provs[p]!=='未知')A.provs.add(DATA.provs[p]);
    if(DATA.cities[ci]!=='未知')A.cities.add(DATA.cities[ci]);
    const k=mPos[m];
    if(k!=null){A.monthRec[k][stage]++;A.monthReport[k].add(sid);}
    if(k!=null&&(!A.firstMonth.has(sid)||m<A.firstMonth.get(sid))){A.firstMonth.set(sid,m);A.firstStage.set(sid,stage);}
    const cb=bucket(A.course,c);cb.rec++;cb.stu.add(sid);
    const pb=bucket(A.prov,p);pb.rec++;pb.stu.add(sid);
    const cib=bucket(A.city,ci);cib.rec++;cib.stu.add(sid);
    const gb=bucket(A.grade,DATA.grades[g]);gb.rec++;gb.stu.add(sid);
    const qaA=pAgg(A.qa,qa.person);qaA.rec++;qaA.stu.add(sid);qaA.subjects.add(qa.subject);qaA.stages.add(qa.stage);
    if(k!=null){qaA.mRec[k]++;qaA.mStu[k].add(sid);}
    const qs=A.qaSubj[qa.person]||(A.qaSubj[qa.person]={});
    const qsb=qs[qa.subject]||(qs[qa.subject]={rec:0,stu:new Set(),stage:qa.stage});qsb.rec++;qsb.stu.add(sid);
    const svA=pAgg(A.sv,svn);svA.rec++;svA.stu.add(sid);svA.subjects.add(svScope(DATA.svs[s]));
    if(k!=null){svA.mRec[k]++;svA.mStu[k].add(sid);}
    if(r[10]!=null){
      const agA=pAgg(A.agent,DATA.agents[r[10]]);agA.rec++;agA.stu.add(sid);
      agA.shops=(agA.shops||new Set());agA.shops.add(DATA.shops[r[11]]);
      agA.provs=(agA.provs||new Set());agA.provs.add(DATA.provs[p]);
      agA.cities=(agA.cities||new Set());agA.cities.add(DATA.cities[r[6]]);
      agA.courses=(agA.courses||new Set());agA.courses.add(DATA.courses[c]);
      agA.courseRec=(agA.courseRec||{});agA.courseRec[c]=(agA.courseRec[c]||0)+1;
      if(k!=null){agA.mRec[k]++;agA.mStu[k].add(sid);}
      const shA=pAgg(A.shop,DATA.shops[r[11]]);shA.rec++;shA.stu.add(sid);
      shA.agents=(shA.agents||new Set());shA.agents.add(DATA.agents[r[10]]);
      shA.provs=(shA.provs||new Set());shA.provs.add(DATA.provs[p]);
      if(k!=null){shA.mRec[k]++;shA.mStu[k].add(sid);}
      const provName=DATA.provs[p],agName=DATA.agents[r[10]],shopName=DATA.shops[r[11]];
      const rg=regionOf(provName);
      const rgA=A.region[rg]||(A.region[rg]={rec:0,stu:new Set(),agents:new Set(),shops:new Set(),provs:new Set()});
      rgA.rec++;rgA.stu.add(sid);rgA.agents.add(agName);rgA.shops.add(shopName);rgA.provs.add(provName);
      const pa=A.provAgent[provName]||(A.provAgent[provName]={rec:0,stu:new Set(),agents:new Set()});
      pa.rec++;pa.stu.add(sid);pa.agents.add(agName);
      const apKey=agName+'||'+provName;
      const ap=A.agentProv[apKey]||(A.agentProv[apKey]={rec:0,stu:new Set()});
      ap.rec++;ap.stu.add(sid);
      const acb=A.agentCity[r[6]]||(A.agentCity[r[6]]={rec:0,stu:new Set(),agents:new Set(),provs:new Set()});
      acb.rec++;acb.stu.add(sid);acb.agents.add(agName);acb.provs.add(provName);
    }
  }
  for(const [sid,m] of A.firstMonth){const k=mPos[m];if(k!=null)A.monthNew[k][A.firstStage.get(sid)]++;}
  let run=0;
  for(let k=0;k<nM;k++){
    const nw=A.monthNew[k]['初中']+A.monthNew[k]['高中']+A.monthNew[k]['其他'];
    A.monthOldStock[k]=run;run+=nw;
    A.monthOldFlow[k]=Math.max(0,A.monthReport[k].size-nw);
  }
  for(const [person,p] of Object.entries(A.qa))A.qaLib[person]=libOfSubjects(p.subjects);
  A.latest=null;
  for(let k=nM-1;k>=0;k--){const t=A.monthRec[k]['初中']+A.monthRec[k]['高中']+A.monthRec[k]['其他'];if(t>0){A.latest=k;break;}}
  return A;
}
const val=(b,metric)=>metric==='rec'?b.rec:b.stu.size;
const totalNew=A=>A.monthNew.map(x=>x['初中']+x['高中']+x['其他']);
const totalRec=A=>A.monthRec.map(x=>x['初中']+x['高中']+x['其他']);

/* charts */
const charts={};
const MAP_PENDING={};
let AGENT_CITY_PTS=[];
let AGENT_ZR_HANDLERS=null;
let REGION_ZR_HANDLERS=null;
let LAST_AGENT_A=null;
let ZOOM_CHART=null;
function chart(id){const el=$(id);if(!el)return null;if(!charts[id]){const w=el.offsetWidth||0,h=el.offsetHeight||0;charts[id]=echarts.init(el,null,w&&h?{width:w,height:h}:undefined);}return charts[id];}
const baseGrid={left:8,right:30,top:34,bottom:8,containLabel:true};
const axisStyle={axisLine:{lineStyle:{color:'#d5dae6'}},axisLabel:{color:'#7a8199'},splitLine:{lineStyle:{color:'#eef1f7'}}};
const line=(name,data,color,axis,label)=>({name,type:'line',smooth:true,symbol:'circle',symbolSize:4,yAxisIndex:axis||0,lineStyle:{width:2,color},itemStyle:{color},data,label:label?{show:true,position:'top',fontSize:9,color:'#7a8199',formatter:p=>fmt(p.value)}:undefined});

function renderStudents(A){
  const labels=A.months.map(x=>x.m);
  const old=state.mixMode==='stock'?A.monthOldStock:A.monthOldFlow;
  const oldName=state.mixMode==='stock'?'老学员(存量)':'老学员(当月复报)';
  const tot=totalNew(A).map((v,k)=>v+old[k]);
  $('mixSub').textContent=state.mixMode==='stock'
    ?'老学员 = 截至上月已报名累计（存量）；总量线 = 新增 + 老 = 累计学员（当月最终值）。'
    :'老学员 = 之前报过且本月再报（复报）；总量线 = 新增 + 老 = 当月报课学员。';
  chart('chartStudents').setOption({
    tooltip:{trigger:'axis'},legend:{top:0,textStyle:{color:'#7a8199'}},grid:baseGrid,
    xAxis:{type:'category',data:labels,...axisStyle,axisLabel:{color:'#7a8199',rotate:40,fontSize:10}},
    yAxis:{type:'value',...axisStyle},
    series:[
      {name:'新增学员',type:'bar',stack:'s',itemStyle:{color:'#2f54eb'},data:totalNew(A),barMaxWidth:20},
      {name:oldName,type:'bar',stack:'s',itemStyle:{color:'#91caff'},data:old,barMaxWidth:20},
      line('总量',tot,'#fa8c16',0,true)
    ]},true);
}
function renderSubjects(A){
  const labels=A.months.map(x=>x.m);
  const series=STAGES.map(st=>({name:'科目数·'+st,type:'bar',stack:'r',itemStyle:{color:SCOLOR[st]},data:A.monthRec.map(x=>x[st]),barMaxWidth:20}));
  series.push(line('科目总量',totalRec(A),'#8c8c8c',0,true));
  chart('chartSubjects').setOption({tooltip:{trigger:'axis'},legend:{top:0,textStyle:{color:'#7a8199'}},grid:baseGrid,xAxis:{type:'category',data:labels,...axisStyle,axisLabel:{color:'#7a8199',rotate:40,fontSize:10}},yAxis:{type:'value',...axisStyle},series},true);
}
function renderGrade(A){
  const gs=GRADE_ORDER.filter(g=>A.grade[g]);
  chart('chartGrade').setOption({tooltip:{trigger:'axis'},grid:baseGrid,xAxis:{type:'category',data:gs,...axisStyle,axisLabel:{color:'#7a8199',rotate:40,fontSize:10}},yAxis:{type:'value',...axisStyle},series:[{type:'bar',barMaxWidth:26,itemStyle:{color:'#2f54eb',borderRadius:[4,4,0,0]},data:gs.map(g=>A.grade[g].stu.size),label:{show:true,position:'top',color:'#7a8199',fontSize:10}}]},true);
}
function catFilter(name){return state.productCat==='all'||catOf(name)===state.productCat;}
function renderProduct(A){
  const rows=Object.entries(A.course).filter(([i])=>catFilter(DATA.courses[i])).map(([i,b])=>({i:+i,name:DATA.courses[i],v:val(b,state.metric)})).sort((a,b)=>b.v-a.v).slice(0,20).reverse();
  hbar('chartProduct',rows,SOFT.blue,name=>{const r=rows.find(x=>x.name===name);if(r)productRegionDrill(r.i);});
}
function renderMap(A,id,withCities){
  if(!mapNames.length)return;
  const focus=id==='chartMap'?state.regionMapFocus:'all';
  const focusProvs=focus==='all'?null:new Set((REGIONS.find(r=>r.name===focus)||{}).provs||[]);
  const inFocus=provName=>!focusProvs||focusProvs.has(normProv(provName));
  const provData=[];
  for(const [p,b] of Object.entries(A.prov)){const n=normProv(DATA.provs[p]);if(n&&inFocus(DATA.provs[p]))provData.push({name:n,value:val(b,state.metric),prov:+p});}
  let cityPts=[];
  if(withCities){
    for(const [ci,b] of Object.entries(A.city)){
      const coord=cityCoord[+ci];if(!coord)continue;
      cityPts.push({name:DATA.cities[+ci],value:[coord[0],coord[1],val(b,state.metric)],ci:+ci,capital:isCapital(DATA.cities[+ci])});
    }
    cityPts.sort((a,b)=>b.value[2]-a.value[2]);
    cityPts.forEach((p,i)=>p.head=i<TOP_CITY_LABEL);
  }
  const max=Math.max(1,...provData.map(x=>x.value),...cityPts.map(x=>x.value[2]));
  const unit=state.metric==='rec'?' 科目':' 名学员';
  mapPaint(id,{provData,max,colors:['#e8edff','#9db4ff','#2f54eb','#1d39c4'],cityPts,cityColor:'#2f54eb',cityLabel:false,
    tooltip:p=>{
      if(p.seriesType==='scatter')return p.name+'：'+fmt(p.value[2])+unit+'<br/>点击查看产品与城市';
      return p.name+'：'+fmt(p.value||0)+unit;
    }});
  const c=charts[id];if(!c)return;
  c.off('click');
  c.on('click',p=>{
    if(id!=='chartMap')return;
    if(p.seriesType==='scatter'&&p.data&&p.data.ci!=null){setRegionFocus({type:'city',ci:p.data.ci,cityName:p.data.name});return;}
    const row=provData.find(x=>x.name===p.name);
    if(row)setRegionFocus({type:'prov',provName:DATA.provs[row.prov]});
    else if(p.componentType!=='series')setRegionFocus({type:'all'});
  });
  c.off('roam');c.off('georoam');
  const sync=()=>syncMapLabels(c,cityPts);
  c.on('roam',sync);c.on('georoam',sync);sync();
  if(id==='chartMap'){
    let zrDown=null;
    const zr=(typeof c.getZr==='function')?c.getZr():null;
    if(zr){
      if(REGION_ZR_HANDLERS){const h=REGION_ZR_HANDLERS;h.zr.off('mousedown',h.onDown);h.zr.off('click',h.onBlank);}
      const onDown=e=>{zrDown=[e.offsetX,e.offsetY];};
      const onBlank=e=>{
        if(e.target)return;
        if(zrDown){const dx=e.offsetX-zrDown[0],dy=e.offsetY-zrDown[1];if(Math.hypot(dx,dy)>5)return;}
        if(state.regionFocusGeo.type!=='all')setRegionFocus({type:'all'});
      };
      zr.off('mousedown',onDown);zr.off('click',onBlank);
      zr.on('mousedown',onDown);zr.on('click',onBlank);
      REGION_ZR_HANDLERS={zr,onDown,onBlank};
    }
  }
}
function hbar(id,rows,color,clickable){
  const c=chart(id); if(!c)return;
  c.setOption({tooltip:{trigger:'axis',axisPointer:{type:'shadow'}},grid:{...baseGrid,right:55,top:6,bottom:6,containLabel:true},
    xAxis:{type:'value',...axisStyle},yAxis:{type:'category',data:rows.map(r=>r.name),...axisStyle,axisLabel:{color:'#4a5168',fontSize:11},axisTick:{show:false},bandGap:'38%'},
    series:[{type:'bar',barMaxWidth:8,itemStyle:{color,borderRadius:[0,4,4,0]},data:rows.map(r=>r.v),label:{show:true,position:'right',color:'#9aa1b5',fontSize:10}}]},true);
  c.off('click');
  if(clickable)c.on('click',p=>clickable(p.name));
}
function renderRegionProvList(A){
  const rows=Object.entries(A.prov).filter(([p])=>DATA.provs[p]!=='未知')
    .map(([p,b])=>({name:DATA.provs[+p],v:val(b,state.metric),p:+p}))
    .sort((a,b)=>b.v-a.v);
  renderRankList('regionProvList',rows,r=>setRegionFocus({type:'prov',provName:r.name}));
}
function renderRegionCityList(A){
  const rows=Object.entries(A.city).filter(([i])=>DATA.cities[i]!=='未知')
    .map(([i,b])=>({name:DATA.cities[+i],v:val(b,state.metric),i:+i}))
    .sort((a,b)=>b.v-a.v);
  renderRankList('regionCityList',rows,r=>setRegionFocus({type:'city',ci:r.i,cityName:r.name}));
}
function renderRegionKpi(A){
  $('rKpiStuN').textContent=fmt(A.students.size);
  $('rKpiProvN').textContent=fmt(A.provs.size);
  $('rKpiCityN').textContent=fmt(A.cities.size);
  $('rKpiRecN').textContent=fmt(A.recs.length);
  if(LASTA.latest!=null){
    $('rKpiNewT').textContent=LASTA.months[LASTA.latest].m+' 新增学员';
    const nn=LASTA.monthNew[LASTA.latest];
    $('rKpiNewN').textContent=fmt(nn['初中']+nn['高中']+nn['其他']);
  }else{$('rKpiNewN').textContent='0';}
}
function renderRegionBar(A){
  const agg={};
  for(const r of A.recs){
    const rg=regionOf(DATA.provs[r[5]]);
    const b=agg[rg]||(agg[rg]={rec:0,stu:new Set()});
    b.rec++;b.stu.add(r[0]);
  }
  const focus=state.regionMapFocus;
  const rows=REGIONS.map(r=>({name:r.name,rec:(agg[r.name]||{rec:0}).rec,stu:(agg[r.name]||{stu:new Set()}).stu}))
    .concat(Object.entries(agg).filter(([k])=>!REGIONS.find(x=>x.name===k)).map(([k,b])=>({name:k,rec:b.rec,stu:b.stu})))
    .sort((a,b)=>val(b,state.metric)-val(a,state.metric));
  const data=rows.map(r=>({name:r.name,value:val(r,state.metric),
    itemStyle:{color:focus==='all'||r.name===focus?'#13c2c2':'#d4dbe8',borderRadius:[0,4,4,0]}}));
 chart('chartRegion').setOption({
    tooltip:{trigger:'axis',axisPointer:{type:'shadow'},formatter:p=>{const r=rows[p[0].dataIndex];return `${r.name}<br/>学员 ${fmt(r.stu.size)} · 科目 ${fmt(r.rec)}`;}},
    grid:{...baseGrid},xAxis:{type:'value',...axisStyle},
    yAxis:{type:'category',data:rows.map(r=>r.name),...axisStyle,axisLabel:{color:'#4a5168',fontSize:11},axisTick:{show:false},bandGap:'32%'},
    series:[{type:'bar',barMaxWidth:16,cursor:'pointer',data,label:{show:true,position:'right',color:'#7a8199',fontSize:11}}]},true);
  const c=charts['chartRegion'];if(!c)return;
  c.off('click');
  c.on('click',p=>{
    const name=rows[p.dataIndex].name;
    state.regionMapFocus=(state.regionMapFocus===name?'all':name);
    renderRegionBar(A);renderMap(LAST_REGION_A||A,'chartMap',true);
  });
}
/* 学员地区：按省/市聚焦派生过滤聚合 */
function regionA(baseA){
  const gf=state.regionFocusGeo;
  const pick=r=>{
    if(gf.type==='all')return true;
    if(gf.type==='prov')return DATA.provs[r[5]]===gf.provName;
    return r[6]===gf.ci;
  };
  const recs=baseA.recs.filter(pick);
  const A={months:baseA.months,nM:baseA.nM,recs,students:new Set(),
    prov:{},city:{},grade:{},course:{},region:{},provs:new Set(),cities:new Set()};
  for(const r of recs){
    const sid=r[0];A.students.add(sid);
    const pb=A.prov[r[5]]||(A.prov[r[5]]={rec:0,stu:new Set()});pb.rec++;pb.stu.add(sid);
    const cb=A.city[r[6]]||(A.city[r[6]]={rec:0,stu:new Set()});cb.rec++;cb.stu.add(sid);
    const gk=DATA.grades[r[7]];const gb=A.grade[gk]||(A.grade[gk]={rec:0,stu:new Set()});gb.rec++;gb.stu.add(sid);
    const ctb=A.course[r[2]]||(A.course[r[2]]={rec:0,stu:new Set()});ctb.rec++;ctb.stu.add(sid);
    const rg=regionOf(DATA.provs[r[5]]);const rgA=A.region[rg]||(A.region[rg]={rec:0,stu:new Set()});rgA.rec++;rgA.stu.add(sid);
    if(DATA.provs[r[5]]!=='未知')A.provs.add(DATA.provs[r[5]]);
    if(DATA.cities[r[6]]!=='未知')A.cities.add(DATA.cities[r[6]]);
  }
  return A;
}
function setRegionFocus(gf){
  const cur=state.regionFocusGeo;
  const same=gf.type==='prov'&&cur.type==='prov'&&cur.provName===gf.provName
    || gf.type==='city'&&cur.type==='city'&&cur.ci===gf.ci;
  state.regionFocusGeo=same?{type:'all'}:gf;
  refreshRegionPanels();
}
function refreshRegionPanels(){
  const rA=regionA(LASTA);LAST_REGION_A=rA;
  renderRegionKpi(rA);renderRegionProvList(rA);renderRegionCityList(rA);renderRegionBar(rA);
  renderRegionTable(rA);renderRegionPies(rA);
  paintRegionFocus();
}
function paintRegionFocus(){
  const c=charts['chartMap'];if(!c)return;
  const gf=state.regionFocusGeo;const def='#f2f4f8';
  let regions=[];
  if(REGION_HL){regions.push({name:REGION_HL,itemStyle:{areaColor:def,borderColor:'#8fa3c4',borderWidth:1.2},label:{show:true,fontWeight:'normal',color:'#5a6278'}});REGION_HL=null;}
  let n=null;
  if(gf.type==='prov')n=normProv(gf.provName);
  else if(gf.type==='city'){const rec=LASTA.recs.find(r=>r[6]===gf.ci);if(rec)n=normProv(DATA.provs[rec[5]]);}
  if(n){REGION_HL=n;regions.push({name:n,itemStyle:{areaColor:'#ffe58f',borderColor:'#faad14',borderWidth:1.5},label:{show:true,fontWeight:'bold',color:'#1d2433'}});}
  if(regions.length)c.setOption({geo:[{regions}]});
}
/* 地区明细表 */
function buildMonth(recs,A){
  const mRec=Array.from({length:A.nM},()=>0);const mStu=Array.from({length:A.nM},()=>new Set());
  const mPos={};A.months.forEach((x,k)=>mPos[x.i]=k);
  for(const r of recs){const k=mPos[r[1]];if(k==null)continue;mRec[k]++;mStu[k].add(r[0]);}
  return {mRec,mStu};
}
function renderRegionTable(rA){
  const agg={};
  for(const r of rA.recs){
    const key=r[5]+'||'+r[6];
    const b=agg[key]||(agg[key]={p:r[5],ci:r[6],rec:0,stu:new Set()});
    b.rec++;b.stu.add(r[0]);
  }
  let rows=Object.values(agg).map(b=>({prov:DATA.provs[b.p],city:DATA.cities[b.ci],p:b.p,ci:b.ci,rec:b.rec,stu:b.stu.size,region:regionOf(DATA.provs[b.p])}))
    .filter(x=>x.prov!=='未知'&&x.city!=='未知');
  const provs=[...new Set(rows.map(x=>x.prov).filter(x=>x&&x!=='未知'))].sort((a,b)=>a.localeCompare(b,'zh'));
  const cities=[...new Set(rows.map(x=>x.city).filter(x=>x&&x!=='未知'))].sort((a,b)=>a.localeCompare(b,'zh'));
  if(state.regionTableProv!=='all')rows=rows.filter(x=>x.prov===state.regionTableProv);
  if(state.regionTableCity!=='all')rows=rows.filter(x=>x.city===state.regionTableCity);
  const s=state.regionTableSort,d=s.dir;
  rows.sort((a,b)=>{
    if(s.key==='prov')return d*a.prov.localeCompare(b.prov,'zh');
    if(s.key==='city')return d*a.city.localeCompare(b.city,'zh');
    if(s.key==='region')return d*a.region.localeCompare(b.region,'zh');
    return d*((a[s.key]||0)-(b[s.key]||0));
  });
  const tool=$('regionTableTool');
  if(tool){
    tool.innerHTML='<label>省份</label><select id="regionProvSel"><option value="all">全部省份</option>'+provs.map(p=>`<option${p===state.regionTableProv?' selected':''}>${p}</option>`).join('')+'</select>'+
      '<label>城市</label><select id="regionCitySel"><option value="all">全部城市</option>'+cities.map(c=>`<option${c===state.regionTableCity?' selected':''}>${c}</option>`).join('')+'</select>'+
      '<span class="hint">共 '+rows.length+' 个省 / 市组合</span>';
    $('regionProvSel').addEventListener('change',e=>{state.regionTableProv=e.target.value;renderRegionTable(LAST_REGION_A);});
    $('regionCitySel').addEventListener('change',e=>{state.regionTableCity=e.target.value;renderRegionTable(LAST_REGION_A);});
  }
  const th=(k,label,num)=>`<th${num?' class="num"':''} data-k="${k}" style="cursor:pointer">${label}${arrow(s,k)}</th>`;
  $('regionTable').innerHTML='<thead><tr>'+th('prov','省份')+th('city','城市')+th('region','大区')+th('stu','学员数',1)+th('rec','科目数',1)+'</tr></thead><tbody>'+
    rows.map(x=>`<tr class="clickable" data-key="${x.p}||${x.ci}"><td><span class="expander" data-key="${x.p}||${x.ci}">月度 ▸</span>${x.prov}</td><td>${x.city}</td><td>${x.region}</td><td class="num">${fmt(x.stu)}</td><td class="num">${fmt(x.rec)}</td></tr>`).join('')+'</tbody>';
}
/* 结构占比饼图 */
const PIE_PALETTE=['#2f54eb','#13c2c2','#7d9bff','#5fc9c2','#b48ce8','#f5a97f','#36cfc9','#95a5c7','#f6c343','#722ed1','#bbb'];
function cityTier(n){if(n<=10)return '1-10';if(n<=50)return '11-50';if(n<=100)return '51-100';if(n<=300)return '101-300';return '300+';}
function regionPie(id,data,onClick){
  const c=chart(id);if(!c)return;
  c.setOption({
    tooltip:{trigger:'item',formatter:p=>`${p.name}<br/>${fmt(p.value)} · 占比 ${p.percent}%`},
    legend:{bottom:0,textStyle:{color:'#7a8199',fontSize:10},itemWidth:10,itemHeight:10},
    series:[{type:'pie',radius:['36%','60%'],center:['50%','42%'],avoidLabelOverlap:true,
      itemStyle:{borderColor:'#fff',borderWidth:2},label:{show:true,fontSize:10,color:'#4a5168',formatter:p=>p.percent+'%'},data}]
  },true);
  if(onClick){c.off('click');c.on('click',p=>{if(p.componentType==='series'&&p.name!=null)onClick(p.name);});}
}
function renderRegionPies(rA){
  const gradeRows=Object.entries(rA.grade).map(([k,b])=>({name:k,value:val(b,state.metric)})).filter(x=>x.value>0).sort((a,b)=>b.value-a.value);
  regionPie('pieGrade',gradeRows.map((x,i)=>({...x,itemStyle:{color:PIE_PALETTE[i%PIE_PALETTE.length]}})),n=>regionPieDetail('grade',n));
  const regionRows=Object.entries(rA.region).map(([k,b])=>({name:k,value:val(b,state.metric)})).filter(x=>x.value>0).sort((a,b)=>b.value-a.value);
  regionPie('pieRegion',regionRows.map((x,i)=>({...x,itemStyle:{color:PIE_PALETTE[i%PIE_PALETTE.length]}})),n=>regionPieDetail('region',n));
  const subjAgg={};
  Object.entries(rA.course).forEach(([c,b])=>{const sj=CINFO[c].subject;subjAgg[sj]=(subjAgg[sj]||0)+val(b,state.metric);});
  const subjRows=Object.entries(subjAgg).map(([k,v])=>({name:k,value:v})).filter(x=>x.value>0).sort((a,b)=>b.value-a.value);
  regionPie('pieSubject',subjRows.map((x,i)=>({...x,itemStyle:{color:PIE_PALETTE[i%PIE_PALETTE.length]}})),n=>regionPieDetail('subject',n));
  const TIER=['1-10','11-50','51-100','101-300','300+'];
  const tierAgg={};TIER.forEach(t=>tierAgg[t]=0);
  Object.values(rA.city).forEach(b=>{const t=cityTier(b.stu.size);tierAgg[t]=(tierAgg[t]||0)+1;});
  const tierRows=TIER.map(t=>({name:t,value:tierAgg[t]||0})).filter(x=>x.value>0);
  regionPie('pieCityTier',tierRows.map((x,i)=>({...x,itemStyle:{color:PIE_PALETTE[i%PIE_PALETTE.length]}})),n=>regionPieDetail('cityTier',n));
}
/* 饼图扇区明细：放大图 + 该分类明细清单 */
function pieDetailModal(title,sub,origId,headers,rows,bind){
  const html='<div class="zoom-chart sm" id="zoomChart"></div>'+
    '<div class="pie-detail"><div class="dtitle">'+sub+'</div><div class="dlist"><table><thead><tr>'+
    headers.map(h=>`<th class="${h.num?'num':''}">${h.label}</th>`).join('')+'</tr></thead><tbody>'+
    rows.map((r,i)=>`<tr class="clickable" data-i="${i}">${r.cells}</tr>`).join('')+'</tbody></table></div></div>';
  openModal(title,'点击清单行可下钻；关闭返回原视图',html,null);
  const src=charts[origId];
  if(src){const zc=echarts.init($('zoomChart'));zc.setOption(src.getOption());ZOOM_CHART=zc;}
  if(bind)$('mBody').querySelectorAll('tr[data-i]').forEach(tr=>tr.addEventListener('click',()=>bind(rows[+tr.dataset.i])));
}
function aggRecs(recs,keyOf){
  const m={};
  for(const r of recs){
    const k=keyOf(r);if(k==null)continue;
    const b=m[k]||(m[k]={rec:0,stu:new Set()});b.rec++;b.stu.add(r[0]);
  }
  return m;
}
/* 学员地区饼图明细 */
function regionPieDetail(kind,name){
  const A=LAST_REGION_A||LASTA;
  const num=v=>fmt(v);
  if(kind==='grade'){
    const recs=A.recs.filter(r=>DATA.grades[r[7]]===name);
    const m=aggRecs(recs,r=>DATA.provs[r[5]]);
    const rows=Object.entries(m).map(([prov,b])=>({prov,stu:b.stu.size,rec:b.rec,cells:`<td>${prov}</td><td class="num">${num(b.stu.size)}</td><td class="num">${num(b.rec)}</td>`}))
      .sort((a,b)=>b.stu-a.stu);
    pieDetailModal('年级结构 · '+name,'省份分布（'+rows.length+' 个省级区域）','pieGrade',
      [{label:'省份'},{label:'学员数',num:1},{label:'科目数',num:1}],rows,
      r=>{closeModal();setRegionFocus({type:'prov',provName:r.prov});});
  }else if(kind==='region'){
    const recs=A.recs.filter(r=>regionOf(DATA.provs[r[5]])===name);
    const m={};
    for(const r of recs){const ci=r[6];const b=m[ci]||(m[ci]={prov:DATA.provs[r[5]],rec:0,stu:new Set()});b.rec++;b.stu.add(r[0]);}
    const rows=Object.entries(m).map(([ci,b])=>({ci,city:DATA.cities[ci],prov:b.prov,stu:b.stu.size,rec:b.rec,cells:`<td>${b.prov}</td><td>${DATA.cities[ci]}</td><td class="num">${num(b.stu.size)}</td><td class="num">${num(b.rec)}</td>`}))
      .sort((a,b)=>b.stu-a.stu);
    pieDetailModal('大区结构 · '+name,'城市分布（'+rows.length+' 个城市）','pieRegion',
      [{label:'省份'},{label:'城市'},{label:'学员数',num:1},{label:'科目数',num:1}],rows,
      r=>{closeModal();setRegionFocus({type:'city',ci:r.ci,cityName:r.city});});
  }else if(kind==='subject'){
    const recs=A.recs.filter(r=>CINFO[r[2]].subject===name);
    const m=aggRecs(recs,r=>DATA.courses[r[2]]);
    const rows=Object.entries(m).map(([c,b])=>({course:c,stu:b.stu.size,rec:b.rec,cells:`<td>${c}</td><td class="num">${num(b.stu.size)}</td><td class="num">${num(b.rec)}</td>`}))
      .sort((a,b)=>b.rec-a.rec);
    pieDetailModal('科目大类结构 · '+name,'产品课程清单（'+rows.length+' 门课程）','pieSubject',
      [{label:'产品（课程名）'},{label:'学员数',num:1},{label:'科目数',num:1}],rows,null);
  }else{
    const m={};
    for(const [ci,b] of Object.entries(A.city)){if(cityTier(b.stu.size)!==name)continue;m[ci]={city:DATA.cities[ci],stu:b.stu.size,rec:b.rec};}
    const rows=Object.entries(m).map(([ci,b])=>({ci,city:b.city,stu:b.stu.size,rec:b.rec,cells:`<td>${b.city}</td><td class="num">${num(b.stu.size)}</td><td class="num">${num(b.rec)}</td>`}))
      .sort((a,b)=>b.stu-a.stu);
    pieDetailModal('城市规模档位 · '+name,'城市清单（'+rows.length+' 个城市）','pieCityTier',
      [{label:'城市'},{label:'学员数',num:1},{label:'科目数',num:1}],rows,
      r=>{closeModal();setRegionFocus({type:'city',ci:r.ci,cityName:r.city});});
  }
}
/* 代理端饼图明细 */
function shopCountTier(n){if(n<=0)return '0';if(n===1)return '1';if(n===2)return '2';if(n<=5)return '3-5';return '6+';}
function agentPieDetail(kind,name){
  const A=LAST_AGENT_A||LASTA;
  const num=v=>fmt(v);
  if(kind==='region'){
    const agents=(A.region[name]&&[...A.region[name].agents])||[];
    const rows=agents.map(ag=>{const b=A.agent[ag];if(!b)return null;const sp=agentSplit(ag);
      return {ag,stu:b.stu.size,shops:b.shops.size,prov:b.provs.size,cells:`<td>${avatar(sp.short)}${sp.short}${sp.code?`<span style="color:var(--muted);font-size:11px"> · ${sp.code}</span>`:''}</td><td class="num">${num(b.stu.size)}</td><td class="num">${b.shops.size}</td><td class="num">${b.provs.size}</td>`};})
      .filter(Boolean).sort((a,b)=>b.stu-a.stu);
    pieDetailModal('大区结构 · '+name,'代理清单（'+rows.length+' 家）','pieAgentRegion',
      [{label:'代理'},{label:'学员数',num:1},{label:'门店数',num:1},{label:'覆盖省份',num:1}],rows,
      r=>agentDrill(r.ag));
  }else if(kind==='layer'){
    const rows=Object.entries(A.agent).filter(([,b])=>agentLayer(b.stu.size)===name).map(([ag,b])=>{const sp=agentSplit(ag);
      return {ag,stu:b.stu.size,shops:b.shops.size,cells:`<td>${avatar(sp.short)}${sp.short}${sp.code?`<span style="color:var(--muted);font-size:11px"> · ${sp.code}</span>`:''}</td><td class="num">${num(b.stu.size)}</td><td class="num">${b.shops.size}</td>`};})
      .sort((a,b)=>b.stu-a.stu);
    pieDetailModal('代理分层 · '+name,'代理清单（'+rows.length+' 家）','pieAgentLayer',
      [{label:'代理'},{label:'学员数',num:1},{label:'门店数',num:1}],rows,r=>agentDrill(r.ag));
  }else if(kind==='shopTier'){
    const rows=Object.entries(A.shop).filter(([,b])=>cityTier(b.stu.size)===name).map(([sh,b])=>{
      const ags=[...(b.agents||[])].join('、');
      return {sh,stu:b.stu.size,cells:`<td>${shortShop(sh)}</td><td class="num">${num(b.stu.size)}</td><td>${ags||'-'}</td>`};}).sort((a,b)=>b.stu-a.stu);
    pieDetailModal('门店规模档位 · '+name,'门店清单（'+rows.length+' 家）','pieAgentShopTier',
      [{label:'门店'},{label:'学员数',num:1},{label:'所属代理'}],rows,null);
  }else{
    const rows=Object.entries(A.agent).filter(([,b])=>shopCountTier(b.shops.size)===name).map(([ag,b])=>{const sp=agentSplit(ag);
      return {ag,shops:b.shops.size,stu:b.stu.size,prov:b.provs.size,cells:`<td>${avatar(sp.short)}${sp.short}${sp.code?`<span style="color:var(--muted);font-size:11px"> · ${sp.code}</span>`:''}</td><td class="num">${b.shops.size}</td><td class="num">${num(b.stu.size)}</td><td class="num">${b.provs.size}</td>`};})
      .sort((a,b)=>b.shops-a.shops||b.stu-a.stu);
    pieDetailModal('代理 · 门店档位 · '+name,'代理清单（'+rows.length+' 家）','pieAgentAgentShop',
      [{label:'代理'},{label:'门店数',num:1},{label:'学员数',num:1},{label:'覆盖省份',num:1}],rows,
      r=>agentDrill(r.ag));
  }
}
function renderSvChart(A,id){
  const rows=Object.entries(A.sv).map(([n,b])=>({name:n,v:b.stu.size})).sort((a,b)=>a.v-b.v);
  hbar(id,rows,SOFT.purple);
}
function qaFiltered(A){return Object.entries(A.qa).filter(([n])=>state.qaLib==='all'||A.qaLib[n]===state.qaLib);}
function renderQaChart(A,id,limit){
  let rows=qaFiltered(A).map(([n,b])=>({name:n,v:b.stu.size})).sort((a,b)=>b.v-a.v);
  if(limit)rows=rows.slice(0,limit);
  hbar(id,rows.reverse(),SOFT.blue);
}

/* ===== 代理商与门店 ===== */
function agentSplit(name){
  if(name==='未标注代理')return {code:'',short:name};
  const m=name.match(/^(\d+)-(.+)$/);
  return m?{code:m[1],short:m[2]}:{code:'',short:name};
}
function shortShop(name){
  const m=name.match(/^\d+-(.+)$/);let s=m?m[1]:name;
  return s.length>20?s.slice(0,20)+'…':s;
}
const LAYER_ORDER=['0(仅科目)','1-10','11-50','51-100','101-300','300+'];
function agentLayer(n){
  if(n<=0)return '0(仅科目)';
  if(n<=10)return '1-10';
  if(n<=50)return '11-50';
  if(n<=100)return '51-100';
  if(n<=300)return '101-300';
  return '300+';
}
/* 按地图当前选中省/市口径派生代理板块聚合数据（地图仍用全国 LASTA） */
function geoAgentA(baseA){
  const gf=state.geoFocus;
  const pick=r=>{
    if(gf.type==='all')return true;
    if(gf.type==='prov')return DATA.provs[r[5]]===gf.provName;
    return r[6]===gf.ci;
  };
  const recs=baseA.recs.filter(pick);
  const A={months:baseA.months,nM:baseA.nM,recs,students:new Set(),
    agent:{},shop:{},region:{},agentProv:{},provAgent:{},agentCity:{}};
  const pAg=name=>A.agent[name]||(A.agent[name]={rec:0,stu:new Set(),shops:new Set(),provs:new Set(),cities:new Set(),courses:new Set(),courseRec:{},mRec:new Array(baseA.nM).fill(0),mStu:Array.from({length:baseA.nM},()=>new Set())});
  for(const r of recs){
    const sid=r[0],provName=DATA.provs[r[5]],cityName=DATA.cities[r[6]];
    A.students.add(sid);
    const agName=r[10]!=null?DATA.agents[r[10]]:null;
    const shopName=r[11]!=null?DATA.shops[r[11]]:null;
    if(!agName)continue;
    const ag=pAg(agName);ag.rec++;ag.stu.add(sid);
    if(shopName)ag.shops.add(shopName);ag.provs.add(provName);ag.cities.add(cityName);ag.courses.add(DATA.courses[r[2]]);
    ag.courseRec[r[2]]=(ag.courseRec[r[2]]||0)+1;
    const rg=regionOf(provName);
    const rgA=A.region[rg]||(A.region[rg]={rec:0,stu:new Set(),agents:new Set(),shops:new Set(),provs:new Set()});
    rgA.rec++;rgA.stu.add(sid);rgA.agents.add(agName);if(shopName)rgA.shops.add(shopName);rgA.provs.add(provName);
    const apKey=agName+'||'+provName;
    const ap=A.agentProv[apKey]||(A.agentProv[apKey]={rec:0,stu:new Set()});ap.rec++;ap.stu.add(sid);
    const pa=A.provAgent[provName]||(A.provAgent[provName]={rec:0,stu:new Set(),agents:new Set()});pa.rec++;pa.stu.add(sid);pa.agents.add(agName);
    const acb=A.agentCity[r[6]]||(A.agentCity[r[6]]={rec:0,stu:new Set(),agents:new Set(),provs:new Set()});
    acb.rec++;acb.stu.add(sid);acb.agents.add(agName);acb.provs.add(provName);
    if(shopName){
      const shA=A.shop[shopName]||(A.shop[shopName]={rec:0,stu:new Set(),agents:new Set(),provs:new Set()});
      shA.rec++;shA.stu.add(sid);shA.agents.add(agName);shA.provs.add(provName);
    }
  }
  return A;
}
function refreshAgentPanels(){
  const gA=geoAgentA(LASTA);
  renderAgentKpi(gA);renderAgentTop(gA);renderAgentLayer(gA);renderShopTop(gA);renderAgentPies(gA);
  renderAgentRegion(gA);renderAgentMap(LASTA);renderAgentTable(gA);
}
/* 点击省/市聚焦：只刷数据面板与明细，地图局部高亮，不整图重绘 */
function refreshAgentOnFocus(){
  const gA=geoAgentA(LASTA);
  renderAgentKpi(gA);renderAgentTop(gA);renderAgentLayer(gA);renderShopTop(gA);renderAgentPies(gA);
  renderAgentRegion(gA);renderAgentTable(gA);
  paintAgentMapFocus();
}
let LAST_PROV_HL=null;
function paintAgentMapFocus(){
  const c=charts['chartAgentMap'];if(!c)return;
  const gf=state.geoFocus;
  const defColor=state.regionFocus==='all'?'#eee':'#f2f4f8';
  let regions=[];
  if(gf.type==='prov'){
    const n=normProv(gf.provName);
    const reset=LAST_PROV_HL&&LAST_PROV_HL!==n?[{name:LAST_PROV_HL,itemStyle:{areaColor:defColor,borderColor:'#8fa3c4',borderWidth:1.2},
      label:{show:true,fontWeight:'normal',color:'#5a6278'}}]:[];
    regions=reset.concat([{name:n,itemStyle:{areaColor:'#ffe58f',borderColor:'#faad14',borderWidth:1.5},
      label:{show:true,fontSize:11,fontWeight:'bold',color:'#1d2433'}}]);
    LAST_PROV_HL=n;
  }else if(LAST_PROV_HL){
    regions=[{name:LAST_PROV_HL,itemStyle:{areaColor:defColor,borderColor:'#8fa3c4',borderWidth:1.2},
      label:{show:true,fontWeight:'normal',color:'#5a6278'}}];
    LAST_PROV_HL=null;
  }
  c.setOption({geo:[{regions}]});
  syncMapLabels(c,AGENT_CITY_PTS);
}
function agentRows(A){
  let rows=Object.entries(A.agent).map(([name,b])=>{
    const sp=agentSplit(name);
    let lastM='-';
    for(let k=A.nM-1;k>=0;k--){if(b.mRec[k]>0){lastM=A.months[k].m;break;}}
    const prods=Object.entries(b.courseRec||{}).sort((x,y)=>y[1]-x[1]).slice(0,3)
      .map(([ci,n])=>DATA.courses[ci]+' '+n);
    const regionStu={};
    for(const [key,ap] of Object.entries(A.agentProv)){
      const sep=key.indexOf('||'),ag=key.slice(0,sep),prov=key.slice(sep+2);
      if(ag!==name)continue;
      const rg=regionOf(prov);
      (regionStu[rg]=regionStu[rg]||new Set());ap.stu.forEach(s=>regionStu[rg].add(s));
    }
    const regionList=Object.entries(regionStu).map(([rg,set])=>({rg,stu:set.size})).sort((a,b)=>b.stu-a.stu);
    const cityArr=[...(b.cities||[])].filter(x=>x&&x!=='未知');
    const cities=cityArr.length?(cityArr.length>2?cityArr.slice(0,2).join('、')+' 等'+cityArr.length+' 市':cityArr.join('、')):'-';
    return {name,code:sp.code,short:sp.short,stu:b.stu.size,rec:b.rec,shops:b.shops.size,
      prov:b.provs.size,cities,lastM,prods:prods.join('、'),regionList,b};
  });
  if(state.agentSearch){const kw=state.agentSearch.toLowerCase();
    rows=rows.filter(r=>r.name.toLowerCase().includes(kw)||r.short.toLowerCase().includes(kw));}
  if(state.regionFilter!=='all')rows=rows.filter(r=>r.regionList.some(x=>x.rg===state.regionFilter));
  return rows;
}
function renderAgentKpi(A){
  CUR_AG=A;
  const entries=Object.entries(A.agent);
  const active=entries.filter(([,b])=>b.stu.size>0);
  const sorted=entries.sort((a,b)=>b[1].stu.size-a[1].stu.size);
  const top10=sorted.slice(0,10).reduce((s,x)=>s+x[1].stu.size,0);
  const un=A.agent['未标注代理'];
  $('kpiAgentN').textContent=fmt(entries.length);
  $('kpiAgentNSub').textContent='有学员 '+active.length+' 家';
  $('kpiShopN').textContent=fmt(Object.keys(A.shop).length);
  $('kpiAgentActive').textContent=fmt(active.length);
  $('kpiTop10Share').textContent=(A.students.size?Math.round(top10/A.students.size*100):0)+'%';
  $('kpiAgentUnmarked').textContent=un?fmt(un.stu.size):'0';
}
function kpiProvSummary(A){
  const map={};
  for(const r of A.recs){
    const prov=(DATA.provs[r[5]]||'未标注');
    const ci=DATA.cities[r[6]];
    const ag=r[10]!=null?DATA.agents[r[10]]:null;
    const shop=r[11]!=null?DATA.shops[r[11]]:null;
    const b=map[prov]||(map[prov]={stu:new Set(),agents:new Set(),shops:new Set(),cities:new Set(),rec:0});
    b.rec++;b.stu.add(r[0]);
    if(ag)b.agents.add(ag);
    if(shop)b.shops.add(shop);
    if(ci&&ci!=='未知')b.cities.add(ci);
  }
  return Object.entries(map).map(([prov,b])=>({prov,agents:b.agents.size,stu:b.stu.size,shops:b.shops.size,cities:[...b.cities].slice(0,3),rec:b.rec}));
}
function kpiScopeSub(){
  if(state.geoFocus.type==='prov')return '当前口径：'+state.geoFocus.provName;
  if(state.geoFocus.type==='city')return '当前口径：'+state.geoFocus.cityName;
  return '当前口径：全国';
}
function kpiDrillAgents(){
  const A=CUR_AG||LASTA;
  const rows=kpiProvSummary(A).sort((a,b)=>b.agents-a.agents||b.stu-a.stu);
  const html='<table><thead><tr><th>省份</th><th class="num">代理数</th><th class="num">学员数</th><th class="num">合作门店</th><th>主要城市</th></tr></thead><tbody>'+
    rows.map(r=>`<tr class="clickable" data-prov="${r.prov}"><td>${r.prov}</td><td class="num">${fmt(r.agents)}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.shops)}</td><td style="color:var(--muted);font-size:12px">${r.cities.join('、')||'—'}</td></tr>`).join('')+'</tbody></table>';
  const paint=()=>{
    $('mBody').innerHTML=html;
    $('mBody').querySelectorAll('tr[data-prov]').forEach(tr=>tr.addEventListener('click',()=>agentProvDrill(tr.dataset.prov)));
  };
  showLayer('代理商总数 · 省份分布',kpiScopeSub()+'，共 '+rows.length+' 个省级区域；点击省份查看当地代理清单',paint,true);
}
function kpiDrillShops(){
  const A=CUR_AG||LASTA;
  const rows=kpiProvSummary(A).sort((a,b)=>b.shops-a.shops||b.stu-a.stu);
  const html='<table><thead><tr><th>省份</th><th class="num">门店数</th><th class="num">学员数</th><th class="num">记录数</th></tr></thead><tbody>'+
    rows.map(r=>`<tr class="clickable" data-prov="${r.prov}"><td>${r.prov}</td><td class="num">${fmt(r.shops)}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td></tr>`).join('')+'</tbody></table>';
  const paint=()=>{
    $('mBody').innerHTML=html;
    $('mBody').querySelectorAll('tr[data-prov]').forEach(tr=>tr.addEventListener('click',()=>agentProvDrill(tr.dataset.prov)));
  };
  showLayer('合作门店 · 省份分布',kpiScopeSub()+'，按省份去重统计门店；点击省份查看当地代理清单',paint,true);
}
function kpiDrillActive(){
  const A=CUR_AG||LASTA;
  const rows=kpiProvSummary(A).filter(r=>r.stu>0).sort((a,b)=>b.agents-a.agents||b.stu-a.stu);
  const html='<table><thead><tr><th>省份</th><th class="num">有学员代理</th><th class="num">学员数</th></tr></thead><tbody>'+
    rows.map(r=>`<tr class="clickable" data-prov="${r.prov}"><td>${r.prov}</td><td class="num">${fmt(r.agents)}</td><td class="num">${fmt(r.stu)}</td></tr>`).join('')+'</tbody></table>';
  const paint=()=>{
    $('mBody').innerHTML=html;
    $('mBody').querySelectorAll('tr[data-prov]').forEach(tr=>tr.addEventListener('click',()=>agentProvDrill(tr.dataset.prov)));
  };
  showLayer('有学员代理 · 省份分布',kpiScopeSub()+'，至少 1 名去重学员的代理；点击省份查看当地代理清单',paint,true);
}
function kpiDrillTop10(){
  const A=CUR_AG||LASTA;
  const sorted=Object.entries(A.agent).sort((a,b)=>b[1].stu.size-a[1].stu.size).slice(0,10);
  const total=A.students.size||1;
  const html='<table><thead><tr><th>代理</th><th class="num">学员数</th><th class="num">学员占比</th></tr></thead><tbody>'+
    sorted.map(([ag,b])=>{const sp=agentSplit(ag);const pct=Math.round(b.stu.size/total*100);return `<tr class="clickable" data-ag="${ag}"><td>${avatar(sp.short)}${sp.short}${sp.code?`<span style="color:var(--muted);font-size:11px"> · ${sp.code}</span>`:''}</td><td class="num">${fmt(b.stu.size)}</td><td class="num">${pct}%</td></tr>`;}).join('')+'</tbody></table>';
  const paint=()=>{
    $('mBody').innerHTML=html;
    $('mBody').querySelectorAll('tr[data-ag]').forEach(tr=>tr.addEventListener('click',()=>agentDrill(tr.dataset.ag)));
  };
  showLayer('TOP10 头部代理',kpiScopeSub()+'，按去重学员数排序；点击代理查看详情',paint,true);
}
function kpiDrillUnmarked(){
  const A=CUR_AG||LASTA;
  const map={};
  for(const r of A.recs){
    if(r[10]==null||DATA.agents[r[10]]!=='未标注代理')continue;
    const prov=DATA.provs[r[5]]||'未标注';
    const b=map[prov]||(map[prov]={stu:new Set(),rec:0});
    b.rec++;b.stu.add(r[0]);
  }
  const rows=Object.entries(map).map(([prov,b])=>({prov,stu:b.stu.size,rec:b.rec})).sort((a,b)=>b.stu-a.stu);
  const html='<table><thead><tr><th>省份</th><th class="num">学员数</th><th class="num">记录数</th></tr></thead><tbody>'+
    rows.map(r=>`<tr><td>${r.prov}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td></tr>`).join('')+'</tbody></table>';
  openModal('未标注代理学员 · 省份分布',kpiScopeSub()+'，底表代理栏为空 / “--”的学员记录',html,null);
}
function renderRankList(elId, items, onPick){
  const el=$(elId); if(!el) return;
  el.classList.toggle('clickable', !!onPick);
  el.innerHTML='';
  items.forEach((r,i)=>{
    const row=document.createElement('div');
    row.className='ri'+(i<3?' top3':'');
    const rk=document.createElement('span'); rk.className='rk'; rk.textContent=i+1;
    const nm=document.createElement('span'); nm.className='nm'; nm.textContent=r.name;
    const vl=document.createElement('span'); vl.className='vl'; vl.textContent=fmt(r.v);
    row.append(rk,nm,vl);
    if(onPick) row.onclick=()=>onPick(r);
    el.appendChild(row);
  });
}
function renderAgentTop(A){
  LAST_AGENT_A=A;
  const rows=agentRows(A).sort((a,b)=>(state.agentMetric==='rec'?b.rec-a.rec:b.stu-a.stu)).slice(0,20);
  const metric=state.agentMetric==='rec'?'rec':'stu';
  renderRankList('agentTopList', rows.map(r=>({name:r.short,v:r[metric],full:r.name})), r=>agentDrill(r.full));
}
function renderAgentLayer(A){
  LAST_AGENT_A=A;
  const cnt={};LAYER_ORDER.forEach(l=>cnt[l]=0);
  Object.values(A.agent).forEach(b=>cnt[agentLayer(b.stu.size)]++);
  const total=Object.values(cnt).reduce((s,x)=>s+x,0);
  const palette=['#c9d4e8','#7d9bff','#5fc9c2','#b48ce8','#f5a97f','#13c2c2'];
  const data=LAYER_ORDER.map((l,i)=>({name:l,value:cnt[l],itemStyle:{color:palette[i]}}));
  chart('chartAgentLayer').setOption({
    tooltip:{trigger:'item',formatter:p=>`${p.name}<br/>代理 ${fmt(p.value)} 家 · 占比 ${total?Math.round(p.value/total*100):0}%`},
    legend:{bottom:0,textStyle:{color:'#7a8199',fontSize:10},itemWidth:10,itemHeight:10},
    series:[{type:'pie',radius:['38%','62%'],center:['50%','44%'],avoidLabelOverlap:true,
      itemStyle:{borderColor:'#fff',borderWidth:2},
      label:{show:true,fontSize:10,color:'#4a5168',formatter:p=>p.percent+'%'},
      data}],
  },true);
}
function renderShopTop(A){
  LAST_AGENT_A=A;
  const rows=Object.entries(A.shop).map(([name,b])=>({name:shortShop(name),v:b.stu.size}))
    .sort((a,b)=>b.v-a.v).slice(0,15);
  renderRankList('shopTopList', rows, null);
}
/* 代理板块四张结构环形饼图 */
function renderAgentPies(gA){
  const byRec=state.agentMetric==='rec';
  const regRows=Object.entries(gA.region).map(([k,b])=>({name:k,value:byRec?b.rec:b.stu.size})).filter(x=>x.value>0).sort((a,b)=>b.value-a.value);
  regionPie('pieAgentRegion',regRows.map((x,i)=>({...x,itemStyle:{color:PIE_PALETTE[i%PIE_PALETTE.length]}})),n=>agentPieDetail('region',n));
  const lc={};LAYER_ORDER.forEach(l=>lc[l]=0);
  Object.values(gA.agent).forEach(b=>lc[agentLayer(b.stu.size)]++);
  const layerRows=LAYER_ORDER.map(l=>({name:l,value:lc[l]||0})).filter(x=>x.value>0);
  regionPie('pieAgentLayer',layerRows.map((x,i)=>({...x,itemStyle:{color:PIE_PALETTE[i%PIE_PALETTE.length]}})),n=>agentPieDetail('layer',n));
  const TIER=['1-10','11-50','51-100','101-300','300+'];const sc={};TIER.forEach(t=>sc[t]=0);
  Object.values(gA.shop).forEach(b=>{const t=cityTier(b.stu.size);sc[t]=(sc[t]||0)+1;});
  const shopRows=TIER.map(t=>({name:t,value:sc[t]||0})).filter(x=>x.value>0);
  regionPie('pieAgentShopTier',shopRows.map((x,i)=>({...x,itemStyle:{color:PIE_PALETTE[i%PIE_PALETTE.length]}})),n=>agentPieDetail('shopTier',n));
  const ST=['0','1','2','3-5','6+'];const ac={};ST.forEach(t=>ac[t]=0);
  Object.values(gA.agent).forEach(b=>{const t=shopCountTier(b.shops.size);ac[t]=(ac[t]||0)+1;});
  const agRows=ST.map(t=>({name:t,value:ac[t]||0})).filter(x=>x.value>0);
  regionPie('pieAgentAgentShop',agRows.map((x,i)=>({...x,itemStyle:{color:PIE_PALETTE[i%PIE_PALETTE.length]}})),n=>agentPieDetail('agentShop',n));
}
function renderAgentRegion(A){
  LAST_AGENT_A=A;
  const focus=state.regionFocus;
  const rows=Object.entries(A.region).map(([rg,b])=>({name:rg,stu:b.stu.size,rec:b.rec,agents:b.agents.size,shops:b.shops.size,provs:b.provs.size}))
    .sort((a,b)=>b.stu-a.stu);
  const data=rows.map(r=>({value:r.stu,name:r.name,
    itemStyle:{color:focus==='all'||r.name===focus?'#13c2c2':'#d4dbe8',borderRadius:[0,4,4,0]}}));
  chart('chartAgentRegion').setOption({
    tooltip:{trigger:'axis',axisPointer:{type:'shadow'},formatter:p=>{const r=rows[p[0].dataIndex];
      return `${r.name}<br/>学员 ${fmt(r.stu)} · 代理 ${r.agents} · 门店 ${r.shops} · 科目 ${fmt(r.rec)}<br/>覆盖 ${r.provs} 个省/市`;}},
    grid:{...baseGrid},xAxis:{type:'value',...axisStyle},
    yAxis:{type:'category',data:rows.map(r=>r.name),...axisStyle,axisLabel:{color:'#4a5168',fontSize:11},axisTick:{show:false},bandGap:'32%'},
    series:[{type:'bar',barMaxWidth:16,cursor:'pointer',data,
      label:{show:true,position:'right',color:'#7a8199',fontSize:11}}]},true);
  const c=charts['chartAgentRegion'];if(!c)return;
  c.off('click');
  c.on('click',p=>{
    const name=rows[p.dataIndex].name;
    state.regionFocus=(state.regionFocus===name?'all':name);
    renderAgentRegion(A);renderAgentMap(A);
  });
}
function renderAgentMap(A){
  if(!mapNames.length)return;
  const focus=state.regionFocus;
  const focusProvs=focus==='all'?null:new Set((REGIONS.find(r=>r.name===focus)||{}).provs||[]);
  const inFocus=provName=>!focusProvs||focusProvs.has(provName);
  const provData=[];
  for(const [provName,b] of Object.entries(A.provAgent)){if(!inFocus(provName))continue;const n=normProv(provName);if(n)provData.push({name:n,value:b.stu.size,agents:b.agents.size,provName});}
  const cityPts=[];
  for(const [ci,b] of Object.entries(A.agentCity)){
    const coord=cityCoord[+ci];if(!coord)continue;
    if(focusProvs&&![...(b.provs||[])].some(p=>focusProvs.has(p)))continue;
    cityPts.push({name:DATA.cities[+ci],value:[coord[0],coord[1],b.stu.size],agents:b.agents.size,ci:+ci,capital:isCapital(DATA.cities[+ci])});
  }
  const sub=$('agentMapSub');
  if(sub){
    let gfText=state.showPts==='pts'
      ?'省界与圆点均按学员数/代理数做青绿渐变，深浅代表数值高低；五角星为省会首府，默认显示省份名，滚轮放大后先显首府再显城市名；点击省份或城市，上方卡片与明细表切换到该地口径；跨区代理在多个大区并列'
      :'省界按学员数与代理数着色；城市统一为黑点、黑色五角星为省会首府（不做渐变），保留城市名标注，默认显示省份名，滚轮放大后先显首府再显城市名；点击省份或城市查看当地代理；跨区代理在多个大区并列';
    if(state.geoFocus.type==='prov')gfText='当前聚焦：'+state.geoFocus.provName+'（再次点击该省返回全国）；上方与两侧卡片已按该省口径统计';
    else if(state.geoFocus.type==='city')gfText='当前聚焦：'+state.geoFocus.cityName+'（再次点击该市返回全国）；上方与两侧卡片已按该市口径统计';
    else if(focus!=='all')gfText='当前聚焦：'+focus+'（点击下方同一大区条形返回全国）；仅显示该大区省份与城市，点击省份或城市查看当地代理';
    sub.textContent=gfText;
  }
  cityPts.sort((a,b)=>b.value[2]-a.value[2]);
  cityPts.forEach((p,i)=>p.head=i<TOP_CITY_LABEL);
  AGENT_CITY_PTS=cityPts;
  const hidePts=state.showPts==='plain';
  const max=Math.max(1,...provData.map(x=>x.value),...cityPts.map(x=>x.value[2]));
  mapPaint('chartAgentMap',{provData,max,colors:['#e6fffb','#87e8de','#13c2c2','#08979c'],cityPts,hidePts,cityColor:'#13c2c2',cityLabel:false,dimColor:focus==='all'?'#eee':'#f2f4f8',
    tooltip:p=>{
      if(p.seriesType==='scatter')return p.name+'：'+fmt(p.value[2])+' 名学员 · '+(p.data.agents||0)+' 家代理<br/>点击查看当地代理';
      return p.name+'：'+fmt(p.value||0)+' 名学员 · '+(p.data?p.data.agents:0)+' 家代理';
    }});
  const c=charts['chartAgentMap'];if(!c)return;
  c.off('click');
  c.on('click',p=>{
    if(p.seriesType==='scatter'&&p.data&&p.data.ci!=null){
      if(state.geoFocus.type==='city'&&state.geoFocus.ci===p.data.ci)state.geoFocus={type:'all'};
      else state.geoFocus={type:'city',ci:p.data.ci,cityName:p.data.name};
      refreshAgentOnFocus();return;
    }
    const row=provData.find(x=>x.name===p.name);
    if(row){
      if(state.geoFocus.type==='prov'&&state.geoFocus.provName===row.provName)state.geoFocus={type:'all'};
      else state.geoFocus={type:'prov',provName:row.provName};
      refreshAgentOnFocus();
    }else if(p.componentType!=='series'){
      state.geoFocus={type:'all'};refreshAgentOnFocus();
    }
  });
  c.off('roam');c.off('georoam');
  // 画布层空白点击：未落在任何省/市图形上（target 为空）即返回全国；带拖拽位移判断，避免拖动误触
  let zrDown=null;
  const zr=(typeof c.getZr==='function')?c.getZr():null;
  if(zr){
    if(AGENT_ZR_HANDLERS){const h=AGENT_ZR_HANDLERS;h.zr.off('mousedown',h.onDown);h.zr.off('click',h.onBlank);}
    const onDown=e=>{zrDown=[e.offsetX,e.offsetY];};
    const onBlank=e=>{
      if(e.target)return;
      if(zrDown){const dx=e.offsetX-zrDown[0],dy=e.offsetY-zrDown[1];if(Math.hypot(dx,dy)>5)return;}
      if(state.geoFocus.type!=='all'){state.geoFocus={type:'all'};refreshAgentOnFocus();}
    };
    // 只移除自己注册的 handler，不带 handler 的 off('click') 会连 ECharts 内部监听一起清掉，导致实例 click 失效
    zr.off('mousedown',onDown);
    zr.off('click',onBlank);
    zr.on('mousedown',onDown);
    zr.on('click',onBlank);
    AGENT_ZR_HANDLERS={zr,onDown,onBlank};
  }
  const sync=()=>syncMapLabels(c,cityPts);
  c.on('roam',sync);c.on('georoam',sync);sync();
  paintAgentMapFocus();
}
/* 放大浮层：图表大图重绘 / 列表完整长展开 */
function openZoom(kind){
  const A=LAST_AGENT_A||LASTA;
  const PIE_ZOOM={regionPieGrade:['pieGrade','年级结构'],regionPieRegion:['pieRegion','大区结构'],regionPieSubject:['pieSubject','科目大类结构'],regionPieCityTier:['pieCityTier','城市规模档位'],
    agentPieRegion:['pieAgentRegion','大区结构'],agentPieLayer:['pieAgentLayer','代理分层'],agentPieShopTier:['pieAgentShopTier','门店规模档位'],agentPieAgentShop:['pieAgentAgentShop','代理 · 门店档位']};
  if(PIE_ZOOM[kind]){
    const [origId,title]=PIE_ZOOM[kind];
    const src=charts[origId];
    openModal(title,'放大查看，关闭后回到原视图','<div class="zoom-chart" id="zoomChart"></div>',null);
    if(src){const zc=echarts.init(document.getElementById('zoomChart'));zc.setOption(src.getOption());ZOOM_CHART=zc;}
    return;
  }
  if(kind==='region'||kind==='layer'){
    const origId=kind==='region'?'chartAgentRegion':'chartAgentLayer';
    const title=kind==='region'?'大区分布（按学员归区）':'代理分层（按学员数分档）';
    const src=charts[origId];
    openModal(title,'放大查看，关闭后回到原视图','<div class="zoom-chart" id="zoomChart"></div>',null);
    if(src){
      const zc=echarts.init(document.getElementById('zoomChart'));
      zc.setOption(src.getOption());
      ZOOM_CHART=zc;
    }
    return;
  }
  if(kind==='regionBar'||kind==='grade'){
    const origId=kind==='regionBar'?'chartRegion':'chartGrade';
    const title=kind==='regionBar'?'大区分布（按学员归区）':'年级分布';
    const src=charts[origId];
    openModal(title,'放大查看，关闭后回到原视图','<div class="zoom-chart" id="zoomChart"></div>',null);
    if(src){
      const zc=echarts.init(document.getElementById('zoomChart'));
      zc.setOption(src.getOption());
      ZOOM_CHART=zc;
    }
    return;
  }
  if(kind==='regionProvList'||kind==='regionCityList'){
    const L=LAST_REGION_A||LASTA;
    if(kind==='regionProvList'){
      const rows=Object.entries(L.prov).filter(([p])=>DATA.provs[p]!=='未知').map(([p,b])=>({name:DATA.provs[+p],v:val(b,state.metric),p:+p})).sort((a,b)=>b.v-a.v);
      openModal('省份 TOP','全部省份排名；点击聚焦到对应省份','<div class="ranklist zoom-list" id="zoomList"></div>',null);
      renderRankList('zoomList',rows,r=>{closeModal();setRegionFocus({type:'prov',provName:r.name});});
    }else{
      const rows=Object.entries(L.city).filter(([i])=>DATA.cities[i]!=='未知').map(([i,b])=>({name:DATA.cities[+i],v:val(b,state.metric),i:+i})).sort((a,b)=>b.v-a.v);
      openModal('城市 TOP','全部城市排名；点击聚焦到对应城市','<div class="ranklist zoom-list" id="zoomList"></div>',null);
      renderRankList('zoomList',rows,r=>{closeModal();setRegionFocus({type:'city',ci:r.i,cityName:r.name});});
    }
    return;
  }
  if(kind==='shop'){
    const rows=Object.entries(A.shop).map(([name,b])=>({name:shortShop(name),v:b.stu.size}))
      .sort((a,b)=>b.v-a.v);
    openModal('门店排行（按学员数）','全部门店去重排名','<div class="ranklist zoom-list" id="zoomList"></div>',null);
    renderRankList('zoomList',rows,null);
    return;
  }
  const metric=state.agentMetric==='rec'?'rec':'stu';
  const rows=agentRows(A).sort((a,b)=>(state.agentMetric==='rec'?b.rec-a.rec:b.stu-a.stu))
    .map(r=>({name:r.short,v:r[metric],full:r.name}));
  const metricTxt=state.agentMetric==='rec'?'科目数':'学员数';
  openModal('业绩排行（按'+metricTxt+'）','全部代理排名','<div class="ranklist zoom-list" id="zoomList"></div>',null);
  renderRankList('zoomList',rows,r=>agentDrill(r.full));
}
function agentCityDrill(ci,cityName){
  const A=LASTA;
  /* 按记录反查该城市下的代理 */
  const agg={};
  for(const r of A.recs){
    if(r[6]!==ci||r[10]==null)continue;
    const ag=DATA.agents[r[10]];const b=agg[ag]||(agg[ag]={stu:new Set(),rec:0});b.rec++;b.stu.add(r[0]);
  }
  const list=Object.entries(agg).map(([ag,b])=>({ag,stu:b.stu.size,rec:b.rec})).sort((a,b)=>b.stu-a.stu);
  const html='<table><thead><tr><th>代理</th><th class="num">学员数</th><th class="num">科目数</th></tr></thead><tbody>'+
    list.map(r=>{const sp=agentSplit(r.ag);return `<tr class="clickable" data-ag="${r.ag}"><td>${avatar(sp.short)}${sp.short}${sp.code?`<span style="color:var(--muted);font-size:11px"> · ${sp.code}</span>`:''}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td></tr>`;}).join('')+'</tbody></table>';
  const paint=()=>{
    $('mBody').innerHTML=html;
    $('mBody').querySelectorAll('tr[data-ag]').forEach(tr=>tr.addEventListener('click',()=>agentDrill(tr.dataset.ag)));
  };
  showLayer(cityName+' · 代理清单',`当前筛选范围内共 ${list.length} 家代理`,paint,true);
}
let AGENT_PROV={provName:'',rows:[]};
function agentProvDrill(provName){
  const A=LASTA;
  /* 反查每个代理在该省各城市的记录数（主市=记录最多的市，用于归类与排序） */
  const cityMap={};
  for(const r of A.recs){
    if(r[10]==null||DATA.provs[r[5]]!==provName)continue;
    const ag=DATA.agents[r[10]],ci=DATA.cities[r[6]];
    if(ci==='未知')continue;
    const m=cityMap[ag]=cityMap[ag]||{};m[ci]=(m[ci]||0)+1;
  }
  const rows=Object.entries(A.agentProv).filter(([k])=>k.endsWith('||'+provName))
    .map(([k,ap])=>{
      const ag=k.slice(0,k.indexOf('||'));
      const cm=cityMap[ag]||{};
      const cities=Object.entries(cm).sort((a,b)=>b[1]-a[1]).map(([c])=>c);
      return {ag,stu:ap.stu.size,rec:ap.rec,cities,primary:cities[0]||'未标注'};
    });
  AGENT_PROV={provName,rows};
  state.agentProvSort={key:'city',dir:1};
  state.agentProvCity='all';
  showLayer(provName+' · 代理清单','',renderAgentProvModal,false);
}
function renderAgentProvModal(){
  const {provName,rows}=AGENT_PROV;
  const sort=state.agentProvSort,filt=state.agentProvCity;
  const allCities=[...new Set(rows.flatMap(r=>r.cities))].sort((a,b)=>a.localeCompare(b,'zh'));
  let view=rows.filter(r=>filt==='all'||r.cities.includes(filt));
  const d=sort.dir;
  view.sort((a,b)=>{
    if(sort.key==='city'){
      const c=a.primary.localeCompare(b.primary,'zh');if(c)return d*c;
      return b.stu-a.stu;
    }
    if(sort.key==='name')return d*a.ag.localeCompare(b.ag,'zh');
    return d*((a[sort.key]||0)-(b[sort.key]||0));
  });
  const cityCell=cities=>{
    if(!cities.length)return '<span style="color:var(--muted)">-</span>';
    return cities.length>2?cities.slice(0,2).join('、')+' 等'+cities.length+' 市':cities.join('、');
  };
  const toolbar='<div style="display:flex;gap:8px;align-items:center;padding:10px 12px;background:#fafbfe;border-bottom:1px solid var(--line)">'+
    '<span style="color:var(--muted);font-size:12px">城市</span><select id="agentProvCitySel">'+
    '<option value="all">全部城市</option>'+
    allCities.map(c=>`<option value="${c}"${filt===c?' selected':''}>${c}</option>`).join('')+'</select>'+
    '<span style="color:var(--muted);font-size:12px;margin-left:auto">点击表头切换升降序</span></div>';
  const th=(k,label,num)=>`<th${num?' class="num"':''} data-sort="${k}" style="cursor:pointer">${label}${arrow(sort,k)}</th>`;
  const html=toolbar+'<table><thead><tr>'+th('city','所属城市')+th('name','代理')+th('stu','学员数',1)+th('rec','科目数',1)+'</tr></thead><tbody>'+
    view.map(r=>{const sp=agentSplit(r.ag);return `<tr class="clickable" data-ag="${r.ag}"><td style="text-align:left">${cityCell(r.cities)}</td><td>${avatar(sp.short)}${sp.short}${sp.code?`<span style="color:var(--muted);font-size:11px"> · ${sp.code}</span>`:''}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td></tr>`;}).join('')+'</tbody></table>';
  $('mSub').textContent=`共 ${view.length} 家代理（全省 ${rows.length} 家）`;
  $('mBody').innerHTML=html;
  const sel=$('agentProvCitySel');
  if(sel)sel.addEventListener('change',e=>{state.agentProvCity=e.target.value;renderAgentProvModal();});
  $('mBody').querySelectorAll('th[data-sort]').forEach(th=>th.addEventListener('click',()=>{
    const k=th.dataset.sort;sort.dir=sort.key===k?-sort.dir:-1;sort.key=k;renderAgentProvModal();
  }));
  $('mBody').querySelectorAll('tr[data-ag]').forEach(tr=>tr.addEventListener('click',()=>agentDrill(tr.dataset.ag)));
}
function renderAgentTable(A){
  const s=state.agentSort;
  let rows=agentRows(A);
  rows.sort((a,b)=>{
    if(s.key==='name')return s.dir*a.short.localeCompare(b.short,'zh');
    if(s.key==='lastM')return s.dir*String(a.lastM).localeCompare(String(b.lastM));
    return s.dir*((a[s.key]||0)-(b[s.key]||0));
  });
  const th=(k,label)=>`<th class="num" data-k="${k}" style="cursor:pointer">${label}${arrow(s,k)}</th>`;
  $('agentTable').innerHTML='<thead><tr><th data-k="name" style="cursor:pointer">代理（编号）'+arrow(s,'name')+'</th>'+
    th('shops','门店数')+th('stu','学员数')+th('rec','科目数')+
    '<th>所属城市</th>'+th('prov','覆盖省份')+
    '<th>大区</th><th>TOP 产品</th><th class="num" data-k="lastM" style="cursor:pointer">最近活跃'+arrow(s,'lastM')+'</th></tr></thead><tbody>'+
    rows.map(r=>`<tr>
      <td><span class="expander" data-p="${r.name}">月度 ▸</span>${avatar(r.short)}${r.short}${r.code?`<span style="color:var(--muted);font-size:11px"> · ${r.code}</span>`:''}</td>
      <td class="num">${fmt(r.shops)}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td>
      <td>${r.cities}</td><td class="num">${fmt(r.prov)}</td><td>${r.regionList.map(x=>x.rg).join('、')||'-'}</td><td>${r.prods||'-'}</td><td class="num">${r.lastM}</td></tr>`).join('')+'</tbody>';
}
function agentDrill(name){
  const A=LASTA;const b=A.agent[name];if(!b)return;
  const sp=agentSplit(name);
  const prod=Object.entries(b.courseRec||{}).sort((x,y)=>y[1]-x[1]).slice(0,12)
    .map(([ci,n])=>`<tr><td>${DATA.courses[ci]}</td><td class="num">${fmt(n)}</td></tr>`).join('');
  const shops=[...b.shops].map(s=>`<tr><td>${shortShop(s)}</td></tr>`).join('');
  const provs=[...b.provs].filter(p=>p!=='未知').map(p=>`<tr><td>${p}</td></tr>`).join('');
  const html='<div class="g2">'
    +'<div class="msec">热销产品 TOP12（科目数）</div><table><thead><tr><th>产品</th><th class="num">科目数</th></tr></thead><tbody>'+prod+'</tbody></table>'
    +'<div class="msec">覆盖省份</div><table><thead><tr><th>省份</th></tr></thead><tbody>'+provs+'</tbody></table>'
    +'<div class="msec">合作门店（'+b.shops.size+'）</div><table><thead><tr><th>门店</th></tr></thead><tbody>'+shops+'</tbody></table>'
    +'</div>';
  showLayer(sp.short+(sp.code?' · '+sp.code:''),'学员 '+fmt(b.stu.size)+' · 科目 '+fmt(b.rec)+' · 门店 '+b.shops.size,()=>{$('mBody').innerHTML=html;},false);
}

/* tables */
function last3Avg(p,nM){const s=Math.max(0,nM-3);let t=0,n=0;for(let k=s;k<nM;k++){t+=p.mRec[k];n++;}return n?t/n:0;}
function sortRows(rows,sort){const d=sort.dir,k=sort.key;return rows.sort((a,b)=>k==='name'?d*a.name.localeCompare(b.name,'zh'):d*((a[k]||0)-(b[k]||0)));}
const arrow=(s,k)=>s.key===k?(s.dir<0?' ↓':' ↑'):'';
function subjTags(A,person){
  const qs=A.qaSubj[person]||{};
  return Object.entries(qs).sort((a,b)=>val(b[1],state.metric)-val(a[1],state.metric))
    .map(([s,b])=>`<span class="tag${b.stage==='高中'?' hs':''}">${s}${fmt(val(b,state.metric))}</span>`).join('');
}
const libTag=l=>`<span class="tag ${l==='理科'?'lib':l==='文科'?'wen':''}">${l}</span>`;
function monthDetail(A,p){
  const labels=A.months.map(x=>x.m);
  let html='<div class="mtable"><table><tbody><tr><th>月份</th><th class="num">科目数</th><th class="num">学员数</th><th class="num">环比</th><th class="num">累计科目数</th></tr>';
  let cum=0;
  for(let k=0;k<A.nM;k++){
    const cur=p.mRec[k];cum+=cur;
    const prev=k>0?p.mRec[k-1]:null;
    let g='—';
    if(prev!=null&&prev>0){const pc=(cur-prev)/prev*100;g=`<span class="${pc>=0?'up':'down'}">${pc>=0?'+':''}${pc.toFixed(1)}%</span>`;}
    else if(prev===0&&cur>0)g='<span class="up">新增</span>';
    html+=`<tr><td>${labels[k]}</td><td class="num">${fmt(cur)}</td><td class="num">${fmt(p.mStu[k].size)}</td><td class="num">${g}</td><td class="num"><b>${fmt(cum)}</b></td></tr>`;
  }
  return html+'</tbody></table></div>';
}
function bindExpand(tableId,getPerson,colSpan=6){
  $(tableId).addEventListener('click',e=>{
    const ex=e.target.closest('.expander');if(!ex)return;
    const tr=ex.closest('tr');const person=ex.dataset.p;
    if(tr.nextElementSibling&&tr.nextElementSibling.classList.contains('detail')){tr.nextElementSibling.remove();ex.textContent='月度 ▸';return;}
    const p=getPerson(person);if(!p)return;
    const d=document.createElement('tr');d.className='detail';
    d.innerHTML=`<td colspan="${colSpan}">${monthDetail(LASTA,p)}</td>`;
    tr.after(d);ex.textContent='月度 ▾';
  });
}
function renderQaTable(A){
  const subjects=new Set();Object.values(A.qa).forEach(p=>p.subjects.forEach(s=>subjects.add(s)));
  const sel=$('qaSubjectFilter'),cur=state.qaSubject;
  sel.innerHTML='<option value="all">全部科目</option>'+[...subjects].sort().map(s=>`<option${s===cur?' selected':''}>${s}</option>`).join('');
  let rows=qaFiltered(A).map(([name,p])=>({name,lib:A.qaLib[name],stu:p.stu.size,rec:p.rec,avg:last3Avg(p,A.nM)}));
  if(state.qaSubject!=='all')rows=rows.filter(r=>(A.qaSubj[r.name]||{})[state.qaSubject]);
  if(state.qaSearch)rows=rows.filter(r=>r.name.toLowerCase().includes(state.qaSearch.toLowerCase()));
  sortRows(rows,state.qaSort);const s=state.qaSort;
  $('qaTable').innerHTML='<thead><tr><th data-k="name">姓名'+arrow(s,'name')+'</th><th>文理</th><th>科目（接单量）</th><th class="num" data-k="stu">群量(学员)'+arrow(s,'stu')+'</th><th class="num" data-k="rec">科目数'+arrow(s,'rec')+'</th><th class="num" data-k="avg">近3月月均'+arrow(s,'avg')+'</th></tr></thead><tbody>'+
    rows.map(r=>`<tr><td><span class="expander" data-p="${r.name}">月度 ▸</span>${avatar(r.name)}${r.name}</td><td>${libTag(r.lib)}</td><td>${subjTags(A,r.name)}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td><td class="num">${r.avg.toFixed(1)}</td></tr>`).join('')+'</tbody>';
}
/* 答疑团队带教树：主管 → 总部带教 → 兼职（代号与底表 qa key 一致） */
const QA_TREE={
  boss:'Harry武', bossSubs:['物理'],
  leaders:[
    {name:'Logan王', subs:['高考数学'], members:['Wu吴','Gao高','Mao毛']},
    {name:'Jeff冉', subs:['高考数学'], members:['Shen沈','Jing景']},
    {name:'Yulia尹', subs:['中考数学'], members:['Si思','Wang晓晨','Tuan团']},
    {name:'Larry唐', subs:['中考数学','生物'], members:['Ella杨','Ke可']},
    {name:'Allen陈', subs:['物理','生物'], members:['Wang馨悦','Xu徐','Mu木','Wang泽俊']},
    {name:'Bob徐', subs:['化学','物理','科学'], members:['Xiao小鱼','Xiao小璇','Yang羊']},
    {name:'Ryan刘', subs:['化学'], members:['Lei雷']},
    {name:'John吴', subs:['化学'], liberal:['地理','历史'], members:[]},
  ]
};
/* 答疑学科大队归类（Larry 归中考数学，Bob 归物理）；成员按所属全职连带兼职一并计入 */
const QA_GROUPS=[
  {name:'高考数学',leaders:['Logan王','Jeff冉']},
  {name:'中考数学',leaders:['Yulia尹','Larry唐']},
  {name:'物理',leaders:['Harry武','Allen陈','Bob徐']},
  {name:'化学',leaders:['Ryan刘','John吴']},
];
function qaGroupMembers(leaders){
  const set=new Set(leaders);
  QA_TREE.leaders.forEach(l=>{if(leaders.includes(l.name))l.members.forEach(m=>set.add(m));});
  return [...set];
}
function subjChipClass(s){
  if(/数学/.test(s))return 'c-math';
  if(/物理/.test(s))return 'c-phys';
  if(/生物/.test(s))return 'c-bio';
  if(/化学|科学/.test(s))return 'c-chem';
  return 'c-lib';
}
function subjChips(subs){return (subs||[]).map(s=>`<span class="chip ${subjChipClass(s)}">${s}</span>`).join('');}
function qaNodeMetric(A,name){
  const p=A.qa[name];
  if(!p)return {curStu:0,curRec:0,prevStu:0,prevRec:0,stuAll:0,avg:0,rec:0,subjArr:[],lib:'—',missing:true,timeAvg:null,stuFromImport:false};
  const k=A.latest;
  const pk=k!=null?k-1:null;
  const qs=A.qaSubj[name]?Object.entries(A.qaSubj[name]).sort((a,b)=>val(b[1],state.metric)-val(a[1],state.metric)).map(x=>x[0]):[];
  const seg=timeSegData();
  const ta=seg&&seg.teacherAvg[name];
  const stuImport=STU_DATA&&STU_DATA.teacherStu[name];
  return {
    curStu:k!=null&&p.mStu[k]?p.mStu[k].size:0,
    curRec:k!=null?(p.mRec[k]||0):0,
    prevStu:stuImport!=null?stuImport:(pk!=null&&p.mStu[pk]?p.mStu[pk].size:0),
    prevRec:pk!=null?(p.mRec[pk]||0):0,
    stuImport:stuImport==null?null:stuImport,
    stuFromImport:stuImport!=null,
    stuAll:p.rec,
    avg:last3Avg(p,A.nM),
    rec:p.rec,
    subjArr:qs,
    lib:A.qaLib[name]||'—',
    timeAvg:ta?ta.avg:null,
    missing:false
  };
}
function qaNmHtml(m){
  const timeTxt=m.timeAvg==null?'—':m.timeAvg.toFixed(2)+'′';
  return `<div class="nm">
    <div class="nm-i"><span class="k">累计学员</span><b>${fmt(m.stuAll)}</b></div>
    <div class="nm-i"><span class="k">本月答疑学员</span><b>${m.stuImport==null?'—':fmt(m.stuImport)}</b></div>
    <div class="nm-i"><span class="k">本月接单</span><b>${fmt(m.curRec)}</b></div>
    <div class="nm-i"><span class="k">平均时效</span><b>${timeTxt}</b></div>
  </div>`;
}
function qaNodeHtml(A,name,{leader=false,subs,liberal,focus=false}={}){
  const m=qaNodeMetric(A,name);
  const chips=subs?subjChips(subs):subjChips(m.subjArr);
  const libChips=liberal?`<span class="chip c-lib">${liberal.join('·')}·文科管理</span>`:'';
  return `<div class="qa-node${leader?' leader':''}${focus?' focused':''}" data-name="${name}">
    <div class="nh">${avatar(name)}<span class="nn">${name}</span><span class="chips">${chips}${libChips}</span></div>
    ${qaNmHtml(m)}
  </div>`;
}
function renderQaTreeCards(A){
  const focus=state.qaFocus;
  const boss=qaNodeMetric(A,QA_TREE.boss);
  let html=`<div class="qa-boss${focus?' focusing':''}"><div class="qa-node leader${focus===QA_TREE.boss?' focused':''}" data-name="${QA_TREE.boss}">
    <div class="nh">${avatar(QA_TREE.boss)}<span class="nn">${QA_TREE.boss}</span><span class="chips"><span class="chip c-lib">理科主管</span>${subjChips(QA_TREE.bossSubs)}</span></div>
    ${qaNmHtml(boss)}
  </div></div><div class="qa-tree-leaders${focus?' focusing':''}">`;
  QA_TREE.leaders.forEach(l=>{
    const lm=l.members.map(n=>qaNodeMetric(A,n));
    const sumStu=lm.reduce((t,x)=>t+(x.stuImport||0),0),sumRec=lm.reduce((t,x)=>t+x.curRec,0);
    const open=!!state.qaOpen[l.name],has=l.members.length>0;
    const toggle=has?`<button class="qa-toggle${open?' on':''}" data-name="${l.name}">${open?'▾':'▸'} 兼职 ${l.members.length} 人</button>`:'<div class="qa-toggle qa-toggle--none">暂未带兼职</div>';
    const members=has?`<div class="qa-tree-members" style="${open?'':'display:none'}">${l.members.map(n=>qaNodeHtml(A,n,{focus:focus===n})).join('')}</div>`:'';
    html+=`<div class="qa-tree-leader">
      ${qaNodeHtml(A,l.name,{leader:true,subs:l.subs,liberal:l.liberal,focus:focus===l.name})}
      <div class="lsum">${has?`带教 ${l.members.length} 人 · 本月答疑学员 ${fmt(sumStu)} · 本月接单 ${fmt(sumRec)}`:''}</div>
      ${toggle}
      ${members}
    </div>`;
  });
  html+='</div>';
  $('qaTreeCards').innerHTML=html;
}
function qaTreeTip(A,name){
  const m=qaNodeMetric(A,name);
  if(m.missing)return name+'：底表无记录';
  const subj=m.subjArr.join('、')||'—';
  const timeTxt=m.timeAvg==null?'—':m.timeAvg.toFixed(2)+'′';
  return `<b>${name}</b><br/>累计学员：${fmt(m.stuAll)}<br/>本月答疑学员：${m.stuImport==null?'—':fmt(m.stuImport)}<br/>本月接单：${fmt(m.curRec)}<br/>平均时效：${timeTxt}<br/>科目：${subj}`;
}
function renderQaTreeChart(A){
  const c=chart('qaTreeChart');if(!c)return;
  const treeData={name:QA_TREE.boss,children:QA_TREE.leaders.map(l=>({
    name:l.name,children:l.members.map(n=>({name:n}))
  }))};
  c.setOption({
    tooltip:{formatter:tt=>qaTreeTip(A,tt.data.name)},
    series:[{type:'tree',data:[treeData],orient:'horizontal',layout:'orthogonal',
      top:'6%',left:'12%',right:'14%',bottom:'6%',symbol:'circle',symbolSize:9,
      expandAndCollapse:false,initialTreeDepth:-1,
      label:{position:'right',verticalAlign:'middle',fontSize:11,color:'#1f2733'},
      leaves:{label:{position:'right',verticalAlign:'middle'}},
      lineStyle:{color:'#c6cddf',width:1.2},itemStyle:{color:'#2f54eb'}
    }]
  },true);
}
function renderQaKpi(){
  const allNames=[QA_TREE.boss,...QA_TREE.leaders.flatMap(l=>[l.name,...l.members])];
  const fullCount=1+QA_TREE.leaders.length;
  const partCount=QA_TREE.leaders.reduce((t,l)=>t+l.members.length,0);
  const elF=$('qaKpiFull'),elP=$('qaKpiPart'),elT=$('qaKpiTime'),elS=$('qaKpiStu'),elSub=$('qaKpiStuSub');
  if(elF)elF.textContent=fmt(fullCount);
  if(elP)elP.textContent=fmt(partCount);
  const tm=timeAvgOf(allNames);
  if(elT)elT.textContent=tm!=null?tm.toFixed(2)+'′':'—';
  if(elT&&elT.nextElementSibling)elT.nextElementSibling.textContent=tm!=null?'人均算术平均':(TIME_SEG==='9-12'?'9–12月待导入':'时效表未导入');
  const stu=STU_DATA&&STU_DATA.teacherStu;
  const vals=stu?Object.values(stu):[];
  if(vals.length){
    const mean=+(vals.reduce((x,y)=>x+y,0)/vals.length).toFixed(1);
    if(elS)elS.textContent=mean.toFixed(1);
    if(elSub)elSub.textContent=`人均上月答疑学员（${vals.length} 人）`;
  }else{
    if(elS)elS.textContent='—';
    if(elSub)elSub.textContent='学员表未导入';
  }
}
function renderQaTree(A){
  const cardEl=$('qaTreeCards'),chartEl=$('qaTreeChart');
  const isCard=state.qaTreeView==='card';
  cardEl.style.display=isCard?'':'none';
  chartEl.style.display=isCard?'none':'';
  if(isCard)renderQaTreeCards(A);else renderQaTreeChart(A);
}
function qaCurStu(A,name){const p=A.qa[name];if(!p)return 0;const k=A.latest;return k!=null&&p.mStu[k]?p.mStu[k].size:0;}
function qaPiePlaceholder(id){
  const c=chart(id);if(!c)return;
  c.setOption({
    title:{text:'数据待补充',left:'center',top:'42%',textStyle:{color:'#b0b6c8',fontSize:13,fontWeight:400}},
    series:[{type:'pie',radius:['36%','60%'],center:['50%','42%'],silent:true,itemStyle:{color:'#eef1f7'},data:[{value:1}]}]
  },true);
}
function renderQaPies(A){
  const teamRows=QA_GROUPS.map(g=>({name:g.name,value:qaGroupMembers(g.leaders).reduce((t,n)=>t+qaCurStu(A,n),0)}))
    .filter(x=>x.value>0).sort((a,b)=>b.value-a.value);
  regionPie('pieQaTeam',teamRows.map((x,i)=>({...x,itemStyle:{color:PIE_PALETTE[i%PIE_PALETTE.length]}})));
  const squadRows=QA_TREE.leaders.map(l=>({name:l.name,value:qaCurStu(A,l.name)+l.members.reduce((t,n)=>t+qaCurStu(A,n),0)}))
    .filter(x=>x.value>0).sort((a,b)=>b.value-a.value);
  regionPie('pieQaSquad',squadRows.map((x,i)=>({...x,itemStyle:{color:PIE_PALETTE[i%PIE_PALETTE.length]}})));
  renderQaTime();
}
/* ===== 兼职预期与实际测算 ===== */
function subjBucket(c){
  if(/物理/.test(c))return '物理';
  if(/化学/.test(c))return '化学';
  if(/数学/.test(c)){if(/高考|高中/.test(c))return '高考数学';if(/中考|初中/.test(c))return '中考数学';return null;}
  return null;
}
function addMonths(base,n){
  const [y,m]=base.split('-').map(Number);const d=new Date(y,m-1+n,1);
  return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0');
}
function subjectRates(){
  const months=DATA.months.filter(m=>m!=='未知');
  const recent=months.slice(-8);const ri=new Set(recent.map(m=>months.indexOf(m)));
  const map={};
  for(const r of DATA.recs){
    if(r[8])continue; if(state.onlyValid&&isExpired(r))continue;
    if(!ri.has(r[1]))continue;
    const b=subjBucket(DATA.courses[r[2]]);if(!b)continue;
    const key=b+'|'+r[3]+'|'+r[1];(map[key]||(map[key]=new Set())).add(r[0]);
  }
  const agg={};
  for(const k in map){const b=k.split('|')[0];(agg[b]||(agg[b]=[])).push(map[k].size);}
  const out={};
  for(const b in agg){const a=agg[b];out[b]=Math.round(a.reduce((s,x)=>s+x,0)/a.length);}
  return {rates:out,window:recent.length?recent[0]+' ~ '+recent[recent.length-1]:''};
}
function computeForecast(){
  const T=window.__TEACHERS__||[];const sr=subjectRates();const rates=sr.rates;
  const g=Number(state.growth)||1;const base=(window.__TEACHERS_META__||{}).baseMonth||'2026-11';
  const ovAll=readExpOv();
  const rows=T.map(t=>{
    const ov=ovAll[expKey(t.subj,t.name)]||{};
    const expGroup=ov.expGroup??t.expGroup, expStu=ov.expStu??t.expStu, expPay=ov.expPay??t.expPay;
    const rate=(rates[t.subj]||0)*g;
    const gapG=expGroup-t.actGroup;
    const monthsG=rate>0?Math.ceil(gapG/rate):Infinity;
    const conv=t.actGroup>0?t.actStu/t.actGroup:0;
    const stuGrowth=rate*conv;
    const stuGap=expStu-t.actStu;
    const monthsS=(t.stuUnconfirmed||stuGrowth<=0)?Infinity:(stuGap<=0?0:Math.ceil(stuGap/stuGrowth));
    const fillM=Math.min(monthsG,monthsS);
    const byGroup=monthsG<=monthsS;
    return Object.assign({},t,{expGroup,expStu,expPay,rate:Math.round(rate),monthsG,monthsS,fillM:Number.isFinite(fillM)?fillM:null,
      fillMonth:Number.isFinite(fillM)?addMonths(base,Math.max(0,fillM)):null,byGroup,
      grpPct:expGroup?t.actGroup/expGroup:0, stuPct:expStu?t.actStu/expStu:0,
      full:(t.actGroup>=expGroup)||(expStu&&t.actStu>=expStu&&!t.stuUnconfirmed)});
  });
  const subj={};
  for(const r of rows){const s=subj[r.subj]||(subj[r.subj]={expGroup:0,actGroup:0,expStu:0,actStu:0,n:0,fill6:0,earliest:null,rate:Math.round((rates[r.subj]||0)*g)});
    s.expGroup+=r.expGroup;s.actGroup+=r.actGroup;s.expStu+=r.expStu;s.actStu+=r.actStu;s.n++;
    if(r.fillM!=null&&r.fillM<=6)s.fill6++;
    if(r.fillM!=null&&(s.earliest==null||r.fillM<s.earliest))s.earliest=r.fillM;
  }
  return {rows,subj,rates,win:sr.window,base};
}
function fillBadge(r){
  if(r.full)return '<span class="badge full">已接满</span>';
  if(r.fillM==null)return '<span class="badge mid">待确认</span>';
  if(r.fillM<=6)return `<span class="badge soon">${r.fillMonth} · ${r.fillM}月</span>`;
  if(r.fillM<=12)return `<span class="badge mid">${r.fillMonth} · ${r.fillM}月</span>`;
  return `<span class="badge far">${r.fillMonth} · ${r.fillM}月</span>`;
}
let LASTF=null;
function renderCalc(){
  if(!window.__TEACHERS__)return;
  const F=computeForecast();LASTF=F;
  const meta=(window.__TEACHERS_META__||{});
  const cnt=s=>F.subj[s]?F.subj[s].n:0;
  $('calcIntro').innerHTML=`共 <b>${F.rows.length}</b> 位答疑兼职（物理${cnt('物理')}/化学${cnt('化学')}/高考数学${cnt('高考数学')}/中考数学${cnt('中考数学')}）。`
    +`推算增速取自主底表各学科<b>往月月均新增学员</b>（${F.win}）：`
    +Object.keys(F.rates).filter(k=>F.rates[k]>5).map(k=>`${k} ${F.rates[k]}/月`).join('、')
    +`。当前增速档 ×${state.growth}。${meta.salaryFormula?'薪资口径：'+meta.salaryFormula+'。':''}`;
  const order=['物理','化学','高考数学','中考数学'].filter(s=>F.subj[s]);
  chart('chartSubjGroup').setOption({tooltip:{trigger:'axis',axisPointer:{type:'shadow'}},legend:{top:0,textStyle:{color:'#7a8199'}},grid:baseGrid,
    xAxis:{type:'category',data:order,...axisStyle},yAxis:{type:'value',...axisStyle},
    series:[
      {name:'预期最大群量',type:'bar',barMaxWidth:34,itemStyle:{color:'#adc6ff',borderRadius:[4,4,0,0]},data:order.map(s=>F.subj[s].expGroup)},
      {name:'11月实际群量',type:'bar',barMaxWidth:34,itemStyle:{color:'#2f54eb',borderRadius:[4,4,0,0]},data:order.map(s=>F.subj[s].actGroup),label:{show:true,position:'top',fontSize:10,color:'#7a8199',formatter:p=>Math.round(F.subj[order[p.dataIndex]].actGroup/F.subj[order[p.dataIndex]].expGroup*100)+'%'}}
    ]},true);
  chart('chartSubjStu').setOption({tooltip:{trigger:'axis',axisPointer:{type:'shadow'}},legend:{top:0,textStyle:{color:'#7a8199'}},grid:baseGrid,
    xAxis:{type:'category',data:order,...axisStyle},yAxis:{type:'value',...axisStyle},
    series:[
      {name:'预期最大学员数',type:'bar',barMaxWidth:34,itemStyle:{color:'#b5f5ec',borderRadius:[4,4,0,0]},data:order.map(s=>F.subj[s].expStu)},
      {name:'11月实际学员数',type:'bar',barMaxWidth:34,itemStyle:{color:'#13c2c2',borderRadius:[4,4,0,0]},data:order.map(s=>F.subj[s].actStu),label:{show:true,position:'top',fontSize:10,color:'#7a8199',formatter:p=>Math.round(F.subj[order[p.dataIndex]].actStu/F.subj[order[p.dataIndex]].expStu*100)+'%'}}
    ]},true);
  renderTimeline(F,order);renderHire(F,order);renderCalcTable(F);
}
function renderTimeline(F,order){
  const cats=F.rows.map(r=>r.name);
  const data=F.rows.map(r=>{
    const m=r.fillM==null?18:Math.min(r.fillM,18);
    let col=r.full?'#cf1322':m<=6?'#fa8c16':m<=12?'#fadb14':'#52c41a';
    return {value:m,itemStyle:{color:col}};
  });
  chart('chartFillTimeline').setOption({tooltip:{trigger:'axis',axisPointer:{type:'shadow'},formatter:ps=>{const i=ps[0].dataIndex;const r=F.rows[i];return r.name+'（'+r.subj+'）<br/>群量 '+fmt(r.actGroup)+'/'+fmt(r.expGroup)+'（'+Math.round(r.grpPct*100)+'%）<br/>学员 '+fmt(r.actStu)+'/'+fmt(r.expStu)+(r.stuUnconfirmed?'（未确认）':'')+'<br/>预计接满：'+(r.full?'已接满':(r.fillMonth||'待确认')+'（'+(r.fillM==null?'-':r.fillM)+'月'+(r.byGroup?'·群量先到':'·学员先到')+'）');}},
    grid:{left:8,right:46,top:30,bottom:8,containLabel:true},
    xAxis:{type:'value',name:'距'+F.base+'(月)',nameTextStyle:{color:'#7a8199',fontSize:10},min:0,max:18,...axisStyle},
    yAxis:{type:'category',data:cats,...axisStyle,axisLabel:{color:'#4a5168',fontSize:11}},
    series:[{type:'bar',barMaxWidth:12,data,
      markLine:{silent:true,symbol:'none',lineStyle:{color:'#cf1322',type:'dashed'},label:{formatter:'6个月',color:'#cf1322',fontSize:10},data:[{xAxis:6}]},
      label:{show:true,position:'right',fontSize:10,color:'#7a8199',formatter:p=>{const r=F.rows[p.dataIndex];return r.full?'满':(r.fillM==null?'?':r.fillM+'月');}}}]},true);
}
function renderHire(F,order){
  $('hireBox').innerHTML=order.map(s=>{const x=F.subj[s];
    const earliest=x.earliest==null?'-':addMonths(F.base,x.earliest);
    const warn=x.fill6>0;
    return `<div class="hireCard${warn?' warn':''}"><div class="hs">${s}（${x.n}人）</div>
      <div class="hl">月均接群 <b>${x.rate}</b>/人·月<br/>
      半年内接满 <b style="color:${warn?'#cf1322':'#389e0d'}">${x.fill6}</b> 人<br/>
      最早接满 <b>${earliest}</b><br/>
      ${warn?'<span style="color:#cf1322">建议提前储备 '+x.fill6+' 名兼职</span>':'产能充足，暂无缺口'}</div></div>`;
  }).join('');
}
function renderCalcTable(F){
  const sel=$('calcSubjectFilter');
  if(sel.options.length<=1)sel.innerHTML='<option value="all">全部学科</option>'+[...new Set(F.rows.map(r=>r.subj))].map(s=>`<option${s===state.calcSubject?' selected':''}>${s}</option>`).join('');
  let rows=F.rows.slice();
  if(state.calcSubject!=='all')rows=rows.filter(r=>r.subj===state.calcSubject);
  if(state.calcSearch)rows=rows.filter(r=>r.name.includes(state.calcSearch));
  const s=state.calcSort;
  rows.sort((a,b)=>s.key==='name'?s.dir*a.name.localeCompare(b.name,'zh')
    :s.key==='grpPct'?s.dir*(a.grpPct-b.grpPct)
    :s.key==='stuPct'?s.dir*(a.stuPct-b.stuPct)
    :s.key==='fillM'?s.dir*((a.fillM==null?999:a.fillM)-(b.fillM==null?999:b.fillM))
    :s.dir*((a[s.key]||0)-(b[s.key]||0)));
  const bar=(p,c)=>`<div class="prog"><i style="width:${Math.min(100,Math.round(p*100))}%;background:${c}"></i></div>`;
  const expSpan=(r,field,val)=>`<span class="exp-edit" data-subj="${r.subj}" data-name="${r.name}" data-field="${field}" data-val="${val}" title="点击修改预期值">${fmt(val)}</span>`;
  $('calcTable').innerHTML='<thead><tr><th data-k="name">姓名'+arrow(s,'name')+'</th><th>学科</th>'
    +'<th class="num" data-k="grpPct">群量 实际/预期'+arrow(s,'grpPct')+'</th><th>达成</th>'
    +'<th class="num" data-k="stuPct">学员 实际/预期'+arrow(s,'stuPct')+'</th><th>达成</th>'
    +'<th class="num" data-k="rate">月增速'+arrow(s,'rate')+'</th>'
    +'<th class="num" data-k="fillM">预计接满'+arrow(s,'fillM')+'</th><th>薪资 实际/预期</th></tr></thead><tbody>'+
    rows.map(r=>`<tr>
      <td>${avatar(r.name)}${r.name}</td>
      <td>${r.subj}</td>
      <td class="num">${fmt(r.actGroup)} / ${expSpan(r,'expGroup',r.expGroup)}</td>
      <td><div class="pcell">${bar(r.grpPct,'#2f54eb')}<span class="pn">${Math.round(r.grpPct*100)}%</span></div></td>
      <td class="num">${fmt(r.actStu)} / ${expSpan(r,'expStu',r.expStu)}${r.stuUnconfirmed?'<span style="color:#d46b08">*</span>':''}</td>
      <td><div class="pcell">${bar(r.stuPct,'#13c2c2')}<span class="pn">${Math.round(r.stuPct*100)}%</span></div></td>
      <td class="num">${r.rate}</td>
      <td class="num">${fillBadge(r)}</td>
      <td class="num">${fmt(r.actPay)} / ${expSpan(r,'expPay',r.expPay)}</td>
    </tr>`).join('')+'</tbody>';
}

function renderSvTable(A){
  let rows=Object.entries(A.sv).map(([name,p])=>({name,scope:[...p.subjects].filter(Boolean).join('/'),stu:p.stu.size,rec:p.rec,avg:last3Avg(p,A.nM)}));
  sortRows(rows,state.svSort);const s=state.svSort;
  $('svTable').innerHTML='<thead><tr><th data-k="name">姓名'+arrow(s,'name')+'</th><th>学科范围</th><th class="num" data-k="stu">群量(学员)'+arrow(s,'stu')+'</th><th class="num" data-k="rec">科目数'+arrow(s,'rec')+'</th><th class="num" data-k="avg">近3月月均'+arrow(s,'avg')+'</th></tr></thead><tbody>'+
    rows.map(r=>`<tr><td><span class="expander" data-p="${r.name}">月度 ▸</span>${avatar(r.name)}${r.name}</td><td>${r.scope||'-'}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td><td class="num">${r.avg.toFixed(1)}</td></tr>`).join('')+'</tbody>';
}
function productCoverage(A){
  const m={};
  for(const r of A.recs){
    const c=r[2];
    const b=m[c]||(m[c]={rec:0,stu:new Set(),prov:new Set(),city:new Set()});
    b.rec++;b.stu.add(r[0]);b.prov.add(r[5]);b.city.add(r[6]);
  }
  return m;
}
function renderCourseTable(A){
  const cov=productCoverage(A);
  const rows=Object.entries(cov).filter(([i])=>catFilter(DATA.courses[i])).map(([i,b])=>({
    i, name:DATA.courses[i], info:CINFO[i], rec:b.rec, stu:b.stu.size,
    provN:b.prov.size, cityN:b.city.size
  })).sort((a,b)=>state.metric==='rec'?b.rec-a.rec:b.stu-a.stu);
  $('courseTable').innerHTML='<thead><tr><th>产品（课程名）</th><th>学段</th><th class="num">覆盖省</th><th class="num">覆盖市</th><th class="num">学员数</th><th class="num">科目数</th></tr></thead><tbody>'+
    rows.map(r=>`<tr class="clickable" data-c="${r.i}"><td>${r.name}</td><td>${r.info.stage}</td><td class="num">${fmt(r.provN)}</td><td class="num">${fmt(r.cityN)}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td></tr>`).join('')+'</tbody>';
  $('courseTable').querySelectorAll('tr[data-c]').forEach(tr=>tr.addEventListener('click',()=>productRegionDrill(+tr.dataset.c)));
}

/* matrix */
let matrixCache=null;
function buildMatrix(A){
  const labels=A.months.map(x=>x.m);let rows=[];
  const mPos={};A.months.forEach((x,k)=>mPos[x.i]=k);
  if(state.matrix==='product'){
    const acc={};
    for(const r of A.recs){const k=mPos[r[1]];if(k==null)continue;const key=DATA.courses[r[2]];
      const a=acc[key]||(acc[key]=state.metric==='rec'?{vals:new Array(A.nM).fill(0)}:{sets:Array.from({length:A.nM},()=>new Set())});
      if(state.metric==='rec')a.vals[k]++;else a.sets[k].add(r[0]);}
    rows=Object.entries(acc).map(([name,a])=>{const vals=state.metric==='rec'?a.vals:a.sets.map(s=>s.size);return{name,vals,total:vals.reduce((x,y)=>x+y,0)};});
  }else{
    const agg=state.matrix==='qa'?A.qa:(state.matrix==='agent'?A.agent:A.sv);
    rows=Object.entries(agg).map(([name,p])=>{const vals=state.metric==='rec'?p.mRec.slice():p.mStu.map(s=>s.size);return{name,vals,total:vals.reduce((a,b)=>a+b,0)};});
  }
  rows.sort((a,b)=>b.total-a.total);
  const colTotals=labels.map((_,k)=>rows.reduce((t,r)=>t+r.vals[k],0));
  matrixCache={labels,rows,colTotals};return matrixCache;
}
function renderMatrix(A){
  const M=buildMatrix(A);
  $('matrixNote').textContent='当前口径：'+(state.metric==='rec'?'科目数':'学员数（月内去重）')+'。学员数口径下同一学员跨月分别计入各月，合计列为各月之和。';
  $('matrixTable').innerHTML='<thead><tr><th>名称</th>'+M.labels.map(m=>`<th class="num">${m}</th>`).join('')+'<th class="num">合计</th></tr></thead><tbody>'+
    M.rows.map(r=>`<tr><td>${r.name}</td>${r.vals.map(v=>`<td class="num">${v?fmt(v):'<span style="color:#c3c8d8">·</span>'}</td>`).join('')}<td class="num"><b>${fmt(r.total)}</b></td></tr>`).join('')+
    `<tr><td><b>合计</b></td>${M.colTotals.map(v=>`<td class="num"><b>${fmt(v)}</b></td>`).join('')}<td class="num"><b>${fmt(M.colTotals.reduce((a,b)=>a+b,0))}</b></td></tr></tbody>`;
  syncSlider();
}
function syncSlider(){
  const w=$('matrixWrap');const max=w.scrollWidth-w.clientWidth;
  $('matrixSlider').value=max>0?Math.round(w.scrollLeft/max*1000):0;
  $('matrixPos').textContent=max>0?Math.round(w.scrollLeft/max*100)+'%':'0%';
}
function exportMatrix(){
  if(!matrixCache)return;const M=matrixCache;
  const lines=[['名称',...M.labels,'合计'].join(',')];
  M.rows.forEach(r=>lines.push([r.name,...r.vals,r.total].join(',')));
  lines.push(['合计',...M.colTotals,M.colTotals.reduce((a,b)=>a+b,0)].join(','));
  const blob=new Blob(['\ufeff'+lines.join('\r\n')],{type:'text/csv;charset=utf-8'});
  const a=document.createElement('a');a.href=URL.createObjectURL(blob);
  a.download=({product:'月度产品',qa:'月度答疑老师',sv:'月度服务学管',agent:'月度代理商'})[state.matrix]+'分配矩阵_'+(state.metric==='rec'?'科目数':'学员数')+'.csv';
  a.click();URL.revokeObjectURL(a.href);
}

/* modal & drills */
let mBackFn=null;
let DRILL=null;
let MODAL_STACK=[];
let CURRENT_LAYER=null;
function showLayer(title,sub,paint,root){
  if(root){MODAL_STACK=[];}
  else if(CURRENT_LAYER){MODAL_STACK.push(CURRENT_LAYER);}
  CURRENT_LAYER={title,sub,paint};
  $('mTitle').textContent=title;$('mSub').textContent=sub;
  const mbox=document.querySelector('#modal .mbox');if(mbox)mbox.style.transform='';
  paint();
  $('modal').classList.add('on');
  updateBack();
}
function backLayer(){
  if(MODAL_STACK.length){
    CURRENT_LAYER=MODAL_STACK.pop();
    $('mTitle').textContent=CURRENT_LAYER.title;$('mSub').textContent=CURRENT_LAYER.sub;
    const mbox=document.querySelector('#modal .mbox');if(mbox)mbox.style.transform='';
    CURRENT_LAYER.paint();
    updateBack();
  }else if(mBackFn){mBackFn();}
  else closeModal();
}
function updateBack(){$('mBack').style.display=(MODAL_STACK.length||mBackFn)?'':'none';}
function openModal(title,sub,html,backFn){
  showLayer(title,sub,()=>{$('mBody').innerHTML=html;},true);
  mBackFn=backFn||null;
  updateBack();
}
function closeModal(){if(ZOOM_CHART){ZOOM_CHART.dispose();ZOOM_CHART=null;}const mbox=document.querySelector('#modal .mbox');if(mbox)mbox.style.transform='';$('modal').classList.remove('on');mBackFn=null;DRILL=null;MODAL_STACK=[];CURRENT_LAYER=null;}
function bindModalDrag(){
  const head=$('mhead');const mbox=document.querySelector('#modal .mbox');
  if(!head||!mbox)return;
  head.addEventListener('mousedown',e=>{
    if(e.target.closest('.x')||e.target.closest('.back'))return;
    const sx=e.clientX,sy=e.clientY;
    const m=/translate\((-?[\d.]+)px,\s*(-?[\d.]+)px\)/.exec(mbox.style.transform);
    const ox=m?parseFloat(m[1]):0,oy=m?parseFloat(m[2]):0;
    head.classList.add('dragging');e.preventDefault();
    const mv=ev=>{mbox.style.transform=`translate(${ox+ev.clientX-sx}px,${oy+ev.clientY-sy}px)`;};
    const up=()=>{head.classList.remove('dragging');document.removeEventListener('mousemove',mv);document.removeEventListener('mouseup',up);};
    document.addEventListener('mousemove',mv);document.addEventListener('mouseup',up);
  });
}
function drillToolbar(){
  return '<div style="display:flex;gap:8px;align-items:center;padding:10px 12px;background:#fafbfe;border-bottom:1px solid var(--line)">'+
    '<span style="color:var(--muted);font-size:12px">大类</span><select id="drillCatSel">'+
    ['all',...CATS].map(c=>`<option value="${c}"${state.drillCat===c?' selected':''}>${c==='all'?'全部':c}</option>`).join('')+'</select>'+
    '<span style="color:var(--muted);font-size:12px;margin-left:auto">点击「科目数/学员数」表头切换升降序</span></div>';
}
function productTable(recs){
  const acc={};
  for(const r of recs){
    const name=DATA.courses[r[2]];
    if(state.drillCat!=='all'&&catOf(name)!==state.drillCat)continue;
    const b=acc[r[2]]||(acc[r[2]]={rec:0,stu:new Set()});b.rec++;b.stu.add(r[0]);
  }
  const s=state.drillSort;
  const rows=Object.entries(acc).map(([i,b])=>({n:DATA.courses[i],rec:b.rec,stu:b.stu.size})).sort((a,b)=>s.dir*((a[s.key]||0)-(b[s.key]||0)));
  return '<table><thead><tr><th>产品（课程名）</th><th class="num" data-sort="rec" style="cursor:pointer">科目数'+arrow(s,'rec')+'</th><th class="num" data-sort="stu" style="cursor:pointer">学员数'+arrow(s,'stu')+'</th></tr></thead><tbody>'+rows.map(r=>`<tr><td>${r.n}</td><td class="num">${fmt(r.rec)}</td><td class="num">${fmt(r.stu)}</td></tr>`).join('')+'</tbody></table>';
}
function productRegionDrill(c){
  const name=DATA.courses[c];
  const sub=LASTA.recs.filter(r=>r[2]===c);
  const tot=state.metric==='rec'?sub.length:new Set(sub.map(r=>r[0])).size;
  const acc={};
  for(const r of sub){const b=acc[r[5]]||(acc[r[5]]={rec:0,stu:new Set()});b.rec++;b.stu.add(r[0]);}
  const rows=Object.entries(acc).map(([i,b])=>{const stu=b.stu.size;const v=val(b,state.metric);return{i:+i,name:DATA.provs[i]||'未知',rec:b.rec,stu,pct:tot?v/tot:0};});
  let kw='',region='all',sort={key:'stu',dir:-1};
  const showPct=r=>tot?(r.pct*100).toFixed(1)+'%':'-';
  const valOf=r=>sort.key==='rec'?r.rec:sort.key==='pct'?r.pct:r.stu;
  function filtered(){
    return rows.filter(r=>(region==='all'||regionOf(r.name)===region)&&(!kw||r.name.includes(kw))).sort((a,b)=>sort.dir*(valOf(a)-valOf(b)));
  }
  function renderBody(){
    const list=filtered();
    const tb=$('mBody').querySelector('tbody');
    tb.innerHTML=list.map(r=>`<tr class="clickable" data-prov="${r.i}"><td>${r.name}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td><td class="num">${showPct(r)}</td></tr>`).join('')
      ||'<tr><td colspan="4" style="color:var(--faint);padding:14px">无匹配省份</td></tr>';
    tb.querySelectorAll('tr[data-prov]').forEach(tr=>tr.addEventListener('click',()=>productCityDrill(c,+tr.dataset.prov)));
  }
  function headHtml(){
    return '<table><thead><tr><th>省份</th><th class="num" data-sort="stu" style="cursor:pointer">学员数'+arrow(sort,'stu')+'</th><th class="num" data-sort="rec" style="cursor:pointer">科目数'+arrow(sort,'rec')+'</th><th class="num" data-sort="pct" style="cursor:pointer">占比'+arrow(sort,'pct')+'</th></tr></thead><tbody></tbody></table>';
  }
  function toolbarHtml(){
    const opts=['all',...REGIONS.map(r=>r.name)].map(x=>`<option value="${x}"${region===x?' selected':''}>${x==='all'?'全部':x}</option>`).join('');
    return `<div class="toolbar" style="margin:0 0 10px"><select id="pfRegion">${opts}</select><input type="search" id="pfKw" placeholder="搜索省份…" value="${kw}"></div>`;
  }
  function bindControls(){
    $('pfRegion').onchange=e=>{region=e.target.value;renderBody();};
    $('pfKw').oninput=e=>{kw=e.target.value;renderBody();};
    $('mBody').querySelectorAll('th[data-sort]').forEach(th=>th.onclick=()=>{const k=th.dataset.sort;sort.dir=sort.key===k?-sort.dir:-1;sort.key=k;$('mBody').innerHTML=toolbarHtml()+headHtml();bindControls();renderBody();});
  }
  function paint(){$('mBody').innerHTML=toolbarHtml()+headHtml();bindControls();renderBody();}
  showLayer(name+' · 地区分布','当前筛选范围内；大区 / 名称可筛选，点击省份查看城市销量',paint,true);
}
function productCityDrill(c,p){
  const sub=LASTA.recs.filter(r=>r[2]===c&&r[5]===p);
  const tot=state.metric==='rec'?sub.length:new Set(sub.map(r=>r[0])).size;
  const acc={};
  for(const r of sub){const b=acc[r[6]]||(acc[r[6]]={rec:0,stu:new Set()});b.rec++;b.stu.add(r[0]);}
  const rows=Object.entries(acc).map(([i,b])=>{const stu=b.stu.size;const v=val(b,state.metric);return{i:+i,name:DATA.cities[i]||'未知',rec:b.rec,stu,pct:tot?v/tot:0};});
  let kw='',sort={key:'stu',dir:-1};
  const showPct=r=>tot?(r.pct*100).toFixed(1)+'%':'-';
  const valOf=r=>sort.key==='rec'?r.rec:sort.key==='pct'?r.pct:r.stu;
  function filtered(){return rows.filter(r=>!kw||r.name.includes(kw)).sort((a,b)=>sort.dir*(valOf(a)-valOf(b)));}
  function renderBody(){
    const list=filtered();
    const tb=$('mBody').querySelector('tbody');
    tb.innerHTML=list.map(r=>`<tr><td>${r.name}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td><td class="num">${showPct(r)}</td></tr>`).join('')
      ||'<tr><td colspan="4" style="color:var(--faint);padding:14px">无匹配城市</td></tr>';
  }
  function headHtml(){
    return '<table><thead><tr><th>城市</th><th class="num" data-sort="stu" style="cursor:pointer">学员数'+arrow(sort,'stu')+'</th><th class="num" data-sort="rec" style="cursor:pointer">科目数'+arrow(sort,'rec')+'</th><th class="num" data-sort="pct" style="cursor:pointer">占比'+arrow(sort,'pct')+'</th></tr></thead><tbody></tbody></table>';
  }
  function toolbarHtml(){
    return `<div class="toolbar" style="margin:0 0 10px"><input type="search" id="pfKw" placeholder="搜索城市…" value="${kw}"></div>`;
  }
  function bindControls(){
    $('pfKw').oninput=e=>{kw=e.target.value;renderBody();};
    $('mBody').querySelectorAll('th[data-sort]').forEach(th=>th.onclick=()=>{const k=th.dataset.sort;sort.dir=sort.key===k?-sort.dir:-1;sort.key=k;$('mBody').innerHTML=toolbarHtml()+headHtml();bindControls();renderBody();});
  }
  function paint(){$('mBody').innerHTML=toolbarHtml()+headHtml();bindControls();renderBody();}
  showLayer(DATA.provs[p]+' · 城市','该产品在本省的城市销量；可搜索 / 排序',paint,false);
}
function bindDrillControls(){
  const sel=$('drillCatSel');
  if(sel)sel.addEventListener('change',e=>{state.drillCat=e.target.value;refreshDrill();});
  $('mBody').querySelectorAll('th[data-sort]').forEach(th=>th.addEventListener('click',()=>{
    const k=th.dataset.sort,s=state.drillSort;s.dir=s.key===k?-s.dir:-1;s.key=k;refreshDrill();
  }));
}
function refreshDrill(){if(CURRENT_LAYER)CURRENT_LAYER.paint();}
function openProductDrill(title,sub,recs,backFn,extra,root){
  DRILL={title,sub,recs,backFn,extra};
  const paint=()=>{
    $('mBody').innerHTML=drillToolbar()+productTable(recs)+(extra?extra():'');
    bindDrillControls();
  };
  showLayer(title,sub,paint,!!root);
  if(backFn)mBackFn=backFn;
}
function regionDrill(recs,title,backFn){
  const acc={};
  for(const r of recs){const b=acc[r[5]]||(acc[r[5]]={rec:0,stu:new Set()});b.rec++;b.stu.add(r[0]);}
  const rows=Object.entries(acc).map(([i,b])=>({i:+i,name:DATA.provs[i],rec:b.rec,stu:b.stu.size})).sort((a,b)=>state.metric==='rec'?b.rec-a.rec:b.stu-a.stu);
  const html='<table><thead><tr><th>省份</th><th class="num">学员数</th><th class="num">科目数</th></tr></thead><tbody>'+
    rows.map(r=>`<tr class="clickable" data-prov="${r.i}"><td>${r.name}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td></tr>`).join('')+'</tbody></table>';
  const paint=()=>{
    $('mBody').innerHTML=html;
    $('mBody').querySelectorAll('tr[data-prov]').forEach(tr=>tr.addEventListener('click',()=>provDrill(+tr.dataset.prov,recs)));
  };
  showLayer(title,'点击省份行查看该省热销产品与城市',paint,!backFn);
  if(backFn)mBackFn=backFn;
}
function provDrill(p,recs,backFn){
  const sub=recs.filter(r=>r[5]===p);
  const extra=()=>{
    const cityAcc={};
    for(const r of sub){const b=cityAcc[r[6]]||(cityAcc[r[6]]={rec:0,stu:new Set()});b.rec++;b.stu.add(r[0]);}
    const cities=Object.entries(cityAcc).map(([i,b])=>({name:DATA.cities[i],rec:b.rec,stu:b.stu.size})).sort((a,b)=>b.rec-a.rec).slice(0,10);
    return '<div class="msec">城市 TOP10</div><table><thead><tr><th>城市</th><th class="num">科目数</th><th class="num">学员数</th></tr></thead><tbody>'+cities.map(c=>`<tr><td>${c.name}</td><td class="num">${fmt(c.rec)}</td><td class="num">${fmt(c.stu)}</td></tr>`).join('')+'</tbody></table>';
  };
  openProductDrill(DATA.provs[p]+' · 产品与城市','当前筛选范围内；可按大类筛选、点表头排序',sub,null,extra,false);
}
function cityListDrill(recs){
  const acc={};
  for(const r of recs){const b=acc[r[6]]||(acc[r[6]]={rec:0,stu:new Set()});b.rec++;b.stu.add(r[0]);}
  const rows=Object.entries(acc).map(([i,b])=>({i:+i,name:DATA.cities[i],rec:b.rec,stu:b.stu.size})).filter(x=>x.name!=='未知').sort((a,b)=>state.metric==='rec'?b.rec-a.rec:b.stu-a.stu);
  const html='<table><thead><tr><th>城市</th><th class="num">学员数</th><th class="num">科目数</th></tr></thead><tbody>'+
    rows.map(r=>`<tr class="clickable" data-ci="${r.i}"><td>${r.name}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td></tr>`).join('')+'</tbody></table>';
  const paint=()=>{
    $('mBody').innerHTML=html;
    $('mBody').querySelectorAll('tr[data-ci]').forEach(tr=>tr.addEventListener('click',()=>cityDrill(+tr.dataset.ci)));
  };
  showLayer('城市清单','点击城市行查看热销产品',paint,true);
}
function cityDrill(ci){
  openProductDrill(DATA.cities[ci]+' · 热销产品','当前筛选范围内；可按大类筛选、点表头排序',LASTA.recs.filter(r=>r[6]===ci),null,null,true);
}
function monthDrill(){
  const A=LASTA;if(A.latest==null)return;
  const mi=A.months[A.latest].i;
  const sub=A.recs.filter(r=>r[1]===mi);
  const extra=()=>{
    const provAcc={};
    for(const r of sub){const b=provAcc[r[5]]||(provAcc[r[5]]={rec:0,stu:new Set()});b.rec++;b.stu.add(r[0]);}
    const provs=Object.entries(provAcc).map(([i,b])=>({name:DATA.provs[i],rec:b.rec,stu:b.stu.size})).sort((a,b)=>b.rec-a.rec).slice(0,12);
    return '<div class="msec">省份 TOP12</div><table><thead><tr><th>省份</th><th class="num">学员数</th><th class="num">科目数</th></tr></thead><tbody>'+provs.map(p=>`<tr><td>${p.name}</td><td class="num">${fmt(p.stu)}</td><td class="num">${fmt(p.rec)}</td></tr>`).join('')+'</tbody></table>';
  };
  openProductDrill(A.months[A.latest].m+' · 省份与产品','当月新增/报课分布；可按大类筛选、点表头排序',sub,null,extra,true);
}
function qaDrill(){
  const rows=Object.entries(LASTA.qa).filter(([n])=>state.modalLib==='all'||LASTA.qaLib[n]===state.modalLib)
    .map(([n,p])=>({n,lib:LASTA.qaLib[n],stu:p.stu.size,rec:p.rec})).sort((a,b)=>b.stu-a.stu);
  const toolbar='<div style="display:flex;gap:6px;align-items:center;padding:10px 12px;background:#fafbfe;border-bottom:1px solid var(--line)"><span style="color:var(--muted);font-size:12px">文理</span>'+
    ['all','理科','文科','文理兼'].map(v=>`<button class="btn ghost" style="padding:4px 12px;font-size:12px;${state.modalLib===v?'background:var(--brand);color:#fff;border-color:var(--brand)':''}" data-lib="${v}">${v==='all'?'全部':v}</button>`).join('')+'</div>';
  const html=toolbar+'<table><thead><tr><th>姓名</th><th>文理</th><th>科目（接单量）</th><th class="num">群量(学员)</th><th class="num">科目数</th></tr></thead><tbody>'+rows.map(r=>`<tr><td>${avatar(r.n)}${r.n}</td><td>${libTag(r.lib)}</td><td>${subjTags(LASTA,r.n)}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td></tr>`).join('')+'</tbody></table>';
  openModal('答疑老师名单（'+rows.length+' 人）','群量 = 去重学员数；科目标签为该科接单量；头像为姓名首字生成',html,null);
  $('mBody').querySelectorAll('button[data-lib]').forEach(b=>b.addEventListener('click',()=>{state.modalLib=b.dataset.lib;qaDrill();}));
}
function qaTeamDrill(kind){
  const names=kind==='full'
    ? [QA_TREE.boss,...QA_TREE.leaders.map(l=>l.name)]
    : QA_TREE.leaders.flatMap(l=>l.members);
  const rows=names.map(n=>({n,m:qaNodeMetric(LASTA,n)}));
  const title=kind==='full'?'全职团队名单':'兼职团队名单';
  const html='<table><thead><tr><th>姓名</th><th>科目</th><th class="num">本月答疑学员</th><th class="num">本月接单</th><th class="num">平均时效</th></tr></thead><tbody>'+
    rows.map(r=>{const t=r.m.timeAvg==null?'—':r.m.timeAvg.toFixed(2)+'′';
      const stu=r.m.stuImport==null?'—':fmt(r.m.stuImport);
      return `<tr><td>${avatar(r.n)}${r.n}</td><td>${subjChips(r.m.subjArr)}</td><td class="num">${stu}</td><td class="num">${fmt(r.m.curRec)}</td><td class="num">${t}</td></tr>`;}).join('')+
    '</tbody></table>';
  openModal(title+'（'+rows.length+' 人）','答疑学员取自答疑学员数表，未导入则显示—；接单为底表当月条数；平均时效来自答疑时效表',html,null);
}
function svDrill(){
  const rows=Object.entries(LASTA.sv).map(([n,p])=>({n,stu:p.stu.size,rec:p.rec})).sort((a,b)=>b.stu-a.stu);
  const html='<table><thead><tr><th>姓名</th><th class="num">群量(学员)</th><th class="num">科目数</th></tr></thead><tbody>'+rows.map(r=>`<tr><td>${avatar(r.n)}${r.n}</td><td class="num">${fmt(r.stu)}</td><td class="num">${fmt(r.rec)}</td></tr>`).join('')+'</tbody></table>';
  openModal('服务学管名单（'+rows.length+' 人）','群量 = 去重学员数（2-3k 量级）；科目数含一人多科',html,null);
}
function expDrill(){regionDrill(LASTA.base.filter(r=>isExpired(r)),'已过期学员 · 地区分布',null);}

/* KPI + render */
function renderKpis(A){
  $('kpiStudents').textContent=fmt(A.students.size);
  $('kpiRecords').textContent=fmt(A.recs.length);
  $('kpiQa').textContent=fmt(A.qaPersons.size);
  $('kpiSv').textContent=fmt(A.svPersons.size);
  $('kpiProv').textContent=fmt(A.provs.size);
  $('kpiCitySub').textContent='覆盖城市 '+fmt(A.cities.size)+' 个';
  $('kpiExp').textContent=fmt(A.expiredStu.size);
  $('kpiExpSub').textContent=state.onlyValid?'有效期已过，默认不计入':'已计入统计（含过期）';
  if(A.latest!=null){
    const m=A.months[A.latest].m,nr=A.monthRec[A.latest],nn=A.monthNew[A.latest];
    $('kpiMonthNewT').textContent=m+' 新增学员';$('kpiMonthRecT').textContent=m+' 科目数';
    $('kpiMonthNew').textContent=fmt(nn['初中']+nn['高中']+nn['其他']);
    $('kpiMonthRec').textContent=fmt(nr['初中']+nr['高中']+nr['其他']);
  }else{$('kpiMonthNew').textContent='0';$('kpiMonthRec').textContent='0';}
}
function renderMeta(){
  $('metaInfo').textContent='数据来源：'+DATA.meta.source+' · '+fmt(DATA.meta.records)+' 条记录'+(DATA.meta.imported?'（本地导入 '+DATA.meta.imported+'，刷新后恢复快照）':' · 导出 '+DATA.meta.exportDate)+' · 统计基准日 '+state.asOf;
}
function renderNote(){
  $('footNote').textContent='提示：左侧切换模块；顶部筛选全局生效。完整口径说明见「数据与口径」页。';
  $('explainNote').innerHTML='口径说明：科目数 = 报课记录条数（一人多科计多科，原"报课人次"）；群量/学员数 = 按学员编号去重（服务学管群量即 2-3k 量级）。新增学员 = 首次转案在该月；老学员(存量) = 截至上月已报名累计；老学员(当月复报) = 之前报过且本月再报；总量 = 新增 + 老。产品维度严格按底稿「课程名称」，大类 = 中考/高考/初中/高中/其他。默认仅有效期内（截止日 ≥ '+state.asOf+'）且非测试；已过期单独列示。文理：理科=数理化生科学信息，文科=语英政史地，跨科=文理兼。代理商/门店取自底表「所属代理」「所属门店」；代理名后缀编号为底表原始编号，栏位为空或“--”归入“未标注”。头像为姓名首字生成（底表无照片）。导入新底表仅本会话生效。';
}
function renderSnap(){
  $('snapRecords').textContent=fmt(DATA.meta.records);
  const rm=realMonths();
  $('snapMonths').textContent=rm.length?rm[0].m+' ~ '+rm[rm.length-1].m:'-';
  $('snapCourses').textContent=fmt(DATA.courses.length);
  $('snapAsOf').textContent=state.asOf;
  $('importHint').textContent='当前数据来源：'+DATA.meta.source+(DATA.meta.imported?'（本地导入 '+DATA.meta.imported+'）':'（发布快照，导出 '+DATA.meta.exportDate+'）')+'。';
}
function renderAll(){
  const A=aggregate();LASTA=A;
  renderMeta();renderKpis(A);renderNote();renderSnap();
  renderStudents(A);renderSubjects(A);renderGrade(A);renderProduct(A);
  renderMap(A,'chartMap',true);renderMap(A,'chartMapOv');
  refreshRegionPanels();
  renderSvChart(A,'chartSv');renderSvChart(A,'chartSvOv');
  renderQaChart(A,'chartQaOv',10);
  renderQaPies(A);
  renderQaTable(A);renderQaTree(A);renderQaKpi();renderSvTable(A);renderCourseTable(A);renderMatrix(A);
  const gA=geoAgentA(A);
  renderAgentKpi(gA);renderAgentTop(gA);renderAgentLayer(gA);renderShopTop(gA);renderAgentPies(gA);renderAgentRegion(gA);renderAgentMap(A);renderAgentTable(gA);
}
/* views */
const VIEWS={
  overview:['chartStudents','chartSubjects','chartMapOv','chartQaOv','chartSvOv'],
  qa:['pieQaTeam','pieQaSquad','pieQaTimeSquad','pieQaTimeLib','qaTreeChart'], qaCalc:['chartSubjGroup','chartSubjStu','chartFillTimeline'], sv:['chartSv'], region:['chartMap','chartGrade','chartRegion','regionProvList','regionCityList','pieGrade','pieRegion','pieSubject','pieCityTier'],
  product:['chartProduct'], matrix:[], agent:['chartAgentLayer','chartAgentRegion','chartAgentMap','pieAgentRegion','pieAgentLayer','pieAgentShopTier','pieAgentAgentShop'], data:[]};
let curView='overview';
function showView(name){
  if(!VIEWS[name])name='overview';
  curView=name;
  document.querySelectorAll('.view').forEach(v=>v.classList.toggle('on',v.id==='view-'+name));
  document.querySelectorAll('#nav button').forEach(b=>{
    const on = b.dataset.view===name || (b.classList.contains('nav-parent') && (name==='qa'||name==='qaCalc'));
    b.classList.toggle('on',on);
  });
  if(name==='qaCalc')renderCalc();
  if(location.hash!=='#/'+name)history.replaceState(null,'','#/'+name);
  setTimeout(()=>{VIEWS[name].forEach(id=>{const c=charts[id];if(!c)return;const el=document.getElementById(id);if(el&&el.offsetWidth>0&&el.offsetHeight>0)c.resize({width:el.offsetWidth,height:el.offsetHeight});});},150);
  if(MAP_PENDING['chartMap'])setTimeout(()=>{MAP_PENDING['chartMap']=false;if(charts['chartMap']){charts['chartMap'].dispose();delete charts['chartMap'];}renderMap(LASTA,'chartMap',true);},200);
  if(MAP_PENDING['chartAgentMap'])setTimeout(()=>{MAP_PENDING['chartAgentMap']=false;if(charts['chartAgentMap']){charts['chartAgentMap'].dispose();delete charts['chartAgentMap'];}renderAgentMap(LASTA);},200);
  requestAnimationFrame(()=>{VIEWS[name].forEach(id=>{const c=charts[id];if(!c)return;const el=document.getElementById(id);if(el&&el.offsetWidth>0&&el.offsetHeight>0)c.resize({width:el.offsetWidth,height:el.offsetHeight});});syncSlider();});
  /* 隐藏视图内以 0 尺寸初始化的饼图，激活后在可见尺寸下重绘一次，避免环体不渲染 */
  if(name==='agent')setTimeout(()=>refreshAgentPanels(),200);
  else if(name==='region')setTimeout(()=>refreshRegionPanels(),200);
}

/* import */
function monthOf(v){
  if(v==null||v==='')return '未知';
  if(v instanceof Date)return v.getFullYear()+'-'+String(v.getMonth()+1).padStart(2,'0');
  if(typeof v==='number'){const d=XLSX.SSF.parse_date_code(v);return d?d.y+'-'+String(d.m).padStart(2,'0'):'未知';}
  const s=String(v).trim();return /^\d{4}-\d{2}/.test(s)?s.slice(0,7):'未知';
}
function endOf(v){
  const s=String(v==null?'':v).trim();
  if(s.includes('~')){const e=s.split('~').pop().trim();return /^\d{4}-\d{2}-\d{2}$/.test(e)?e:'';}
  return /^\d{4}-\d{2}-\d{2}$/.test(s)?s:'';
}
function importWorkbook(buf,fileName){
  const wb=XLSX.read(buf,{type:'array',cellDates:true});
  const ws=wb.Sheets[wb.SheetNames[0]];
  const rows=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:''});
  let hi=-1;
  for(let i=0;i<Math.min(6,rows.length);i++)if(rows[i].some(c=>String(c).trim()==='学员信息')){hi=i;break;}
  if(hi<0)throw new Error('未找到表头（需包含「学员信息」列）');
  const hdr=rows[hi].map(c=>String(c).trim());const col={};
  ['学员信息','课程名称','转案时间','服务学管','答疑学管','省','市','年级','有效期','所属代理','所属门店'].forEach(n=>col[n]=hdr.indexOf(n));
  for(const n of ['学员信息','课程名称','转案时间','服务学管','答疑学管'])if(col[n]<0)throw new Error('缺少必需列：'+n);
  const dicts={months:{},courses:{},qas:{},svs:{},provs:{},cities:{},grades:{},agents:{},shops:{}};
  const idx=(k,v)=>{const d=dicts[k];if(!(v in d))d[v]=Object.keys(d).length;return d[v];};
  const recs=[];const clean=v=>{const s=String(v==null?'':v).trim();return s===''||s==='-'?'未知':s;};
  const cleanAgent=v=>{const s=String(v==null?'':v).trim();return s===''||s==='-'||s==='--'?'未标注代理':s;};
  const cleanShop=v=>{const s=String(v==null?'':v).trim();return s===''||s==='-'||s==='--'?'未标注门店':s;};
  for(let i=hi+1;i<rows.length;i++){
    const r=rows[i];const sid=String(r[col['学员信息']]).split('-')[0].trim();
    if(!/^\d+$/.test(sid))continue;
    const course=String(r[col['课程名称']]).trim(),qa=String(r[col['答疑学管']]).trim(),sv=String(r[col['服务学管']]).trim();
    if(!course||!qa||!sv)continue;
    recs.push([Number(sid),idx('months',monthOf(r[col['转案时间']])),idx('courses',course),idx('qas',qa),idx('svs',sv),
      idx('provs',col['省']>=0?clean(r[col['省']]):'未知'),idx('cities',col['市']>=0?clean(r[col['市']]):'未知'),idx('grades',col['年级']>=0?clean(r[col['年级']]):'未知'),
      isTest(course,qa,sv)?1:0,col['有效期']>=0?endOf(r[col['有效期']]):'',
      idx('agents',col['所属代理']>=0?cleanAgent(r[col['所属代理']]):'未标注代理'),
      idx('shops',col['所属门店']>=0?cleanShop(r[col['所属门店']]):'未标注门店')]);
  }
  if(!recs.length)throw new Error('未解析到有效记录');
  const months=Object.keys(dicts.months).sort((a,b)=>a==='未知'?1:b==='未知'?-1:a.localeCompare(b));
  const mremap={};months.forEach((m,i)=>mremap[dicts.months[m]]=i);recs.forEach(r=>r[1]=mremap[r[1]]);
  const keys=k=>Object.keys(dicts[k]).sort((a,b)=>dicts[k][a]-dicts[k][b]);
  DATA={meta:{source:fileName,exportDate:'',imported:new Date().toLocaleString('zh-CN',{hour12:false}),records:recs.length},
    months,courses:keys('courses'),qas:keys('qas'),svs:keys('svs'),provs:keys('provs'),cities:keys('cities'),grades:keys('grades'),agents:keys('agents'),shops:keys('shops'),recs};
  state.asOf=todayStr();rebuildMeta();initMonthSelects();renderAll();
  return recs.length;
}

/* controls */
function initMonthSelects(){
  const rm=realMonths();
  const opts=rm.map((x,k)=>`<option value="${k}">${x.m}</option>`).join('');
  $('monthFrom').innerHTML=opts;$('monthTo').innerHTML=opts;
  let start=rm.findIndex(x=>x.m>='2025-01');if(start<0)start=0;
  state.from=start;state.to=rm.length-1;
  $('monthFrom').value=start;$('monthTo').value=state.to;
}
function seg(id,key,cb){$(id).addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;[...$(id).children].forEach(x=>x.classList.toggle('on',x===b));state[key]=b.dataset.v;(cb||renderAll)();});}
function bind(){
  seg('stageSeg','stage');seg('metricSeg','metric');
  seg('mixMode','mixMode',()=>renderStudents(LASTA));
  seg('productCat','productCat',()=>{renderProduct(LASTA);renderCourseTable(LASTA);});
  seg('qaLibSeg','qaLib',()=>{renderQaChart(LASTA,'chartQaOv',10);renderQaTable(LASTA);});
  seg('qaTreeSeg','qaTreeView',()=>renderQaTree(LASTA));
  $('qaTimeSeg').addEventListener('click',e=>{
    const b=e.target.closest('button');if(!b)return;
    [...$('qaTimeSeg').children].forEach(x=>x.classList.toggle('on',x===b));
    TIME_SEG=b.dataset.v;renderQaTime();renderQaTree(LASTA);
  });
  $('qaTreeCards').addEventListener('click',e=>{
    const tog=e.target.closest('.qa-toggle');
    if(tog){state.qaOpen[tog.dataset.name]=!state.qaOpen[tog.dataset.name];renderQaTreeCards(LASTA);return;}
    const node=e.target.closest('.qa-node');if(!node)return;
    const n=node.dataset.name;
    state.qaFocus=state.qaFocus===n?null:n;
    renderQaTreeCards(LASTA);
  });
  $('monthFrom').addEventListener('change',e=>{state.from=+e.target.value;if(state.from>state.to){state.to=state.from;$('monthTo').value=state.to;}renderAll();});
  $('monthTo').addEventListener('change',e=>{state.to=+e.target.value;if(state.to<state.from){state.from=state.to;$('monthFrom').value=state.from;}renderAll();});
  $('testToggle').addEventListener('change',e=>{state.includeTest=e.target.checked;renderAll();});
  $('validToggle').addEventListener('change',e=>{state.onlyValid=e.target.checked;renderAll();});
  $('matrixTabs').addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;[...$('matrixTabs').children].forEach(x=>x.classList.toggle('on',x===b));state.matrix=b.dataset.v;renderMatrix(aggregate());});
  $('matrixExport').addEventListener('click',exportMatrix);
  $('matrixWrap').addEventListener('scroll',syncSlider);
  $('matrixSlider').addEventListener('input',e=>{const w=$('matrixWrap');const max=w.scrollWidth-w.clientWidth;w.scrollLeft=(+e.target.value/1000)*max;syncSlider();});
  $('qaSearch').addEventListener('input',e=>{state.qaSearch=e.target.value;renderQaTable(aggregate());});
  $('qaSubjectFilter').addEventListener('change',e=>{state.qaSubject=e.target.value;renderQaTable(aggregate());});
  $('qaTable').addEventListener('click',e=>{const th=e.target.closest('th[data-k]');if(!th)return;const k=th.dataset.k,s=state.qaSort;s.dir=s.key===k?-s.dir:-1;s.key=k;renderQaTable(aggregate());});
  $('svTable').addEventListener('click',e=>{const th=e.target.closest('th[data-k]');if(!th)return;const k=th.dataset.k,s=state.svSort;s.dir=s.key===k?-s.dir:-1;s.key=k;renderSvTable(aggregate());});
  bindExpand('qaTable',p=>LASTA.qa[p]);
  bindExpand('svTable',p=>LASTA.sv[p]);
  seg('agentMetric','agentMetric',()=>refreshAgentPanels());
  seg('agentPtsSeg','showPts',()=>refreshAgentPanels());
  $('agentSearch').addEventListener('input',e=>{state.agentSearch=e.target.value;refreshAgentPanels();});
  $('regionFilter').addEventListener('change',e=>{state.regionFilter=e.target.value;refreshAgentPanels();});
  $('agentTable').addEventListener('click',e=>{const th=e.target.closest('th[data-k]');if(!th)return;const k=th.dataset.k,s=state.agentSort;s.dir=s.key===k?-s.dir:-1;s.key=k;refreshAgentPanels();});
  bindExpand('agentTable',p=>LASTA.agent[p],8);
  $('regionTable').addEventListener('click',e=>{
    const ex=e.target.closest('.expander');
    if(ex){e.stopPropagation();
      const tr=ex.closest('tr');const [p,ci]=ex.dataset.key.split('||');
      if(tr.nextElementSibling&&tr.nextElementSibling.classList.contains('detail')){tr.nextElementSibling.remove();ex.textContent='月度 ▸';return;}
      const sub=LAST_REGION_A.recs.filter(r=>String(r[5])===p&&String(r[6])===ci);
      const tmpP=buildMonth(sub,LASTA);
      const d=document.createElement('tr');d.className='detail';
      d.innerHTML=`<td colspan="5">${monthDetail(LASTA,tmpP)}</td>`;
 tr.after(d);ex.textContent='月度 ▾';return;
    }
    const th=e.target.closest('th[data-k]');
    if(th){const k=th.dataset.k,s=state.regionTableSort;s.dir=s.key===k?-s.dir:-1;s.key=k;renderRegionTable(LAST_REGION_A);return;}
    const tr=e.target.closest('tr.clickable');
    if(tr){const [p,ci]=tr.dataset.key.split('||');
      if(DATA.cities[+ci]!=='未知')setRegionFocus({type:'city',ci:+ci,cityName:DATA.cities[+ci]});
      else setRegionFocus({type:'prov',provName:DATA.provs[+p]});
    }
  });
  const kpiDrillMap={agent:kpiDrillAgents,shop:kpiDrillShops,active:kpiDrillActive,top10:kpiDrillTop10,unmarked:kpiDrillUnmarked,qaFull:()=>qaTeamDrill('full'),qaPart:()=>qaTeamDrill('part')};
  document.querySelectorAll('.kpi.click[data-kpi]').forEach(el=>el.addEventListener('click',()=>kpiDrillMap[el.dataset.kpi]()));
  seg('growthSeg','growth',()=>renderCalc());
  $('resetExpBtn').addEventListener('click',()=>{localStorage.removeItem(EXP_KEY);renderCalc();});
  $('calcSearch').addEventListener('input',e=>{state.calcSearch=e.target.value;if(LASTF)renderCalcTable(LASTF);});
  $('calcSubjectFilter').addEventListener('change',e=>{state.calcSubject=e.target.value;if(LASTF)renderCalcTable(LASTF);});
  $('calcTable').addEventListener('click',e=>{const th=e.target.closest('th[data-k]');if(!th)return;const k=th.dataset.k,s=state.calcSort;s.dir=s.key===k?-s.dir:(k==='name'||k==='fillM'?1:-1);s.key=k;if(LASTF)renderCalcTable(LASTF);});
  $('calcTable').addEventListener('click',e=>{
    const span=e.target.closest('.exp-edit');if(!span||span.classList.contains('editing'))return;
    const subj=span.dataset.subj,name=span.dataset.name,field=span.dataset.field,val=span.dataset.val;
    const input=document.createElement('input');
    input.type='number';input.className='exp-input';input.value=val;input.min=0;
    span.classList.add('editing');span.textContent='';span.appendChild(input);input.focus();input.select();
    let done=false;
    const commit=save=>{if(done)return;done=true;
      const nv=Number(input.value);
      if(save&&Number.isFinite(nv)&&nv>0){const ov=readExpOv();const k=expKey(subj,name);ov[k]=ov[k]||{};ov[k][field]=nv;writeExpOv(ov);}
      renderCalc();};
    input.addEventListener('keydown',ev=>{if(ev.key==='Enter'){commit(true);ev.stopPropagation();}if(ev.key==='Escape')commit(false);});
    input.addEventListener('blur',()=>commit(true));
  });
  $('kStudents').addEventListener('click',()=>regionDrill(LASTA.recs,'学员地区分布',null));
  $('kRecords').addEventListener('click',()=>regionDrill(LASTA.recs,'报课科目数地区分布',null));
  $('kProv').addEventListener('click',()=>regionDrill(LASTA.recs,'学员地区分布',null));
  $('kQa').addEventListener('click',qaDrill);
  $('kSv').addEventListener('click',svDrill);
  $('kExp').addEventListener('click',expDrill);
  $('kMonthNew').addEventListener('click',monthDrill);
  $('kMonthRec').addEventListener('click',monthDrill);
  $('rKpiStu').addEventListener('click',()=>regionDrill(LASTA.recs,'学员地区分布',null));
  $('rKpiProv').addEventListener('click',()=>regionDrill(LASTA.recs,'学员地区分布',null));
  $('rKpiRec').addEventListener('click',()=>regionDrill(LASTA.recs,'报课科目数地区分布',null));
  $('rKpiCity').addEventListener('click',()=>cityListDrill(LASTA.recs));
  $('rKpiNew').addEventListener('click',monthDrill);
  $('mClose').addEventListener('click',closeModal);
  $('mBack').addEventListener('click',backLayer);
  $('modal').addEventListener('click',e=>{if(e.target===$('modal'))closeModal();});
  $('filterToggle').addEventListener('click',()=>{
    const h=$('filterBar');const open=h.classList.toggle('filterOpen');
    $('filterToggle').textContent=open?'收起 ▴':'筛选 ▾';
  });
  $('importBtn').addEventListener('click',()=>$('fileInput').click());
  $('importTimeBtn').addEventListener('click',()=>$('timeFileInput').click());
  $('timeFileInput').addEventListener('change',e=>{
    const f=e.target.files[0];if(!f)return;const msg=$('timeMsg');msg.className='';msg.textContent='解析中…';
    const reader=new FileReader();
    reader.onload=()=>{try{TIME_DATA=parseTimeWorkbook(reader.result,f.name);writeTime(TIME_DATA);renderQaTime();msg.className='';msg.textContent='已导入 '+TIME_DATA.count+' 位老师';}
      catch(err){msg.className='err';msg.textContent='导入失败：'+err.message;}e.target.value='';};
    reader.onerror=()=>{msg.className='err';msg.textContent='文件读取失败';};
    reader.readAsArrayBuffer(f);
  });
  $('importStuBtn').addEventListener('click',()=>$('stuFileInput').click());
  $('stuFileInput').addEventListener('change',async e=>{
    const files=[...e.target.files];if(!files.length)return;const msg=$('stuMsg');msg.className='';msg.textContent='解析中…';
    try{
      const merged={teacherStu:{},unmatched:new Set()};
      for(const f of files){
        const buf=await new Promise((res,rej)=>{const r=new FileReader();r.onload=()=>res(r.result);r.onerror=()=>rej(r.error);r.readAsArrayBuffer(f);});
        const part=parseStuWorkbook(buf,f.name);
        Object.assign(merged.teacherStu,part.teacherStu);
        part.unmatched.forEach(x=>merged.unmatched.add(x));
      }
      STU_DATA={source:files.map(f=>f.name).join('；'),imported:new Date().toLocaleString('zh-CN',{hour12:false}),teacherStu:merged.teacherStu,count:Object.keys(merged.teacherStu).length,unmatched:[...merged.unmatched]};
      writeStu(STU_DATA);renderQaTree(LASTA);renderQaKpi();
      const extra=STU_DATA.unmatched.length?'，未识别 '+STU_DATA.unmatched.length+' 人':'';
      msg.className='';msg.textContent='已导入 '+STU_DATA.count+' 位老师'+extra;
    }catch(err){msg.className='err';msg.textContent='导入失败：'+err.message;}
    e.target.value='';
  });
  $('fileInput').addEventListener('change',e=>{
    const f=e.target.files[0];if(!f)return;const msg=$('importMsg');msg.className='';msg.textContent='解析中…';
    const reader=new FileReader();
    reader.onload=()=>{try{const n=importWorkbook(reader.result,f.name);msg.className='ok';msg.textContent='已导入 '+fmt(n)+' 条记录';}catch(err){msg.className='err';msg.textContent='导入失败：'+err.message;}e.target.value='';};
    reader.onerror=()=>{msg.className='err';msg.textContent='文件读取失败';};
    reader.readAsArrayBuffer(f);
  });
  window.addEventListener('resize',()=>{Object.values(charts).forEach(c=>c.resize());syncSlider();});
  $('nav').addEventListener('click',e=>{
    const grp=e.target.closest('.grp');
    if(grp){
      const closed=grp.classList.toggle('closed');
      let n=grp.nextElementSibling;
      while(n && !n.classList.contains('grp')){n.classList.toggle('hide',closed);n=n.nextElementSibling;}
      return;
    }
    const parent=e.target.closest('.nav-parent');
    if(parent){
      const sub=$('qaSubnav');
      const closed=parent.classList.toggle('closed');
      sub.classList.toggle('hide',closed);
      return;
    }
    const b=e.target.closest('button[data-view]');
    if(b){showView(b.dataset.view);if(window.matchMedia('(max-width:900px)').matches)document.body.classList.remove('nav-open');}
  });
  /* 面板最小化 / 展开 */
  document.querySelectorAll('main .card > h2').forEach(h=>{
    if(h.querySelector('.min-btn'))return;
    const mb=document.createElement('button');mb.className='min-btn';mb.textContent='−';mb.title='最小化 / 展开';
    h.appendChild(mb);
    if(h.dataset.zoom){
      const zb=document.createElement('button');zb.className='max-btn';zb.textContent='⛶';zb.title='放大查看';
      h.appendChild(zb);
    }
  });
  document.querySelector('main').addEventListener('click',e=>{
    const mb=e.target.closest('.min-btn');if(mb){
      const card=mb.closest('.card');card.classList.toggle('min');
      mb.textContent=card.classList.contains('min')?'▢':'−';
      return;
    }
    const zb=e.target.closest('.max-btn');if(zb){
      const h2=zb.closest('h2');openZoom(h2.dataset.zoom);
    }
  });
  bindModalDrag();
  $('navToggle').addEventListener('click',()=>{
    if(window.matchMedia('(max-width:900px)').matches)document.body.classList.toggle('nav-open');
    else document.body.classList.toggle('nav-collapsed');
  });
  $('navMask').addEventListener('click',()=>document.body.classList.remove('nav-open'));
  window.addEventListener('hashchange',()=>showView((location.hash||'').replace('#/','')||'overview'));
}

const mqMobile=window.matchMedia('(max-width:900px)');
function applyMq(){document.documentElement.classList.toggle('mq-mobile',mqMobile.matches);requestAnimationFrame(()=>{Object.values(charts).forEach(c=>c.resize());syncSlider();});}

let booted=false;
function boot(){
  if(booted)return;booted=true;
  rebuildMeta();initMonthSelects();bind();
  if(mqMobile.addEventListener)mqMobile.addEventListener('change',applyMq);else mqMobile.addListener(applyMq);
  applyMq();
  if(window.__CHINA__){echarts.registerMap('china',window.__CHINA__);mapNames=window.__CHINA__.features.map(f=>f.properties.name);}
  buildCityCoords();
  renderAll();
  showView((location.hash||'').replace('#/','')||'overview');
}
function hideGate(){ const g=$('loginGate'); if(g)g.classList.add('hide'); }

const gate=$('loginGate'), gUser=$('gateUser'), gPass=$('gatePass'), gErr=$('gateErr'), gLogin=$('gateLogin'), logout=$('logoutBtn');
function doLogin(){
  const u=(gUser.value||'').trim(), p=(gPass.value||'').trim();
  if(u===GATE_USER && p===GATE_PASS){ gErr.textContent=''; markGate(); hideGate(); boot(); }
  else { gErr.textContent='账号或密码不正确，请重试'; gPass.focus(); }
}
gLogin.addEventListener('click',doLogin);
gPass.addEventListener('keydown',e=>{ if(e.key==='Enter')doLogin(); });
gUser.addEventListener('keydown',e=>{ if(e.key==='Enter')gPass.focus(); });
if(logout)logout.addEventListener('click',()=>{ clearGate(); location.reload(); });

if(gatePassed()){ hideGate(); boot(); }
})();
