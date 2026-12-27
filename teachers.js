/* 答疑兼职 · 预期与实际 · 薪资测算（来源：答疑兼职_预期与实际_薪资测算.xlsx，11月实际快照）
   字段：subj学科 name姓名 expGroup预期最大接群量 expStu预期最大答疑学员数 expPay预期最大薪资
        actStu11月实际答疑学员数 paper11月试卷分析量 actGroup11月实际群量 actPay实际薪资 note备注
   薪资口径：底薪1500 + 答疑学员数×25元。预期区间统一取上界。雷宇扬预期学员未确认(stuUnconfirmed)。 */
window.__TEACHERS__ = [
  {subj:'物理',name:'小鱼',expGroup:1700,expStu:60,expPay:3000,actStu:40,paper:16,actGroup:1165,actPay:2500,note:''},
  {subj:'物理',name:'王泽俊',expGroup:2000,expStu:100,expPay:4000,actStu:49,paper:14,actGroup:1250,actPay:2725,note:'预期学员100以内'},
  {subj:'物理',name:'王馨悦',expGroup:1600,expStu:50,expPay:2750,actStu:42,paper:13,actGroup:1069,actPay:2550,note:'自述现在1200群'},
  {subj:'物理',name:'小璇',expGroup:1500,expStu:60,expPay:3000,actStu:38,paper:14,actGroup:1078,actPay:2450,note:''},
  {subj:'物理',name:'徐佳成',expGroup:1800,expStu:60,expPay:3000,actStu:51,paper:23,actGroup:1566,actPay:2775,note:'自述现在1600-1700群'},
  {subj:'物理',name:'羊怀远',expGroup:2000,expStu:80,expPay:3500,actStu:50,paper:19,actGroup:1523,actPay:2750,note:'预期学员60-80，按上界'},
  {subj:'物理',name:'木木',expGroup:2000,expStu:60,expPay:3000,actStu:45,paper:20,actGroup:1483,actPay:2625,note:'自述现在1600群'},
  {subj:'化学',name:'雷宇扬',expGroup:3000,expStu:200,expPay:6500,actStu:69,paper:26,actGroup:2087,actPay:3225,note:'预期最大答疑学员数未填，暂无法测算学员上限',stuUnconfirmed:true},
  {subj:'高考数学',name:'沈莉',expGroup:2500,expStu:200,expPay:6500,actStu:132,paper:30,actGroup:1584,actPay:4800,note:'预期学员180-200按上界；可接到2500停'},
  {subj:'高考数学',name:'景旭',expGroup:3000,expStu:300,expPay:9000,actStu:108,paper:39,actGroup:1539,actPay:4200,note:'可一直接到明年中高考'},
  {subj:'高考数学',name:'吴明飞',expGroup:2500,expStu:200,expPay:6500,actStu:119,paper:30,actGroup:1572,actPay:4475,note:'预期学员180-200按上界'},
  {subj:'高考数学',name:'毛新发',expGroup:2000,expStu:200,expPay:6500,actStu:88,paper:29,actGroup:1400,actPay:3700,note:'即“毛老师”；预期学员180-200按上界'},
  {subj:'高考数学',name:'高志锋',expGroup:2000,expStu:200,expPay:6500,actStu:110,paper:33,actGroup:1457,actPay:4250,note:'预期学员180-200按上界'},
  {subj:'中考数学',name:'许宇思',expGroup:3500,expStu:150,expPay:5250,actStu:70,paper:30,actGroup:2128,actPay:3250,note:'即“思思”；可一直接群'},
  {subj:'中考数学',name:'王晓晨',expGroup:3500,expStu:200,expPay:6500,actStu:64,paper:28,actGroup:2142,actPay:3100,note:'预期群3200-3500、学员150-200，按上界'},
  {subj:'中考数学',name:'团子',expGroup:3000,expStu:150,expPay:5250,actStu:51,paper:20,actGroup:2020,actPay:2775,note:'可一直接群'},
  {subj:'中考数学',name:'杨依依',expGroup:4000,expStu:150,expPay:5250,actStu:58,paper:26,actGroup:2081,actPay:2950,note:'即“Ella”'},
  {subj:'中考数学',name:'张铎',expGroup:2200,expStu:100,expPay:4000,actStu:56,paper:23,actGroup:1832,actPay:2900,note:'即可乐；预期学员80-100按上界'}
];
window.__TEACHERS_META__ = {
  baseMonth:'2026-11',
  salaryFormula:'底薪1500 + 答疑学员数×25元',
  notes:[
    '薪资 = 底薪1500 + 答疑学员数 × 25元；预期最大薪资按“预期最大答疑学员数”上界测算，实际薪资按11月答疑学员数测算。',
    '试卷分析仅覆盖期中/期末/一模/二模，属周期性奖励，单独成列，不计入本表薪资。',
    '名单：毛新发=毛老师、杨依依=Ella、张铎=可乐；晴天/漆嘉怡/晨曦为文科老师，不纳入本表。',
    '预期区间统一取上界（如180-200→200、60-80→80、80-100→100、3200-3500→3500）。',
    '11月实际数据取自《答疑学管月度数据表》；自述“目前群量”与数据表实际群量以数据表为准。'
  ]
};

/* 预置答疑学员（上月=2026-11 最终取值）：离线包兜底，本地 localStorage 有导入快照时优先本地 */
window.__PRESET_STU__ = {
  source:'答疑学员月度数据表【11月】.xlsx',
  imported:'',
  teacherStu:{
    'Xiao小鱼':40,'Wang泽俊':49,'Wang馨悦':42,'Xiao小璇':38,'Xu徐':51,'Yang羊':50,'Mu木':45,'Lei雷':69,
    'Mao毛':88,'Gao高':110,'Jing景':108,'Wu吴':119,'Shen沈':132,'Ella杨':58,'Ke可':56,'Tuan团':51,
    'Wang晓晨':64,'Si思':70,'John吴':66,'Harry武':35,'Allen陈':32,'Ryan刘':43,'Bob徐':53,'Logan王':74,
    'Jeff冉':72,'Yulia尹':67,'Larry唐':53
  },
  count:27,
  unmatched:['马晓宇','金老师','林老师','雨秋','晴天','漆嘉怡','晨曦','Clara','Nana','Grace']
};

/* 预置答疑时效：按段分组（1-4月 / 5-8月 / 9-12月 / 全年合计）。9-12月表暂缺，置 null；离线包兜底，本地 localStorage 有导入快照时优先本地 */
window.__PRESET_TIME__ = {
  source:'答疑时效查询【1-4月】+【5-8月】.xlsx',
  imported:'',
  segments:{
    '1-4':{teacherAvg:{
      'Harry武':{avg:20.1,n:194},
      'Logan王':{avg:15.7,n:287},
      'Jeff冉':{avg:15.8,n:348},
      'Yulia尹':{avg:31.3,n:148},
      'Larry唐':{avg:59.5,n:393},
      'Allen陈':{avg:10.2,n:303},
      'Bob徐':{avg:35.8,n:300},
      'Ryan刘':{avg:20.2,n:428},
      'John吴':{avg:28.9,n:371},
      'Wu吴':{avg:18.2,n:551},
      'Gao高':{avg:19.4,n:370},
      'Mao毛':{avg:11.1,n:424},
      'Shen沈':{avg:15.1,n:509},
      'Jing景':{avg:15.6,n:520},
      'Si思':{avg:25.8,n:241},
      'Wang晓晨':{avg:19.0,n:225},
      'Tuan团':{avg:21.9,n:290},
      'Ella杨':{avg:25.8,n:261},
      'Ke可':{avg:27.1,n:217},
      'Wang馨悦':{avg:16.2,n:295},
      'Xu徐':{avg:22.2,n:95},
      'Mu木':{avg:21.8,n:52},
      'Wang泽俊':{avg:40.4,n:269},
      'Xiao小鱼':{avg:34.6,n:205},
      'Xiao小璇':{avg:18.5,n:353},
      'Yang羊':{avg:20.8,n:137},
      'Lei雷':{avg:26.3,n:328}
    },count:27},
    '5-8':{teacherAvg:{
      'Harry武':{avg:25.0,n:132},
      'Logan王':{avg:14.1,n:239},
      'Jeff冉':{avg:17.1,n:263},
      'Yulia尹':{avg:28.1,n:213},
      'Larry唐':{avg:60.1,n:334},
      'Allen陈':{avg:11.0,n:188},
      'Bob徐':{avg:26.1,n:345},
      'Ryan刘':{avg:21.8,n:356},
      'John吴':{avg:28.3,n:292},
      'Wu吴':{avg:17.4,n:614},
      'Gao高':{avg:17.7,n:442},
      'Mao毛':{avg:8.9,n:471},
      'Shen沈':{avg:17.4,n:567},
      'Jing景':{avg:16.8,n:547},
      'Si思':{avg:19.8,n:353},
      'Wang晓晨':{avg:20.3,n:301},
      'Tuan团':{avg:23.5,n:258},
      'Ella杨':{avg:27.3,n:248},
      'Ke可':{avg:27.8,n:165},
      'Wang馨悦':{avg:15.5,n:187},
      'Xu徐':{avg:27.4,n:295},
      'Mu木':{avg:30.9,n:232},
      'Wang泽俊':{avg:23.8,n:301},
      'Xiao小鱼':{avg:28.0,n:237},
      'Xiao小璇':{avg:22.9,n:247},
      'Yang羊':{avg:24.9,n:325},
      'Lei雷':{avg:30.7,n:451}
    },count:27},
    '9-12':null,
    'all':{teacherAvg:{
      'Harry武':{avg:22.1,n:326},
      'Logan王':{avg:15.0,n:526},
      'Jeff冉':{avg:16.4,n:611},
      'Yulia尹':{avg:29.4,n:361},
      'Larry唐':{avg:59.8,n:727},
      'Allen陈':{avg:10.5,n:491},
      'Bob徐':{avg:30.6,n:645},
      'Ryan刘':{avg:20.9,n:784},
      'John吴':{avg:28.6,n:663},
      'Wu吴':{avg:17.8,n:1165},
      'Gao高':{avg:18.5,n:812},
      'Mao毛':{avg:9.9,n:895},
      'Shen沈':{avg:16.3,n:1076},
      'Jing景':{avg:16.2,n:1067},
      'Si思':{avg:22.2,n:594},
      'Wang晓晨':{avg:19.7,n:526},
      'Tuan团':{avg:22.7,n:548},
      'Ella杨':{avg:26.5,n:509},
      'Ke可':{avg:27.4,n:382},
      'Wang馨悦':{avg:15.9,n:482},
      'Xu徐':{avg:26.1,n:390},
      'Mu木':{avg:29.2,n:284},
      'Wang泽俊':{avg:31.6,n:570},
      'Xiao小鱼':{avg:31.1,n:442},
      'Xiao小璇':{avg:20.3,n:600},
      'Yang羊':{avg:23.7,n:462},
      'Lei雷':{avg:28.8,n:779}
    },count:27}
  }
};
