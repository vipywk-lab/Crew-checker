(function(){
  if(document.getElementById('_crewck')){document.getElementById('_crewck').remove();return;}
  // 편조점검 규칙은 GitHub 비공개 저장소의 rules.json 한 곳에서만 관리 (북마클릿/월간조회 공용)
  var RULES_URL='https://api.github.com/repos/vipywk-lab/Crew-checker-rules/contents/rules.json?ref=main';
  var TOKEN_KEY='_crewck_token';
  function store(name){try{return window[name];}catch(e){return null;}}
  function readToken(){
    var v='';
    ['sessionStorage','localStorage'].forEach(function(n){try{v=v||store(n).getItem(TOKEN_KEY)||'';}catch(e){}});
    return v;
  }
  function clearToken(){['sessionStorage','localStorage'].forEach(function(n){try{store(n).removeItem(TOKEN_KEY);}catch(e){}});}
  // keep=true면 이 PC에 계속 저장, 아니면 이 탭을 닫을 때까지만 저장
  function saveToken(t,keep){clearToken();try{store(keep?'localStorage':'sessionStorage').setItem(TOKEN_KEY,t);}catch(e){}}

  // 토큰 입력 창. 닫기 전까지 점검은 시작되지 않음
  function askToken(msg){
    var old=document.getElementById('_crewck');if(old)old.remove();
    var w=document.createElement('div');
    w.id='_crewck';
    w.setAttribute('role','dialog');w.setAttribute('aria-label','규칙 파일 토큰 입력');
    w.innerHTML='<style>'
      +'#_crewck{all:initial;position:fixed;top:12px;right:12px;z-index:2147483647;box-sizing:border-box;width:400px;max-width:calc(100vw - 24px);padding:22px;border-radius:20px;background:#fff;color:#16191f;font:400 14px/1.5 "Pretendard","Malgun Gothic","맑은 고딕",sans-serif;box-shadow:0 0 0 1px rgba(22,25,31,.06),0 24px 64px -12px rgba(22,25,31,.32)}'
      +'#_crewck *{all:unset;box-sizing:border-box;font:inherit}#_crewck style{display:none}#_crewck div{display:block}'
      +'#_crewck .t{font-size:18px;font-weight:700}#_crewck .s{margin:6px 0 14px;color:#525a67}'
      +'#_crewck .e{margin:0 0 12px;padding:10px 12px;border-radius:10px;background:#ffecec;color:#a50b1d}#_crewck .e:empty{display:none}'
      +'#_crewck input[type=text]{display:block;width:100%;height:42px;padding:0 12px;border-radius:10px;background:#f3f4f6;cursor:text;-webkit-text-security:disc}'
      +'#_crewck label{display:flex;align-items:center;gap:8px;margin:12px 0 18px;cursor:pointer}'
      +'#_crewck input[type=checkbox]{all:revert;width:16px;height:16px;margin:0}'
      +'#_crewck .b{display:flex;justify-content:flex-end;gap:8px}#_crewck button{padding:9px 16px;border-radius:10px;background:#f0f2f5;font-weight:600;cursor:pointer}'
      +'#_crewck button.ok{background:#16191f;color:#fff}#_crewck button:disabled{opacity:.5;cursor:default}'
      +'#_crewck input[type=text]:focus,#_crewck button:focus-visible{outline:2px solid #2563eb;outline-offset:1px}'
      +'</style><div class="t">규칙 파일 토큰 입력</div>'
      +'<div class="s">NAS 월간조회 폴더의 rules_token.txt 내용을 붙여 넣어 주세요.</div><div class="e" role="alert"></div>'
      +'<input type="text" autocomplete="off" spellcheck="false" aria-label="토큰">'
      +'<label><input type="checkbox"><span>나만 쓰는 PC (다음부터 묻지 않음)</span></label>'
      +'<div class="b"><button type="button" class="no">취소</button><button type="button" class="ok">확인</button></div>';
    var inp=w.querySelector('input[type=text]'),chk=w.querySelector('input[type=checkbox]'),ok=w.querySelector('.ok');
    w.querySelector('.e').textContent=msg||'';
    function submit(){
      var t=inp.value.replace(/\s+/g,'');
      if(!/^[A-Za-z0-9_]+$/.test(t)){w.querySelector('.e').textContent='토큰 형식이 아닙니다. 파일 내용을 그대로 붙여 넣어 주세요.';inp.focus();return;}
      if(ok.disabled)return;
      ok.disabled=true;
      loadRules(t,function(){saveToken(t,chk.checked);w.remove();});
    }
    ok.addEventListener('click',submit);
    w.querySelector('.no').addEventListener('click',function(){w.remove();});
    w.addEventListener('keydown',function(e){e.stopPropagation();if(e.key==='Escape')w.remove();else if(e.key==='Enter'&&e.target===inp&&!e.isComposing){e.preventDefault();submit();}});
    document.body.appendChild(w);
    inp.focus();
  }

  function loadRules(token,onOk){
  fetch(RULES_URL,{headers:{Authorization:'Bearer '+token,Accept:'application/vnd.github.raw+json'},cache:'no-store'}).then(function(r){
    if(r.status===401){clearToken();askToken('토큰이 맞지 않거나 만료되었습니다. 최신 토큰을 넣어 주세요.');return null;}
    if(r.status===403||r.status===404){askToken('이 토큰으로는 규칙 파일을 볼 수 없습니다 (HTTP '+r.status+'). 최신 토큰인지 확인하고, 계속되면 승무계획팀 담당자에게 알려주세요.');return null;}
    if(!r.ok)throw new Error('HTTP '+r.status);
    return r.json();
  }).then(function(RULES){
    if(RULES===null)return;
    if(onOk)onOk();
    // 규칙 파일에 오타가 있으면 일부 규칙이 빠진 채 판정되므로 중단
    var bad=rulesErrors(RULES);
    if(bad.length){
      alert('규칙 파일(rules.json)에 잘못된 내용이 있어 점검을 중단합니다.\n\n'
        +bad.slice(0,8).join('\n')+(bad.length>8?'\n외 '+(bad.length-8)+'건':'')
        +'\n\n승무계획팀 담당자에게 알려주세요.');
      return;
    }
    try{ run(RULES); }
    catch(e){ alert('편조점검 실행 중 오류가 발생했습니다.\n\n'+e.message); }
  }).catch(function(e){
    // 오래된 규칙으로 잘못 판정하는 것보다 실행을 멈추는 편이 안전
    alert('규칙 파일(rules.json)을 불러올 수 없어 점검을 중단합니다.\n\n'
      +'사유: '+e.message+'\n\n'
      +'네트워크 또는 GitHub 접속 상태를 확인한 뒤 다시 실행해주세요.');
    // 입력 창이 열려 있으면 다시 시도할 수 있게 함
    var b=document.querySelector('#_crewck button.ok');if(b)b.disabled=false;
  });

  }
  var saved=readToken();
  if(saved)loadRules(saved);else askToken('');

  // 규칙 파일 형식 검사. 월간조회 rules_errors와 같은 규칙
  function rulesErrors(R){
    var err=[],NAME=/^[가-힣]{2,5}$/,AP=/^[A-Z]{3,4}$/;
    var isObj=function(v){return !!v&&typeof v==='object'&&!Array.isArray(v);};
    var txt=function(v){return v===undefined?'없음':JSON.stringify(v);};
    function list(v,path,re){
      if(!Array.isArray(v)){err.push(path+': 목록이 없거나 형식이 다름');return;}
      v.forEach(function(x){if(typeof x!=='string'||!re.test(x))err.push(path+': 잘못된 값 '+txt(x));});
    }
    function day(v){
      if(typeof v!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(v))return false;
      var d=new Date(v+'T00:00:00Z');
      return !isNaN(d.getTime())&&d.toISOString().slice(0,10)===v;
    }
    function entry(e,path,spec){
      if(!isObj(e)){err.push(path+': 형식이 다름');return;}
      Object.keys(e).forEach(function(k){if(k.charAt(0)!=='_'&&k!=='from'&&k!=='until'&&!spec[k])err.push(path+': 알 수 없는 항목 '+k);});
      Object.keys(spec).forEach(function(k){if(!spec[k](e[k],e))err.push(path+': '+k+' 값 확인 '+txt(e[k]));});
      var ok=true;
      ['from','until'].forEach(function(k){if(e[k]!==undefined&&!day(e[k])){ok=false;err.push(path+': '+k+' 날짜 확인 '+txt(e[k]));}});
      if(ok&&e.from&&e.until&&e.from>e.until)err.push(path+': 시작일이 종료일보다 늦음');
    }
    var isName=function(v){return typeof v==='string'&&NAME.test(v);},isGrade=function(v){return v==='A'||v==='B'||v==='C';};
    if(!isObj(R))return ['파일 형식이 다름'];
    if(typeof R.cmsUrl!=='string'||!/^https:\/\/[^\s]+$/.test(R.cmsUrl))err.push('cmsUrl: CMS 주소가 없거나 형식이 다름');
    // 비어 있으면 안 되는 목록
    function filled(v,path){if(Array.isArray(v)&&!v.length)err.push(path+': 목록이 비어 있음');}
    var seen={};
    ['A','B','C'].forEach(function(g){
      var a=isObj(R.airports)?R.airports[g]:undefined;
      list(a,'airports.'+g,AP);filled(a,'airports.'+g);
      if(Array.isArray(a))a.forEach(function(x){if(seen[x]&&seen[x]!==g)err.push('airports: '+x+'가 '+seen[x]+'와 '+g+'에 모두 있음');seen[x]=g;});
    });
    ['koreanAirports','hr1000Airports','watchAirports'].forEach(function(k){list(R[k],k,AP);});
    filled(R.koreanAirports,'koreanAirports');
    // 등급표에 없는 공항코드는 오타로 봄
    var known=function(v){return Object.prototype.hasOwnProperty.call(seen,v);};
    if(Array.isArray(R.hr1000Airports))R.hr1000Airports.forEach(function(x){if(typeof x==='string'&&AP.test(x)&&!known(x))err.push('hr1000Airports: '+x+'가 공항 등급표에 없음');});
    ['cxrBan','dadBan','foAonly','foABonly','qa','dlcp','flti','hr1000','captainTrainee'].forEach(function(k){list(R[k],k,NAME);});
    if(!isObj(R.safetyByMonth)||!Object.keys(R.safetyByMonth).some(function(k){return k.charAt(0)!=='_';}))err.push('safetyByMonth: 없음');
    else Object.keys(R.safetyByMonth).forEach(function(k){
      if(k.charAt(0)==='_')return;
      if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(k))err.push('safetyByMonth: 잘못된 월 '+k);
      var m=R.safetyByMonth[k]||{};
      list(m.ban,'safetyByMonth.'+k+'.ban',NAME);list(m.ok,'safetyByMonth.'+k+'.ok',NAME);
    });
    if(!isObj(R.gradeOverride))err.push('gradeOverride: 없음');
    else Object.keys(R.gradeOverride).forEach(function(n){
      if(n.charAt(0)==='_')return;
      if(!NAME.test(n))err.push('gradeOverride: 잘못된 이름 '+n);
      var es=[].concat(R.gradeOverride[n]),path='gradeOverride.'+n;
      filled(es,path);
      es.forEach(function(e){entry(e,path,{grade:isGrade});});
      // 기간이 겹치면 앞 항목만 적용되므로 오류로 봄
      var sane=es.every(function(e){return isObj(e)&&['from','until'].every(function(k){return e[k]===undefined||day(e[k]);});});
      if(sane)es.forEach(function(a,i){es.slice(i+1).forEach(function(b){
        if((a.from||'0')<=(b.until||'9')&&(b.from||'0')<=(a.until||'9'))err.push(path+': 기간이 겹침');
      });});
    });
    [['foLimit',{name:isName,rule:function(v,e){return v==='AB'||(e.side==='fo'?v===undefined:v==='A');},side:function(v){return v==null||v==='fo';}}],
     ['capNotice',{airport:function(v){return typeof v==='string'&&known(v);},grade:isGrade}]].forEach(function(t){
      if(!Array.isArray(R[t[0]]))err.push(t[0]+': 목록이 없거나 형식이 다름');
      else R[t[0]].forEach(function(e,i){entry(e,t[0]+' '+(i+1)+'번째',t[1]);});
    });
    return err;
  }

  function run(RULES){
  var tables=document.querySelectorAll('table');
  // 편조 테이블 자동 탐색: 노선 패턴(XXX/XXX)이 가장 많은 테이블 선택.
  // CMS 구조가 바뀌어 못 찾으면 기존 방식(tables[1])으로 폴백.
  function pickTable(ts){
    var best=null,bestScore=0;
    for(var i=0;i<ts.length;i++){
      var txt=ts[i].textContent||'';
      var mm=txt.match(/[A-Z]{3,4}\/[A-Z]{3,4}/g);
      var score=mm?mm.length:0;
      if(score>bestScore){bestScore=score;best=ts[i];}
    }
    return bestScore>=3?best:(ts[1]||null);
  }
  var TB=pickTable(tables);
  if(!TB){alert('편조 데이터를 찾을 수 없습니다.\n스케줄 페이지(CrewPairList.php)가 맞는지 확인해주세요.');return;}
  var dm=location.href.match(/d=(\d{4}-\d{2}-\d{2})/);
  var VERSION='v58';
  var UPDATED='2027-01-02';
  // 날짜를 고르지 않은 화면은 오늘(KST) 기준으로 판정
  var scheduleDate=dm?dm[1]:new Date(Date.now()+9*3600*1000).toISOString().slice(0,10);
  var date=scheduleDate.replace(/-/g,'/')+(dm?'':' (날짜 미선택, 오늘 기준)');
  var ym=scheduleDate.slice(0,7);

  var CFG={
    A:new Set(RULES.airports.A),
    B:new Set(RULES.airports.B),
    C:new Set(RULES.airports.C),
    cxrBan:new Set(RULES.cxrBan),
    dadBan:new Set(RULES.dadBan),
    foAonly:new Set(RULES.foAonly),
    foABonly:new Set(RULES.foABonly),
    qa:new Set(RULES.qa),
    dlcp:new Set(RULES.dlcp||RULES.cp||[]),
    flti:new Set(RULES.flti||[]),
    spBan:new Set(),
    spOK:new Set(),
    gradeOverride:new Map(Object.keys(RULES.gradeOverride||{}).map(function(k){return [k,RULES.gradeOverride[k]];})),
    hr1000Airports:new Set(RULES.hr1000Airports),
    hr1000:new Set(RULES.hr1000),
    captainTrainee:new Set(RULES.captainTrainee||[]),
    capNotice:(RULES.capNotice||[])
  };
  CFG.capABfo=new Set();
  (RULES.foLimit||[]).forEach(function(e){if(!ovActive(e,scheduleDate))return;if(e.side==='fo')CFG.capABfo.add(e.name);else(e.rule==='A'?CFG.foAonly:CFG.foABonly).add(e.name);});
  var SP_BY_MONTH=RULES.safetyByMonth;
  var _mk=Object.keys(SP_BY_MONTH).filter(function(k){return k.charAt(0)!=='_';}).sort();
  var spKey = SP_BY_MONTH[ym] ? ym
            : (_mk.filter(function(k){return k<=ym;}).pop()||_mk[0]);
  var spSel=SP_BY_MONTH[spKey];
  CFG.spBan=new Set(spSel.ban);
  CFG.spOK=new Set(spSel.ok);
  var spMonthLabel=spKey.replace('-','.')+' 기준';
  var spMissing=!SP_BY_MONTH[ym]; // 조회월 명단이 rules.json에 아직 없음 → 이전 달 명단으로 대체 중
  var rows=[];
  TB.querySelectorAll('tr').forEach(function(tr){
    var cells=tr.cells;
    if(!cells||cells.length<3){
      var t=tr.textContent.replace(/[\t\n\r]+/g,' ').replace(/ {2,}/g,' ').trim();
      if(t)rows.push({line:t,hasCap:true});
      return;
    }
    // 태그가 다른 글자는 띄어서 읽음 (등급 없는 이름이 다음 이름과 붙어 읽히지 않게)
    var nodeTxt=function(n){
      if(n.nodeType===3)return n.nodeValue;
      if(n.nodeType!==1||/^(SCRIPT|STYLE)$/i.test(n.nodeName))return '';
      return Array.prototype.map.call(n.childNodes,nodeTxt).join(' ');
    };
    // 이름·등급·LV 사이 공백 제거 ("홍길동 C LV" → "홍길동CLV"). 월간조회 cell_txt와 같은 규칙
    var cellTxt=function(c){
      return nodeTxt(c).replace(/\s+/g,' ')
        .replace(/([가-힣]) *([ABCX]) *(LV)?(?![A-Za-z])/g,function(_,n,g,lv){return n+g+(lv||'');}).trim();
    };
    var capCell=cellTxt(cells[0]),foCell=cellTxt(cells[1]),extraCell=cells.length>2?cellTxt(cells[2]):'';
    var nameRe=/[가-힣]{2,5}([ABCX](LV)?)?/g,m;
    var caps=[],fos=[],extras=[];
    while((m=nameRe.exec(capCell))!==null)caps.push(m[0]);
    nameRe.lastIndex=0;
    while((m=nameRe.exec(foCell))!==null)fos.push(m[0]);
    nameRe.lastIndex=0;
    while((m=nameRe.exec(extraCell))!==null)extras.push(m[0]);
    // 기장 칸에 여러 명이면 유자격(A/B/C) 기장을 앞으로 (X 훈련생이 먼저 표시돼도 실제 기장 기준으로 판정, 강제 등급 반영)
    var capRank=function(n){return isGraded(n)?0:1;};
    var byRank=function(a){return a.map(function(n,i){return[n,i];}).sort(function(x,y){return capRank(x[0])-capRank(y[0])||x[1]-y[1];}).map(function(x){return x[0];});};
    caps=byRank(caps);
    // 부기장 칸도 유자격 부기장을 앞으로 (훈련생이 먼저 표시돼도 실제 부기장 기준으로 판정)
    fos=byRank(fos);
    var rest='';
    for(var i=3;i<cells.length;i++)rest+=' '+cellTxt(cells[i]);
    var ordered=[],maxLen=Math.max(caps.length,fos.length);
    for(var k=0;k<maxLen;k++){
      if(k<caps.length)ordered.push(caps[k]);
      if(k<fos.length)ordered.push(fos[k]);
    }
    ordered=ordered.concat(extras);
    var line=(ordered.join(' ')+rest).trim();
    if(line)rows.push({line:line,hasCap:caps.length>0,nFo:fos.length,capCell:caps,foCell:fos});
  });
  if(!rows.length){alert('편조 데이터를 찾을 수 없습니다.');return;}
  var raw=rows;
  var KR=new Set(RULES.koreanAirports);
  function isDom(rt){var p=String(rt||'').split('/');return KR.has(p[0])&&KR.has(p[1]);}
  var WATCH=new Set(RULES.watchAirports||[]);
  function hitsWatch(rt){var p=String(rt||'').split('/');return WATCH.has(p[0])||WATCH.has(p[1]);}

  function getName(s){return s.replace(/[ABCX](LV)?.*$/,'');}
  function hasLV(s){return /^[가-힣]{2,5}[ABCX]LV/.test(s);}
  function getSiteGrade(s){
    var m=s.match(/^[가-힣]{2,5}([ABCX])(LV)?/);
    return m?m[1]:'';
  }
  function ovActive(ov,d){return(!ov.from||d>=ov.from)&&(!ov.until||d<=ov.until);}
  // 한 사람에 기간별 여러 건 지정 가능: 값이 객체 1개 또는 배열. 오늘 날짜에 해당하는 것을 반환
  function ovFor(n){
    var v=CFG.gradeOverride.get(n);if(!v)return null;
    var a=Array.isArray(v)?v:[v];
    for(var i=0;i<a.length;i++)if(ovActive(a[i],scheduleDate))return a[i];
    return null;
  }
  function getGrade(s){
    var n=getName(s);
    var ov=ovFor(n);
    if(ov)return ov.grade;
    return getSiteGrade(s);
  }
  function isGraded(n){return['A','B','C'].includes(getGrade(n));}
  function isJunk(s){return /^\d{1,2}\/\d{1,2}/.test(s)||/편조/.test(s)||/점검/.test(s)||s.length===0;}

  function foEffOf(s){
    var g=getGrade(s);
    if(CFG.captainTrainee.has(getName(s))||g==='X')return 'SKIP';
    return g;
  }
  // 짝에 따라 달라지는 위반이 있는지 (등급 조합, 개인별 편조 제한)
  function pairBad(cap,fo){
    var cg=getGrade(cap),fe=foEffOf(fo),cn=getName(cap);
    return(cg==='C'&&fe!=='A')||(fe==='C'&&cg!=='A')
      ||(CFG.foAonly.has(cn)&&fe!=='A')||(CFG.foABonly.has(cn)&&!['A','B'].includes(fe))
      ||(CFG.capABfo.has(getName(fo))&&cg==='C');
  }
  // 짝을 바꾸면 모든 조가 정상이 되는 조합이 있는지
  function hasCleanPairing(caps,fos){
    if(!caps.length)return true;
    return fos.some(function(f,i){
      return !pairBad(caps[0],f)&&hasCleanPairing(caps.slice(1),fos.slice(0,i).concat(fos.slice(i+1)));
    });
  }

  function parse(rowObjs){
    // LV 단독 라인은 앞 행 마지막 이름에 병합
    var merged=[];
    rowObjs.forEach(function(o){
      var L=o.line;
      if(/^LV$/.test(L)&&merged.length>0&&/[가-힣]{2,5}[ABCX]?$/.test(merged[merged.length-1].line)){
        merged[merged.length-1].line+=L;
      }else merged.push({line:L,hasCap:o.hasCap,nFo:o.nFo,capCell:o.capCell,foCell:o.foCell});
    });
    var clean=merged.filter(function(o){return !isJunk(o.line);});
    // 각 행(line)을 하나의 block으로 파싱 (line=block 1:1), hasCap 보존
    var blocks=[];
    clean.forEach(function(o){
      var allRe=/(\d{2}:\d{2})|([A-Z]{3,4}\/[A-Z]{3,4})|(\d{3,4}F?)(?![\d:])|([가-힣]{2,5}([ABCX](LV)?)?)/g,m,typed=[];
      while((m=allRe.exec(o.line))!==null){
        if(m[1])typed.push({t:'time',v:m[1]});
        else if(m[2])typed.push({t:'route',v:m[2]});
        else if(m[3])typed.push({t:'flight',v:m[3]});
        else if(m[4])typed.push({t:'name',v:m[4]});
      }
      var names=[],flights=[],i=0,N=typed.length;
      while(i<N&&typed[i].t==='name'){names.push(typed[i].v);i++;}
      while(i<N){
        if(typed[i].t==='flight'){
          var f=typed[i].v;i++;
          if(i<N&&typed[i].t==='route'){var r=typed[i].v;i++;while(i<N&&typed[i].t==='time')i++;flights.push({fl:f,rt:r});}
        }else i++;
      }
      if(names.length||flights.length)blocks.push({names:names,flights:flights,hasCap:o.hasCap,nFo:o.nFo,capCell:o.capCell,foCell:o.foCell});
    });
    // 편명만 있고 이름 없는 block은 앞 block에 편명 흡수 (연속 편명 대응)
    var blk2=[];
    blocks.forEach(function(b){
      if(!b.names.length&&b.flights.length&&blk2.length){
        blk2[blk2.length-1].flights.push.apply(blk2[blk2.length-1].flights,b.flights);
      }else if(b.names.length)blk2.push(b);
    });
    // 분류: 기장셀 있는 행 → main / 기장셀 없는 행 → pending(부분합류 후보)
    // foSeat: 그 레그의 부기장 칸에 있는 사람 (칸 구조를 모르면 null)
    function mkLegs(flights,fo,extra,foSeat){return flights.map(function(f){return{fl:f.fl,rt:f.rt,fo:fo||'',extra:(extra||[]).slice(),foSeat:foSeat?foSeat.slice():null};});}
    var mains=[],pending=[],solos=[];
    blk2.forEach(function(b){
      if(b.hasCap)mains.push({cap:b.names[0],fo:b.names[1]||'',extra:b.names.slice(2),flights:b.flights,
        legs:mkLegs(b.flights,b.names[1],b.names.slice(2),b.foCell),capCell:b.capCell,foCell:b.foCell,row:b.names});
      else pending.push(b);
    });
    // 부분합류 병합: 기장 없는 행을 편명 겹치는 편조에 붙임 (레그 단위로 정확히 담당자 반영)
    pending.forEach(function(p){
      function isSub(n){var g=getGrade(n);return g==='X'||g==='';}
      // FO셀/기타셀 구분: nFo 없으면(구조 미상) 기존처럼 첫 이름=FO
      var nFo=(typeof p.nFo==='number')?p.nFo:1;
      var pFos=p.names.slice(0,nFo),pExtras=p.names.slice(nFo);
      var left=new Set(p.flights.map(function(f){return f.fl;})),merged=false;
      // 등급 있는 FO셀 인원 → 해당 레그 FO 교대 / 훈련생·DH(무등급·X)와 기타셀 인원 → 기존 FO 유지하고 동승자로 추가
      var foReal=pFos.filter(function(n){return !isSub(n);});
      var foSub=pFos.filter(isSub);
      // 가장 많이 겹치는 편조부터 붙이고, 남은 레그는 다음 편조에 붙임 (중간에 기장이 바뀌는 경우)
      while(left.size){
        var target=null,best=0;
        mains.forEach(function(m){
          var mfl=new Set(m.flights.map(function(f){return f.fl;})),cnt=0;
          left.forEach(function(f){if(mfl.has(f))cnt++;});
          if(cnt>best){best=cnt;target=m;}
        });
        if(!target)break;
        merged=true;
        var hit=new Set();
        target.legs.forEach(function(leg){
          if(!left.has(leg.fl))return;
          hit.add(leg.fl);
          var add=foSub.concat(pExtras);
          if(foReal.length){
            // 기장과 부기장이 1명씩인 편조에서 교대되는 원래 부기장만 빠지고, 이미 타고 있던 사람은 유지
            var swapped=(target.foCell||[]).indexOf(leg.fo)>=0&&!isSub(leg.fo)
              &&(target.foCell||[]).filter(isGraded).length===1&&(target.capCell||[]).filter(isGraded).length<=1;
            var keep=leg.fo&&!swapped?[leg.fo]:[];
            leg.extra=keep.concat(leg.extra,foReal.slice(1),add);
            leg.fo=foReal[0];
          }else{
            // 부기장 자리가 비어 있고 X가 부기장 칸에 있으면 그 레그의 부기장으로 봄
            if(!leg.fo){
              var fx=add.findIndex(function(n,i){return i<foSub.length&&getGrade(n)==='X';});
              if(fx>=0)leg.fo=add.splice(fx,1)[0];
            }
            leg.extra=leg.extra.concat(add);
          }
          if(leg.foSeat)leg.foSeat=leg.foSeat.concat(pFos);
        });
        hit.forEach(function(f){left.delete(f);});
        p.names.forEach(function(nm){ // 대표 표시값
          if(!target.fo)target.fo=nm;
          else if(nm!==target.fo&&target.extra.indexOf(nm)<0)target.extra.push(nm);
        });
      }
      if(merged)return;
      if(!p.names.every(isSub)&&p.names.length>=2){
        mains.push({cap:p.names[0],fo:p.names[1],extra:p.names.slice(2),flights:p.flights,
          legs:mkLegs(p.flights,p.names[1],p.names.slice(2))});
      }else{p.asSolo=true;solos.push(p);} // 겹치는 편조 없음 → 별도 표시
    });
    // 4인편성 split: 기장 칸에 유자격자가 2명 이상이고 짝이 될 부기장도 2명 이상일 때만 나눔
    var result=[];
    mains.forEach(function(m){
      var capGr=(m.capCell||[]).filter(isGraded);
      var rowNames=m.row||[];
      var others=rowNames.filter(function(n){return(m.capCell||[]).indexOf(n)<0&&(m.foCell||[]).indexOf(n)<0;});
      var foGr=(m.foCell||[]).concat(others).filter(isGraded);
      var nPair=Math.min(capGr.length,foGr.length);
      if(nPair<2){result.push(m);return;}
      capGr=capGr.slice(0,nPair);foGr=foGr.slice(0,nPair);
      // 짝에 들어가지 않은 사람은 어느 조인지 알 수 없으므로 모든 조의 동승자로 봄
      var rest=rowNames.filter(function(n){return capGr.indexOf(n)<0&&foGr.indexOf(n)<0;});
      var alt=hasCleanPairing(capGr,foGr);
      capGr.forEach(function(c,i){
        result.push({cap:c,fo:foGr[i],extra:rest.slice(),flights:m.flights,pairAlt:alt&&pairBad(c,foGr[i]),
          legs:m.legs.map(function(leg){
            // 일부 레그만 합류한 사람은 그 레그에만 추가
            var add=[leg.fo].concat(leg.extra).filter(function(n){return n&&rowNames.indexOf(n)<0;});
            return{fl:leg.fl,rt:leg.rt,fo:foGr[i],extra:rest.concat(add),foSeat:null};
          })});
      });
    });
    solos.forEach(function(s){
      if(s.asSolo)result.push({isSolo:true,names:s.names,flights:s.flights});
    });
    return result;
  }

  function groupLegs(legs){
    // fo/extra 조합이 같은 연속 레그를 하나의 그룹으로 묶음 (실제 담당 구간 기준)
    var groups=[];
    (legs||[]).forEach(function(leg){
      var key=leg.fo+'|'+leg.extra.join(',');
      var last=groups[groups.length-1];
      if(last&&last.key===key){last.flights.push({fl:leg.fl,rt:leg.rt});}
      else groups.push({key:key,fo:leg.fo,extra:leg.extra,flights:[{fl:leg.fl,rt:leg.rt}]});
    });
    return groups;
  }

  // 부기장 자리에 유자격자가 없는 레그의 경고 문구. 문제없으면 h가 빈 문자열
  function foSeatIssue(b,leg,capG){
    var none={h:'',who:''},seat=leg.foSeat;
    if(!seat||seat.some(isGraded)||(leg.fo&&isGraded(leg.fo)))return none;
    // C기장 관숙 편성(FO A 동승)은 정상 편성이므로 제외
    if(capG==='C'&&leg.extra.some(function(n){return getGrade(n)==='A';}))return none;
    var x=seat.filter(function(n){return getGrade(n)==='X';})[0];
    if(x)return{h:'X등급 부기장 단독 편조 (자격 미반영 의심, 확인 필요)',who:x};
    if(seat.length)return{h:'무등급 부기장 단독 편조 (확인 필요)',who:seat[0]};
    // 기장 칸에 2명 이상이면 캡틴 훈련 등으로 보고 제외
    if((b.capCell||[]).length>=2)return none;
    return{h:'부기장 없음 (확인 필요)',who:'-'};
  }

  function check(blocks){
    var violations=[],internalV=[],specials=[],ccap=[],cfo=[],aap=[],intok=[],domList=[],capTrainee=[];
    var seen={cc:new Map(),cf:new Map(),aa:new Map(),sp:new Set(),io:new Set()};
    function track(arr,map,key,obj){var e=map.get(key);if(!e){obj._f=obj.fl.split('/');map.set(key,obj);arr.push(obj);return;}obj.fl.split('/').forEach(function(f){if(e._f.indexOf(f)<0)e._f.push(f);});e.fl=e._f.join('/');if(!obj.ok)e.ok=false;}
    var flSet=new Set();
    var ferrySet=new Set();
    var curDom=false;
    function sp(g,fl,c){var k=g+'|'+fl+'|'+c;if(!seen.sp.has(k)){seen.sp.add(k);specials.push({g:g,fl:fl,c:c,d:curDom});}}
    blocks.forEach(function(b){
      curDom=b.flights.length>0&&b.flights.some(function(f){return isDom(f.rt)||hitsWatch(f.rt);});
      if(b.isSolo){
        var fls0=b.flights.map(function(f){return f.fl;}).join('/');
        b.flights.forEach(function(f){flSet.add(f.fl);if(/F$/.test(f.fl))ferrySet.add(f.fl);});
        b.names.forEach(function(n){
          var g=getGrade(n),label=g==='X'?'DH/훈련':'추가탑승';
          sp(label,fls0,getName(n));
        });
        return;
      }
      var capN=getName(b.cap),capG=getGrade(b.cap);
      var fls=b.flights.map(function(f){return f.fl;}).join('/');
      b.flights.forEach(function(f){flSet.add(f.fl);if(/F$/.test(f.fl))ferrySet.add(f.fl);});
      if(curDom){
        var intLegs=b.flights.filter(function(f){return !isDom(f.rt);});
        domList.push({cap:b.cap,fo:b.fo,extra:(b.extra||[]).join(','),
          fl:fls,rt:b.flights.map(function(f){return f.rt;}).join(' → '),
          mix:intLegs.length>0});
      }
      // 사람 속성(사이트등급 갱신/LV/심사관)은 편조 대표 인원 기준 1회 표시 (레그 무관)
      [b.cap,b.fo].concat(b.extra||[]).forEach(function(raw){
        if(!raw)return;
        var nm=getName(raw),sg=getSiteGrade(raw);
        var ov0=ovFor(nm);
        if(ov0&&sg===ov0.grade){
          sp('✅사이트 등급 갱신 확인(오버라이드 해제 가능)',fls,nm+'('+sg+')');
        }
        if(hasLV(raw))sp('🌫️LV 저시정 제한',fls,getName(raw)+' ('+getGrade(raw)+'LV)');
      });
      // 기장 칸에 유자격자가 없음 → 자격 미반영 의심. 같은 칸에 유자격자가 있으면 훈련으로 보고 제외
      var capCell=b.capCell||[];
      if(capCell.length&&!capCell.some(isGraded)){
        if(capCell.some(function(n){return getGrade(n)==='X';}))
          internalV.push({h:'X등급 기장 단독 편조 (자격 미반영 의심, 확인 필요)',fl:fls,p:b.cap+'/'+(b.fo||'-')});
        else if(b.flights.length)
          internalV.push({h:'무등급 기장 단독 편조 (확인 필요)',fl:fls,p:b.cap+'/'+(b.fo||'-')});
      }
      // 부기장 자리는 레그별로 확인 (일부 레그만 합류한 사람 포함)
      var seatRuns=[];
      (b.legs||[]).forEach(function(leg){
        var w=foSeatIssue(b,leg,capG),last=seatRuns[seatRuns.length-1];
        if(last&&last.h===w.h&&last.who===w.who)last.fls.push(leg.fl);
        else seatRuns.push({h:w.h,who:w.who,fls:[leg.fl]});
      });
      seatRuns.forEach(function(x){if(x.h)internalV.push({h:x.h,fl:x.fls.join('/'),p:b.cap+'/'+x.who});});
      // 지정한 공항에 지정한 등급의 기장이 편조되면 알림 (위반 아님, 기간은 rules.json capNotice)
      CFG.capNotice.forEach(function(e){
        if(!ovActive(e,scheduleDate))return;
        var nf=b.flights.filter(function(f){return String(f.rt||'').split('/').indexOf(e.airport)>=0;}).map(function(f){return f.fl;}).join('/');
        if(!nf)return;
        (capCell.length?capCell:[b.cap]).forEach(function(n){
          if(getGrade(n)===e.grade)sp('⚠️'+e.airport+' '+e.grade+'등급 기장 편조 (확인 필요'+(e.until?', '+e.until+'까지':'')+')',nf,getName(n)+'('+e.grade+')');
        });
      });
      var foN0=getName(b.fo);
      if(CFG.qa.has(capN))sp('ℹ️품질심사관',fls,capN);
      if(CFG.qa.has(foN0))sp('ℹ️품질심사관',fls,foN0);
      if(CFG.dlcp.has(capN))sp('ℹ️사내심사관',fls,capN);
      if(CFG.dlcp.has(foN0))sp('ℹ️사내심사관',fls,foN0);
      if(CFG.flti.has(capN))sp('ℹ️교관',fls,capN);
      if(CFG.flti.has(foN0))sp('ℹ️교관',fls,foN0);

      // ── 규정/세이프티 판정은 실제 담당 구간(레그 그룹) 단위로 정확히 처리 ──
      var srcLegs=(b.legs&&b.legs.length)?b.legs:b.flights.map(function(f){return{fl:f.fl,rt:f.rt,fo:b.fo,extra:b.extra||[]};});
      var groups=groupLegs(srcLegs);
      groups.forEach(function(grp){
        var grpFo=grp.fo||'',grpExtra=grp.extra||[];
        var grpFoN=getName(grpFo),grpFoG=getGrade(grpFo);
        var isCaptTrainee=grpFo&&CFG.captainTrainee.has(grpFoN);
        var grpFoEff=(grpFoG===''||grpFoG==='X')?(grpFoG==='X'?'SKIP':''):grpFoG;
        if(isCaptTrainee)grpFoEff='SKIP';
        var grpFls=grp.flights.map(function(f){return f.fl;}).join('/');
        var pair=b.cap+'/'+(grpFo||'-');
        var altMsg=b.pairAlt?' - 4인 편성, 짝 확인 필요':'';
        // FO 없이 기장 칸의 X와 둘만 타는 캡틴 훈련이면 부기장 등급 제한을 적용하지 않음
        var isCapTraining=grpFoG==='X'&&(b.capCell||[]).indexOf(grpFo)>=0;
        if(isCaptTrainee)capTrainee.push({cap:b.cap,fo:grpFo,fl:grpFls,grade:grpFoG,d:curDom});

        var hasTrainee=(capG===''||capG==='X')||(grpFoG===''||grpFoG==='X')||grpExtra.some(function(e){var g=getGrade(e);return g===''||g==='X';});
        if(hasTrainee){
          [b.cap,grpFo].concat(grpExtra).forEach(function(rw){
            if(!rw)return;
            var nm=getName(rw),g=getGrade(rw);
            if(g===''||g==='X')return;
            if(!CFG.spBan.has(nm))return;
            if(CFG.spOK.has(nm))sp('ℹ️SP 예외자(세이프티 가능)',grpFls,nm+' - 훈련/관숙 동승, 세이프티 가능');
            else internalV.push({h:'세이프티 불가자 + 훈련/관숙 동승 (확인 필요)',fl:grpFls,p:nm+' / '+pair});
          });
        }

        grp.flights.forEach(function(flt){
          var parts=flt.rt.split('/'),org=parts[0],dst=parts[1];
          if(capG==='C'){
            var ok=grpFoEff==='A',obsAFO=null;
            if(!ok&&(grpFoEff==='SKIP'||grpFoEff==='')){
              obsAFO=grpExtra.find(function(e){return getGrade(e)==='A';});
              if(obsAFO)ok=true;
            }
            var ck='cc|'+pair;
            track(ccap,seen.cc,ck,{p:pair,fl:grpFls,ok:ok});
            if(!ok){
              var msg=(grpFoEff==='SKIP'||grpFoEff==='')?'C기장 관숙 편성 위반(FO A 동승 필요)':'C기장 페어링 위반';
              violations.push({g:msg+altMsg,fl:flt.fl,p:pair});
            }
            if(obsAFO&&ok)sp('✅C기장 관숙편성',grpFls,b.cap+'+'+grpFo+'+'+getName(obsAFO)+'(A)');
            [org,dst].forEach(function(ap){
              if(CFG.B.has(ap))violations.push({g:'B공항 C기장 위반',fl:flt.fl,p:pair,ap:ap});
              if(!CFG.A.has(ap)&&!CFG.B.has(ap)&&!CFG.C.has(ap))violations.push({g:'C기장 분류외 공항 위반',fl:flt.fl,p:pair,ap:ap});
            });
          }
          if(grpFoEff==='C'){
            var ok2=capG==='A',ck2='cf|'+pair;
            track(cfo,seen.cf,ck2,{p:pair,fl:grpFls,ok:ok2});
            if(!ok2)violations.push({g:'C부기장 페어링 위반'+altMsg,fl:flt.fl,p:pair});
            [org,dst].forEach(function(ap){
              if(!CFG.A.has(ap)&&!CFG.B.has(ap)&&!CFG.C.has(ap))violations.push({g:'C부기장 분류외 공항 위반',fl:flt.fl,p:pair,ap:ap});
            });
          }
          [org,dst].forEach(function(ap){
            if(CFG.A.has(ap)){
              var cok=capG==='A',fok=grpFoEff==='A'||grpFoEff==='SKIP';
              var k='aa|'+pair+'|'+ap;
              track(aap,seen.aa,k,{p:pair,fl:grpFls,ap:ap,ok:cok&&fok});
              if(!cok)violations.push({g:'A공항 기장 등급 위반',fl:flt.fl,p:pair,ap:ap});
              if(!fok)violations.push({g:'A공항 부기장 등급 위반',fl:flt.fl,p:pair,ap:ap});
            }
            if(capG!=='C'&&!CFG.A.has(ap)&&!CFG.B.has(ap)&&!CFG.C.has(ap))sp('ℹ️분류외 공항 운항 (공항 등급표 확인 필요)',grpFls,b.cap+' ('+ap+')');
            if(ap==='CXR'&&CFG.cxrBan.has(capN))internalV.push({h:'CXR 금지',fl:flt.fl,p:b.cap});
            if(ap==='DAD'&&CFG.dadBan.has(capN))internalV.push({h:'DAD 금지',fl:flt.fl,p:b.cap});
            if(CFG.hr1000Airports.has(ap)){
              if(!CFG.hr1000.has(capN))violations.push({g:'1000시간 미만 기장 운항 (생지공항 전용요건)',fl:flt.fl,p:b.cap,ap:ap});
              else sp('🛫생지공항(1000hr↑) 정상',grpFls,b.cap+' ('+ap+')');
            }
          });
          if(CFG.foAonly.has(capN)&&!isCapTraining){
            if(grpFoEff!=='A')internalV.push({h:capN+' FO제한위반'+altMsg,fl:flt.fl,p:grpFo});
            else{var iok='io|'+pair;if(!seen.io.has(iok)){seen.io.add(iok);intok.push({cap:b.cap,fl:grpFls,fo:grpFo,rule:'FO A only'});}}
          }
          if(grpFo&&CFG.capABfo.has(grpFoN)&&capG==='C')internalV.push({h:grpFoN+' 기장제한위반(B 이상 기장과 편조)'+altMsg,fl:flt.fl,p:b.cap});
          if(CFG.foABonly.has(capN)&&!isCapTraining){
            if(!['A','B'].includes(grpFoEff))internalV.push({h:capN+' FO제한위반'+altMsg,fl:flt.fl,p:grpFo});
            else{var iok2='io|'+pair;if(!seen.io.has(iok2)){seen.io.add(iok2);intok.push({cap:b.cap,fl:grpFls,fo:grpFo,rule:'FO A/B only'});}}
          }
        });
        if(grpFoG==='X')sp('DH/훈련',grpFls,grpFoN);
        if(grpExtra.length){
          var ng=grpExtra.filter(function(e){return getGrade(e)===''&&/^[가-힣]{2,4}$/.test(e);});
          var g2=grpExtra.filter(function(e){return['A','B','C'].includes(getGrade(e));});
          var gx=grpExtra.filter(function(e){return getGrade(e)==='X';});
          if(ng.length)sp('추가탑승',grpFls,ng.join(','));
          if(g2.length)sp('추가탑승',grpFls,g2.join(','));
          if(gx.length)sp('DH/훈련',grpFls,gx.map(function(e){return getName(e);}).join(','));
        }
      });
    });
    return{violations:violations,internalV:internalV,specials:specials,ccap:ccap,cfo:cfo,aap:aap,intok:intok,domList:domList,total:flSet.size,ferry:ferrySet.size,ferryList:Array.from(ferrySet),capTrainee:capTrainee};
  }

  function esc(s){return String(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');}
  // 이름 뒤 등급 글자(A/B/C/X, LV)를 CMS 본 화면과 같은 색 배지로 표시
  function nmH(s){
    var t=String(s||''),m=t.match(/^([가-힣]{2,5})([ABCX])(LV)?(.*)$/);
    if(!m)return esc(t);
    return esc(m[1])+'<i class="gb g'+m[2]+'">'+m[2]+'</i>'+(m[3]?'<i class="gb gL">LV</i>':'')+esc(m[4]);
  }
  // 편명을 누르면 복사되는 버튼으로 표시 (여러 편이면 편마다 따로)
  function flH(fl){return esc(fl).replace(/\d+F?/g,function(n){return '<button type="button" class="fc" data-c="'+n+'" title="누르면 '+n+' 복사">'+n+'</button>';});}
  function pairH(p){return String(p||'').split('/').map(nmH).join(' / ');}
  // 특이사항 그룹명: 앞쪽 이모지 제거 후 색 점으로 대체 (환경별 이모지 렌더 편차 방지)
  function lblH(g){
    var s=String(g||''),k='in';
    if(/^(✅|🛫)/.test(s))k='ok';else if(/^🌫|확인 필요/.test(s))k='wn';
    return '<span class="dot '+k+'"></span>'+esc(s.replace(/^[^A-Za-z0-9가-힣]+/,''));
  }

  var STYLE=[
    '#_crewck,#_crewck button{font-family:"CrewckSans","Pretendard","Malgun Gothic","맑은 고딕","Apple SD Gothic Neo",sans-serif}',
    '#_crewck,#_crewck *{box-sizing:border-box}',
    '#_crewck{--z:1;position:fixed;top:12px;right:12px;width:560px;max-width:calc(100vw - 24px);height:calc(100vh - 24px);overflow-y:auto;overscroll-behavior:contain;scrollbar-width:thin;scrollbar-color:#cdd2da transparent;z-index:2147483647;padding:0 20px 16px;border-radius:20px;background:#fff;color:#16191f;font-size:calc(13.5px*var(--z));line-height:1.45;letter-spacing:-.01em;text-align:left;box-shadow:0 0 0 1px rgba(22,25,31,.06),0 24px 64px -12px rgba(22,25,31,.32);transition:transform 280ms cubic-bezier(.22,.8,.24,1);animation:_ckin 320ms cubic-bezier(.22,.8,.24,1)}',
    '@keyframes _ckin{from{transform:translateX(48px);opacity:0}}',
    '#_crewck.fd{transform:translateX(calc(100% - 28px));overflow:hidden}',
    '#_crewck svg{display:block;flex:none;width:1em;height:1em;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}',
    '#_crewck button{height:auto;min-width:0;min-height:0;margin:0;border:0;box-shadow:none;letter-spacing:inherit;line-height:1.4;text-shadow:none;cursor:pointer}',
    '#_crewck .hdl{display:none;position:absolute;z-index:4;left:0;top:0;width:40px;height:100%;padding:0 0 0 5px;border-radius:0;background:#fff;color:#16191f;font-size:18px;text-align:left}',
    '#_crewck.fd .hdl{display:block}',
    '#_crewck .hd{position:sticky;top:0;z-index:3;display:flex;justify-content:space-between;align-items:center;margin:0 -20px;padding:16px 16px 10px 20px;background:rgba(255,255,255,.94);-webkit-backdrop-filter:blur(12px);backdrop-filter:blur(12px)}',
    '#_crewck .ttl{display:flex;align-items:center;gap:9px;font-size:calc(20px*var(--z));font-weight:700;line-height:1.3;letter-spacing:-.025em}',
    '#_crewck .ttl svg{width:22px;height:22px;fill:#E4002B;stroke:none}',
    '#_crewck .dt{color:#69717f;font-size:calc(13px*var(--z));font-weight:400;letter-spacing:-.01em}',
    '#_crewck .hb{display:flex;gap:2px}',
    '#_crewck .hb button{display:flex;align-items:center;justify-content:center;width:36px;height:36px;padding:0;border-radius:10px;background:none;color:#69717f;font-size:19px}',
    '#_crewck .bn{margin:4px 0 10px;padding:11px 14px;border-radius:12px;background:#fff4e2;color:#7a4300;font-size:calc(13px*var(--z));font-weight:600}',
    '#_crewck .vd{margin:4px 0 16px;padding:18px;border-radius:16px;background:#f3f4f6}',
    '#_crewck .vd .vt{display:flex;align-items:center;gap:12px}',
    '#_crewck .vd .ic{display:flex;align-items:center;justify-content:center;flex:none;width:40px;height:40px;border-radius:50%;background:#69717f;color:#fff;font-size:22px}',
    '#_crewck .vd .ic svg{stroke-width:2.6}',
    '#_crewck .vd .vh{font-size:calc(21px*var(--z));font-weight:700;line-height:1.3;letter-spacing:-.03em}',
    '#_crewck .vd .vs{color:#525a67;font-size:calc(13px*var(--z))}',
    '#_crewck .vd.good{background:#e8f7ee}#_crewck .vd.good .ic{background:#12854a}#_crewck .vd.good .vh{color:#0b5c32}#_crewck .vd.good .vs{color:#33694b}',
    '#_crewck .vd.bad{background:#ffecec}#_crewck .vd.bad .ic{background:#d9152a}#_crewck .vd.bad .vh{color:#a50b1d}#_crewck .vd.bad .vs{color:#7d3a42}',
    '#_crewck .vd.warn{background:#fff4e2}#_crewck .vd.warn .ic{background:#b85c00}#_crewck .vd.warn .vh{color:#7a4300}#_crewck .vd.warn .vs{color:#7a5a33}',
    '#_crewck .st{display:flex;flex-wrap:wrap;gap:6px;margin-top:14px}',
    '#_crewck .st button{display:flex;align-items:center;gap:6px;padding:7px 12px;border-radius:99px;background:#fff;color:#2b303a;font-size:calc(13px*var(--z));font-weight:500}',
    '#_crewck .st b{color:#2b303a;font-weight:700;font-variant-numeric:tabular-nums}#_crewck .st .r b{color:#d9152a}#_crewck .st .o b{color:#b85c00}',
    '#_crewck .tl{display:flex;align-items:center;gap:4px;margin-bottom:14px}',
    '#_crewck .cktabs{display:flex;gap:4px;margin-right:auto}',
    '#_crewck .cktab{padding:7px 13px;border-radius:99px;background:none;color:#69717f;font-size:calc(13.5px*var(--z));font-weight:600}',
    '#_crewck .cktab.on{background:#16191f;color:#fff}',
    '#_crewck .tb{padding:6px 9px;border-radius:9px;background:none;color:#525a67;font-size:calc(13px*var(--z));font-weight:500}',
    '#_crewck .tb:disabled{color:#b9bfc9;cursor:default}',
    '#_crewck .only{display:flex;align-items:center;gap:7px;margin-right:6px}',
    '#_crewck .only i{position:relative;width:30px;height:18px;border-radius:99px;background:#cdd2da;transition:background-color 160ms ease}',
    '#_crewck .only i::after{content:"";position:absolute;left:2px;top:2px;width:14px;height:14px;border-radius:50%;background:#fff;transition:transform 160ms ease}',
    '#_crewck .only.on{color:#a50b1d;font-weight:700}#_crewck .only.on i{background:#d9152a}#_crewck .only.on i::after{transform:translateX(12px)}',
    '#_crewck .sec{margin:0 0 22px;scroll-margin-top:72px}',
    '#_crewck .sh{display:flex;align-items:center;gap:7px;margin:0 0 8px;font-size:calc(16px*var(--z));font-weight:700;letter-spacing:-.02em}',
    '#_crewck .sh em{color:#69717f;font-style:normal;font-weight:500;font-variant-numeric:tabular-nums}',
    '#_crewck .sec.v .sh,#_crewck .sec.v .sh em{color:#c40f23}#_crewck .sec.i .sh,#_crewck .sec.i .sh em{color:#a35200}',
    '#_crewck .sec.fl .sh{animation:_ckfl 1100ms ease-out}',
    '@keyframes _ckfl{0%,40%{background:#ffe9a8;box-shadow:0 0 0 6px #ffe9a8;border-radius:4px}100%{background:rgba(255,233,168,0);box-shadow:0 0 0 6px rgba(255,233,168,0);border-radius:4px}}',
    '#_crewck .cd{display:flex;gap:14px;margin-bottom:6px;padding:12px 14px;border-radius:12px;background:#fff5f5}',
    '#_crewck .sec.i .cd{background:#fff8ec}',
    '#_crewck .cd .f{flex:none;min-width:calc(46px*var(--z));max-width:34%;font-size:calc(15px*var(--z));font-weight:700;line-height:1.4}',
    '#_crewck .cd .m{min-width:0}#_crewck .cd .h{font-weight:600}#_crewck .cd .p{margin-top:2px;color:#3a404b}',
    '#_crewck .g{margin-bottom:16px}',
    '#_crewck .gl{display:flex;align-items:center;gap:7px;margin-bottom:6px;color:#3a404b;font-size:calc(13px*var(--z));font-weight:600}',
    '#_crewck .gl em{color:#69717f;font-style:normal;font-weight:500}',
    '#_crewck .dot{flex:none;width:7px;height:7px;border-radius:50%;background:#8a93a1}#_crewck .dot.ok{background:#12854a}#_crewck .dot.wn{background:#e07a00}',
    '#_crewck .its{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(100%,calc(240px*var(--z))),1fr));gap:6px}',
    '#_crewck .it{display:flex;justify-content:space-between;align-items:center;gap:10px;min-width:0;padding:8px 12px;border-radius:10px;background:#f5f6f8}',
    '#_crewck .it.w{grid-column:1/-1}',
    '#_crewck .it .nm{font-weight:600}#_crewck .it .fls{text-align:right}',
    '#_crewck .chs{display:flex;flex-wrap:wrap;gap:6px}',
    '#_crewck .chs .it{padding:5px 11px;border-radius:99px;gap:7px}#_crewck .chs .it .nm{font-weight:500}',
    '#_crewck .fls,#_crewck .fc{color:#525a67;font-variant-numeric:tabular-nums}',
    '#_crewck button.fc{display:inline;padding:1px 2px;border-radius:5px;background:none;font-size:inherit;font-weight:inherit;line-height:inherit;cursor:copy}',
    '#_crewck .cd .fc{color:inherit}',
    '#_crewck .gb{display:inline-block;min-width:calc(18px*var(--z));margin-left:4px;padding:0 5px;border-radius:6px;background:#e4e7ec;color:#454c58;font-style:normal;font-size:calc(11px*var(--z));font-weight:700;line-height:1.65;letter-spacing:0;text-align:center;vertical-align:.08em}',
    '#_crewck .gb.gA{background:#d3f1de;color:#0d5f35}#_crewck .gb.gC{background:#ffe3bd;color:#7f3d00}#_crewck .gb.gL{background:#e8defd;color:#5a2ba6}',
    '#_crewck details.sec{padding:0;border-radius:14px;background:#f5f6f8}',
    '#_crewck summary{display:flex;align-items:center;gap:8px;padding:13px 16px;font-size:calc(14px*var(--z));font-weight:600;list-style:none;cursor:pointer;user-select:none}',
    '#_crewck summary::-webkit-details-marker{display:none}',
    '#_crewck summary .sm{color:#69717f;font-weight:400;font-size:calc(13px*var(--z))}',
    '#_crewck summary svg{margin-left:auto;color:#69717f;font-size:18px;transition:transform 200ms ease}',
    '#_crewck details[open]>summary svg{transform:rotate(180deg)}',
    '#_crewck .dv{padding:0 16px 6px}',
    '#_crewck .rw{display:flex;align-items:center;gap:12px;padding:8px 0;border-top:1px solid #e6e8ec}',
    '#_crewck .gl+.rw{border-top:0}',
    '#_crewck .rw .a{flex:1;min-width:0;font-weight:500}#_crewck .rw .b{flex:none;max-width:42%;text-align:right}#_crewck .rw .c{flex:none;min-width:calc(40px*var(--z));text-align:right}',
    '#_crewck .rt{display:block;color:#69717f;font-size:calc(12.5px*var(--z));font-weight:400}',
    '#_crewck span.ok{color:#12854a;font-weight:600}#_crewck span.bad{color:#d9152a;font-weight:700}',
    '#_crewck .mut{color:#69717f;font-weight:400}',
    '#_crewck .tag{display:inline-block;margin-left:6px;padding:0 7px;border-radius:6px;background:#ffe3bd;color:#7f3d00;font-size:calc(11.5px*var(--z));font-weight:600;line-height:1.65}',
    '#_crewck .none{padding:28px 0;color:#69717f;text-align:center}',
    '#_crewck .xls{display:flex;align-items:center;gap:7px;margin-left:auto;padding:9px 14px;border-radius:10px;background:#16191f;color:#fff;font-size:calc(13px*var(--z));font-weight:600}#_crewck .xls svg{font-size:16px}',
    '#_crewck .ft{display:flex;justify-content:space-between;flex-wrap:wrap;gap:2px 12px;padding-top:12px;border-top:1px solid #eceef1;color:#69717f;font-size:calc(12px*var(--z))}#_crewck .ft b{font-weight:600}#_crewck .fgt{padding:0;background:none;color:#69717f;font-size:inherit;text-decoration:underline}',
    '#_crewck .toast{position:sticky;bottom:4px;z-index:3;width:fit-content;margin:0 auto;padding:9px 16px;border-radius:99px;background:#16191f;color:#fff;font-size:calc(13px*var(--z));font-weight:600}#_crewck .toast:empty{display:none}',
    '@media (hover:hover) and (pointer:fine){#_crewck .hb button:hover,#_crewck .cktab:not(.on):hover,#_crewck .tb:not(:disabled):hover{background:#f0f2f5;color:#16191f}#_crewck .st button:hover{background:#fbfbfc;box-shadow:0 1px 4px rgba(22,25,31,.14)}#_crewck button.fc:hover{background:#dde1e8;color:#16191f}#_crewck .xls:hover{background:#333946}}',
    '#_crewck button:focus-visible,#_crewck summary:focus-visible{outline:2px solid #2563eb;outline-offset:1px}',
    '@media (prefers-reduced-motion:reduce){#_crewck,#_crewck *,#_crewck *::after{transition:none!important;animation:none!important}}',
    '#_crewck .vt>.st{margin:0 0 0 auto}'
  ].join('');

  function downloadDomExcel(L, dateLabel){
    var nMix=L.filter(function(x){return x.mix;}).length;
    var rowsHtml=L.map(function(x){
      var lvNote=(hasLV(x.cap)||hasLV(x.fo))?'저경력 기장':'';
      var extra=x.extra?('+'+x.extra):'';
      if(lvNote)extra=(extra?extra+' / ':'')+lvNote;
      var mixTag=x.mix?'<span style="color:#b8860b;font-weight:bold"> [국제혼합]</span>':'';
      var bg=x.mix?'#fff8e1':'#ffffff';
      var extraStyle='border:1px solid #ccc;padding:6px 10px;color:#666'+(lvNote?';font-weight:bold;color:#b8860b':'');
      return '<tr style="background:'+bg+'">'
        +'<td style="border:1px solid #ccc;padding:6px 10px">'+esc(x.cap)+'</td>'
        +'<td style="border:1px solid #ccc;padding:6px 10px">'+esc(x.fo)+'</td>'
        +'<td style="'+extraStyle+'">'+esc(extra)+'</td>'
        +'<td style="border:1px solid #ccc;padding:6px 10px;text-align:center">'+esc(x.fl)+mixTag+'</td>'
        +'<td style="border:1px solid #ccc;padding:6px 10px">'+esc(x.rt)+'</td>'
        +'</tr>';
    }).join('');
    var html=''
      +'<html><head><meta charset="UTF-8"></head><body>'
      +'<table style="border-collapse:collapse;font-family:맑은 고딕,sans-serif;font-size:13px">'
      +'<tr><td colspan="5" style="font-size:16px;font-weight:bold;padding:8px 4px;color:#E4002B">✈ 국내선 편조 - '+esc(dateLabel)+'</td></tr>'
      +'<tr><td colspan="5" style="padding:2px 4px 10px;color:#555">총 '+L.length+'건 (순수국내 '+(L.length-nMix)+' / 국제혼합 '+nMix+')</td></tr>'
      +'<tr style="background:#1F3864;color:#fff;font-weight:bold">'
      +'<td style="border:1px solid #ccc;padding:6px 10px">기장</td>'
      +'<td style="border:1px solid #ccc;padding:6px 10px">부기장</td>'
      +'<td style="border:1px solid #ccc;padding:6px 10px">기타</td>'
      +'<td style="border:1px solid #ccc;padding:6px 10px">편명</td>'
      +'<td style="border:1px solid #ccc;padding:6px 10px">노선</td>'
      +'</tr>'
      +rowsHtml
      +'</table></body></html>';
    var blob=new Blob(['\ufeff'+html],{type:'application/vnd.ms-excel;charset=utf-8'});
    var url=URL.createObjectURL(blob);
    var a=document.createElement('a');
    a.href=url;
    a.download='국내선편조_'+dateLabel.replace(/\//g,'-')+'.xls';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(function(){URL.revokeObjectURL(url);},1000);
  }

  // 화면 아이콘 (환경별 글꼴 차이가 없도록 SVG 사용)
  function ico(k){
    var P={
      plane:'<path d="M21 15.6v-1.9l-7.6-4.8V3.8a1.4 1.4 0 0 0-2.8 0v5.1L3 13.7v1.9l7.6-2.4v4.9l-2.1 1.6v1.5l3.5-1 3.5 1v-1.5l-2.1-1.6v-4.9z"/>',
      ok:'<path d="M5.5 12.5l4.3 4.3 8.7-9.3"/>',
      al:'<path d="M12 6.5v7M12 17.6v.1"/>',
      x:'<path d="M6 6l12 12M18 6L6 18"/>',
      fold:'<path d="M6 6l6 6-6 6M13 6l6 6-6 6"/>',
      open:'<path d="M15 6l-6 6 6 6"/>',
      down:'<path d="M6 9.5l6 6 6-6"/>',
      xls:'<path d="M12 4v11M7.5 11l4.5 4.5 4.5-4.5M5 20h14"/>'
    };
    return '<svg viewBox="0 0 24 24" aria-hidden="true">'+P[k]+'</svg>';
  }

  // 탭, 위반만 보기, 글자 크기
  function toolBar(mode){
    var i=ZOOMS.indexOf(zoom),h='<div class="tl"><div class="cktabs" role="tablist">';
    [['all','전체'],['dom','국내선']].forEach(function(t){
      h+='<button type="button" class="cktab'+(mode===t[0]?' on':'')+'" role="tab" aria-selected="'+(mode===t[0])+'" data-m="'+t[0]+'">'+t[1]+'</button>';
    });
    h+='</div>';
    if(mode==='all')h+='<button type="button" class="tb only'+(onlyV?' on':'')+'" role="switch" aria-checked="'+onlyV+'">위반만 보기<i></i></button>';
    return h+'<button type="button" class="tb zm" data-z="-1" aria-label="글자 작게" title="글자 작게"'+(i<=0?' disabled':'')+'>가−</button>'
      +'<button type="button" class="tb zm" data-z="1" aria-label="글자 크게" title="글자 크게"'+(i>=ZOOMS.length-1?' disabled':'')+'>가+</button></div>';
  }
  // 점검 결론
  function verdict(tone,icon,title,sub,extra){
    return '<div class="vd '+tone+'"><div class="vt"><span class="ic">'+ico(icon)+'</span><div role="status"><div class="vh">'+title+'</div><div class="vs">'+sub+'</div></div>'+(extra&&extra.side||'')+'</div>'+(extra&&extra.below||'')+'</div>';
  }
  // 누르면 해당 목록으로 이동
  function goBtn(n,label,cls,go){return n?'<button type="button" class="'+cls+'" data-go="'+go+'" title="'+label+' 목록으로 이동">'+label+' <b>'+n+'</b></button>':'';}
  function secH(t,n){return '<div class="sh">'+t+' <em>'+n+'</em></div>';}
  function card(fl,msg,who){return '<div class="cd"><div class="f">'+flH(fl)+'</div><div class="m"><div class="h">'+msg+'</div><div class="p">'+who+'</div></div></div>';}
  function line(a,fl,c){return '<div class="rw"><div class="a">'+a+'</div><div class="b fls">'+flH(fl)+'</div>'+(c?'<div class="c">'+c+'</div>':'')+'</div>';}
  function okH(ok){return ok?'<span class="ok">정상</span>':'<span class="bad">위반</span>';}

  function renderDom(r){
    var L=r.domList,nMix=L.filter(function(x){return x.mix;}).length;
    var h=verdict('','plane','국내선 '+L.length+'건','순수 국내 '+(L.length-nMix)+'건, 국제 혼합 '+nMix+'건',
      {side:L.length?'<button type="button" id="_domXlsBtn" class="xls">'+ico('xls')+'엑셀 다운로드</button>':''})+toolBar('dom');
    if(!L.length)return h+'<div class="none">국내선 편조가 없습니다</div>';
    h+='<div class="sec info">';
    L.forEach(function(x){
      h+=line(nmH(x.cap)+' / '+nmH(x.fo)+(x.extra?' <span class="mut">+'+esc(x.extra)+'</span>':'')+(x.mix?'<span class="tag">국제혼합</span>':'')+'<span class="rt">'+esc(x.rt)+'</span>',x.fl);
    });
    return h+'</div>';
  }

  // 특이사항 한 건: 이름(등급 배지)과 편명
  function spNm(t){
    var m=t.match(/^([가-힣]{2,5}) ?\(([ABCX])(LV)?\)$/);
    return nmH(m?m[1]+m[2]+(m[3]||''):t);
  }
  function spItem(x){
    var t=String(x.c||''),names=/^[가-힣A-Z,+() ]+$/.test(t);
    var h=names?t.split('+').map(function(a){return a.split(',').map(spNm).join(', ');}).join(' + '):esc(t);
    return '<div class="it'+(t.length>14?' w':'')+'"><span class="nm">'+h+'</span><span class="fls">'+flH(x.fl)+'</span></div>';
  }

  function render(r,mode){
    if(mode==='dom')return renderDom(r);
    var vc=r.violations.length,ic=r.internalV.length,sc=r.specials.length,h='';
    var tot='<span'+(r.ferry?' title="페리편: '+esc(r.ferryList.join(', '))+'"':'')+'>총 '+r.total+'편'+(r.ferry?' (페리 '+r.ferry+'편 포함)':'')+'</span>';
    var go='<div class="st">'+goBtn(vc,'규정위반','r','v')+goBtn(ic,'내부위반','o','i')+goBtn(sc,'특이사항','','note')+'</div>';
    if(!vc&&!ic&&!sc)go='';
    // 읽은 편이 없으면 이상 없음으로 표시하지 않음
    if(!r.total)h+=verdict('warn','al','점검하지 못했습니다','편명을 읽지 못했습니다. 스케줄 화면을 확인해주세요.',{below:go});
    else if(vc||ic)h+=verdict(vc?'bad':'warn','al','위반 '+(vc+ic)+'건',tot,{below:go});
    else h+=verdict('good','ok','이상 없음',tot+', 규정위반·내부위반 0건'+(spMissing?'<br>세이프티는 '+spMonthLabel+' 명단으로 판정':''),{side:go});
    h+=toolBar('all');
    if(vc){
      h+='<div class="sec v">'+secH('규정위반',vc);
      r.violations.forEach(function(v){h+=card(v.fl,esc(v.g)+(v.ap?' ('+v.ap+')':''),pairH(v.p));});
      h+='</div>';
    }
    if(ic){
      h+='<div class="sec i">'+secH('내부위반',ic);
      r.internalV.forEach(function(v){h+=card(v.fl,esc(v.h),pairH(v.p));});
      h+='</div>';
    }
    if(onlyV){if(!vc&&!ic&&r.total)h+='<div class="none">표시할 위반이 없습니다</div>';return h;}
    if(sc){
      h+='<div class="sec note">'+secH('특이사항',sc);
      var sgGroups={},sgOrder=[];
      r.specials.forEach(function(x){
        if(!sgGroups[x.g]){sgGroups[x.g]=[];sgOrder.push(x.g);}
        sgGroups[x.g].push(x);
      });
      // 확인이 필요한 항목을 먼저, 교관·심사관은 마지막에 작게 표시
      var rank=function(g){return /^⚠/.test(g)?-1:/확인/.test(g)?0:/교관|심사관/.test(g)?2:1;};
      [-1,0,1,2].forEach(function(k){
        sgOrder.filter(function(g){return rank(g)===k;}).forEach(function(g){
          h+='<div class="g"><div class="gl">'+lblH(g)+' <em>'+sgGroups[g].length+'</em></div><div class="'+(k===2?'chs':'its')+'">'+sgGroups[g].map(spItem).join('')+'</div></div>';
        });
      });
      h+='</div>';
    }
    if(r.intok.length){
      h+='<div class="sec ok">'+secH('내부 제한 정상 페어링',r.intok.length);
      r.intok.forEach(function(x){h+=line(nmH(x.cap)+' <span class="mut">('+esc(x.rule)+')</span> / '+nmH(x.fo),x.fl);});
      h+='</div>';
    }
    if(r.capTrainee.length){
      h+='<div class="sec trn">'+secH('기장훈련생 페어링 (등급체크 제외)',r.capTrainee.length);
      r.capTrainee.forEach(function(x){h+=line(nmH(x.cap)+' / '+nmH(x.fo)+' <span class="mut">('+esc(x.grade)+')</span>',x.fl);});
      h+='</div>';
    }
    if(r.ccap.length||r.cfo.length||r.aap.length){
      var bad=function(a){return a.filter(function(x){return!x.ok;}).length;};
      var gpV=bad(r.ccap)+bad(r.cfo)+bad(r.aap),parts=[];
      if(r.ccap.length)parts.push('C기장 '+r.ccap.length);
      if(r.cfo.length)parts.push('C부기장 '+r.cfo.length);
      if(r.aap.length)parts.push('A공항 '+r.aap.length);
      h+='<details class="sec info"'+(gpV?' open':'')+'><summary>등급별 편조 <span class="sm">'+parts.join(', ')+'</span>'+(gpV?'<span class="bad">위반 '+gpV+'</span>':'')+ico('down')+'</summary><div class="dv">';
      [['C기장',r.ccap],['C부기장',r.cfo],['A공항',r.aap]].forEach(function(t){
        if(!t[1].length)return;
        h+='<div class="g"><div class="gl">'+t[0]+' <em>'+t[1].length+'</em></div>';
        t[1].forEach(function(x){h+=line(pairH(x.p)+(x.ap?' <span class="mut">'+esc(x.ap)+'</span>':''),x.fl,okH(x.ok));});
        h+='</div>';
      });
      h+='</div></details>';
    }
    return h;
  }

  var result=check(parse(raw));
  var panel=document.createElement('div');
  panel.id='_crewck';
  // 제목 줄 날짜: 2026년 12월 28일 (월)
  var dp=scheduleDate.split('-'),wd='일월화수목금토'.charAt(new Date(scheduleDate+'T00:00:00Z').getUTCDay());
  var dateH=dp[0]+'년 '+Number(dp[1])+'월 '+Number(dp[2])+'일 ('+wd+')'+(dm?'':' 날짜 미선택, 오늘 기준');
  var HEAD='<div class="hd"><div class="ttl">'+ico('plane')+'편조 점검 <span class="dt">'+dateH+'</span></div>'
    +'<div class="hb"><button type="button" class="fold" aria-label="패널 접기" title="오른쪽으로 접기">'+ico('fold')+'</button><button type="button" class="x" aria-label="닫기" title="닫기 (Esc)" onclick="document.getElementById(\'_crewck\').remove()">'+ico('x')+'</button></div></div>'
    +'<button type="button" class="hdl" aria-label="패널 펼치기" title="펼치기">'+ico('open')+'</button>'
    +(spMissing?'<div class="bn">'+ym.replace("-",".")+' 세이프티 명단이 아직 없어 '+spMonthLabel+' 명단으로 판정 중입니다. rules.json 확인 필요</div>':'');
  var FOOT='<div class="ft"><span>세이프티(FO) 명단 기준 <b>'+spMonthLabel+'</b></span><span>최신본 자동 로드 (GitHub) · <b>'+VERSION+' · '+UPDATED+'</b></span><button type="button" class="fgt">이 PC에서 토큰 지우기</button></div><div class="toast" role="status"></div>';
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label','편조 점검');

  // 스타일은 한 번만 넣고, 다시 그릴 때는 내용만 바꿈
  var css=document.createElement('style'),body=document.createElement('div');
  css.textContent=STYLE;
  panel.appendChild(css);panel.appendChild(body);
  // 화면 글꼴 (없거나 막혀 있으면 PC 글꼴로 표시)
  if(window.FontFace&&!window._crewckFont){
    window._crewckFont=true;
    new FontFace('CrewckSans','url("https://raw.githubusercontent.com/vipywk-lab/Crew-checker/main/crew_font.woff2")',{weight:'45 920',display:'swap'})
      .load().then(function(f){document.fonts.add(f);},function(){});
  }

  var mode='all',onlyV=false;
  // 글자 크기는 이 브라우저에만 저장 (저장이 막혀 있으면 기본 크기로 표시)
  var ZOOMS=[0.9,1,1.12,1.25,1.4],zoom=1;
  try{var zs=parseFloat(localStorage.getItem('_crewck_zoom'));if(ZOOMS.indexOf(zs)>=0)zoom=zs;}catch(e){}
  var toastTimer=null;
  function toast(msg){
    var t=panel.querySelector('.toast');
    if(!t)return;
    t.textContent=msg;
    clearTimeout(toastTimer);
    toastTimer=setTimeout(function(){t.textContent='';},1600);
  }
  // http 화면에서는 navigator.clipboard를 쓸 수 없어 예전 방식으로 복사
  function copyOld(txt){
    var act=document.activeElement,a=document.createElement('textarea'),ok=false;
    a.value=txt;a.setAttribute('readonly','');a.style.cssText='position:fixed;top:0;left:0;opacity:0';
    document.body.appendChild(a);a.select();
    try{ok=document.execCommand('copy');}catch(e){}
    document.body.removeChild(a);
    if(act&&act.focus)act.focus({preventScroll:true});
    return ok;
  }
  function copyFl(txt){
    function done(ok){toast(ok?txt+' 복사됨':'복사하지 못했습니다. 편명을 직접 선택해 복사해주세요.');}
    if(navigator.clipboard&&window.isSecureContext)navigator.clipboard.writeText(txt).then(function(){done(true);},function(){done(copyOld(txt));});
    else done(copyOld(txt));
  }
  function goSec(k){
    if(k==='note'&&onlyV){onlyV=false;draw();}
    var el=panel.querySelector('.sec.'+k);
    if(!el)return;
    el.scrollIntoView({block:'start'});
    el.classList.remove('fl');void el.offsetWidth;el.classList.add('fl');
  }
  function draw(){
    panel.style.setProperty('--z',zoom);
    body.innerHTML=HEAD+render(result,mode)+FOOT;
    var foldBtn=panel.querySelector('.fold'),hdlBtn=panel.querySelector('.hdl');
    if(foldBtn)foldBtn.addEventListener('click',function(){panel.scrollTop=0;panel.classList.add('fd');});
    if(hdlBtn)hdlBtn.addEventListener('click',function(){panel.classList.remove('fd');});
    panel.querySelectorAll('.cktab').forEach(function(btn){
      btn.addEventListener('click',function(){
        mode=btn.getAttribute('data-m');
        var sc=panel.scrollTop;
        draw();
        panel.scrollTop=sc;
      });
    });
    var onlyBtn=panel.querySelector('.only');
    if(onlyBtn)onlyBtn.addEventListener('click',function(){onlyV=!onlyV;draw();panel.scrollTop=0;panel.querySelector('.only').focus({preventScroll:true});});
    panel.querySelectorAll('.zm').forEach(function(btn){
      btn.addEventListener('click',function(){
        var d=btn.getAttribute('data-z'),sc=panel.scrollTop;
        zoom=ZOOMS[Math.max(0,Math.min(ZOOMS.length-1,ZOOMS.indexOf(zoom)+Number(d)))];
        try{localStorage.setItem('_crewck_zoom',zoom);}catch(e){}
        draw();
        panel.scrollTop=sc;
        panel.querySelector('.zm[data-z="'+d+'"]').focus({preventScroll:true});
      });
    });
    panel.querySelectorAll('[data-go]').forEach(function(btn){btn.addEventListener('click',function(){goSec(btn.getAttribute('data-go'));});});
    panel.querySelectorAll('.fc').forEach(function(btn){btn.addEventListener('click',function(){copyFl(btn.getAttribute('data-c'));});});
    panel.querySelector('.fgt').addEventListener('click',function(){clearToken();toast('토큰을 지웠습니다. 다음 실행 때 다시 입력합니다.');});
    var xlsBtn=panel.querySelector('#_domXlsBtn');
    if(xlsBtn){
      xlsBtn.addEventListener('click',function(){
        downloadDomExcel(result.domList, date);
      });
    }
  }
  draw();
  document.body.appendChild(panel);
  // Esc 키로 닫기 (패널이 열려 있을 때만)
  function onKey(e){
    if(!document.body.contains(panel)){document.removeEventListener('keydown',onKey);return;}
    if(e.key==='Escape'){panel.remove();document.removeEventListener('keydown',onKey);}
  }
  document.addEventListener('keydown',onKey);
  }
})();
