import {chartTypes} from './chart-model.mjs';
import {editablePrintSettings,printSettingsPlan} from './print-settings.mjs';
import './desktop-tabs.css';

export const categories = [
  ['재무','재무','finance'],['논리','논리','logic'],['텍스트','텍스트','strings'],
  ['날짜 및 시간','날짜·시간','dateFx'],['찾기 및 참조','찾기·참조','lookup'],['수학 및 삼각','수학·삼각','math']
];
const charts={bar:'column',line:'line',pie:'pie','bar-horizontal':'horizontal',area:'area',
  scatter:'scatter',bubble:'bubble',doughnut:'ring',radar:'radar',combo:'combo'};
const list=(label,id,options)=>`<label>${label}<select data-scale="${id}" aria-label="인쇄 ${label}">${options.map(([n,t])=>`<option value="${n}">${t}</option>`).join('')}</select></label>`;
function scaleControls(){
  const pages=[[0,'자동'],...[1,2,3,4,5,6,7,8,9,10].map(n=>[n,n+'페이지'])];
  return '<div class="scale-fields">'+list('너비','fitWidth',pages)+list('높이','fitHeight',pages)+
    list('배율','scale',[['fit','맞춤'],...[10,25,50,60,70,75,80,85,90,95,100,110,120,125,150,175,200,250,300,400].map(n=>[n,n+'%'])])+'</div>';
}

export function desktopTab(tab,{group,btn,ib,icon}){
  const big=(id,label,img)=>btn(id,label,img,'large-btn');
  const stack=(...items)=>'<div class="stack">'+items.join('')+'</div>';
  const tray=(...items)=>'<div class="tool-tray">'+items.join('')+'</div>';
  const check=(id,label)=>btn(id,label,null,'small-btn tab-check');
  const split=label=>label.replace(' 및 ',' 및<br>');
  switch(tab){
    case '삽입':
      return group('표',big('pivot','피벗 테이블','pivot') +big('table-style','표','table'),'compact-commands')+
        group('일러스트레이션',big('picture','그림','picture'))+
        group('차트',big('chart-insert','모든 차트','allCharts')+tray(...Object.entries(charts).map(([type,img])=>ib('chart-'+type,chartTypes[type]+' 차트 삽입',img))))+
        group('필터',big('filter','필터','filter'))+group('링크',big('cell-link','링크','link'))+
        group('메모',big('note','새 메모','addNote'))+
        group('텍스트',big('print-headers','머리글/바닥글','header'))+
        group('기호',big('symbols','기호','symbol'))+
        group('워크시트',big('add-sheet','새 시트','newSheet')+big('duplicate-sheet','시트 복제','copy'),'compact-commands');
    case '페이지 레이아웃':
      return group('페이지 설정',big('print-margins','여백','margins')+big('orientation-menu','방향','orientation')+
        big('paper-menu','크기','size')+big('area-menu','인쇄 영역','printArea')+
        big('break-menu','나누기','breaks')+big('print-titles','인쇄 제목','titles')+big('page-setup','페이지 설정','format'))+
        group('크기 조정',scaleControls())+
        group('시트 옵션','<div class="sheet-option"><b>눈금선</b>'+check('toggle-grid','보기')+check('print-grid','인쇄')+'</div>'+
          '<div class="sheet-option"><b>머리글</b>'+check('toggle-headings','보기')+'</div>')+
        group('정렬',big('chart-pane','선택 창','selectPane')+stack(btn('bring-front','맨 앞으로 가져오기','up'),btn('send-back','맨 뒤로 보내기','down'))) +
        group('인쇄',big('print','인쇄 / PDF','print'));
    case '수식':
      return group('함수 라이브러리',big('function','함수 삽입','functionFx')+
        '<div class="paste-split">'+big('autosum','자동 합계','sum')+ib('aggregate-menu','자동 합계 함수 선택','chevron')+'</div>'+
        big('recent-menu','최근 사용','recent')+categories.map(([label,category,img])=>
          big('category:'+category,label,img).replace('>'+label+'</span>','>'+split(label)+'</span>')).join('')+big('other-menu','함수 더 보기','other'))+
        group('정의된 이름',big('name-manager','이름 관리자','names')+stack(btn('define-name','이름 정의','defineName'),btn('use-name','수식에 사용','useName'))) +
        group('수식 분석',stack(btn('precedents','참조되는 셀 추적','precedents'),btn('show-formulas','수식 표시','formulas'),btn('evaluate-formula','수식 계산','inspect')))+
        group('계산',big('recalculate','지금 계산','calculate'));
    case '데이터':
      return group('데이터 가져오기 및 변환',big('open','데이터 가져오기','importData')+stack(btn('open-text','텍스트/CSV에서','csv'),btn('table-style','범위를 표로 변환','table'),btn('save-csv','CSV 내보내기','download')))+
        group('피벗 테이블',big('pivot-refresh-all','모두 새로 고침','refresh')+big('pivot','피벗 테이블','pivot'),'compact-commands')+
        group('정렬 및 필터',stack(ib('sort-asc','오름차순 정렬','asc'),ib('sort-desc','내림차순 정렬','desc'))+big('sort-menu','정렬','sorted')+
          big('filter','필터','filter')+stack(btn('clear-filter','지우기','clearFilter'),btn('reapply-filter','다시 적용','undoFilter')))+
        group('데이터 도구',big('split-column','텍스트 나누기','split')+stack(btn('remove-duplicates','중복된 항목 제거','duplicates'),btn('validation','데이터 유효성 검사','validation')))+
        group('윤곽',big('outline-menu','숨기기 및 표시','outline'));
    case '검토':
      return group('검토',big('find','찾기 및 바꾸기','search')+big('compatibility','호환성 검사','checkFile'))+
        group('메모',big('note','새 메모','addNote')+big('remove-note','삭제','removeNote')+big('prev-note','이전','previous')+big('next-note','다음','next')+
          stack(btn('read-note','메모 보기','note'),btn('all-notes','메모 모두 표시','notes')))+
        group('보호',big('protection-info','시트 보호 상태','lock'))+
        group('통합 문서',big('rename-book','이름 바꾸기','file'));
    case '보기':
      return group('통합 문서 보기',big('normal-view','기본','table')+big('page-setup','페이지 설정','margins')+big('print','인쇄 / PDF','print'),'compact-commands')+
        group('표시',stack(check('toggle-formula-bar','수식 입력줄'),check('toggle-grid','눈금선'),check('toggle-headings','머리글')))+
        group('확대/축소',big('zoom-dialog','확대/축소','search')+big('zoom-reset','100%','zoom100')+big('zoom-selection','선택 영역 확대/축소','fit')+
          stack(ib('zoom-in','확대','plus'),ib('zoom-out','축소','minus')))+
        group('창',big('new','새 통합 문서','newSheet')+big('freeze-menu','틀 고정','freeze')+
          stack(btn('sheet-menu','시트 전환','selectPane'),btn('collapse','리본 접기','up'),btn('theme','화면 테마','moon')))+
        group('매크로',big('vba','매크로','macro'))+group('수식',check('show-formulas','수식 표시'));
    case '개발 도구':
      return group('코드',big('vba','매크로','macro')+stack(btn('macro-help','VBA 실행 안내','info'),btn('compatibility','파일 호환성','checkFile')))+
        group('매크로 사용 통합 문서',big('open','XLSM 열기','open')+big('save-xlsm','XLSM 저장','workbook')+big('save-xlsx','매크로 제외 XLSX','download'))+
        group('검사',big('name-manager','이름 관리자','names')+big('protection-info','보호 상태','lock'));
    case '도움말':
      return group('도움말',big('ribbon-help','도움말','help')+big('commands','명령 검색','idea')+big('shortcuts','키보드 단축키','keyboard')+
        big('demo','예제 통합 문서','training')+big('compatibility','파일 호환성','checkFile'))+
        group('업데이트',big('updates-check','업데이트 확인','refresh')+big('updates-manual','수동 업데이트','download')+big('updates-status','업데이트 진행 상황','info'))+
        group('Sheet Studio',big('about','앱 정보','workbook'));
    default:return '';
  }
}

export const papers={9:'A4',8:'A3',11:'A5',13:'B5',1:'Letter',5:'Legal'};
export const tabMenus={
  'break-menu':[['break-insert','페이지 나누기 삽입','breaks'],['break-remove','페이지 나누기 제거','erase'],['break-reset','모든 페이지 나누기 다시 설정','undo']],
  'orientation-menu':[['portrait','세로','file'],['landscape','가로','orientation']],
  'paper-menu':[9,8,11,13,1,5].map(id=>['paper:'+id,papers[id],'size']).concat(['-',['page-setup','기타 용지 크기…','format']]),
  'area-menu':[['set-area','인쇄 영역 설정','printArea'],['clear-area','인쇄 영역 해제','erase'],['print-range','인쇄 영역 편집…','titles']],
  'aggregate-menu':[['autosum','합계','sum'],['func-average','평균','functionFx'],['func-count','숫자 개수','functionFx'],['fx:MAX','최댓값','functionFx'],['fx:MIN','최솟값','functionFx'],'-',['function','함수 더 보기…','functionFx']],
  'other-menu':['통계','공학','정보','확률·분포','이전 버전 호환'].map(c=>['category:'+c,c,'other']).concat(['-',['function','모든 함수…','functionFx']]),
  'outline-menu':[['hide-row','행 숨기기'],['unhide-row','행 숨기기 취소'],'-',['hide-col','열 숨기기'],['unhide-col','열 숨기기 취소']]
};

export function syncPrintFields(ribbon,book,sheet){
  const settings=editablePrintSettings(book,sheet);
  for(const field of ribbon.querySelectorAll('[data-scale]')){
    const key=field.dataset.scale;
    const n=key==='scale'?(settings.mode==='fit'?'fit':Math.round(settings.scale)):(settings.mode==='fit'?settings[key]:0);
    if(![...field.options].some(o=>o.value===String(n)))field.add(new Option(n+(key==='scale'?'%':'페이지'),n));
    field.value=String(n);
    field.disabled=!!book.nativeSource||sheet.kind==='chart';
  }
  const grid=ribbon.querySelector('[data-action="print-grid"]');
  grid.classList.toggle('active',settings.gridLines);
  grid.setAttribute('aria-pressed',String(settings.gridLines));
  grid.disabled=!!book.nativeSource||sheet.kind==='chart';
  const label=(id,title)=>ribbon.querySelector('[data-action="'+id+'"]').title=title;
  label('orientation-menu','방향 · '+(settings.orientation==='landscape'?'가로':'세로'));
  label('paper-menu','크기 · '+(papers[settings.paperId]||'원본 용지'));
  label('area-menu','인쇄 영역 · '+(settings.areas||'사용 중인 영역'));
}

export function modifyPrint(book,sheet,patch){
  const settings=editablePrintSettings(book,sheet);
  if(settings.referenceWarning)throw Error('먼저 페이지 설정에서 기존 인쇄 영역과 인쇄 제목을 확인하세요.');
  const next={...settings,scale:Math.round(settings.scale),...patch};
  if(patch.gridLines==='toggle')next.gridLines=!settings.gridLines;
  if(patch.mode==='fit'&&settings.mode!=='fit'){
    next.fitWidth=patch.fitWidth??(patch.fitHeight===undefined?1:0);
    next.fitHeight=patch.fitHeight??0;
  }
  return printSettingsPlan(book,sheet,next);
}
