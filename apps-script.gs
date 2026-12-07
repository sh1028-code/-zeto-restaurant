// 구글 시트 > 확장 프로그램 > Apps Script 에 이 코드를 통째로 붙여넣고 저장 후 '웹 앱'으로 배포하세요.
// 반마다 '3반' 같은 탭이 자동으로 만들어지고, 학생이 단계를 끝낼 때마다 그 반 탭의 학생 줄이 갱신돼요.
// '로그' 탭에는 단계가 끝날 때마다 한 줄씩 쌓여요.
// ① 시트에서 [확장 프로그램 > Apps Script]로 열었다면 SHEET_ID는 비워 두세요.
// ② script.google.com 에서 따로 만들었다면, 시트 주소 .../spreadsheets/d/여기부분/edit 의 '여기부분'을 아래 따옴표 안에 넣으세요.
const SHEET_ID='';
function book(){const b=SHEET_ID?SpreadsheetApp.openById(SHEET_ID):SpreadsheetApp.getActiveSpreadsheet();if(!b)throw new Error('시트와 연결되지 않았어요. SHEET_ID에 시트 주소의 ID를 넣어 주세요.');return b}
// 처음 한 번 위쪽 함수 선택칸에서 setup 을 골라 [실행]을 눌러 권한을 허용하세요.
function setup(){book();logSheet()}
const HEAD=['이름','진행','총점','정확도(%)','1일차','2일차','3일차','4일차','5일차','보스','모자','앞치마','꾸미기','배경','마지막 기록'];
function sheetFor(cls){const ss=book(),n=cls+'반';let s=ss.getSheetByName(n);if(!s){s=ss.insertSheet(n);s.appendRow(HEAD);s.setFrozenRows(1);s.getRange(1,1,1,HEAD.length).setFontWeight('bold')}return s}
function logSheet(){const ss=book();let s=ss.getSheetByName('로그');if(!s){s=ss.insertSheet('로그');s.appendRow(['시간','반','이름','단계','단계점수','총점','정확도'])}return s}
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function doGet(e){if(e&&e.parameter&&e.parameter.ping)return out({ok:1,v:2});const all=[];
 book().getSheets().forEach(s=>{const m=s.getName().match(/^(\d+)반$/);if(!m)return;
  s.getDataRange().getValues().slice(1).forEach(r=>{if(!r[0])return;all.push({cls:+m[1],name:String(r[0]),score:+r[2]||0,acc:+r[3]||0,st:[r[4],r[5],r[6],r[7],r[8],r[9]],eq:{hat:String(r[10]),out:String(r[11]),acc:String(r[12]),bg:String(r[13])}})})});
 return out(all)}
function doPost(e){const l=LockService.getScriptLock();l.waitLock(10000);try{
 const d=JSON.parse(e.postData.contents),cls=Math.round(+d.cls),name=String(d.name||'').replace(/[^가-힣a-zA-Z]/g,'').slice(0,6),day=Math.round(+d.day),score=Math.round(+d.score),ss=Math.round(+d.ss)||0,acc=Math.round(+d.acc)||0;
 if(!(cls>=1&&cls<=30)||name.length<2||!(day>=1&&day<=6)||!(score>=0&&score<=100000))return out({ok:0});
 const eq=d.eq||{},s=sheetFor(cls),v=s.getDataRange().getValues();let row=-1;for(let i=1;i<v.length;i++)if(String(v[i][0])==name){row=i+1;break}
 const old=row>0?v[row-1]:[name,'',0,0,'','','','','','','','','','',''];
 const st=[old[4],old[5],old[6],old[7],old[8],old[9]];st[day-1]=(day==6?'클리어':ss);
 let reached=0;st.forEach((x,i)=>{if(x!=='')reached=i+1});
 const rec=[name,reached>=6?'보스 클리어':reached+'단계',Math.max(+old[2]||0,score),acc||old[3],st[0],st[1],st[2],st[3],st[4],st[5],String(eq.hat||''),String(eq.out||''),String(eq.acc||''),String(eq.bg||''),new Date()];
 if(row<0)s.appendRow(rec);else s.getRange(row,1,1,rec.length).setValues([rec]);
 logSheet().appendRow([new Date(),cls,name,day==6?'보스':day,ss,score,acc]);
 return out({ok:1})}finally{l.releaseLock()}}
