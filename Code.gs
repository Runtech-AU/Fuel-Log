/*
FUEL LOG 1.6.5  |  Portable installer for Google Sheets  |  Australia

INSTALL ONCE PER INDEPENDENT LOG
1. On a computer, sign in as the intended owner. Open https://sheets.new
   and name the new, empty spreadsheet. Keep sharing Restricted.
2. Open Extensions > Apps Script. In Code.gs select ALL (Ctrl+A or Cmd+A)
   and replace the entire contents, including Google's myFunction wrapper,
   with this whole file. Save. No other files or libraries are required.
3. In the function dropdown choose initialiseFuelLog and click Run.
   Review Google's permissions and authorise only if you trust the script.
   Wait for Execution completed. Reload the spreadsheet.
4. Confirm the eight tabs and choose Fuel app > Show access code.
   Each new installation generates a separate code. Only give spreadsheet
   edit access to trusted administrators.
5. In Apps Script select Deploy > New deployment > gear > Web app.
   Execute as Me. For access without Google logins choose Anyone if available
   and permitted by your organisation. Anyone with the link can see the
   sign-in screen. Anyone with the link and code can read recent records
   and export delivery prices and references. Keep both private. Click Deploy.
6. Copy THIS deployment's web app URL ending /exec. All phones using this
   log use that URL. A separate log needs another new blank spreadsheet,
   a fresh bound project and its own deployment. No records are migrated.
7. Open the link in Safari or Chrome and add it to the home screen. Open
   the icon and enter the code. Browser privacy settings may clear remembered
   codes. iPhone Passwords can store the code for AutoFill. Internet required.
8. Verify a real entry appears in the correct tab and on a second phone.
   If a save is unconfirmed, retry unchanged in the same window. After
   reopening, check the sheet before resubmitting to avoid a duplicate.

UPGRADE FROM 1.3, 1.4, 1.5.x OR 1.6.0–1.6.4
Replace Code.gs, save, then edit the existing web app deployment and choose
New version. Do not rerun setup. Refresh open phones. Reserve Fuel Log F:G
for Reading and Unit. Empty columns are labelled automatically on first fill.
If already used for other data, move that data first.
Tank dips automatically restore missing C:G formulas on the destination row.
For an earlier failed dip, check recent dips before submitting again.

UPGRADE FROM 1.2 ONLY
Replace Code.gs with this file and run upgradeFuelLog once in the bound editor.
Leave existing records intact. Machines column B and Fuel Log column E must
be empty for the upgrade. Choose existing machine types in Machines B.
Classify earlier fills separately in Fuel Log E after reviewing past use.
Update the existing deployment using Manage deployments > Edit > New version.
New installations run initialiseFuelLog only.

OPTIONAL FEEDBACK
See INSTALL.md before deploying. The owner must authorise external requests.
Set FUEL_FEEDBACK_TOKEN in Script Properties only for installations authorised
to send feedback to the private Runtech-AU/Fuel-Log repository.
Never paste a token into source code or a spreadsheet.

RELEASE CHECKLIST
For every revision update FUEL_VERSION, this heading, the affected topics
in helpMarkup_ and the releaseNotes_ entry for that version. Run
checkFuelHelp before deployment. Open Help and verify changed workflows.
OPERATION
- Help opens the embedded guide without leaving the current entry.
- Recent fills shows the saved type per fill. O = Off Road, R = Road,
  T = Truck and a dash means unclassified.
- Choose fuel type once when creating a machine. Older machines with no
  type prompt once. A fill uses the stored type and keeps it permanently.
  Off Road defaults to hours. Road and Truck default to km. Operators can
  change the unit for one fill. Reports > Export PDF prepares
  the BAS quarter containing the selected date, with bulk fills first. Tap Download PDF to save.
  Change future assignments on Machines. Use Fuel Reports to select a
  financial year starting in July and optionally filter to a machine.
  BAS quarters start in July, October, January and April. Phone reports show
  full Monday-Sunday weeks. Sheet weeks are clipped to the selected FY.
  These are usage totals only. No tax credit calculation is performed.
- One bulk tank per installation. Dates use Adelaide time. The financial
  year starts on 1 July. Use AUD per litre with a consistent GST basis.
- Add machines in the app or below the Machines header. Log deliveries
  and closing tank dips in the app or the blue spreadsheet input cells.
  Enter one measured closing dip after all movements on that date.
  A delivery alone does not establish the tank level. The dashboard and
  mobile estimate use the latest dip plus later deliveries less later use.
  The since-delivery figure counts the entire delivery day.
- Use the Dashboard, Summary and Machine Consumption tabs for reporting.
  Correct errors in the underlying data tabs. Preserve tab names, formulas,
  column order and hidden entry IDs. Replace access code signs out devices
  on their next data request. Reissue the new code to trusted operators.
- This installer is for fresh workbooks. It stops on an existing installation.
  Never rerun setup for an app update. For a compatible code update, edit
  the existing deployment and select New version to keep its /exec URL.
*/
function initialiseFuelLog(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  if(!book)throw Error('Run from the Apps Script editor of a blank spreadsheet.');
  const lock=LockService.getScriptLock();
  lock.waitLock(15000);
  try{
    setup_(book);
    SpreadsheetApp.flush();
    console.log('Fuel Log installed. Reload the spreadsheet and use the Fuel app menu.');
  }finally{lock.releaseLock()}
}
function setup_(book){
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('book'))throw Error('Already set up. Reload the spreadsheet.');
  if(book.getNumSheets()!=1 || book.getSheets()[0].getLastRow())throw Error('Start with a new blank spreadsheet.');
  book.setSpreadsheetLocale('en_AU');
  book.setSpreadsheetTimeZone('Australia/Adelaide');
  const log=book.getSheets()[0].setName('Fuel Log'), machines=book.insertSheet('Machines'), summary=book.insertSheet('Summary');
  log.appendRow(['Date','Machine','Litres','Entry ID']);
  machines.appendRow(['Machine']);
  log.getRange('A2:A').setNumberFormat('dd/mm/yyyy');
  log.getRange('B2:B').setNumberFormat('@');
  log.getRange('C2:C').setNumberFormat('#,##0.00#');
  machines.getRange('A2:A').setNumberFormat('@');
  log.hideColumns(4);
  summary.getRange('A1').setFormula(`=IF(COUNT('Fuel Log'!C2:C)=0,{"Month","Machine","Litres"},QUERY({ARRAYFORMULA(IF('Fuel Log'!A2:A="","",TEXT('Fuel Log'!A2:A,"yyyy-mm"))),'Fuel Log'!B2:C},"select Col1,Col2,sum(Col3) where Col1 is not null and Col2 is not null group by Col1,Col2 order by Col1 desc,Col2 label Col1 'Month',Col2 'Machine',sum(Col3) 'Litres'",0))`);
  summary.getRange('C2:C').setNumberFormat('#,##0.00#');
  for(const s of [log,machines,summary]){
    s.setFrozenRows(1);s.setRowHeight(1,36);
    s.setColumnWidths(1,3,145);s.setColumnWidth(s===machines?1:2,260);
    s.getRange(1,1,1,s===machines?1:3).setBackground('#00654e').setFontColor('white').setFontWeight('bold');
  }
  buildFuelReports_(book);
  installPeriods_(book);
  ensureMeter_(log);
  p.setProperties({book:book.getId(),code:newCode_()});
}
function newCode_(){return Utilities.getUuid().replace(/-/g,'').slice(0,16)}
function onOpen(){SpreadsheetApp.getUi().createMenu('Fuel app').addItem('Show access code','showCode_').addItem('Replace access code','rotate_').addToUi()}
function showCode_(){SpreadsheetApp.getUi().alert(PropertiesService.getScriptProperties().getProperty('code')||'Run initialiseFuelLog first')}
function rotate_(){
  const ui=SpreadsheetApp.getUi();
  if(ui.alert('Replace the code for all phones?',ui.ButtonSet.YES_NO)===ui.Button.YES){
    PropertiesService.getScriptProperties().setProperty('code',newCode_());showCode_();
  }
}
function doGet(){return HtmlService.createHtmlOutput(page_()).setTitle('Fuel Log').addMetaTag('viewport','width=device-width, initial-scale=1')}
function remainingFuel_(book){
  try {
    const value=book.getSheetByName('Dashboard').getRange('B14').getValue();
    return Number.isFinite(value)?value:null;
  }catch(e){return null}
}
function ensureMeter_(log){
 if(log.getMaxColumns()<7)log.insertColumnsAfter(log.getMaxColumns(),7-log.getMaxColumns());
 const header=log.getRange('F1:G1'),[a,b]=header.getValues()[0];
 if(a==='Reading'&&b==='Unit')return true;
 if(!log.getRange('F:G').isBlank())return false;
 header.setValues([['Reading','Unit']]).setBackground('#00654e').setFontColor('white').setFontWeight('bold');
 log.getRange('F2:F').setNumberFormat('#,##0.00#');
 return true
}
// Called only after fuelRequest has checked the shared access code.
// Keep the destination fixed. Never return GitHub responses, headers or tokens.
function submitFeedback_(data){
  const bad={error:'Choose a category and enter a short title and details.'};
  if(!data||!['bug','feature'].includes(data.kind)||typeof data.title!=='string'||typeof data.details!=='string'||
     data.title.length>100||data.details.length>2500||typeof data.id!=='string'||!/^[a-f0-9-]{36}$/.test(data.id))return bad;
  const title=data.title.trim().replace(/\s+/g,' '),details=data.details.trim();
  if(!title||!details)return bad;
  const props=PropertiesService.getScriptProperties();
  const token=(props.getProperty('FUEL_FEEDBACK_TOKEN')||'').trim();
  if(!token)return {error:'Feedback is not connected. Contact the log owner.'};
  const text=title+'\n'+details,code=props.getProperty('code');
  if(!code||text.toLowerCase().includes(code.toLowerCase())||text.includes(token)||/github_pat_|gh[pousr]_|script\.google\.com\/macros\//i.test(text))
    return {error:'Remove access codes, private links or credentials before sending.'};
  const lock=LockService.getScriptLock(),key='fuelFeedbackLog',now=Date.now();
  const unknown={error:'Delivery unconfirmed. Ask the owner to check GitHub before sending again.'};
  const recent=()=>JSON.parse(props.getProperty(key)||'[]').filter(x=>now-x.at<86400000);
  if(!lock.tryLock(3000))return {error:'Busy. Try again shortly.'};
  try{
    const list=recent(),previous=list.find(x=>x.id===data.id);
    if(previous)return previous.number?{number:previous.number}:unknown;
    if(list.filter(x=>now-x.at<3600000).length>=10)return {error:'Feedback limit reached for this log. Try again in an hour.'};
    props.setProperty(key,JSON.stringify([...list.slice(-79),{id:data.id,at:now}]));
  }finally{lock.releaseLock()}
  const category=data.kind==='bug'?'Bug':'Feature request';
  // Indent operator text as plain code so markdown cannot embed images or issue commands.
  const safeTitle=title.replace(/@/g,'＠');
  const payload={title:'['+category+'] '+safeTitle,body:'Fuel Log v'+FUEL_VERSION+' · '+category+'\n\n    '+details.replace(/\r\n?|\n/g,'\n    ')};
  let number=0,rejected=false;
  try{
    const result=UrlFetchApp.fetch('https://api.github.com/repos/Runtech-AU/Fuel-Log/issues',{
      method:'post',contentType:'application/json',headers:{Authorization:'Bearer '+token,Accept:'application/vnd.github+json'},
      payload:JSON.stringify(payload),muteHttpExceptions:true,followRedirects:false
    });
    const status=result.getResponseCode();
    if(status===201){
      const n=JSON.parse(result.getContentText()).number;
      if(Number.isSafeInteger(n)&&n>0)number=n;
    }else rejected=[400,401,403,404,410,422,429].includes(status);
  }catch(e){return unknown}
  if(lock.tryLock(3000)){
    try{
      const list=recent(),item=list.find(x=>x.id===data.id);
      if(item&&number)item.number=number;
      props.setProperty(key,JSON.stringify(rejected?list.filter(x=>x.id!==data.id):list));
    }finally{lock.releaseLock()}
  }
  if(number)return {number};
  return rejected?{error:'GitHub declined this report. Contact the log owner and retry once resolved.'}:unknown;
}

function fuelRequest(code,action,data){
  const p=PropertiesService.getScriptProperties().getProperties();
  if(!p.code||code!==p.code)return {error:'Invalid access code.',denied:true};
  if(action==='feedback')return submitFeedback_(data);
  if(action==='pdf'){
    const report=fuelRequest(code,'usage',{date:data.date,period:'quarter'});
    if(report.error)return report;
    const pdf=Utilities.newBlob(reportHtml_(report),'text/html','report.html').getAs('application/pdf');
    return {pdf:Utilities.base64Encode(pdf.getBytes()),filename:'Fuel-Log-BAS-'+report.start+'.pdf'};
  }
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))return {error:'Busy. Please retry.'};
  try{
    const book=SpreadsheetApp.openById(p.book), log=book.getSheetByName('Fuel Log'), list=book.getSheetByName('Machines');
    if(['delivery','dip','readDelivery','readDip'].includes(action))return stockAction_(book,action,data);
    if(action==='usage')return {...usagePeriod_(log,data),remaining:remainingFuel_(book)};
    const allowed=['Road','Off Road','Truck'];
    const entries=list.getRange(2,1,Math.max(1,list.getLastRow()-1),2).getDisplayValues();
    let names=entries.map(r=>r[0].trim()).filter(Boolean);
    const types=entries.filter(r=>r[0].trim()).map(r=>[r[0].trim(),allowed.includes(r[1])?r[1]:'']);
    const name=String(data.name||'').trim().replace(/\s+/g,' ');
    const match=names.find(n=>n.toLowerCase()===name.toLowerCase());
    let chosen='';
    if(action==='add'||action==='save'){
      if(!name||name.length>80||/^[=+@-]/.test(name))return {error:'Use a machine name starting with a letter or number.'};
      const idx=entries.findIndex(r=>r[0].trim()===match);
      const current=idx>=0?entries[idx][1]:'';
      const category=action==='save'&&current?current:data.category;
      if(current&&!allowed.includes(current))return {error:'Correct the fuel type in Machines first.'};
      if(!allowed.includes(category))return {error:'Select Road, Off Road or Truck. Reload if this is an older app.'};
      if(action==='add'&&current&&current!==category)return {error:'Machine already exists. Select the existing machine or use a different name.'};
      if(action==='add'){
        chosen=match||name;
        if(!match){list.appendRow([name,category]);names.push(name);types.push([name,category])}
        else if(!current){list.getRange(idx+2,2).setValue(category);types.find(r=>r[0]===match)[1]=category}
      }else{
        const {date,litres,id}=data;
        if(!match)return {error:'Refresh and choose a listed machine.'};
        if(!/^\d{4}-\d\d-\d\d$/.test(date)||!isFinite(Date.parse(date))||new Date(date).toISOString().slice(0,10)!==date||
           !Number.isFinite(litres)||litres<=0||!/^[-a-f0-9]{36}$/.test(id))return {error:'Check the date and litres.'};
        const reading=data.reading==null?'':data.reading,unit=reading===''?'':data.unit;
        if(reading!==''&&(!Number.isFinite(reading)||reading<0||!['km','h'].includes(unit)))return {error:'Check the odometer or hours reading.'};
        if(!log.getRange('D:D').createTextFinder(id).matchEntireCell(true).findNext()){
          if(!ensureMeter_(log))return {error:'Fuel Log columns F:G are in use. Move that data before saving.'};
          if(!current){list.getRange(idx+2,2).setValue(category);types.find(r=>r[0]===match)[1]=category}
          log.appendRow([Utilities.parseDate(date,'Australia/Adelaide','yyyy-MM-dd'),match,litres,id,category,reading,unit]);
        }
      }
      SpreadsheetApp.flush();
    }
    const count=Math.min(50,log.getLastRow()-1);
    const meter=log.getMaxColumns()>=7&&log.getRange('F1:G1').getValues()[0].join('|')==='Reading|Unit';
    const fills=count>0?log.getRange(log.getLastRow()-count+1,1,count,meter?7:5).getDisplayValues().reverse()
      .map(([date,machine,litres,,type,reading,unit])=>[date,machine,type==='Off Road'?'O':type==='Road'?'R':type==='Truck'?'T':'–',litres,reading?reading+' '+unit:'']):[];
    return {types,names:names.sort(),chosen,fills,remaining:remainingFuel_(book)};
  }finally{lock.releaseLock()}
}
// Keep the installer and the mobile save path on the same formulas.
function dipFormulas_(i){
    const movement=(qty,date)=>'SUMIFS('+qty+','+date+',">"&C'+i+','+date+',"<"&(A'+i+'+1))';
    const a='A'+i,c='C'+i;
    const prev='MAXIFS(A$5:A,A$5:A,"<"&'+a+',B$5:B,"<>")';
    const calc=x=>'=IF('+c+'="","",'+x+')';
    return ['=IF(OR('+a+'="",B'+i+'=""),"",IF('+prev+'>0,'+prev+',""))',calc(movement("'Bulk Deliveries'!B5:B","'Bulk Deliveries'!A5:A")),calc(movement("'Fuel Log'!C2:C","'Fuel Log'!A2:A")),calc('INDEX(B$5:B,MATCH('+c+',A$5:A,0))+D'+i+'-E'+i),calc('B'+i+'-F'+i)];
}
function prepareDipRow_(tab,row){
  const block=tab.getRange(row,3,1,5),existing=block.getFormulas()[0];
  if(existing.every(Boolean))return '';
  const headers=tab.getRange(4,1,1,8).getValues()[0];
  if(headers.join('|')!=='Closing date|Measured (L)|Previous dip|Delivered (L)|Used (L)|Expected (L)|Variance (L)|Notes')
    return 'Check the Tank Reconciliation headings in A4:H4. Dip not saved.';
  const formulas=dipFormulas_(row);
  const missing=[];
  for(let j=0;j<5;j++){
    if(existing[j])continue;
    const cell=tab.getRange(row,3+j);
    if(!cell.isBlank())return 'Check Tank Reconciliation '+String.fromCharCode(67+j)+row+'. Dip not saved.';
    missing.push([cell,formulas[j]]);
  }
  if(missing.length===5)block.setFormulas([formulas]);
  else for(const [cell,formula] of missing)cell.setFormula(formula);
  SpreadsheetApp.flush();
  if(!block.getFormulas()[0].every(Boolean)||block.getDisplayValues()[0].some(v=>v.startsWith('#')))
    return 'Check Tank Reconciliation C'+row+':G'+row+'. Dip not saved.';
  return '';
}
function stockAction_(book,action,data){
  const dip=action==='dip'||action==='readDip', tab=book.getSheetByName(dip?'Tank Reconciliation':'Bulk Deliveries');
  const zone='Australia/Adelaide', iso=d=>Utilities.formatDate(d,zone,'yyyy-MM-dd');
  if(!tab)return {error:'Report tab missing. Check the spreadsheet.'};
  const idCol=dip?9:6, height=tab.getMaxRows()-4;
  const rows=tab.getRange(5,1,height,idCol).getValues();
  const key=action==='dip'||action==='delivery';
  if(key){
    const {date,litres,id,price,detail}=data;
    if(typeof date!=='string'||!/^\d{4}-\d\d-\d\d$/.test(date)||date<'1900-01-01'||date>iso(new Date())||!isFinite(Date.parse(date))||new Date(date).toISOString().slice(0,10)!==date)return {error:'Choose a valid date up to today.'};
    if(!Number.isFinite(litres)||litres<0||(!dip&&litres===0)||typeof id!=='string'||!/^[-a-f0-9]{36}$/.test(id))return {error:'Check the litres and retry.'};
    if(!dip&&price!==null&&(!Number.isFinite(price)||price<0))return {error:'Check price per litre.'};
    if(typeof detail!=='string'||detail.length>180||detail.trim().startsWith('='))return {error:'Use plain text without a leading equals sign.'};
    const token='fuel:'+id;
    const found=rows.findIndex(r=>r[idCol-1]===token);
    if(found<0||rows[found][0]===''){
      if(dip&&rows.some(r=>r[0] instanceof Date&&iso(r[0])===date))return {error:'A closing dip already exists for this date. Correct it in Tank Reconciliation if needed.'};
      const idx=found>=0?found:rows.findIndex(r=>r.every(v=>v===''));
      if(idx<0)return {error:'No spare rows. Extend the report sheet first.'};
      const row=idx+5;
      const h=tab.getRange(4,idCol);
      if(h.isBlank()){
        if(!tab.getRange(5,idCol,height,1).isBlank())return {error:'The reference column is in use. Check the sheet.'};
        h.setValue('Mobile entry ID');tab.hideColumns(idCol);
      }else if(h.getValue()!=='Mobile entry ID')return {error:'Check the reference column in Sheets.'};
      if(dip){
        try{
          const error=prepareDipRow_(tab,row);
          if(error)return {error};
        }catch(e){
          console.error(String(e));
          return {error:'Unable to restore Tank Reconciliation C'+row+':G'+row+'. Check sheet permissions and formulas. Dip not saved.'};
        }
      }
      const d=Utilities.parseDate(date,zone,'yyyy-MM-dd');
      const text=detail.trim();
      tab.getRange(row,idCol-1,1,2).setValues([[text?"'"+text:'',token]]);
      const vals=dip?[d,litres]:[d,litres,price===null?'':price];
      tab.getRange(row,1,1,vals.length).setValues([vals]);
      SpreadsheetApp.flush();
      rows[idx]=tab.getRange(row,1,1,idCol).getValues()[0];
    }
  }
  const history=rows.filter(r=>r[0] instanceof Date&&typeof r[1]==='number').reverse().sort((a,b)=>b[0]-a[0]).slice(0,20).map(r=>[Utilities.formatDate(r[0],zone,'dd/MM/yyyy'),r[1],dip?String(r[7]||''):(typeof r[2]==='number'?'$'+(r[1]*r[2]).toFixed(2):'Unpriced')]);
  return {history,remaining:remainingFuel_(book)};
}
const FUEL_VERSION = '1.6.5';
function releaseNotes_(){
 return {
  '1.6.5':'Use Help → Send feedback to report a bug or request a feature without a GitHub account.',
  '1.6.4':'Help is now built in. Use the topic index and close the guide to continue an unfinished entry.',
  '1.6.3':'Tank dips can restore missing formulas in empty reconciliation cells.'
 }[FUEL_VERSION];
}
function checkFuelHelp(){
 const guide=helpMarkup_();
 if(!releaseNotes_() || !releaseNotes_().trim())throw Error('Add release notes and review Help for '+FUEL_VERSION);
 for(let i=1;i<=7;i++){
  if(!guide.includes('id="p'+i+'"')||!guide.includes('href="#p'+i+'"'))throw Error('Missing Help topic '+i);
 }
 if(!guide.includes('Send to GitHub')||!guide.includes('Send feedback'))throw Error('Missing feedback instructions');
 if(!guide.includes(releaseNotes_())||!guide.includes('What’s new in '+FUEL_VERSION))throw Error('Help version mismatch');
 console.log('Help checked for '+FUEL_VERSION);
}
function helpMarkup_(){
 const release=releaseNotes_() || 'The guide has not yet been reviewed for this revision.';
 return `<style>
*{box-sizing:border-box}:host{margin:0;background:#edf4f1;color:#193731;font:16px/1.45 Arial,sans-serif}section{max-width:850px;margin:18px auto;padding:4%;background:white;border-top:5px solid #00654e}header,footer{display:flex;justify-content:space-between;font-weight:bold;font-size:.8em;letter-spacing:.08em;color:#00654e}footer{margin-top:24px;border-top:1px solid #aacbc0;padding-top:10px}h1{font-size:2em;line-height:1.1;margin:.65em 0 .22em;color:#073e33}h2{font-size:1.28em;margin:1em 0 .4em;color:#00654e}p,ol{margin:.55em 0}ol{padding-left:1.6em}li{padding-left:.35em;margin:.42em 0}li::marker{font-weight:bold;color:#00654e}aside{background:#fff4d9;border-left:4px solid #d59c28;padding:.8em 1em;margin:1em 0;color:#453820}table{border-collapse:collapse;width:100%;font-size:.96em}td,th{text-align:left;vertical-align:top;padding:.57em .7em;border-bottom:1px solid #cfdfda}th{background:#00654e;color:white}td:first-child{font-weight:bold;width:25%}tr:nth-child(odd){background:#eef6f2}a{color:#00654e}nav{display:grid;grid-template-columns:1fr 1fr;gap:.5em}nav a{padding:.65em;background:#edf6f1;font-weight:bold}small{font-size:.98em;color:#47635d}
@media screen and (max-width:680px){:host{font-size:15px}section{margin:0 auto 16px;padding:20px 14px}nav{grid-template-columns:1fr}table,tbody,tr,td{display:block}tr:first-child{display:none}td:first-child{width:100%;background:#e2f0eb}td:before{content:attr(data-label) " · ";font-weight:bold;color:#00654e}td:first-child:before{content:''}h1{font-size:1.8em}}
</style>
<section id="p1"><header><span>FUEL LOG &nbsp; / &nbsp; ${FUEL_VERSION}</span><span>HELP &amp; HOW-TO</span></header><main><h1>Quick start</h1><small>One shared tank per log • Internet required • Adelaide dates</small><aside><b>What’s new in ${FUEL_VERSION}</b><br>${release}</aside>
<h2>Open the shared log</h2><ol>
<li>Open the farm’s web link ending in <b>/exec</b> in Safari or Chrome. Use the same link on every phone that records fuel for this tank. Add it to your home screen for quick access.</li>
<li>Enter the <b>Access code</b> and tap <b>Open log</b>. Tick <b>Remember on this device</b> only on a trusted phone. On a shared device, tap <b>Sign out</b> when finished.</li></ol>
<h2>Choose the right action</h2><table>
<tr><th data-label="What happened?">What happened?</th><th data-label="Open this screen">Open this screen</th><th data-label="What to enter">What to enter</th></tr>
<tr><td data-label="What happened?">You filled a tractor, truck or vehicle from the tank.</td><td data-label="Open this screen">Machine fill</td><td data-label="What to enter">Litres taken out. Choose the machine and tap <b>Log fuel</b>.</td></tr>
<tr><td data-label="What happened?">A supplier filled the bulk tank.</td><td data-label="Open this screen">Bulk delivery</td><td data-label="What to enter">Litres received. Add the price and reference if available.</td></tr>
<tr><td data-label="What happened?">You measured the tank at the end of the day.</td><td data-label="Open this screen">Tank dip</td><td data-label="What to enter">Actual litres left after all movements. Save once per date.</td></tr>
<tr><td data-label="What happened?">You need totals or a quarterly PDF.</td><td data-label="Open this screen">Reports</td><td data-label="What to enter">Choose a period and a date within it.</td></tr></table><aside><b>Check before leaving the pump.</b> Wait for the saved message. Check the machine, date and litres in the recent list. If the save is uncertain, see page 5 before entering it again.</aside>
<p>Tap <b>Help</b> from any screen. Choose a topic below or scroll. Tap <b>Close</b> to return to your entry.</p>
<h2>Find a task</h2><nav><a href="#p2">02 &nbsp; Machine fills</a><a href="#p3">03 &nbsp; Bulk deliveries and tank dips</a><a href="#p4">04 &nbsp; Reports and PDF export</a><a href="#p5">05 &nbsp; Sync and troubleshooting</a><a href="#p6">06 &nbsp; Spreadsheet reference</a><a href="#p7">07 &nbsp; Setup and access</a></nav></main><footer><a href="#p1">QUICK START &amp; INDEX</a><span>01 / 07</span></footer></section>
<section id="p2"><header><span>FUEL LOG &nbsp; / &nbsp; ${FUEL_VERSION}</span><span>HELP &amp; HOW-TO</span></header><main><h1>Machine fills</h1><small>Record fuel taken from the bulk tank and identify the machine that used it.</small>
<h2>Add a machine once</h2><ol>
<li>Open <b>Machine fill → Machine → + Add machine</b>. An empty log opens in add mode automatically.</li>
<li>Enter a clear <b>New machine name</b>, such as Tractor 2. Start with a letter or number and use up to 80 characters. Check the list first to avoid two names for one machine.</li>
<li>Choose <b>Fuel type</b> and tap <b>Add machine</b>. The app selects the machine. Continue below to record the litres.</li></ol>
<h2>Log a fill</h2><ol>
<li>Check <b>Date</b> and select the machine. For an older machine with no type, choose one when prompted. The app saves that choice for future fills.</li>
<li>Optionally enter the current <b>Odometer / hours</b> reading. Check <b>Unit</b>. You can switch between <b>km</b> and <b>Hours</b> for this fill. Leave the reading blank if unknown.</li>
<li>Enter <b>Fuel quantity (L)</b> greater than zero, with up to three decimal places. Tap <b>Log fuel</b> and wait for the saved message.</li>
<li>Check <b>Recent fills</b>. The last 50 log rows appear in reverse entry order. A backdated fill can appear at the top. The reading appears under the machine when supplied.</li></ol>
<h2>Read the Type column</h2><table>
<tr><th data-label="Type">Type</th><th data-label="Fuel type">Fuel type</th><th data-label="Default meter unit">Default meter unit</th></tr>
<tr><td data-label="Type">O</td><td data-label="Fuel type">Off Road</td><td data-label="Default meter unit">Hours</td></tr>
<tr><td data-label="Type">R</td><td data-label="Fuel type">Road</td><td data-label="Default meter unit">km</td></tr>
<tr><td data-label="Type">T</td><td data-label="Fuel type">Truck</td><td data-label="Default meter unit">km</td></tr>
<tr><td data-label="Type">–</td><td data-label="Fuel type">Unclassified</td><td data-label="Default meter unit">Review the original entry in Fuel Log column E.</td></tr></table><aside><b>Example</b> · A tractor shows 3,482.6 hours and takes 125 L. Enter <b>3482.6</b> in the reading field, select <b>Hours</b> and enter <b>125</b> in Fuel quantity. Only the 125 L counts towards usage.</aside>
<p>Fuel type is the reporting category. Changing a machine’s type in Sheets affects future fills. Existing fills keep the type saved at the time.</p></main><footer><a href="#p1">QUICK START &amp; INDEX</a><span>02 / 07</span></footer></section>
<section id="p3"><header><span>FUEL LOG &nbsp; / &nbsp; ${FUEL_VERSION}</span><span>HELP &amp; HOW-TO</span></header><main><h1>Bulk deliveries and tank dips</h1><small>A delivery records fuel coming in. A closing dip measures what is left.</small>
<h2>Record a delivery</h2><ol>
<li>Open <b>Bulk delivery</b>. Check <b>Delivery date</b> and enter <b>Delivered (L)</b> from the docket. Use today or a past date and a quantity above zero.</li>
<li>If known, enter <b>Price per litre</b> in AUD, up to four decimal places. Use the same GST basis as other deliveries. Check the cost preview. For example, 2,000 L at $1.8500/L costs $3,700.</li>
<li>Add <b>Supplier / reference</b> if available and tap <b>Save delivery</b>. Check <b>Recent deliveries</b> for the date, litres and cost. A blank price shows as <b>Unpriced</b>. Add it later in Sheets.</li></ol>
<h2>Take a closing dip</h2><ol>
<li>Wait until all fills and deliveries for the day are complete. Open <b>Tank dip</b> and select the <b>Closing date</b>. Only one closing reading is allowed per date, up to today.</li>
<li>Enter <b>Measured tank level (L)</b>. Use the actual litres remaining, including zero for an empty tank. Add optional <b>Notes</b>, then tap <b>Save tank dip</b>.</li>
<li>Confirm the reading in <b>Recent dips</b>. Both stock lists show up to 20 entries by date. Notes and supplier references accept up to 180 characters and cannot begin with an equals sign.</li></ol>
<h2>Understand the tank balance</h2>
<p>The first closing dip sets the baseline. <b>Est. Remaining fuel</b> uses the latest closing dip plus later deliveries minus later machine fills through today. The dip already includes everything on its date. A delivery alone cannot establish a balance.</p><table>
<tr><th data-label="Example movement">Example movement</th><th data-label="Tank position">Tank position</th></tr>
<tr><td data-label="Example movement">Monday closing dip</td><td data-label="Tank position">10,000 L measured</td></tr>
<tr><td data-label="Example movement">Tuesday delivery of 2,000 L less 750 L used</td><td data-label="Tank position">11,250 L expected</td></tr>
<tr><td data-label="Example movement">Tuesday closing dip of 11,100 L</td><td data-label="Tank position">−150 L variance</td></tr></table><aside><b>The next estimate starts at 11,100 L.</b> Variance equals measured minus expected. A negative result means less fuel than expected. Check dates, dockets, missing fills and the measurement before drawing conclusions.</aside></main><footer><a href="#p1">QUICK START &amp; INDEX</a><span>03 / 07</span></footer></section>
<section id="p4"><header><span>FUEL LOG &nbsp; / &nbsp; ${FUEL_VERSION}</span><span>HELP &amp; HOW-TO</span></header><main><h1>Reports and PDF export</h1><small>Use the phone for period totals and Google Sheets for a single-machine filter.</small>
<h2>Review usage on screen</h2><ol>
<li>Open <b>Reports</b>. Under <b>Period</b>, choose <b>Weekly</b> (Monday to Sunday), <b>Monthly</b> (calendar month) or <b>BAS quarter</b>.</li>
<li>Set <b>Any date in the period</b>. Check the displayed start and end dates. Tap <b>Refresh report</b> to pick up recent changes.</li>
<li>Review <b>Bulk deliveries</b> for dates, references and litres received. <b>Usage by type</b> totals Road, Off Road, Truck and Unclassified. <b>By machine</b> groups litres by machine and saved type. One machine can appear under more than one type.</li></ol><aside><b>Delivered and used are separate totals.</b> Fuel received can remain in the tank for a later period. The remaining fuel figure is the current estimate, even when reviewing an earlier period.</aside>
<h2>Save a BAS quarter PDF</h2><ol>
<li>Select <b>BAS quarter</b> so the screen matches the export. Pick a date in the required quarter and check the quarter shown below the export button.</li>
<li>Tap <b>Export BAS quarter PDF</b>. Wait for <b>PDF ready</b>, then tap <b>Download PDF</b>. If a preview opens, use the device’s save or share menu to save a copy.</li>
<li>Check the dates and all three sections in order. <b>Bulk fills</b> includes supplier references, litres, AUD/L and cost. <b>Quarterly summary</b> lists litres by type and total used. <b>Machine breakdown</b> shows litres by machine and type.</li></ol><table>
<tr><th data-label="BAS quarter">BAS quarter</th><th data-label="Months">Months</th><th data-label="Example for 2026–27">Example for 2026–27</th></tr>
<tr><td data-label="BAS quarter">Q1</td><td data-label="Months">July – September</td><td data-label="Example for 2026–27">1 Jul – 30 Sep 2026</td></tr>
<tr><td data-label="BAS quarter">Q2</td><td data-label="Months">October – December</td><td data-label="Example for 2026–27">1 Oct – 31 Dec 2026</td></tr>
<tr><td data-label="BAS quarter">Q3</td><td data-label="Months">January – March</td><td data-label="Example for 2026–27">1 Jan – 31 Mar 2027</td></tr>
<tr><td data-label="BAS quarter">Q4</td><td data-label="Months">April – June</td><td data-label="Example for 2026–27">1 Apr – 30 Jun 2027</td></tr></table><aside><b>Every PDF covers all machines for one quarter</b>, even from Weekly or Monthly. Missing delivery prices make the cost total <b>Incomplete</b>. Review unclassified fills and missing prices, then export again. Fuel Log does not calculate tax credits.</aside></main><footer><a href="#p1">QUICK START &amp; INDEX</a><span>04 / 07</span></footer></section>
<section id="p5"><header><span>FUEL LOG &nbsp; / &nbsp; ${FUEL_VERSION}</span><span>HELP &amp; HOW-TO</span></header><main><h1>Sync and troubleshooting</h1><small>Check whether a record already exists before trying another save.</small>
<h2>If a save is unconfirmed</h2><ol>
<li>Keep the same window open. Restore the internet connection. If the app says <b>Save unconfirmed</b>, retry without changing any fields in that window. The app reuses the entry ID to guard against a duplicate.</li>
<li>If you closed or reloaded the page, check the recent list and ask an administrator to verify the original sheet before resubmitting. Check the date, machine or reference and litres.</li>
<li>If the record exists, leave it in place. If it is wrong, correct the original row using page 6. Only submit a fresh entry if the original is missing.</li></ol>
<h2>Check the connection</h2>
<p>The active screen checks for updates every minute while visible and when you return to it. Tap <b>Refresh</b> beside a recent list or <b>Refresh report</b> in Reports. Check the update time on the recent list. If another phone differs, confirm both use the same link.</p><table>
<tr><th data-label="What you see">What you see</th><th data-label="What to do">What to do</th></tr>
<tr><td data-label="What you see">Invalid access code</td><td data-label="What to do">Check the link and ask for the current code. A replacement code signs phones out on their next request. Browser privacy settings may clear a remembered code.</td></tr>
<tr><td data-label="What you see">Busy or Sync failed</td><td data-label="What to do">Wait briefly, check reception and refresh. For an uncertain save, follow the steps above.</td></tr>
<tr><td data-label="What you see">Machine already exists</td><td data-label="What to do">Choose it from the list. Ask the administrator to correct its type in Machines if necessary.</td></tr>
<tr><td data-label="What you see">No remaining fuel figure</td><td data-label="What to do">Check for a valid closing dip and a numeric Dashboard B14 result. Refresh the phone.</td></tr>
<tr><td data-label="What you see">Closing dip already exists</td><td data-label="What to do">Check Recent dips. Correct the existing row in Tank Reconciliation if needed.</td></tr>
<tr><td data-label="What you see">Dip not saved or a C:G error</td><td data-label="What to do">Check Recent dips first. Versions 1.6.3 and later restore missing formulas in blank cells on the target row. An administrator should check the indicated cells, headings A4:H4 and permissions before retrying.</td></tr>
<tr><td data-label="What you see">PDF unavailable</td><td data-label="What to do">Check the date and connection. Refresh the report and export again. Wait for the download link.</td></tr></table>
<h2>Send feedback</h2><p>Sign in to Fuel Log and tap <b>Help → Send feedback</b>. Choose <b>Bug report</b> or <b>Feature request</b>. Enter a title and describe the steps and expected result, or explain the change you need. Leave out credentials and private records.</p>
<p>Tap <b>Send to GitHub</b> once. The private Fuel Log repository receives your text and app version. Keep the issue number. If delivery is uncertain, ask the owner to check before resubmitting. If feedback is disconnected, contact the owner.</p></main><footer><a href="#p1">QUICK START &amp; INDEX</a><span>05 / 07</span></footer></section>
<section id="p6"><header><span>FUEL LOG &nbsp; / &nbsp; ${FUEL_VERSION}</span><span>HELP &amp; HOW-TO</span></header><main><h1>Spreadsheet reference</h1><small>Administrator guide • Eight tabs in the shared Google Sheets workbook</small>
<h2>Correct an entry at its source</h2>
<p>Find the original row by date, name or reference and litres. Edit only the relevant input cells. Refresh the phone and check the affected report. Preserve tab names, column order, formulas and hidden entry IDs.</p><table>
<tr><th data-label="Data tab">Data tab</th><th data-label="Fields to use">Fields to use</th></tr>
<tr><td data-label="Data tab">Machines</td><td data-label="Fields to use">From row 2, <b>A</b> holds the machine name and <b>B</b> the future fuel type. Use consistent names. Earlier fills keep their saved values.</td></tr>
<tr><td data-label="Data tab">Fuel Log</td><td data-label="Fields to use">From row 2, <b>A</b> date, <b>B</b> machine, <b>C</b> litres, <b>E</b> saved type, <b>F</b> reading and <b>G</b> unit (h or km). Review unclassified rows individually. Leave hidden <b>D</b> intact.</td></tr>
<tr><td data-label="Data tab">Bulk Deliveries</td><td data-label="Fields to use">From row 5, <b>A</b> date, <b>B</b> litres, <b>C</b> AUD/L and <b>E</b> reference. Cost in <b>D</b> calculates automatically. Leave <b>F</b> for mobile IDs.</td></tr>
<tr><td data-label="Data tab">Tank Reconciliation</td><td data-label="Fields to use">From row 5, <b>A</b> closing date, <b>B</b> measured litres and <b>H</b> notes. <b>C–G</b> calculate previous dip date, deliveries, usage, expected level and variance. Leave <b>I</b> for mobile IDs.</td></tr></table>
<h2>Choose a reporting tab</h2><table>
<tr><th data-label="Report tab">Report tab</th><th data-label="What it shows">What it shows</th></tr>
<tr><td data-label="Report tab">Dashboard</td><td data-label="What it shows">Usage today, this week, month and financial year to date, total use, last delivery and use since then including the whole delivery day. Also shows last dip, balance, daily average over up to 30 calendar days and estimated days left at that rate, with no reserve. Purchases include year-to-date litres and cost, all-time spend and unpriced count. Spend excludes missing prices.</td></tr>
<tr><td data-label="Report tab">Summary</td><td data-label="What it shows">Monthly litres by machine, newest month first.</td></tr>
<tr><td data-label="Report tab">Machine Consumption</td><td data-label="What it shows">Set <b>B3</b> to a calendar year for January–December litres, annual totals and the all-machines row.</td></tr>
<tr><td data-label="Report tab">Fuel Reports</td><td data-label="What it shows">Set <b>B2</b> to the July starting year, e.g. 2026 for 2026–27. Choose a machine in <b>D2</b> or clear it for all. Compare quarters, months and weeks by type. Weeks stop at financial year boundaries. Highlighted column G flags unclassified litres.</td></tr></table></main><footer><a href="#p1">QUICK START &amp; INDEX</a><span>06 / 07</span></footer></section>
<section id="p7"><header><span>FUEL LOG &nbsp; / &nbsp; ${FUEL_VERSION}</span><span>HELP &amp; HOW-TO</span></header><main><h1>Setup and access</h1><small>Owner guide • Use a separate installation for each independent bulk tank.</small>
<h2>Set up a new log</h2><ol>
<li>Sign in as the intended owner on a computer. Create a blank Google spreadsheet with one empty tab. Name it and keep sharing restricted.</li>
<li>Open <b>Extensions → Apps Script</b>. Replace all of <b>Code.gs</b> with the complete Fuel Log ${FUEL_VERSION} installer text. Save. Select <b>initialiseFuelLog</b>, click <b>Run</b> and review the permissions. Authorise only if you trust the script.</li>
<li>Wait for <b>Execution completed</b>. Reload the spreadsheet, check the eight tabs on page 6 and select <b>Fuel app → Show access code</b>.</li>
<li>In Apps Script, select <b>Deploy → New deployment → gear → Web app</b>. Choose <b>Execute as Me</b>. For access without Google sign-in, choose <b>Anyone</b> only if available and permitted. Click <b>Deploy</b>.</li>
<li>Give trusted operators the web app URL ending in <b>/exec</b> and the code. Verify a real entry in its sheet and on a second phone. A separate installation starts empty with its own URL and code.</li></ol><aside><b>Keep the link and code private.</b> Anyone with both can submit entries, read recent records and export prices and references. Limit spreadsheet editing to trusted administrators. Use <b>Fuel app → Replace access code</b> and confirm to revoke the old code. Give the new code to current operators.</aside>
<h2>Update an existing installation to ${FUEL_VERSION}</h2>
<p><b>Versions 1.3, 1.4, 1.5.x and 1.6.0–1.6.4</b> · Check Fuel Log F:G are free or already labelled Reading and Unit. Move unrelated data first. Replace Code.gs and save. Empty headers are added on the first fill.</p>
<p><b>Version 1.2 only</b> · Check Machines B and Fuel Log E are empty. Replace Code.gs, save and run <b>upgradeFuelLog</b> once. Assign machine types in Machines B. Review earlier fills separately in Fuel Log E.</p>
<p><b>For both paths</b> · Use <b>Deploy → Manage deployments → Edit → New version → Deploy</b> to retain the existing link. Refresh open phones. Never rerun initialiseFuelLog on an existing log.</p>
<p><b>Optional feedback</b> · Follow INSTALL.md to authorise external requests and configure the private repository token in Script Properties. Never put the token in this workbook.</p>
<p>If a stock sheet has no spare rows, extend it before retrying. For reference-column errors, check the reserved mobile ID columns on page 6. Preserve existing IDs.</p></main><footer><a href="#p1">QUICK START &amp; INDEX</a><span>07 / 07</span></footer></section>`;
}
function page_(){return `<!doctype html><html lang="en-AU"><head><style>
*{box-sizing:border-box}body{background:#eff5f2;color:#15372e;font:16px system-ui;margin:0}main{max-width:570px;margin:auto;padding:18px}
header,section>div{display:flex;align-items:center;justify-content:space-between;gap:10px}
h1{font-size:29px;letter-spacing:-1px}h2{font-size:18px}section{background:white;border:1px solid #dce6df;border-radius:18px;padding:18px;margin-bottom:16px}
label{display:block;font-weight:600;font-size:14px;margin-bottom:16px}button,input,select{font:inherit;font-size:16px;border-radius:10px;padding:12px;min-height:48px}
input,select{width:100%;min-width:0;border:1px solid #bccdc6;background:white;color:inherit;margin-top:6px;appearance:none}
select{appearance:auto}button{border:none;background:#00694e;color:white;font-weight:650;cursor:pointer}form>button{width:100%}
button.alt{background:#e5f3eb;color:#006047;font-size:14px;min-height:40px;padding:10px}button:disabled{opacity:.5}
input[type=checkbox]{appearance:auto;width:18px;min-height:18px;vertical-align:middle}p{font-size:14px;margin:0 0 14px}table{width:100%;border-collapse:collapse;font-size:14px}td,th{text-align:left;padding:12px 3px;border-bottom:1px solid #edf1ef;overflow-wrap:anywhere}td:last-child,th:last-child{text-align:right}td:first-child{white-space:nowrap}th{color:#537266}

nav{display:flex;gap:4px;margin-bottom:15px;background:#dceae5;border-radius:13px;padding:4px}
nav button{flex:1;padding:6px 2px;background:transparent;color:#225349;font-size:14px;line-height:18px}
nav button[aria-pressed=true]{background:#00694e;color:white}
[hidden]{display:none!important}fieldset{border:0;padding:0;margin:0;min-width:0}
#stockRows td:nth-child(2){text-align:right;padding-right:10px}
#stockRows td:last-child{max-width:135px}
#message{font-weight:600}#message:empty{display:none}
#reports td:first-child{white-space:normal}#reports td:last-child{white-space:nowrap;font-weight:600}#usageRows tr:last-child{background:#e5f3eb;font-weight:bold}#rangeLabel{font-weight:bold;color:#00654e}#cat:disabled{opacity:1;color:#00654e;background:#f1f7f4}
#recentFills{table-layout:fixed;width:100%;font-variant-numeric:tabular-nums;-webkit-text-size-adjust:100%}
#recentFills .dateCol{width:6.6em}
#recentFills .typeCol{width:3.2em}
#recentFills .litresCol{width:5.7em}
#recentFills th,#recentFills td{padding:11px 3px;vertical-align:middle;text-align:left}
#recentFills th{white-space:nowrap}
#recentFills .typeCell{text-align:center;font-weight:650}
#recentFills .litresCell{text-align:right}
#recentFills .machineCell{overflow-wrap:anywhere}
@media(max-width:440px){#fuel>section:last-child{padding:14px 10px}#recentFills{font-size:13px}}
@media(max-width:355px){#recentFills{font-size:12px}#recentFills .litresCol{width:5em}}
header h1{margin-right:auto}
#guide{padding:0;border:0;width:min(96vw,880px);max-width:100%;height:94vh;height:94dvh;max-height:98%;border-radius:14px;background:#edf4f1;color:inherit;overflow:hidden}
#guide[open]{display:flex;flex-direction:column}
#guide::backdrop{background:#08291fc2}
#guideBar{display:flex;align-items:center;gap:10px;background:#00654e;color:white;padding:8px 12px}
#guideBar strong{margin-right:auto}
#guideBody{overflow:auto;overscroll-behavior:contain;flex:1;min-height:0;overflow-wrap:anywhere}
#feedbackBar{padding:8px 12px;background:white;border-bottom:1px solid #dce6df}
#feedbackOpen,#feedbackSend{width:100%;min-height:44px}
#feedbackForm{overflow:auto;overscroll-behavior:contain;padding:0 18px 18px;background:white;flex:1;min-height:0}
#feedbackForm textarea{display:block;width:100%;font:16px system-ui;min-height:110px;resize:vertical;border:1px solid #bccdc6;border-radius:10px;color:inherit;padding:12px;margin-top:6px}
#feedbackStatus{font-weight:600;margin:12px 0}
body:has(#guide[open]){overflow:hidden}
@media(max-width:360px){header h1{font-size:23px}header{gap:5px}}
</style></head><body>
<dialog id="guide" aria-labelledby="guideTitle"><div id="guideBar"><strong id="guideTitle">Help · v${FUEL_VERSION}</strong><button type="button" class="alt" id="guideIndex">Index</button><button type="button" class="alt" id="guideClose" autofocus>Close</button></div><div id="feedbackBar"><button type="button" id="feedbackOpen" aria-expanded="false" aria-controls="feedbackForm">Send feedback</button></div>
<form id="feedbackForm" hidden>
<h2>Report a bug or request a feature</h2>
<p id="feedbackIntro">Your report and app version go to the private Runtech-AU/Fuel-Log GitHub repository. Leave out names, access codes, private links and fuel records.</p>
<fieldset id="feedbackFields">
<label>Type<select id="feedbackType"><option value="bug">Bug report</option><option value="feature">Feature request</option></select></label>
<label>Title<input id="feedbackTitle" required maxlength="100" placeholder="Short summary"></label>
<label>Details<textarea id="feedbackDetails" rows="5" required maxlength="2500"></textarea></label>
<button id="feedbackSend" type="submit">Send to GitHub</button></fieldset>
<p id="feedbackStatus" role="status"></p></form>
<div id="guideBody" tabindex="0"></div></dialog>
<template id="guideContent">${helpMarkup_()}</template>
<main><header><h1>Fuel Log</h1><button type="button" class="alt" id="guideOpen" aria-haspopup="dialog">Help</button><button class="alt" id="exit" hidden>Sign out</button></header>
<p id="estimate" hidden aria-live="polite" style="font-size:17px">Est. Remaining fuel: <strong id="balance" style="color:#c40000;font-size:21px;font-weight:800"></strong>L</p>
<p id="message" role="status">Enter the farm access code.</p>
<section id="gate"><form id="login"><label>Access code<input id="code" required type="password" autocomplete="current-password"></label>
<label><input id="remember" type="checkbox"> Remember on this device</label><button>Open log</button></form></section>
<article hidden id="app">
<nav aria-label="Entry type"><button data-kind="fill" aria-pressed="true">Machine fill</button><button data-kind="delivery" aria-pressed="false">Bulk delivery</button><button data-kind="dip" aria-pressed="false">Tank dip</button><button data-kind="reports" aria-pressed="false">Reports</button></nav>
<section id="reports" hidden><h2>Fuel usage</h2>
<label>Period<select id="period"><option value="week">Weekly</option><option value="month">Monthly</option><option value="quarter">BAS quarter</option></select></label>
<label>Any date in the period<input type="date" id="reportDate" required></label>
<p id="rangeLabel"></p>
<button id="exportPdf">Export BAS quarter PDF</button><p id="quarterHint" style="margin:10px 0"></p> <a hidden id="download" target="_blank" rel="noopener" style="display:block;padding:12px 0;color:#00654e;font-weight:bold">Download PDF</a>
<p id="pdfStatus" role="status"></p><h2>Bulk deliveries</h2><table><tbody id="received"></tbody></table><h2>Usage by type</h2><table><tbody id="usageRows"></tbody></table>
<h2>By machine</h2><table><tbody id="byMachine"></tbody></table>
<button class="alt" id="reloadReport">Refresh report</button></section>
<div id="stock" hidden>
<section><form id="stockForm"><fieldset id="fields">
<p id="stockHint"></p>
<label><span id="dateLabel"></span><input type="date" id="stockDay" required></label>
<label><span id="qtyLabel"></span><input type="number" id="stockQty" step="0.001" inputmode="decimal" required placeholder="0.00"></label>
<label id="priceLabel">Price per litre (AUD, optional)<input type="number" id="price" min="0" step="0.0001" inputmode="decimal" placeholder="e.g. 2.2000"></label>
<label><span id="detailLabel"></span><input id="detail" maxlength="180"></label>
<p id="cost"></p></fieldset><button id="stockSave">Save</button></form></section>
<section><div><h2 id="stockTitle"></h2><button class="alt" id="stockRefresh">Refresh</button></div><p id="stockTime"></p>
<table><thead><tr><th>Date</th><th>Litres</th><th id="third"></th></tr></thead><tbody id="stockRows"></tbody></table></section></div>
<div id="fuel"><section><form id="entry">
<label>Date<input type="date" id="day" required></label>
<label>Machine<select id="machine" required></select></label>
<label id="extra" hidden>New machine name<input maxlength="80" id="nameInput" placeholder="e.g. Sprayer"></label>
<label id="catLabel" hidden><span id="catTitle">Fuel type</span><select id="cat"><option value="">Choose type</option><option>Road</option><option>Off Road</option><option>Truck</option></select><small id="catHint" style="display:block;margin-top:5px;font-weight:400;color:#386454"></small></label>
<div id="meter" style="display:flex;gap:10px"><label style="flex:1;min-width:0">Odometer / hours (optional)<input type="number" min="0" step="0.001" inputmode="decimal" id="reading" placeholder="Reading"></label><label>Unit<select id="unit"><option value="km">km</option><option value="h">Hours</option></select></label></div>
<label id="volume">Fuel quantity (L)<input type="number" inputmode="decimal" step="0.001" min="0.001" id="litres" required placeholder="0.00"></label>
<button id="submit">Log fuel</button></form></section>
<section><div><h2>Recent fills</h2><button class="alt" id="refresh">Refresh</button></div><p id="sync"></p>
<table id="recentFills"><colgroup><col class="dateCol"><col><col class="typeCol"><col class="litresCol"></colgroup><thead><tr><th scope="col" class="dateCell">Date</th><th scope="col" class="machineCell">Machine</th><th scope="col" class="typeCell">Type</th><th scope="col" class="litresCell">Litres</th></tr></thead><tbody id="rows"></tbody></table></section></div></article></main>
<script>
const el=id=>document.getElementById(id), m=el('machine'), q=el('litres'), n=el('nameInput'), day=el('day');
let ready=false,busy=false,lastKey='',uid='';
const today=()=>new Intl.DateTimeFormat('sv-SE',{timeZone:'Australia/Adelaide'}).format(new Date());
day.value=today();
const cat=el('cat'),reading=el('reading'),unit=el('unit');let machineTypes=new Map(),prevMachine=null;
function defaultUnit(type){return type==='Off Road'?'h':'km'}
cat.onchange=()=>{unit.value=defaultUnit(cat.value)};
function mode(){
 const add=m.value==='add',known=machineTypes.get(m.value.slice(2));
 if(prevMachine!==m.value){cat.value='';reading.value='';unit.value=defaultUnit(known)}
 prevMachine=m.value;
 const ask=add||!!m.value&&!known;
 el('catLabel').hidden=cat.disabled=!ask;cat.required=ask;
 el('catHint').textContent=ask?'Saved for all future fills.':'';
 el('meter').hidden=reading.disabled=unit.disabled=add;
 el('extra').hidden=!add;n.required=add;el('volume').hidden=add;q.disabled=add;
 el('submit').textContent=add?'Add machine':'Log fuel'
}
m.onchange=mode;
function showEstimate(v){
 const valid=Number.isFinite(v);
 el('balance').textContent=valid?v.toLocaleString('en-AU',{maximumFractionDigits:3}):'';
 el('estimate').hidden=!valid
}
function note(t){el('message').textContent=t}
let kind='fill',stockKey='',stockId='';
const fbForm=el('feedbackForm'),fbOpen=el('feedbackOpen'),fbFields=el('feedbackFields'),fbStatus=el('feedbackStatus');
let fbPending=false,fbId='',fbKey='',fbSession=0;
function feedbackPanel(open){
 fbForm.hidden=!open;el('guideBody').hidden=open;
 fbOpen.textContent=open?'Back to Help':'Send feedback';
 fbOpen.setAttribute('aria-expanded',String(open));
 if(open){
  fbFields.hidden=!ready;
  el('feedbackIntro').hidden=!ready;
  if(!ready)fbStatus.textContent='Close Help and sign in to Fuel Log to send feedback.';
  else if(!fbId&&!fbPending&&!fbStatus.textContent.startsWith('Sent'))fbStatus.textContent='';
  fbForm.scrollTop=0;
 }
}
fbOpen.onclick=()=>feedbackPanel(fbForm.hidden);
const fbHint=()=>{el('feedbackDetails').placeholder=el('feedbackType').value==='bug'?'What did you do? What happened and what did you expect?':'What would you like to do? How would it help?'};
el('feedbackType').onchange=fbHint;fbHint();
fbForm.oninput=()=>{if(!fbPending)fbStatus.textContent=''};
fbForm.onsubmit=e=>{
 e.preventDefault();
 if(!ready||fbPending)return;
 const data={kind:el('feedbackType').value,title:el('feedbackTitle').value.trim(),details:el('feedbackDetails').value.trim()};
 if(!data.title||!data.details){fbStatus.textContent='Enter a title and details.';return}
 const key=JSON.stringify(data),session=fbSession;
 if(key!==fbKey){fbId=crypto.randomUUID();fbKey=key}
 fbFields.disabled=fbPending=true;fbStatus.textContent='Sending…';
 function finish(r){
  if(session!==fbSession)return;
  fbFields.disabled=fbPending=false;
  if(r&&r.denied){signout();feedbackPanel(true);return}
  if(r&&r.number){
   fbForm.reset();fbHint();fbId=fbKey='';
   fbStatus.textContent='Sent. GitHub issue #'+r.number+' created. Keep this number for follow-up.';
  }else fbStatus.textContent=r&&r.error||'Delivery unconfirmed. Retry unchanged or ask the owner to check GitHub.';
 }
 google.script.run.withFailureHandler(()=>finish(null)).withSuccessHandler(finish)
  .fuelRequest(el('code').value.trim(),'feedback',{...data,id:fbId})
};
const sd=el('stockDay'),sq=el('stockQty'),sp=el('price'),st=el('detail');
{
 const dialog=el('guide'),body=el('guideBody'),root=body.attachShadow({mode:'open'});
 root.append(el('guideContent').content.cloneNode(true));
 const index=()=>{feedbackPanel(false);body.scrollTop=0;body.focus({preventScroll:true})};
 el('guideOpen').onclick=()=>{dialog.showModal();body.scrollTop=0;if(!fbForm.hidden)feedbackPanel(true)};
 el('guideClose').onclick=()=>dialog.close();
 el('guideIndex').onclick=index;
 root.addEventListener('click',event=>{
  const link=event.target.closest('a[href^="#"]');
  if(!link)return;
  event.preventDefault();
  const target=root.getElementById(link.hash.slice(1));
  if(target){target.tabIndex=-1;target.focus({preventScroll:true});target.scrollIntoView({block:'start'})}
 });
}
const buttons=document.querySelectorAll('nav button');
function total(){
 el('cost').textContent=kind==='delivery'&&sq.value&&sp.value?'Delivery cost '+(Number(sq.value)*Number(sp.value)).toLocaleString('en-AU',{style:'currency',currency:'AUD'}):''
}
function displayKind(next){
 resetPdf();kind=next;
 buttons.forEach(b=>b.setAttribute('aria-pressed',String(b.dataset.kind===kind)));
 const dip=kind==='dip';
 el('reports').hidden=kind!=='reports';el('stock').hidden=kind==='fill'||kind==='reports';el('fuel').hidden=kind!=='fill';
 el('stockHint').textContent=dip?'Enter one closing reading after all fills and deliveries for the day.':'Enter the litres delivered to the bulk tank. Use the same GST basis as the spreadsheet.';
 el('dateLabel').textContent=dip?'Closing date':'Delivery date';
 el('qtyLabel').textContent=dip?'Measured tank level (L)':'Delivered (L)';
 el('priceLabel').hidden=sp.disabled=dip;
 el('detailLabel').textContent=dip?'Notes (optional)':'Supplier / reference (optional)';
 el('stockSave').textContent=dip?'Save tank dip':'Save delivery';
 el('stockTitle').textContent=dip?'Recent dips':'Recent deliveries';
 el('third').textContent=dip?'Notes':'Cost';
 el('stockRows').replaceChildren();el('stockTime').textContent='';
 sd.max=sd.value=today();sq.min=dip?'0':'0.001';sq.value=sp.value=st.value='';total()
}
buttons.forEach(b=>b.onclick=()=>{
 if(busy||kind===b.dataset.kind)return;
 if(kind!=='fill'&&(sq.value||sp.value||st.value)&&!confirm('Discard the unsaved entry?'))return;
 displayKind(b.dataset.kind);note('');update()
});
sq.oninput=sp.oninput=total;
el('stockRefresh').onclick=()=>stockCall(false);
el('stockForm').onsubmit=e=>{e.preventDefault();stockCall(true)};
function stockCall(save,quiet=false){
 if(!ready||busy||kind==='fill')return;
 const data={date:sd.value,litres:Number(sq.value),price:sp.value===''?null:Number(sp.value),detail:st.value.trim()};
 if(save){
  const k=kind+JSON.stringify(data);
  if(k!==stockKey){stockId=crypto.randomUUID();stockKey=k}
  data.id=stockId;
 }
 busy=true;el('fields').disabled=save;document.querySelectorAll('main button:not(#guideOpen)').forEach(b=>b.disabled=true);
 if(!quiet)note(save?'Saving…':'Updating…');
 const finish=()=>{busy=false;el('fields').disabled=false;document.querySelectorAll('main button:not(#guideOpen)').forEach(b=>b.disabled=false)};
 google.script.run.withFailureHandler(()=>{
  showEstimate(null);
  finish();el('stockTime').textContent='Sync failed';note(save?'Save unconfirmed. Retry unchanged or check Sheets.':'Cannot refresh. Check your connection.')
 }).withSuccessHandler(r=>{
  finish();if(r.error){if(r.denied)signout();note(r.error);return}
  showEstimate(r.remaining);
  if(save){note((kind==='dip'?'Tank dip':'Delivery')+' saved · '+data.litres+' L');stockKey='';sq.value=sp.value=st.value='';sd.value=today();total()}
  else if(!quiet)note('');
  el('stockRows').replaceChildren();
  for(const row of r.history){const tr=el('stockRows').insertRow();row.forEach(v=>tr.insertCell().textContent=typeof v==='number'?v.toLocaleString('en-AU'):v)}
  el('stockTime').textContent=(r.history.length?'Updated ':'No entries yet · ')+new Date().toLocaleTimeString('en-AU')
 }).fuelRequest(el('code').value.trim(),save?kind:(kind==='dip'?'readDip':'readDelivery'),save?data:{})
}
function signout(){
 fbSession++;fbForm.reset();fbHint();fbId=fbKey=fbStatus.textContent='';fbPending=fbFields.disabled=false;feedbackPanel(false);
 showEstimate(null);
 displayKind('fill');stockKey='';prevMachine=null;machineTypes.clear();cat.value='';el('usageRows').replaceChildren();el('byMachine').replaceChildren();
 ready=false;el('app').hidden=true;el('gate').hidden=false;el('exit').hidden=true;
 el('code').value='';el('rows').replaceChildren();m.replaceChildren();reading.value=q.value=n.value='';resetPdf();uid='';lastKey='';
 try{localStorage.removeItem('fuelAccess')}catch(e){} note('Enter the farm access code.')
}
el('exit').onclick=signout;
function call(action,data={},quiet=false){
 if(busy)return;
 if(action==='save'||action==='add'){m.disabled=cat.disabled=reading.disabled=unit.disabled=true}
 busy=true;document.querySelectorAll('main button:not(#guideOpen)').forEach(b=>b.disabled=true);
 if(!quiet)note(action==='save'?'Saving…':'Connecting…');
 function done(){busy=false;m.disabled=false;reading.disabled=unit.disabled=m.value==='add';cat.disabled=el('catLabel').hidden;document.querySelectorAll('main button:not(#guideOpen)').forEach(b=>b.disabled=false)}
 google.script.run.withFailureHandler(()=>{
  showEstimate(null);
 done();el('sync').textContent='Sync failed';
 note(action==='save'?'Save unconfirmed. Check connection and retry unchanged.':'Could not connect. Please retry.')
 }).withSuccessHandler(r=>{
 done();if(r.error){if(r.denied)signout();note(r.error);return}
  showEstimate(r.remaining);
 if(!ready){try{if(el('remember').checked)localStorage.setItem('fuelAccess',el('code').value.trim())}catch(e){note('Browser storage unavailable.')}}
 ready=true;el('gate').hidden=true;el('exit').hidden=false;el('app').hidden=false;
 machineTypes=new Map(r.types);
 const selected=r.chosen?'m:'+r.chosen:m.value;
 m.replaceChildren(new Option('Choose machine',''),...r.names.map(x=>new Option(x,'m:'+x)),new Option('+ Add machine','add'));
 m.value=r.names.length?selected:'add';if(m.selectedIndex<0)m.value='';
 if(action==='save'){prevMachine=null;reading.value='';uid='';lastKey='';if(q.value===String(data.litres)||Number(q.value)===data.litres)q.value='';day.value=today();note(data.name+' · '+data.category+' · '+data.litres+' L saved')}
 else if(action==='add'){n.value='';note(r.chosen+' selected. Enter litres below.')}
 else if(!quiet)note(r.names.length?'':'Add your first machine below.');
 mode();el('rows').replaceChildren();
 for(const row of r.fills){
  const tr=el('rows').insertRow();
  const [date,machine,type,litres]=row.length===3?[row[0],row[1],'–',row[2]]:row;
  function put(cls,value){const c=tr.insertCell();c.className=cls;c.textContent=value;return c}
  put('dateCell',date);
  const cell=put('machineCell',machine);
  if(row[4]){const small=document.createElement('small');small.style.display='block';small.textContent=row[4];cell.append(small)}
  put('typeCell',type||'–').title=({O:'Off Road',R:'Road',T:'Truck'})[type]||'Unclassified';
  put('litresCell',litres)
 }
 el('sync').textContent=(r.fills.length?'Updated ':'No fills yet · ')+new Date().toLocaleTimeString('en-AU')
 }).fuelRequest(el('code').value.trim(),action,data)
}
el('login').onsubmit=e=>{e.preventDefault();call('read')};
el('entry').onsubmit=e=>{
 e.preventDefault();if(busy)return;
 if(m.value==='add')return call('add',{name:n.value,category:cat.value});
 const d={date:day.value,name:m.value.slice(2),category:machineTypes.get(m.value.slice(2))||cat.value,reading:reading.value===''?null:Number(reading.value),unit:reading.value===''?'':unit.value,litres:Number(q.value)},k=JSON.stringify(d);
 if(k!==lastKey){uid=crypto.randomUUID();lastKey=k}
 call('save',{...d,id:uid})
};
el('refresh').onclick=()=>call('read');
const rd=el('reportDate'),period=el('period');rd.value=today();
let pdfSeq=0,pdfUrl='',reportSeq=0;
function resetPdf(){
 pdfSeq++;
 if(pdfUrl)URL.revokeObjectURL(pdfUrl);
 pdfUrl='';el('download').hidden=true;el('download').removeAttribute('href');
 el('pdfStatus').textContent='';el('exportPdf').disabled=false
}
el('exportPdf').onclick=()=>{
 if(!rd.reportValidity())return;
 resetPdf();
 const seq=pdfSeq,status=el('pdfStatus'),btn=el('exportPdf');
 btn.disabled=true;status.textContent='Preparing PDF…';
 function fail(){if(seq===pdfSeq){btn.disabled=false;status.textContent='PDF unavailable. Please retry.'}}
 google.script.run.withFailureHandler(fail).withSuccessHandler(r=>{
  if(seq!==pdfSeq)return;
  btn.disabled=false;
  if(r.error){if(r.denied)signout();note(r.error);status.textContent='';return}
  try{
   const link=el('download');
   pdfUrl=URL.createObjectURL(new Blob([Uint8Array.from(atob(r.pdf),c=>c.charCodeAt(0))],{type:'application/pdf'}));
   link.href=pdfUrl;link.download=r.filename;link.hidden=false;
   status.textContent='PDF ready. Tap Download PDF to save.'
  }catch(e){fail()}
 }).fuelRequest(el('code').value.trim(),'pdf',{date:rd.value,period:'quarter'})
};
function report(){
 const seq=++reportSeq;
 const mo=Number(rd.value.slice(5,7))-1,idx=Math.floor(mo/3);
 el('quarterHint').textContent=rd.value?'PDF covers BAS Q'+((idx+2)%4+1)+' · '+['Jan–Mar','Apr–Jun','Jul–Sep','Oct–Dec'][idx]+' '+rd.value.slice(0,4)+' · Bulk fills, quarterly summary and machine breakdown.':'';
 el('received').replaceChildren();
 if(!rd.value){el('rangeLabel').textContent='Select a date.';el('usageRows').replaceChildren();el('byMachine').replaceChildren();return}
 if(!ready||busy||kind!=='reports'||!rd.value)return;
 const key=period.value+rd.value;
 el('usageRows').replaceChildren();el('byMachine').replaceChildren();el('rangeLabel').textContent='Loading…';
 function current(){return seq===reportSeq&&ready&&kind==='reports'&&key===period.value+rd.value}
 google.script.run.withFailureHandler(()=>{if(current())el('rangeLabel').textContent='Unable to refresh. Please retry.'}).withSuccessHandler(r=>{
 if(!current())return;
 if(r.error){if(r.denied)signout();note(r.error);return}
 showEstimate(r.remaining);el('rangeLabel').textContent=r.label;
 function row(t,k,v){const tr=el(t).insertRow();tr.insertCell().textContent=k;tr.insertCell().textContent=v.toLocaleString('en-AU',{maximumFractionDigits:3})+' L'}
 el('usageRows').replaceChildren();el('byMachine').replaceChildren();
 for(const [date,ref,l] of r.deliveries)row('received',date+(ref?' · '+ref:''),l);
 row('received','Total delivered',r.received);
 ['Road','Off Road','Truck','Unclassified'].forEach((v,i)=>row('usageRows',v,r.totals[i]));
 row('usageRows','Total',r.totals.reduce((a,b)=>a+b,0));
 for(const pair of r.machines)row('byMachine',pair[0],pair[1])
 }).fuelRequest(el('code').value.trim(),'usage',{date:rd.value,period:period.value})
}
rd.oninput=period.onchange=el('reloadReport').onclick=()=>{resetPdf();report()};
function update(){if(!el("guide").open&&ready&&!document.hidden){if(kind==='reports')return report();sd.max=today();if(kind==='fill')call('read',{},true);else stockCall(false,true)}}
setInterval(update,60000);document.addEventListener('visibilitychange',update);
try{const v=localStorage.getItem('fuelAccess');if(v){el('remember').checked=true;el('code').value=v;call('read')}}catch(e){}
</script></body></html>`}

function buildFuelReports_(b) {
  const tabs=['Dashboard','Bulk Deliveries','Tank Reconciliation','Machine Consumption'];
  if(tabs.some(t=>b.getSheetByName(t)))throw Error('Report sheet already exists. No changes made.');
  const [d,p,r,m]=tabs.map(t=>b.insertSheet(t));
  const green='#00654e', ink='#123d36', pale='#e6f4ed', blue='#1156a2', num='#,##0.00#', dt='dd mmm yyyy', cash='"$"#,##0.00';
  const at=(s,a)=>s.getRange(a);
  function band(s,a,value,bg=ink){
    at(s,a).merge().setValue(value).setBackground(bg).setFontColor('white').setFontWeight('bold').setVerticalAlignment('middle');
  }
  function base(s,widths,title,desc,heads){
    const n=widths.length,z=String.fromCharCode(64+n);
    s.setHiddenGridlines(true).setFrozenRows(4);
    widths.forEach((w,i)=>s.setColumnWidth(i+1,w));
    s.setRowHeight(1,40).setRowHeight(2,44).setRowHeight(4,32);
    band(s,'A1:'+z+'1','  '+title);
    at(s,'A1').setFontSize(15);
    band(s,'A2:'+z+'2',desc,pale);
    at(s,'A2').setFontColor(ink).setFontWeight('normal').setWrap(true);
    s.getRange(4,1,1,n).setValues([heads]).setBackground(green).setFontColor('white').setFontWeight('bold').setVerticalAlignment('middle');
  }
  const input=(s,a)=>at(s,a).setBackground('#eef6ff').setFontColor(blue);
  const form=(s,a,x)=>at(s,a).setFormula('='+x);
  function validate(s,a,x){at(s,a).setDataValidation(SpreadsheetApp.newDataValidation().requireFormulaSatisfied(x).setAllowInvalid(false).build())}
  const dates="'Fuel Log'!A2:A",lit="'Fuel Log'!C2:C",names="'Fuel Log'!B2:B",pd="'Bulk Deliveries'!A5:A",pl="'Bulk Deliveries'!B5:B",pc="'Bulk Deliveries'!D5:D",rd="'Tank Reconciliation'!A5:A",rl="'Tank Reconciliation'!B5:B";
  const sum=(q,t,x,y='TODAY()',op='>=')=>'SUMIFS('+q+','+t+',"'+op+'"&'+x+','+t+',"<"&('+y+'+1))';
  base(p,[160,150,145,160,260],'Bulk deliveries','Enter deliveries in blue. Use AUD per litre on a consistent GST basis. The dashboard includes deliveries through today.',['Delivery date','Delivered (L)','AUD per litre','Cost (AUD)','Supplier / reference']);
  input(p,'A5:C');input(p,'E5:E');
  at(p,'A5:A').setNumberFormat(dt);at(p,'B5:B').setNumberFormat(num);at(p,'C5:C').setNumberFormat('"$"0.0000');at(p,'D5:D').setNumberFormat(cash);
  validate(p,'A5:A','=AND(ISNUMBER(A5),A5=INT(A5),A5>0,A5<=TODAY())');
  validate(p,'B5:B','=AND(ISNUMBER(B5),B5>0)');validate(p,'C5:C','=AND(ISNUMBER(C5),C5>=0)');
  form(p,'D5','ARRAYFORMULA(IF((A5:A="")+(B5:B="")+(C5:C=""),"",ROUND(B5:B*C5:C,2)))');
  base(r,[156,145,150,145,140,143,147,200],'Tank reconciliation','Enter one closing dip per date after all movements. The first reading sets the baseline. Variance is measured less expected. Each dip resets the estimate.',['Closing date','Measured (L)','Previous dip','Delivered (L)','Used (L)','Expected (L)','Variance (L)','Notes']);
  input(r,'A5:B');input(r,'H5:H');at(r,'A5:A').setNumberFormat(dt);at(r,'B5:G').setNumberFormat(num);at(r,'C5:C').setNumberFormat(dt);
  validate(r,'A5:A','=AND(ISNUMBER(A5),A5>0,A5=INT(A5),A5<=TODAY(),COUNTIF($A$5:$A,A5)=1)');validate(r,'B5:B','=AND(ISNUMBER(B5),B5>=0)');
  const f=[];
  for(let i=5;i<=r.getMaxRows();i++)f.push(dipFormulas_(i));
  r.getRange(5,3,f.length,5).setFormulas(f);
  r.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setFontColor('#aa3415').setBackground('#fff1e5').setRanges([at(r,'G5:G')]).build()]);
  base(d,[265,172,460],'Fuel dashboard','All quantities are litres. Figures assume one shared tank. Totals update from Fuel Log, Bulk Deliveries and Tank Reconciliation.',['Measure','Result','Calculation']);
  d.setRowHeights(5,19,31);
  const fy='DATE(YEAR(TODAY())-IF(MONTH(TODAY())<7,1,0),7,1)';
  function line(i,label,x,hint,fmt=num){
    at(d,'A'+i).setValue(label);form(d,'B'+i,x);at(d,'C'+i).setValue(hint);
    at(d,'A'+i+':C'+i).setVerticalAlignment('middle').setBackground(i%2?'#f3f8f6':'white');
    at(d,'B'+i).setNumberFormat(fmt).setFontSize(12).setFontColor(green).setFontWeight('bold');
  }
  line(5,'Used today',sum(lit,dates,'TODAY()'),'Adelaide local date');
  line(6,'Used this week',sum(lit,dates,'TODAY()-WEEKDAY(TODAY(),2)+1'),'Monday to today');
  line(7,'Used this month',sum(lit,dates,'EOMONTH(TODAY(),-1)+1'),'Calendar month to date');
  line(8,'Used this financial year',sum(lit,dates,fy),'1 July to today');
  line(9,'Last delivery','IFERROR(MAX(FILTER('+pd+','+pd+'>0,'+pd+'<=TODAY(),'+pl+'>0)),"")','Enter the delivery date and litres in Bulk Deliveries.',dt);
  line(10,'Used since last delivery','IF(B9="","",'+sum(lit,dates,'B9')+')','Includes all fills on the delivery date.');
  band(d,'A11:C11','  Tank position',green);
  line(12,'Last closing dip','IFERROR(MAX(FILTER('+rd+','+rd+'>0,'+rd+'<=TODAY(),ISNUMBER('+rl+'))),"")','Enter a measured closing level in Tank Reconciliation.',dt);
  line(13,'Measured at last dip','IF(B12="","",INDEX('+rl+',MATCH(B12,'+rd+',0)))','Includes all movements on the dip date.');
  line(14,'Estimated remaining','IF(B12="","",B13+'+sum(pl,pd,'B12','TODAY()','>')+'-'+sum(lit,dates,'B12','TODAY()','>')+')','Closing dip plus deliveries less use after that date.');
  line(15,'Daily average (L/day)','IFERROR('+sum(lit,dates,'TODAY()-29')+'/MIN(30,TODAY()-MIN(FILTER('+dates+','+dates+'>0,'+dates+'<=TODAY()))+1),"")','Up to 30 calendar days from first logged use, including today.');
  line(16,'Estimated days remaining','IF(OR(B14="",B15="",B15<=0),"",MAX(0,B14/B15))','Days to empty at the recent rate, excluding any reserve.','0.0');
  band(d,'A17:C17','  Fuel purchases',green);
  line(18,'Delivered this financial year',sum(pl,pd,fy),'Litres delivered since 1 July');
  line(19,'Cost this financial year',sum(pc,pd,fy),'AUD for priced deliveries since 1 July',cash);
  line(20,'Total expenditure',sum(pc,pd,'1'),'AUD for all priced deliveries through today',cash);
  line(21,'Unpriced deliveries','COUNTIFS('+pd+',">0",'+pd+',"<="&TODAY(),'+pl+',">0",\'Bulk Deliveries\'!C5:C,"")','Missing prices are excluded from expenditure.','0');
  line(22,'Total logged use',sum(lit,dates,'1'),'All fills through today');
  base(m,[225,...Array(12).fill(95),125],'Machine consumption','Change the blue calendar year in B3 to view monthly litres. Machines with logged usage appear automatically. The total row includes all machines.',['Machine','Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec','Total (L)']);
  m.setFrozenRows(5);at(m,'A3').setValue('Calendar year');input(m,'B3');form(m,'B3','YEAR(TODAY())');validate(m,'B3','=AND(ISNUMBER(B3),B3=INT(B3),B3>=1900,B3<9999)');
  at(m,'A5:N5').setBackground(pale).setFontWeight('bold');at(m,'A5').setValue('All machines');at(m,'B5:N').setNumberFormat('#,##0.0##');
  form(m,'A6','IFERROR(SORT(UNIQUE(FILTER('+names+','+names+'<>"",'+dates+'>=DATE(B3,1,1),'+dates+'<DATE(B3+1,1,1)))),"")');
  for(let j=1;j<=12;j++){
    const col=String.fromCharCode(65+j);
    form(m,col+'5','SUM('+col+'6:'+col+')');
    form(m,col+'6','MAP(A6:A,LAMBDA(machine,IF(machine="","",SUMIFS('+lit+','+names+',machine,'+dates+',">="&DATE($B$3,'+j+',1),'+dates+',"<"&DATE($B$3,'+(j+1)+',1)))))');
  }
  form(m,'N5','SUM(B5:M5)');form(m,'N6','ARRAYFORMULA(IF(A6:A="","",B6:B+C6:C+D6:D+E6:E+F6:F+G6:G+H6:H+I6:I+J6:J+K6:K+L6:L+M6:M))');
  for(const [s,col] of [[p,6],[r,9]]){s.getRange(4,col).setValue('Mobile entry ID');s.hideColumns(col)}
  b.setActiveSheet(d);SpreadsheetApp.flush();
  for(const s of tabs.map(t=>b.getSheetByName(t))){
    const errors=s.getRange(1,1,22,s.getLastColumn()).getDisplayValues().flat().filter(v=>/^#(REF|VALUE|N\/A|DIV|NAME|ERROR|NUM)/.test(v));
    console.log(s.getName()+' errors '+errors.length);
  }
}

function upgradeFuelLog(){
  const b=SpreadsheetApp.getActiveSpreadsheet();
  if(!b||b.getId()!==PropertiesService.getScriptProperties().getProperty('book'))throw Error('Use the existing bound fuel workbook.');
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{installPeriods_(b)}finally{lock.releaseLock()}
}
function installPeriods_(b){
  const m=b.getSheetByName('Machines'),log=b.getSheetByName('Fuel Log');
  if(b.getSheetByName('Fuel Reports')||!m.getRange('B:B').isBlank()||!log.getRange('E:E').isBlank())throw Error('Fuel Reports or fuel type columns already in use. No changes made.');
  const s=b.insertSheet('Fuel Reports'),green='#00654e',pale='#e5f3eb',navy='#163a34';
  const hdr=r=>r.setBackground(green).setFontColor('white').setFontWeight('bold').setVerticalAlignment('middle');
  const inp=r=>r.setFontColor('#1455a0').setBackground('#e9f4ff');
  const rule=SpreadsheetApp.newDataValidation().requireValueInList(['Road','Off Road','Truck'],true).setAllowInvalid(false).build();
  for(const [t,c,i] of [[m,'B',2],[log,'E',5]]){
    t.setColumnWidth(i,160);hdr(t.getRange(c+'1').setValue('Fuel type'));inp(t.getRange(c+'2:'+c)).setDataValidation(rule)
  }
  s.setHiddenGridlines(true);s.setFrozenRows(5);[168,128,128,110,110,110,136,120].forEach((w,i)=>s.setColumnWidth(i+1,w));
  s.setRowHeights(1,84,26);s.setRowHeight(1,40);
  hdr(s.getRange('A1:H1').merge().setValue('  Fuel usage by type   /   Litres')).setBackground(navy).setFontSize(15);
  s.getRange('A2').setValue('FY starting July');
  inp(s.getRange('B2')).setFormula('=YEAR(TODAY())-IF(MONTH(TODAY())<7,1,0)').setNumberFormat('0').setDataValidation(SpreadsheetApp.newDataValidation().requireNumberBetween(1900,9998).setAllowInvalid(false).build());
  s.getRange('C2').setValue('Machine');
  inp(s.getRange('D2:F2').merge()).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(m.getRange('A2:A'),true).setAllowInvalid(false).build());
  s.getRange('G2:H2').merge().setValue('Blank = all machines');
  s.getRange('A3:H3').merge().setBackground(pale).setValue('Choose a starting year and optionally a machine. Weeks run Monday to Sunday and are clipped at 1 July and 30 June.');
  s.getRange('A4:H4').merge().setValue('Review unclassified litres in Fuel Log column E. Each fill keeps its original fuel type when a machine changes category.');
  const litre="'Fuel Log'!$C$2:$C",dates="'Fuel Log'!$A$2:$A",machine="'Fuel Log'!$B$2:$B",type="'Fuel Log'!$E$2:$E";
  function block(row,count,title,step){
    hdr(s.getRange(row,1,1,8).setValues([[title,'Start','End','Road','Off Road','Truck','Unclassified','Total (L)']]));
    const out=[];
    for(let k=0;k<count;k++){
      const i=row+k+1,a='B'+i,z='C'+i,start='DATE($B$2,7,1)',end='DATE($B$2+1,6,30)';
      const first=step?'EDATE('+start+','+step*k+')':k?'IF(OR(C'+(i-1)+'="",C'+(i-1)+'>='+end+'),"",C'+(i-1)+'+1)':start;
      const wrap=x=>'=IF('+a+'="","",'+x+')';
      const last=step?'EOMONTH('+a+','+(step-1)+')':'MIN('+end+','+a+'+7-WEEKDAY('+a+',2))';
      const name=step===3?'"Q'+(k+1)+' · "&TEXT('+a+',"mmm")&"–"&TEXT('+z+',"mmm")':step?'TEXT('+a+',"mmm yyyy")':'"Week '+(k+1)+'"';
      const sum=col=>{
        const core='SUMIFS('+litre+','+dates+',">="&'+a+','+dates+',"<"&('+z+'+1)'+(col?','+type+','+col+'$'+row:'');
        return wrap('IF($D$2="",'+core+'),'+core+','+machine+',SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($D$2,"~","~~"),"*","~*"),"?","~?")))')
      };
      out.push([wrap(name),'='+first,wrap(last),sum('D'),sum('E'),sum('F'),wrap('ROUND(H'+i+'-SUM(D'+i+':F'+i+'),3)'),sum('')]);
    }
    s.getRange(row+1,1,count,8).setFormulas(out);
    s.getRange(row+1,2,count,2).setNumberFormat('dd mmm yyyy');
    const bottom=row+count+1;
    s.getRange(bottom,1).setValue('Financial year');
    s.getRange(bottom,4,1,5).setFormulas([['D','E','F','G','H'].map(c=>'=SUM('+c+(row+1)+':'+c+(bottom-1)+')')]);
    s.getRange(row+1,4,count+1,5).setNumberFormat('#,##0.00#');
    s.getRange(row+1,8,count,1).setFontWeight('bold').setBackground('#f2f8f5');
    s.getRange(bottom,1,1,8).setBackground(pale).setFontWeight('bold');
  }
  block(5,4,'BAS quarters',3);block(12,12,'Months',1);block(27,54,'Weeks',0);
  s.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground('#ffe5c0').setFontColor('#813710').setRanges([s.getRange('G6:G82')]).build()]);
  SpreadsheetApp.flush();
  const errors=s.getRange('A5:H82').getDisplayValues().flat().filter(v=>/^#(REF|VALUE|N\/A|DIV|NAME|ERROR|NUM)/.test(v));
  console.log('Report errors '+errors.length);
}

function usagePeriod_(log,data){
 const {date,period}=data;
 if(!/^\d{4}-\d\d-\d\d$/.test(date)||!isFinite(Date.parse(date))||new Date(date).toISOString().slice(0,10)!==date||!['week','month','quarter'].includes(period))return {error:'Select a valid period.'};
 const day=new Date(date+'T00:00:00Z'),mo=day.getUTCMonth(),yr=day.getUTCFullYear(),week=period==='week',quarter=period==='quarter';
 const month=quarter?3*Math.floor(mo/3):mo;
 const first=week?new Date(+day-86400000*((day.getUTCDay()+6)%7)):new Date(Date.UTC(yr,month,1));
 const last=new Date(week?+first+6*86400000:Date.UTC(yr,month+(quarter?3:1),0));
 const iso=d=>d.toISOString().slice(0,10),start=iso(first),end=iso(last);
 const totals=[0,0,0,0],groups=new Map();
 const rows=log.getLastRow()>1?log.getRange(2,1,log.getLastRow()-1,5).getValues():[];
 for(const [d,name,qty,,cat] of rows){
  if(!(d instanceof Date)||typeof qty!=='number')continue;
  const stamp=Utilities.formatDate(d,'Australia/Adelaide','yyyy-MM-dd');
  if(stamp<start||stamp>end)continue;
  const i=['Road','Off Road','Truck'].indexOf(cat),ml=Math.round(qty*1000);
  totals[i<0?3:i]+=ml;
  const label=String(name)+' · '+(i<0?'Unclassified':cat);
  groups.set(label,(groups.get(label)||0)+ml)
 }
 const pretty=s=>s.split('-').reverse().join('/');
 const bulk=log.getParent().getSheetByName('Bulk Deliveries');
 const deliveries=[];
 for(const [d,l,price,,ref] of bulk.getRange(5,1,bulk.getMaxRows()-4,5).getValues()){
  if(!(d instanceof Date)||!Number.isFinite(l))continue;
  const stamp=Utilities.formatDate(d,'Australia/Adelaide','yyyy-MM-dd');
  if(stamp>=start&&stamp<=end)deliveries.push([stamp,String(ref||''),l,Number.isFinite(price)?price:null])
 }
 deliveries.sort((a,b)=>a[0].localeCompare(b[0]));
 const received=deliveries.reduce((s,d)=>s+Math.round(d[2]*1000),0)/1000;
 deliveries.forEach(d=>d[0]=pretty(d[0]));
 return {start,deliveries,received,label:({week:'Weekly · ',month:'Monthly · ',quarter:''}[period])+(quarter?'BAS Q'+(1+Math.floor(((month+6)%12)/3))+' · ':'')+pretty(start)+' – '+pretty(end),totals:totals.map(v=>v/1000),machines:Array.from(groups).sort().map(([k,v])=>[k,v/1000])};
}


// Render only the selected period. No temporary Drive files or external services.
function reportHtml_(r){
 const esc=v=>String(v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
 const num=v=>v.toLocaleString('en-AU',{maximumFractionDigits:3});
 const money=(v,n=2)=>v===null?'Unpriced':'$'+v.toLocaleString('en-AU',{minimumFractionDigits:n,maximumFractionDigits:n});
 function table(title,heads,rows){
  return '<table class="'+(title==='Quarterly summary'?'summary':'detail')+'"><thead><tr><th colspan="'+heads.length+'">'+title+'</th></tr><tr>'+heads.map(h=>'<th>'+h+'</th>').join('')+'</tr></thead><tbody>'+
   rows.map(row=>'<tr>'+row.map(v=>'<td>'+esc(v)+'</td>').join('')+'</tr>').join('')+'</tbody></table>'
 }
 const deliveries=r.deliveries.map(([date,ref,l,p])=>[date,ref||'—',num(l),p===null?'—':money(p,4),p===null?'Unpriced':money(l*p)]);
 if(!deliveries.length)deliveries.push(['','No bulk fills recorded','','','']);
 deliveries.push(['','Total bulk fills',num(r.received),'',r.deliveries.some(d=>d[3]===null)?'Incomplete':money(r.deliveries.reduce((s,d)=>s+d[2]*d[3],0))]);
 const types=['Road','Off Road','Truck','Unclassified'].map((k,i)=>[k,num(r.totals[i])]);
 types.push(['Total used',num(r.totals.reduce((a,b)=>a+b,0))]);
 return '<!doctype html><html><head><meta charset="UTF-8"><style>'+
 '@page{size:A4;margin:16mm}body{font:10pt Arial,sans-serif;color:#15372e}h1{font-size:21pt;margin:0 0 5pt}p{margin:0 0 16pt}table{width:100%;border-collapse:collapse;margin-bottom:16pt;-fs-table-paginate:paginate}thead{display:table-header-group}tr{page-break-inside:avoid}td,th{padding:6pt;text-align:left;border-bottom:1px solid #dce6df;overflow-wrap:anywhere;word-wrap:break-word}th{background:#e5f3eb}thead tr:first-child th{background:#00654e;color:white;text-align:left;font-size:12pt}td:last-child,th:last-child{text-align:right;white-space:nowrap}td:first-child{min-width:65pt}tbody tr:last-child{font-weight:bold}tbody tr:last-child{background:#e5f3eb}table.summary{page-break-inside:avoid}table:last-of-type tbody tr:last-child{background:white;font-weight:normal}</style></head><body>'+
 '<h1>Fuel Log</h1><p>'+esc(r.label)+' &nbsp; / &nbsp; All machines &nbsp; / &nbsp; AUD</p>'+
 table('Bulk fills',['Date','Supplier / reference','Litres','AUD / L','Cost'],deliveries)+
 table('Quarterly summary',['Fuel type','Litres used'],types)+
 table('Machine breakdown',['Machine · fuel type','Litres used'],r.machines.length?r.machines.map(([name,l])=>[name,num(l)]):[['No fills recorded','—']])+'</body></html>'
}
