// STACK -> Google Sheets sync. Paste into Extensions > Apps Script of your Sheet.
const TOKEN = 'CHANGE-THIS-TO-A-LONG-RANDOM-SECRET';

function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function sheet(n){const ss=SpreadsheetApp.getActiveSpreadsheet();return ss.getSheetByName(n)||ss.insertSheet(n)}
function fill(name,rows){const sh=sheet(name);sh.clearContents();if(rows.length)sh.getRange(1,1,rows.length,rows[0].length).setValues(rows)}

function doPost(e){
  try{
    const b=JSON.parse(e.postData.contents);
    if(b.token!==TOKEN)return out({error:'bad token'});
    const S=b.data, names={};
    S.challenges.forEach(c=>names[c.id]=c.name);
    fill('Challenges',[['Name','Type','Length','Start','Step','Start date','Status','Custom amounts','ID']]
      .concat(S.challenges.map(c=>[c.name,c.kind,c.length,c.start,c.step,c.startDate,c.status,(c.amounts||[]).join(', '),c.id])));
    fill('Ledger',[['Date','Type','Amount','Challenge','Slots claimed','Note','ID','Time']]
      .concat(S.transactions.map(t=>[t.date,t.type,t.amount,names[t.challengeId]||'(deleted)',(t.claims||[]).join(', '),t.note||'',t.id,new Date(t.ts)])));
    // full raw copy, split into chunks (cell limit ~50k chars) so it can be restored
    const j=JSON.stringify(S), rows=[];
    for(let i=0;i<j.length;i+=40000)rows.push([j.slice(i,i+40000)]);
    const bk=sheet('Backup');bk.clearContents();bk.getRange(1,1,rows.length,1).setValues(rows);
    bk.getRange(1,3).setValue('Last sync: '+new Date());
    return out({ok:true});
  }catch(err){return out({error:String(err)})}
}

function doGet(e){
  if(e.parameter.token!==TOKEN)return out({error:'bad token'});
  const v=sheet('Backup').getRange(1,1,Math.max(1,sheet('Backup').getLastRow()),1).getValues();
  const j=v.map(r=>r[0]).join('');
  if(!j)return out({error:'no backup yet'});
  return ContentService.createTextOutput(j).setMimeType(ContentService.MimeType.JSON);
}
