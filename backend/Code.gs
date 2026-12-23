// Meetup Ops backend. One Apps Script web app writes to the 3 branch workbooks.
// Deploy: script.google.com > New project > paste this > Deploy > Web app
// Execute as: Me. Who has access: Anyone. Copy the /exec URL into config.js.
var SHEETS = {
  Kaslik:   '1jUWByMJYGKn7XiFrZuZgn_nhj-O-vyNGyoKqHUrCyiA',
  Dekwaneh: '1ZNHPK_xiOU9H5G5w8GXV5jILlJypRFCvE2fKnNWyXJ4',
  Jounieh:  '1-71kzlhEYbyDlkFKft_uHsymwKwRsErheH95qc92luM'
};
var LIVE_FROM = '2027-01-01'; // rows before this date are marked TEST

function doGet(e){ return out({ok:true, service:'meetup-ops', branches:Object.keys(SHEETS)}); }
function doPost(e){
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var d = JSON.parse(e.postData.contents);
    var branch = d.branch;
    if(!SHEETS[branch]) return out({ok:false,error:'unknown branch'});
    var ss = SpreadsheetApp.openById(SHEETS[branch]);
    if(d.action==='closingCorrection'){
      // Correction is admin only: George / Elie / Michel, with the Admin Code
      // from this branch workbook Config tab. Staff code never passes, and a
      // blank Admin Code means correction stays closed until George sets it.
      var adm = adminCheck(ss, d);
      if(adm) return out({ok:false,error:adm});
    } else if(!codeOk(ss, d)) return out({ok:false,error:'wrong staff code'});
    var ref = d.ref || (d.action + '-' + Date.now());
    var status = (String(d.date||'') < LIVE_FROM) ? 'TEST' : 'LIVE';
    var detail=status;
    if(d.action==='closing') closing(ss,branch,d,ref,status);
    else if(d.action==='closingCorrection') detail=closingCorrection(ss,branch,d,ref);
    else if(d.action==='order') order(ss,branch,d,ref,status);
    else if(d.action==='receiving') receiving(ss,branch,d,ref);
    else if(d.action==='transfer') transfer(ss,branch,d,ref,status);
    else if(d.action==='checklist') checklist(ss,branch,d,ref);
    else if(d.action==='petty') petty(ss,branch,d,ref,status);
    else return out({ok:false,error:'unknown action'});
    log(ss,branch,d.action,ref,d.by||'',detail);
    return out({ok:true,ref:ref,status:status});
  }catch(err){ return out({ok:false,error:String(err)}); }
  finally{ lock.releaseLock(); }
}
function out(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function tab(ss,name){ return ss.getSheetByName(name); }
function n(v){ var x=parseFloat(v); return isNaN(x)?0:x; }
function codes(ss){
  var cfg = tab(ss,'Config').getDataRange().getValues(), staff='', admin='';
  cfg.forEach(function(r){ if(r[0]==='Staff Code') staff=String(r[1]||''); if(r[0]==='Admin Code') admin=String(r[1]||''); });
  return {staff:staff, admin:admin};
}
function codeOk(ss,d){
  var c = codes(ss);
  if(!c.staff && !c.admin) return true; // test mode until George sets codes
  return String(d.code||'')===c.staff || String(d.code||'')===c.admin;
}
function adminCheck(ss,d){
  // Returns an error string, or '' when this correction may proceed.
  var first = String(d.by||'').trim().toLowerCase().split(/\s+/)[0];
  if(['george','elie','elias','michel'].indexOf(first)<0)
    return 'correction bass la George / Elie / Michel';
  var admin = codes(ss).admin;
  if(!admin) return 'admin code ba3d ma n7at bel Config tab. George y7otto awwal, ba3den el correction byemshi.';
  if(String(d.adminCode||d.code||'')!==admin) return 'admin code ghalat. Correction bass la George / Elie / Michel.';
  return '';
}
function cashFlow(ss,ref,date,type,cat,desc,inL,outL,inU,outU,by){
  var sh=tab(ss,'Cash Flow'), row=sh.getLastRow()+1;
  sh.appendRow([ref,date,type,cat,desc,inL,outL,inU,outU,
    '=SUM($F$2:F'+row+')-SUM($G$2:G'+row+')','=SUM($H$2:H'+row+')-SUM($I$2:I'+row+')',by,ref]);
}
function closing(ss,branch,d,ref,status){
  var s=d.sales||{}, dr=d.drawer||{}, ex=d.exchange||{};
  var adt=n(s.adt), netL=n(s.netLbp), netU=n(s.netUsd);
  tab(ss,'ADT & Sales').appendRow([d.date,branch,adt,netL,netU,adt?Math.round(netL/adt):0,
    n(s.cashLbp),n(s.cashUsd),n(s.creditLbp),n(s.creditUsd),n(s.totersLbp),n(s.totersUsd),
    n(s.noknokLbp),n(s.noknokUsd),n(s.rate),d.by||'',new Date(),status,ref]);
  tab(ss,'Closing Drawer').appendRow([d.date,branch,n(dr.floatLbp),n(dr.floatUsd),
    n(dr.expectedLbp),n(dr.expectedUsd),n(dr.countedLbp),n(dr.countedUsd),
    n(dr.countedLbp)-n(dr.expectedLbp),n(dr.countedUsd)-n(dr.expectedUsd),
    n(ex.usdOut),n(ex.lbpIn),n(ex.lbpOut),n(ex.usdIn),d.note||'',d.by||'',new Date(),status,ref]);
  // Cash flow, same flow George fills manually: cash sales in, petty out, exchange both sides
  if(n(s.cashLbp)||n(s.cashUsd)) cashFlow(ss,ref,d.date,'SALES','Cashier','Cash sales '+status,n(s.cashLbp),0,n(s.cashUsd),0,d.by||'');
  (d.petty||[]).forEach(function(p){
    tab(ss,'Petty Cash').appendRow([d.date,p.supplier||'',p.description||'',n(p.lbp),n(p.usd),p.receipt||'',d.by||'','',ref,status]);
    cashFlow(ss,ref,d.date,'EXPENSES',p.supplier||'Petty cash',p.description||'',0,n(p.lbp),0,n(p.usd),d.by||'');
  });
  if(n(ex.usdOut)||n(ex.lbpIn)) cashFlow(ss,ref,d.date,'EXCHANGE','USD to LBP','Exchange',n(ex.lbpIn),0,0,n(ex.usdOut),d.by||'');
  if(n(ex.lbpOut)||n(ex.usdIn)) cashFlow(ss,ref,d.date,'EXCHANGE','LBP to USD','Exchange',0,n(ex.lbpOut),n(ex.usdIn),0,d.by||'');
  (d.wastage||[]).forEach(function(w){
    tab(ss,'Wastage').appendRow([d.date,branch,w.category||'',w.item||'',n(w.qty),w.reason||'',w.note||'',
      n(w.unitLbp),n(w.unitUsd),n(w.qty)*n(w.unitLbp),n(w.qty)*n(w.unitUsd),d.by||'',ref]);
  });
}
function closingCorrection(ss,branch,d,ref){
  // Correct cash on hand on an already submitted closing. Same row updated,
  // old and new values returned for the Audit Log. No new closing row.
  var sh=tab(ss,'Closing Drawer'), vals=sh.getDataRange().getValues(), row=-1;
  var tz=ss.getSpreadsheetTimeZone()||'Asia/Beirut';
  function dateStr(v){ return (v instanceof Date)?Utilities.formatDate(v,tz,'yyyy-MM-dd'):String(v).slice(0,10); }
  for(var i=1;i<vals.length;i++){
    if(ref && String(vals[i][18])===String(ref)){ row=i; break; } // S = ref
  }
  if(row<0){ // no ref known: latest submitted closing for this branch + date
    for(var j=vals.length-1;j>=1;j--){
      if(String(vals[j][1])===branch && dateStr(vals[j][0])===String(d.date)){ row=j; break; }
    }
  }
  if(row<0) throw new Error('closing not found for '+branch+' '+d.date+(ref?' ref '+ref:''));
  var r=vals[row], oldL=n(r[6]), oldU=n(r[7]), expL=n(r[4]), expU=n(r[5]);
  var newL=n(d.countedLbp), newU=n(d.countedUsd);
  sh.getRange(row+1,7).setValue(newL);            // G counted LBP
  sh.getRange(row+1,8).setValue(newU);            // H counted USD
  sh.getRange(row+1,9).setValue(newL-expL);       // I far2 LBP
  sh.getRange(row+1,10).setValue(newU-expU);      // J far2 USD
  var note=String(r[14]||'');
  sh.getRange(row+1,15).setValue((note?note+' | ':'')+'Correction cash on hand: '+(d.reason||''));
  return 'CORRECTION cash on hand: '+oldU+' USD + '+oldL+' LBP -> '+newU+' USD + '+newL+
    ' LBP | far2 '+(oldU-expU)+' USD / '+(oldL-expL)+' LBP -> '+(newU-expU)+' USD / '+(newL-expL)+
    ' LBP | reason: '+(d.reason||'')+' | closing date '+dateStr(r[0])+' ref '+String(r[18]||ref||'');
}
function order(ss,branch,d,ref,status){
  (d.items||[]).forEach(function(it){
    tab(ss,'Orders').appendRow([ref,d.date,branch,it.item,it.category||'',it.supplier||'',
      n(it.qty),'','',status==='TEST'?'TEST - submitted':'Submitted',d.by||'',new Date(),'']);
  });
}
function receiving(ss,branch,d,ref){
  // Update matching order/transfer lines with received qty + far2
  [['Orders',1,7,8,9,10,13],['Transfers',1,6,7,8,13,17]].forEach(function(cfg){
    var sh=tab(ss,cfg[0]), vals=sh.getDataRange().getValues();
    (d.items||[]).forEach(function(it){
      for(var i=1;i<vals.length;i++){
        if(String(vals[i][cfg[1]-1])===String(d.orderRef) && String(vals[i][cfg[0]==='Orders'?3:4])===String(it.item)){
          var ordered=n(vals[i][cfg[2]-1]);
          sh.getRange(i+1,cfg[3]).setValue(n(it.received));
          sh.getRange(i+1,cfg[4]).setValue(n(it.received)-ordered);
          sh.getRange(i+1,cfg[5]).setValue('Received');
          sh.getRange(i+1,cfg[6]).setValue(new Date());
        }
      }
    });
  });
}
function transfer(ss,branch,d,ref,status){
  (d.items||[]).forEach(function(it){
    tab(ss,'Transfers').appendRow([ref,d.date,d.from||'Kaslik',d.to||branch,it.item,n(it.qty),'','',
      n(it.unitLbp),n(it.unitUsd),n(it.qty)*n(it.unitLbp),n(it.qty)*n(it.unitUsd),
      status==='TEST'?'TEST - in transit':'In transit',d.by||'','',new Date(),'']);
  });
  // Mirror into receiving branch workbook so they see it awaiting
  if(d.to && SHEETS[d.to] && d.to!==branch){
    var other=SpreadsheetApp.openById(SHEETS[d.to]);
    (d.items||[]).forEach(function(it){
      tab(other,'Transfers').appendRow([ref,d.date,d.from||'Kaslik',d.to,it.item,n(it.qty),'','',
        n(it.unitLbp),n(it.unitUsd),n(it.qty)*n(it.unitLbp),n(it.qty)*n(it.unitUsd),
        status==='TEST'?'TEST - in transit':'In transit',d.by||'','',new Date(),'']);
    });
  }
}
function checklist(ss,branch,d,ref){
  (d.tasks||[]).forEach(function(t){
    tab(ss,'Checklists').appendRow([d.date,branch,d.type||'',t.task,t.done?'YES':'NO',t.note||'',d.by||'',new Date(),ref]);
  });
}
function petty(ss,branch,d,ref,status){
  tab(ss,'Petty Cash').appendRow([d.date,d.supplier||'',d.description||'',n(d.lbp),n(d.usd),d.receipt||'',d.by||'',d.approvedBy||'',ref,status]);
  cashFlow(ss,ref,d.date,'EXPENSES',d.supplier||'Petty cash',d.description||'',0,n(d.lbp),0,n(d.usd),d.by||'');
}
function log(ss,branch,action,ref,by,details){
  tab(ss,'Audit Log').appendRow([new Date(),branch,action,ref,by,details]);
}
