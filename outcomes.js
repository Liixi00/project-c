/* PROJECT C — controlled commercial outcomes v0.4.3.
   Outcome journal entries preserve the offer revision number. Confirmed
   commitments have their own room-line keys, sharing commercial ComponentKey. */
const PC_OUTCOME_KIND="COMMERCIAL_OUTCOME";
const PC_OUTCOME_ACTIONS=["CONFIRM","MARK_LOST","CANCEL_CONFIRMED","REOPEN"];
function pcOutcomeDate(raw,today=pcDbToday()){
 if(pcDbBlank(raw))return today;
 if(typeof raw==="number"){if(!pcValidStayDate(raw)||raw>today)throw Error("Enter a valid outcome date, no later than today.");return raw;}
 const match=String(raw).match(/^(\d{4})-(\d{2})-(\d{2})$/);if(!match)throw Error("Enter a valid outcome date.");
 const d=new Date(Date.UTC(Number(match[1]),Number(match[2])-1,Number(match[3])));
 if(d.toISOString().slice(0,10)!==raw)throw Error("Enter a valid outcome date.");
 const value=Math.round((d.getTime()-Date.UTC(1899,11,30))/86400000);
 if(!pcValidStayDate(value)||value>today)throw Error("Enter a valid outcome date, no later than today.");return value;
}
function pcOutcomeLabel(action){return {CONFIRM:"Confirm accommodation arrangement",MARK_LOST:"Mark request lost",CANCEL_CONFIRMED:"Cancel confirmed arrangement",REOPEN:"Reopen lost or cancelled request"}[action]||action;}
function pcOutcomeSelectScenario(snapshot,raw){
 const eligible=snapshot.scenarios.filter(s=>snapshot.rooms.some(l=>l.ScenarioKey===s.ScenarioKey&&l.RecordStage==="Quoted"&&l.LineStatus==="PENDING"));
 if(!eligible.length)throw Error("No pending quoted accommodation scenario is available to confirm.");
 let chosen;if(pcDbBlank(raw)){if(eligible.length!==1)throw Error("More than one quoted scenario exists. Enter the exact scenario reference to confirm.");chosen=eligible[0];}else{const found=eligible.filter(x=>pcDbCode(x.ScenarioName)===pcDbCode(raw));if(found.length!==1)throw Error("The specified scenario has no unique pending quoted accommodation solution.");chosen=found[0];}
 return chosen;
}
function pcOutcomeCheckConfirmLines(lines,date,r){
 if(!lines.length)throw Error("The selected scenario contains no pending quoted accommodation lines.");
 if(pcValidStayDate(r.ConfirmationDate)&&date<r.ConfirmationDate)throw Error("Confirmation date cannot precede the first confirmation.");
 if(pcValidStayDate(r.OfferDate)&&date<r.OfferDate)throw Error("Confirmation date cannot precede the offer date.");
 for(const row of lines){
  const label="Line "+row.LineNumber+" ("+(row.RoomCode||"unknown room")+")";
  if(pcDbBlank(row.RoomCode)||pcDbBlank(row.BedConfiguration)||!["SGL","DBL","TRPL","QUAD"].includes(row.Occupancy)||!Number.isSafeInteger(row.RoomQuantity)||row.RoomQuantity<=0||!pcValidStayDate(row.ArrivalDate)||!pcValidStayDate(row.DepartureDate)||row.DepartureDate<=row.ArrivalDate||!["RO","BB"].includes(row.RateBasis))throw Error(label+" needs an exact room allocation, occupancy, basis and stay dates before confirmation.");
  for(const field of ["AdultsPerRoom","ChildrenPerRoom","ExtraBedsPerRoom","BreakfastPayingGuestsPerRoom","ComplimentaryRooms","ComplimentaryBreakfastRooms","ComplimentaryExtraBedRooms","TaxableGuestsPerRoom"])if(!pcValidQuantity(row[field]))throw Error(label+" has unresolved "+field+".");
  if(row.AdultsPerRoom+row.ChildrenPerRoom<=0||[row.ComplimentaryRooms,row.ComplimentaryBreakfastRooms,row.ComplimentaryExtraBedRooms].some(n=>n>row.RoomQuantity))throw Error(label+" contains inconsistent guest or complimentary quantities.");
  for(const [field,needed,max] of [["QuotedRORate",true,Infinity],["BreakfastRate",row.BreakfastPayingGuestsPerRoom>0,Infinity],["ExtraBedRate",row.ExtraBedsPerRoom>0,Infinity],["AccommodationVATRate",true,1],["BreakfastVATRate",row.BreakfastPayingGuestsPerRoom>0,1],["CityTaxRate",row.TaxableGuestsPerRoom>0,Infinity]])if(needed&&!pcValidMoney(row[field],max))throw Error(label+" has unresolved "+field+".");
 }
}
function pcOutcomeSnapshot(current,action,date,reason,notes,scenarioRef,keys,now){
 const before=current.snapshot,after=pcRevisionClone(before),r=after.request,a=after.arrangement;
 if(!PC_OUTCOME_ACTIONS.includes(action))throw Error("Choose a supported commercial outcome.");
 if(!pcValidStayDate(date)||date<r.RequestDate)throw Error("Outcome date cannot precede the request date.");
 if(r.RequestTypeCode!=="ACC"||a.ArrangementType!=="ACC")throw Error("Whole-arrangement outcomes currently support accommodation-only requests. Event and mixed component outcomes will be enabled separately.");
 let chosen="",affected=0,added=0;
 function touch(){r.UpdatedAt=now;a.UpdatedAt=now;a.UpdatedBy=r.SalespersonCode;a.RecordVersion+=1;}
 function loss(item,cancel=false){item.StatusCode="LOST";item.LostDate=date;item.LostReasonCode=reason;if(Object.hasOwn(item,"StatusDetails")||item===r)item.StatusDetails=notes;if(cancel)item.CancellationDate=date;}
 function loseLine(item,cancel=false){item.LineStatus="LOST";item.LostDate=date;item.LostReasonCode=reason;item.StatusDetails=notes;item.UpdatedAt=now;if(cancel)item.CancellationDate=date;}
 if(action==="CONFIRM"){
  if(r.StatusCode!=="PENDING"||a.StatusCode!=="PENDING")throw Error("Only an open pending arrangement can be confirmed. Reopen it first if necessary.");
  if(before.rooms.some(l=>l.RecordStage==="Confirmed"&&l.LineStatus==="CONFIRMED"))throw Error("An active confirmed commitment already exists.");
  if(reason)throw Error("A lost reason does not apply to a confirmation.");
  const scenario=pcOutcomeSelectScenario(before,scenarioRef);chosen=scenario.ScenarioName;
  const quotes=before.rooms.filter(l=>l.ScenarioKey===scenario.ScenarioKey&&l.RecordStage==="Quoted");
  if(quotes.some(l=>l.LineStatus!=="PENDING"))throw Error("All quoted lines in the selected arrangement must be pending before confirmation.");
  pcOutcomeCheckConfirmLines(quotes,date,r);
  if(Object.keys(keys).length!==quotes.length||new Set(Object.values(keys)).size!==quotes.length||Object.values(keys).some(k=>!pcDbIsUuid(k)||before.rooms.some(l=>l.RoomLineKey===k)))throw Error("Confirmed room-line identifiers are invalid or duplicated.");
  for(const line of after.rooms)if(line.ScenarioKey===scenario.ScenarioKey&&line.RecordStage==="Quoted"){
   const id=keys[line.RoomLineKey];if(!id)throw Error("A confirmed line identifier is missing.");
   line.LineStatus="CONFIRMED";line.ConfirmationDate=pcDbBlank(line.ConfirmationDate)?date:line.ConfirmationDate;line.UpdatedAt=now;affected++;
   // Preserve the actual accepted values independently of the quoted row.
   after.rooms.push({...line,RoomLineKey:id,RecordStage:"Confirmed",ConfirmationDate:date,LostDate:"",LostReasonCode:"",CancellationDate:"",StatusDetails:"",CreatedAt:now,UpdatedAt:now});added++;
  }
  for(const s of after.scenarios){const desired=s.ScenarioKey===scenario.ScenarioKey?"YES":"NO";if(s.IsPrimary!==desired){s.IsPrimary=desired;s.UpdatedAt=now;}}
  r.StatusCode="CONFIRMED";a.StatusCode="CONFIRMED";r.ConfirmationDate=pcDbBlank(r.ConfirmationDate)?date:r.ConfirmationDate;a.ConfirmationDate=pcDbBlank(a.ConfirmationDate)?date:a.ConfirmationDate;r.StatusDetails=notes;touch();
 }else if(action==="MARK_LOST"){
  if(r.StatusCode!=="PENDING"||!["PENDING","LOST"].includes(a.StatusCode))throw Error("Only a pending request can be marked lost. Use Cancel Confirmed Arrangement for confirmed business.");
  if(!reason)throw Error("Choose an active lost reason code.");if(Object.keys(keys).length)throw Error("Unexpected confirmation identifiers.");
  for(const l of after.rooms)if(l.RecordStage==="Quoted"&&l.LineStatus==="PENDING"){loseLine(l);affected++;}
  loss(r);if(a.StatusCode!=="LOST")loss(a);touch();
 }else if(action==="CANCEL_CONFIRMED"){
  if(r.StatusCode!=="CONFIRMED"||a.StatusCode!=="CONFIRMED")throw Error("Only a confirmed accommodation arrangement can be cancelled.");
  if(!reason)throw Error("Choose an active cancellation reason code.");if(Object.keys(keys).length)throw Error("Unexpected confirmation identifiers.");
  const active=before.rooms.filter(l=>l.RecordStage==="Confirmed"&&l.LineStatus==="CONFIRMED");
  if(!active.length)throw Error("No active confirmed accommodation lines found.");if(active.some(l=>!pcValidStayDate(l.ConfirmationDate)||date<l.ConfirmationDate))throw Error("Cancellation date cannot precede confirmation.");
  const components=new Set(active.map(l=>l.ComponentKey));
  for(const l of after.rooms)if(components.has(l.ComponentKey)&&["Quoted","Confirmed"].includes(l.RecordStage)&&l.LineStatus==="CONFIRMED"){loseLine(l,true);affected++;}
  // Previously approved policy: preserve the first confirmation history;
  // if the only confirmed arrangement is cancelled, the request returns to pending.
  loss(a,true);r.StatusCode="PENDING";r.CancellationDate=date;r.StatusDetails=notes;touch();
 }else{
  if(!((r.StatusCode==="LOST"&&a.StatusCode==="LOST")||(r.StatusCode==="PENDING"&&a.StatusCode==="LOST")))throw Error("Only a lost or cancelled arrangement can be reopened.");
  const last=[r.LostDate,r.CancellationDate,a.LostDate,a.CancellationDate].filter(pcValidStayDate);if(last.some(d=>date<d))throw Error("Reopening date cannot precede the previous loss or cancellation.");
  if(reason||Object.keys(keys).length)throw Error("No lost reason or new line identifiers apply to reopening.");
  for(const item of [r,a]){item.StatusCode="PENDING";item.LostDate="";item.LostReasonCode="";item.CancellationDate="";}r.StatusDetails=notes;
  for(const l of after.rooms)if(l.RecordStage==="Quoted"&&l.LineStatus==="LOST"){l.LineStatus="PENDING";l.LostDate="";l.LostReasonCode="";l.CancellationDate="";l.StatusDetails="";l.UpdatedAt=now;affected++;}
  // Inactive historical Confirmed rows are never reopened as commitments.
  touch();
 }
 // Verify the exact schema of every target row before writing any journal.
 for(const [name,records] of Object.entries(pcRevisionTableState(after))){pcRevisionMapByKey(name,records);for(const row of records)pcDbArray(name,row);}
 return {after,chosen,affected,added};
}
function pcOutcomeBuildPlan(current,action,rawDate,rawReason,rawNotes,scenario,uuid=pcDbUuid,now=pcDbTimestamp(),today=pcDbToday()){
 const date=pcOutcomeDate(rawDate,today),reason=pcDbCode(rawReason),notes=pcDbText(rawNotes);if(notes.length>2000)throw Error("Outcome notes are limited to 2,000 characters.");
 const keys={};if(action==="CONFIRM"){if(current.snapshot.request.StatusCode!=="PENDING"||current.snapshot.arrangement.StatusCode!=="PENDING")throw Error("Only an open pending arrangement can be confirmed. Reopen it first if necessary.");const chosen=pcOutcomeSelectScenario(current.snapshot,scenario);for(const row of current.snapshot.rooms.filter(l=>l.ScenarioKey===chosen.ScenarioKey&&l.RecordStage==="Quoted"))keys[row.RoomLineKey]=uuid();}
 const result=pcOutcomeSnapshot(current,action,date,reason,notes,scenario,keys,now),r=result.after.request;
 const history={HistoryKey:uuid(),RequestKey:r.RequestKey,ArrangementKey:result.after.arrangement.ArrangementKey,ScenarioKey:"",EntityType:"Request",EntityKey:r.RequestKey,ChangeType:action,FieldName:"Commercial outcome",PreviousValue:current.snapshot.request.StatusCode+" / "+current.snapshot.arrangement.StatusCode,NewValue:r.StatusCode+" / "+result.after.arrangement.StatusCode,EffectiveDate:date,ChangeNotes:pcOutcomeLabel(action)+(result.chosen?" | "+result.chosen:"")+(reason?" | "+reason:"")+(notes?" | "+notes:""),ChangedBy:r.SalespersonCode,ChangedAt:now};
 const plan={v:3,kind:PC_OUTCOME_KIND,saveToken:uuid(),previousToken:current.token,revisionNumber:current.number,sequence:current.sequence+1,createdAt:now,action,date,reason,notes,scenario:result.chosen,keys,affected:result.affected,added:result.added,after:result.after,history};
 return pcOutcomeValidatePayload(plan,current);
}
function pcOutcomeValidatePayload(plan,current){
 if(!plan||plan.v!==3||plan.kind!==PC_OUTCOME_KIND||!pcDbIsUuid(plan.saveToken)||plan.previousToken!==current.token||plan.revisionNumber!==current.number||plan.sequence!==current.sequence+1||!plan.after||!plan.history||typeof plan.createdAt!=="string"||typeof plan.reason!=="string"||typeof plan.notes!=="string"||typeof plan.scenario!=="string"||!plan.keys||typeof plan.keys!=="object"||Array.isArray(plan.keys))throw Error("Invalid or out-of-sequence commercial outcome journal.");
 const result=pcOutcomeSnapshot(current,plan.action,plan.date,plan.reason,plan.notes,plan.scenario,plan.keys,plan.createdAt),r=result.after.request,h=plan.history;
 if(!pcDbSame(result.after,plan.after)||result.affected!==plan.affected||result.added!==plan.added||result.chosen!==plan.scenario)throw Error("Outcome journal does not reproduce the authorized status transition.");
 if(h.RequestKey!==r.RequestKey||h.EntityKey!==r.RequestKey||h.ArrangementKey!==result.after.arrangement.ArrangementKey||!pcDbIsUuid(h.HistoryKey)||h.EntityType!=="Request"||h.ChangeType!==plan.action||h.FieldName!=="Commercial outcome"||h.PreviousValue!==current.snapshot.request.StatusCode+" / "+current.snapshot.arrangement.StatusCode||h.NewValue!==r.StatusCode+" / "+result.after.arrangement.StatusCode||h.EffectiveDate!==plan.date||h.ChangedBy!==r.SalespersonCode||h.ChangedAt!==plan.createdAt||!pcDbBlank(h.ScenarioKey)||h.ChangeNotes!==pcOutcomeLabel(plan.action)+(plan.scenario?" | "+plan.scenario:"")+(plan.reason?" | "+plan.reason:"")+(plan.notes?" | "+plan.notes:""))throw Error("Outcome journal history does not match the authorized status transition.");
 pcDbArray("tblChangeHistory",h);if(JSON.stringify(plan).length>30000)throw Error("Outcome exceeds safe Excel journal storage limit. No database rows written.");return plan;
}
function pcOutcomeAssertCurrent(db,before,after){
 const actual=pcRevisionRelevantDb(db,before),old=pcRevisionTableState(before),next=pcRevisionTableState(after);
 for(const name of Object.keys(old)){
  const prevMap=pcRevisionMapByKey(name,old[name]),target=pcRevisionMapByKey(name,next[name]),found=pcRevisionMapByKey(name,actual[name]);
  for(const [key,row] of prevMap)if(!target.has(key)||!found.has(key)||!pcRevisionRecordSame(name,found.get(key),row)&&!pcRevisionRecordSame(name,found.get(key),target.get(key)))throw Error("Current records do not match previous or prepared outcome: "+name+". No automatic overwrite.");
  for(const [key,row] of found)if(!prevMap.has(key)&&!pcRevisionRecordSame(name,row,target.get(key)))throw Error("Unexpected record found during outcome recovery: "+name);
  // Verify new keys against the complete table as well as this request's subset.
  for(const [key,row] of target)if(!prevMap.has(key)){
   const matches=pcDbRecords(db[name]).filter(x=>x[PC_REQUEST_DB_SCHEMA[name].key]===key);if(matches.length>1||matches.length===1&&!pcRevisionRecordSame(name,matches[0],row))throw Error("New commitment key conflicts with an existing record.");
  }
 }
}
async function pcOutcomeReadReasons(context){
 const table=context.workbook.worksheets.getItem("CONFIG").tables.getItem("tblLostReasons"),header=table.getHeaderRowRange(),body=table.getDataBodyRange();header.load("values");body.load("values");await context.sync();
 if(!pcDbHeadersMatch(header.values[0],["LostReasonCode","LostReasonName","Active"]))throw Error("Lost reasons table has an unexpected layout.");
 const reasons=body.values.filter(r=>pcDbCode(r[2])==="YES").map(r=>({code:pcDbCode(r[0]),name:pcDbText(r[1])}));
 if(new Set(reasons.map(r=>r.code)).size!==reasons.length||reasons.some(r=>!r.code))throw Error("Lost reason codes are missing or duplicated.");return reasons;
}
async function pcShowProjectCLostReasons(){return await Excel.run(async context=>{await pcVerifyAccommodationWriteContext(context);return await pcOutcomeReadReasons(context);});}
async function pcOutcomeExecutePlan(context,plan){
 const db=await pcDbReadReady(context),rows=pcDbRecords(db.tblSaveJournal),pending=rows.filter(j=>j.State!=="COMMITTED");
 if(pending.length!==1||pending[0].SaveToken!==plan.saveToken)throw Error("The prepared outcome journal is not uniquely pending.");
 const chain=pcRevisionResolveChain(rows,plan.after.request.RequestKey,true);if(!chain.pending||!pcDbSame(chain.pending,plan))throw Error("Prepared outcome no longer matches journal.");
 pcRevisionVerifyRegister(db,chain);pcRevisionVerifyHistory(db,chain);pcOutcomeAssertCurrent(db,chain.snapshot,plan.after);
 const previous=pcRevisionTableState(chain.snapshot),target=pcRevisionTableState(plan.after);
 for(const name of Object.keys(previous)){
  const next=pcRevisionMapByKey(name,target[name]),old=pcRevisionMapByKey(name,previous[name]);
  for(const item of previous[name])await pcRevisionReplaceRecord(context,name,item,next.get(item[PC_REQUEST_DB_SCHEMA[name].key]));
  for(const [key,row] of next)if(!old.has(key))await pcDbInsertRecord(context,name,row);
 }
 await pcDbInsertRecord(context,"tblChangeHistory",plan.history);
 const check=await pcDbReadReady(context);pcRevisionAssertCurrent(check,plan.after);pcRevisionVerifyRegister(check,chain);
 if(pcDbRecords(check.tblChangeHistory).filter(r=>pcRevisionRecordSame("tblChangeHistory",r,plan.history)).length!==1)throw Error("Outcome history verification failed.");
 await pcDbUpdateState(context,"tblSaveJournal",plan.saveToken,"COMMITTED","Commercial outcome verified: "+plan.action);
 const committed=pcRevisionFindState(await pcDbReadReady(context),plan.after.request.RequestID);
 if(committed.token!==plan.saveToken||committed.number!==plan.revisionNumber)throw Error("Saved commercial outcome could not be verified.");return plan;
}
async function pcApplyProjectCOutcome({id,action,date,reason,notes,scenario}){
 if(PC_ACCOMMODATION_STATE.eventRegistration)throw Error("Stop accommodation monitoring first.");
 let journalStarted=false;try{return await Excel.run(async context=>{
  const source=await pcVerifyAccommodationWriteContext(context);const db=await pcDbReadReady(context);if(pcDbRecords(db.tblSaveJournal).some(j=>j.State!=="COMMITTED"))throw Error("Resume the interrupted save before applying a commercial outcome.");
  const current=pcRevisionFindState(db,id);
  if(["MARK_LOST","CANCEL_CONFIRMED"].includes(action)){const reasons=await pcOutcomeReadReasons(context);if(!reasons.some(r=>r.code===pcDbCode(reason)))throw Error("Enter an active lost reason code. Use View Lost Reasons for the list.");}else if(!pcDbBlank(reason))throw Error("Clear the lost reason for confirmation or reopening.");
  // If the current request is already in an editable draft, never silently
  // confirm unsaved commercial edits. A different or stale draft is not used.
  if(action==="CONFIRM"){
   const draftSheet=context.workbook.worksheets.getItemOrNullObject(PC_CHANGE_TITLE);await context.sync();
   if(!draftSheet.isNullObject){
    const idCell=draftSheet.getRange("D9"),marker=draftSheet.getRange("AS35:AV35");idCell.load("values");marker.load("values");await context.sync();
    if(pcDbCode(idCell.values[0][0])===pcDbCode(id)){
     if(marker.values[0][1]!==current.token)throw Error("CHANGE INPUT contains an older or incomplete draft of this request. Reload the latest saved offer before confirming.");
     const verified=await pcRevisionDraftContext(context),input=await pcDbCaptureInput(context,verified),lookups=await pcDbReadLookups(context);
     if(pcRevisionBuildPlan(input,current,lookups,source.config))throw Error("CHANGE INPUT contains unsaved offer changes. Save the revision or reload the saved offer before confirming.");
    }
   }
  }
  const plan=pcOutcomeBuildPlan(current,action,date,reason,notes,scenario);
  journalStarted=true;await pcDbInsertRecord(context,"tblSaveJournal",{SaveToken:plan.saveToken,RequestKey:plan.after.request.RequestKey,RequestID:plan.after.request.RequestID,State:"PREPARED",PayloadJSON:JSON.stringify(plan),CreatedAt:plan.createdAt,UpdatedAt:plan.createdAt,Notes:"Commercial outcome: "+action});
  await pcOutcomeExecutePlan(context,plan);return {outcome:plan};
 });}catch(error){if(journalStarted)throw Error((error.message||String(error))+"\n\nAn outcome journal may already exist. Use Resume Interrupted Save before retrying.");throw error;}
}
function pcFormatOutcomeSave(result){const p=result.outcome,r=p.after.request,a=p.after.arrangement;return "COMMERCIAL OUTCOME SAVED AND VERIFIED\n\nRequest ID: "+r.RequestID+"\nOffer revision: "+pcRevisionRef(p.revisionNumber)+" (unchanged)\nAction: "+pcOutcomeLabel(p.action)+"\nRequest status: "+r.StatusCode+"\nArrangement status: "+a.StatusCode+"\nOutcome date: "+pcDbDateText(p.date)+(p.scenario?"\nSelected scenario: "+p.scenario:"")+"\nAffected quote/commitment lines: "+p.affected+"\nNew confirmed room lines: "+p.added+"\n\nPrevious offer snapshots and confirmation history retained. No new commercial ID issued.\n\nReload CHANGE INPUT before further edits.";}
async function pcOutcomeVerifyMonitoringAllowed(context,verified){
 const id=verified.sheet.getRange("D9");id.load("values");await context.sync();const state=pcRevisionFindState(await pcDbReadReady(context),id.values[0][0]);
 if(state.token!==verified.token)throw Error("This CHANGE INPUT draft is stale. Reload the saved request before monitoring.");
 if(state.snapshot.request.StatusCode!=="PENDING"||state.snapshot.arrangement.StatusCode!=="PENDING")throw Error("Only an open pending arrangement can be edited. Confirmed or lost arrangements are read-only until reopened.");
}
