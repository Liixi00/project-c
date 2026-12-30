/* PROJECT C — controlled offer revisions, v0.4.3
   Initial save remains immutable in tblSaveJournal. Later journal entries
   store a complete verified snapshot and reference their predecessor.
   Current tables are updated only from a matching predecessor or target. */
const PC_REV_KIND="OFFER_REVISION";
const PC_REV_REQUEST_EDIT=["ClientName","ClientTypeCode","GroupName","ContactName","ContactEmail","ContactPhone","Country","OfferDate","GeneralNotes"];
const PC_REV_ROOM_EDIT=["RoomCode","BedConfiguration","Occupancy","ArrivalDate","DepartureDate","DateFlexibility","RoomQuantity","QuantityType","AdultsPerRoom","ChildrenPerRoom","RateBasis","ExtraBedsPerRoom","BreakfastPayingGuestsPerRoom","ComplimentaryRooms","QuotedRORate","ExtraBedRate","BreakfastRate","AccommodationVATRate","BreakfastVATRate","CityTaxRate","TaxableGuestsPerRoom","RoomNotes","MinRoomQuantity","MaxRoomQuantity","ComplimentaryBreakfastRooms","ComplimentaryExtraBedRooms"];
const PC_REV_ROOM_CALCULATED=["RateYear","SeasonCode","BracketCode","SuggestedRORate"];
const PC_REV_ROOM_META=["DefaultTracking","RateTracking","UpdatedAt"];
const PC_REV_ARR_EDIT=["GroupName","UpdatedAt","UpdatedBy","RecordVersion"];
const pcRevisionRef=n=>"R"+String(n).padStart(2,"0");
const pcRevisionClone=x=>JSON.parse(JSON.stringify(x));
function pcRevisionRecordSame(name,a,b){return !!a&&!!b&&pcDbSame(pcDbArray(name,a),pcDbArray(name,b));}
function pcRevisionTableState(snapshot){return {tblRequests:[snapshot.request],tblArrangements:[snapshot.arrangement],tblScenarios:snapshot.scenarios,tblRoomLines:snapshot.rooms};}
function pcRevisionInitialSnapshot(p){return {request:p.request,arrangement:p.arrangement,scenarios:p.scenarios,rooms:p.rooms};}
function pcRevisionFieldsSame(a,b,fields){return fields.every(k=>pcDbNorm(a[k])===pcDbNorm(b[k]));}
function pcRevisionAssertOnly(name,before,after,allowed){
 if(!before||!after)throw Error("Missing predecessor or revised record in "+name);
 pcDbArray(name,before);pcDbArray(name,after);
 for(const field of PC_REQUEST_DB_SCHEMA[name].headers)if(!allowed.includes(field)&&pcDbNorm(before[field])!==pcDbNorm(after[field]))throw Error("Immutable field changed: "+name+" / "+field);
}
function pcRevisionMapByKey(name,records){
 const key=PC_REQUEST_DB_SCHEMA[name].key,m=new Map();
 for(const r of records){if(!pcDbIsUuid(r[key])||m.has(r[key]))throw Error("Missing or duplicate technical key in revised "+name);m.set(r[key],r);}
 return m;
}
function pcRevisionValidateTransition(before,after){
 if(!before||!after||!Array.isArray(after.scenarios)||!Array.isArray(after.rooms))throw Error("Invalid offer revision snapshot.");
 pcRevisionAssertOnly("tblRequests",before.request,after.request,[...PC_REV_REQUEST_EDIT,"UpdatedAt"]);
 if(after.request.StatusCode!=="PENDING"||before.arrangement.StatusCode!=="PENDING")throw Error("Only pending requests can be revised in this release.");
 pcRevisionAssertOnly("tblArrangements",before.arrangement,after.arrangement,PC_REV_ARR_EDIT);
 const arrangementChanged=before.arrangement.GroupName!==after.arrangement.GroupName;
 if(arrangementChanged){if(after.arrangement.RecordVersion!==before.arrangement.RecordVersion+1||after.arrangement.UpdatedBy!==after.request.SalespersonCode)throw Error("Arrangement record version is inconsistent.");}
 else if(!pcRevisionRecordSame("tblArrangements",before.arrangement,after.arrangement))throw Error("Non-commercial arrangement metadata changed.");
 const previousScenarios=pcRevisionMapByKey("tblScenarios",before.scenarios),newScenarios=pcRevisionMapByKey("tblScenarios",after.scenarios);
 if(previousScenarios.size!==newScenarios.size)throw Error("Adding or removing scenarios is not supported in this revision release.");
 for(const [key,old] of previousScenarios)if(!pcRevisionRecordSame("tblScenarios",old,newScenarios.get(key)))throw Error("Scenario relationships and information must remain unchanged.");
 const oldRooms=pcRevisionMapByKey("tblRoomLines",before.rooms),newRooms=pcRevisionMapByKey("tblRoomLines",after.rooms);
 if(oldRooms.size!==newRooms.size)throw Error("Adding or removing room lines is not supported in this revision release.");
 for(const [key,old] of oldRooms){
  const next=newRooms.get(key);if(!next)throw Error("An existing room line is missing from the revision.");
  if(old.RecordStage!=="Quoted"){
   if(!pcRevisionRecordSame("tblRoomLines",old,next))throw Error("Original requested or confirmed room records are protected.");
  }else pcRevisionAssertOnly("tblRoomLines",old,next,[...PC_REV_ROOM_EDIT,...PC_REV_ROOM_CALCULATED,...PC_REV_ROOM_META]);
 }
 return after;
}
function pcRevisionChanges(before,after){
 const changes=[];const add=(entity,field,a,b)=>{if(pcDbNorm(a)!==pcDbNorm(b))changes.push({entity,field,from:pcDbNorm(a),to:pcDbNorm(b)});};
 for(const f of PC_REV_REQUEST_EDIT)add("Request",f,before.request[f],after.request[f]);
 add("A01","GroupName",before.arrangement.GroupName,after.arrangement.GroupName);
 const oldMap=pcRevisionMapByKey("tblRoomLines",before.rooms),scenarios=new Map(before.scenarios.map(s=>[s.ScenarioKey,s.ScenarioName]));
 for(const next of after.rooms){const old=oldMap.get(next.RoomLineKey);for(const field of PC_REV_ROOM_EDIT)add((scenarios.get(old.ScenarioKey)||"Scenario")+" / line "+old.LineNumber,field,old[field],next[field]);}
 return changes;
}
function pcRevisionValidatePayload(plan,current){
 if(!plan||plan.v!==2||plan.kind!==PC_REV_KIND||!pcDbIsUuid(plan.saveToken)||plan.previousToken!==current.token||plan.revisionNumber!==current.number+1||!plan.after||!plan.history||typeof plan.createdAt!=="string")throw Error("Invalid or out-of-sequence offer revision payload.");
 const before=current.snapshot,after=pcRevisionValidateTransition(before,plan.after),h=plan.history;
 if(h.RequestKey!==before.request.RequestKey||h.EntityKey!==before.request.RequestKey||!pcDbIsUuid(h.HistoryKey)||h.ChangeType!=="OFFER_REVISION"||h.EntityType!=="Request"||h.FieldName!=="Offer revision"||h.PreviousValue!==pcRevisionRef(current.number)||h.NewValue!==pcRevisionRef(plan.revisionNumber)||h.ChangedBy!==after.request.SalespersonCode||h.ChangedAt!==plan.createdAt||!pcDbBlank(h.ArrangementKey)||!pcDbBlank(h.ScenarioKey))throw Error("Offer revision history identity does not match the journal.");
 pcDbArray("tblChangeHistory",h);
 const changes=pcRevisionChanges(before,after);
 if(!changes.length||!pcDbSame(changes,plan.changes))throw Error("Offer revision change summary does not match the snapshot.");
 if(JSON.stringify(plan).length>30000)throw Error("Offer revision exceeds safe Excel journal storage limit.");
 return plan;
}
function pcRevisionParseEnvelope(row){
 if(!["COMMITTED","PREPARED"].includes(row.State))throw Error("Unexpected request journal state; review before continuing.");
 let payload;try{payload=JSON.parse(row.PayloadJSON);}catch(_){throw Error("Request journal is unreadable. Review database integrity before continuing.");}
 const r=payload?.v===1?payload.request:payload?.after?.request;
 if(!r||row.SaveToken!==payload.saveToken||row.RequestKey!==r.RequestKey||row.RequestID!==r.RequestID)throw Error("Save-journal identity does not match payload.");
 if(payload.v!==1&&!(payload.v===2&&payload.kind===PC_REV_KIND)&&!(payload.v===3&&typeof pcOutcomeValidatePayload==="function"&&payload.kind==="COMMERCIAL_OUTCOME"))throw Error("Unsupported save-journal version.");
 return {row,payload};
}
function pcRevisionResolveChain(journalRows,requestKey,allowPending=false){
 const relevant=journalRows.filter(j=>j.RequestKey===requestKey).map(pcRevisionParseEnvelope);
 const pending=relevant.filter(j=>j.row.State!=="COMMITTED");
 if(pending.length&&!allowPending)throw Error("Request is not verified as committed. Use Resume Interrupted Save.");
 if(pending.length>1)throw Error("Multiple interrupted revisions found; manual review required.");
 const committed=relevant.filter(j=>j.row.State==="COMMITTED");
 const initial=committed.filter(j=>j.payload.v===1);
 if(initial.length!==1)throw Error("Request has no unique verified initial save. Use Resume Interrupted Save or review the database.");
 const p=pcDbValidatePlan(initial[0].payload),snap=pcRevisionInitialSnapshot(p);
 let state={snapshot:snap,token:p.saveToken,number:1,sequence:1,history:[{number:1,token:p.saveToken,at:p.request.CreatedAt,snapshot:snap,changes:[],historyKey:p.history.HistoryKey}],outcomes:[],initial:p};
 const remaining=committed.filter(j=>j.payload.v!==1);
 const validate=(entry,current)=>entry.v===2?pcRevisionValidatePayload(entry,current):pcOutcomeValidatePayload(entry,current);
 while(remaining.length){
  const children=remaining.filter(j=>j.payload.previousToken===state.token);
  if(children.length!==1)throw Error("Disconnected or branched save journal. Manual review required.");
  const entry=children[0],plan=validate(entry.payload,state);
  remaining.splice(remaining.indexOf(entry),1);
  if(plan.v===2)state={...state,snapshot:plan.after,token:plan.saveToken,number:plan.revisionNumber,sequence:state.sequence+1,history:[...state.history,{number:plan.revisionNumber,token:plan.saveToken,at:plan.createdAt,snapshot:plan.after,changes:plan.changes,historyKey:plan.history.HistoryKey}]};
  else state={...state,snapshot:plan.after,token:plan.saveToken,sequence:state.sequence+1,outcomes:[...state.outcomes,{action:plan.action,date:plan.date,reason:plan.reason,notes:plan.notes,scenario:plan.scenario,from:plan.history.PreviousValue,to:plan.history.NewValue,token:plan.saveToken,at:plan.createdAt,historyKey:plan.history.HistoryKey,revisionNumber:plan.revisionNumber}]};
 }
 if(pending.length){const target=validate(pending[0].payload,state);state.pending=target;}
 return state;
}
function pcRevisionVerifyRegister(db,state){
 const list=pcDbRecords(db.tblIDRegister).filter(r=>r.RequestID===state.snapshot.request.RequestID);
 if(list.length!==1||list[0].State!=="ISSUED"||list[0].RequestKey!==state.snapshot.request.RequestKey||list[0].SaveToken!==state.initial.saveToken||list[0].SequenceNumber!==state.initial.register.SequenceNumber||list[0].SalespersonCode!==state.initial.register.SalespersonCode)throw Error("The original commercial ID registration is not verified.");
}
function pcRevisionRelevantDb(db,snapshot){
 const request=snapshot.request,arr=snapshot.arrangement,scenarioKeys=new Set(snapshot.scenarios.map(s=>s.ScenarioKey));
 return {
  tblRequests:pcDbRecords(db.tblRequests).filter(r=>r.RequestKey===request.RequestKey||pcDbCode(r.RequestID)===pcDbCode(request.RequestID)),
  tblArrangements:pcDbRecords(db.tblArrangements).filter(a=>a.RequestKey===request.RequestKey||a.ArrangementKey===arr.ArrangementKey),
  tblScenarios:pcDbRecords(db.tblScenarios).filter(s=>s.RequestKey===request.RequestKey||s.ArrangementKey===arr.ArrangementKey||scenarioKeys.has(s.ScenarioKey)),
  tblRoomLines:pcDbRecords(db.tblRoomLines).filter(r=>r.ArrangementKey===arr.ArrangementKey||scenarioKeys.has(r.ScenarioKey)||snapshot.rooms.some(x=>x.RoomLineKey===r.RoomLineKey))
 };
}
function pcRevisionAssertCurrent(db,before,after=before){
 const existing=pcRevisionRelevantDb(db,before),prev=pcRevisionTableState(before),next=pcRevisionTableState(after);
 for(const name of Object.keys(prev)){
  const old=pcRevisionMapByKey(name,prev[name]),target=pcRevisionMapByKey(name,next[name]),actual=pcRevisionMapByKey(name,existing[name]);
  if(actual.size!==old.size||target.size!==old.size)throw Error("Current records no longer match their committed journal: "+name);
  for(const [key,row] of actual)if(!pcRevisionRecordSame(name,row,old.get(key))&&!pcRevisionRecordSame(name,row,target.get(key)))throw Error("Current records no longer match their committed journal: "+name+". No automatic overwrite.");
 }
}
function pcRevisionVerifyHistory(db,state){
 const h=pcDbRecords(db.tblChangeHistory);
 for(const version of [...state.history,...(state.outcomes||[])])if(h.filter(r=>r.HistoryKey===version.historyKey&&r.RequestKey===state.snapshot.request.RequestKey).length!==1)throw Error("Offer revision history record is missing or duplicated.");
}
function pcRevisionFindState(db,id){
 const key=pcDbCode(id);if(!key)throw Error("Enter a Request ID.");
 const matches=pcDbRecords(db.tblRequests).filter(r=>pcDbCode(r.RequestID)===key);
 if(matches.length!==1)throw Error(matches.length?"Duplicate Request ID; manual review required.":"No saved request found: "+key);
 const state=pcRevisionResolveChain(pcDbRecords(db.tblSaveJournal),matches[0].RequestKey);
 pcRevisionVerifyRegister(db,state);pcRevisionAssertCurrent(db,state.snapshot);pcRevisionVerifyHistory(db,state);return state;
}
function pcRevisionResult(state,snapshot=state.snapshot,number=state.number,token=state.token){return {request:snapshot.request,arrangements:[snapshot.arrangement],scenarios:snapshot.scenarios,rooms:snapshot.rooms,revisionNumber:number,revisionToken:token};}
async function pcRevisionFindSavedRequest(id){return await Excel.run(async context=>{await pcVerifyAccommodationWriteContext(context);const state=pcRevisionFindState(await pcDbReadReady(context),id);return pcRevisionResult(state);});}
function pcRevisionTracking(input,fields,oldJSON,reader){
 const previous=reader(input),stored=reader(oldJSON);if(!previous&&!stored&&fields.every(pcDbBlank))return "";
 const base=previous||stored;
 return JSON.stringify({v:1,fields:fields.map((v,i)=>({manual:base?base[i].manual||base[i].last!==v:!pcDbBlank(v),last:pcDbNorm(v)}))});
}
function pcRevisionBuildPlan(input,current,lookups,config,now=pcDbTimestamp(),uuid=pcDbUuid,today=pcDbToday()){
 const before=current.snapshot,after=pcRevisionClone(before),r=after.request,f=input.form;
 if(pcDbCode(f.RequestID)!==pcDbCode(r.RequestID))throw Error("The loaded request ID is immutable. Reload CHANGE INPUT.");
 const salesperson=pcDbActiveLookup(lookups,"tblSalespeople",f.Salesperson,"SalespersonCode","SalespersonName");
 const requestType=pcDbActiveLookup(lookups,"tblRequestTypes",f.RequestType,"RequestTypeCode","RequestTypeName");
 const status=pcDbActiveLookup(lookups,"tblStatuses",f.Status,"StatusCode","StatusName");
 if(salesperson!==r.SalespersonCode||requestType!==r.RequestTypeCode||f.RequestDate!==r.RequestDate)throw Error("Salesperson, request type and original request date are immutable in this revision release.");
 if(status!=="PENDING"||r.StatusCode!=="PENDING"||before.arrangement.StatusCode!=="PENDING")throw Error("This release saves pending revisions only. Confirmation and cancellation are separate operations.");
 if(!pcDbText(f.ClientName).trim()&&!pcDbText(f.GroupName).trim())throw Error("Enter Company / Agency or Group name.");
 if(!pcDbBlank(f.OfferDate)&&(!pcValidStayDate(f.OfferDate)||f.OfferDate<f.RequestDate))throw Error("Offer date must be on or after the request date.");
 for(const name of PC_REV_REQUEST_EDIT){if(name==="ClientTypeCode")r[name]=pcDbActiveLookup(lookups,"tblClientTypes",f.ClientType,"ClientTypeCode","ClientTypeName",false);else if(name==="OfferDate")r[name]=pcDbNorm(f[name]);else r[name]=pcDbText(f[name]);}
 if(!pcRevisionFieldsSame(before.request,r,PC_REV_REQUEST_EDIT))r.UpdatedAt=now;
 if(before.arrangement.GroupName===before.request.GroupName&&r.GroupName!==before.request.GroupName){after.arrangement.GroupName=r.GroupName;after.arrangement.UpdatedAt=now;after.arrangement.UpdatedBy=r.SalespersonCode;after.arrangement.RecordVersion=before.arrangement.RecordVersion+1;}
 const roomRows=new Map();for(const line of input.rooms){const key=line["Room line key"];if(!pcDbIsUuid(key)||roomRows.has(key))throw Error("New, removed or duplicate room lines are not supported in this revision release. Reload the request.");roomRows.set(key,line);}
 if(roomRows.size!==before.rooms.length)throw Error("Adding or removing accommodation lines is not supported in this revision release. Reload the request.");
 const scenarios=new Map(before.scenarios.map(s=>[s.ScenarioKey,s.ScenarioName]));
 after.rooms=before.rooms.map(old=>{
  const line=roomRows.get(old.RoomLineKey);if(!line||line["Component key"]!==old.ComponentKey)throw Error("Room line technical identity changed. Reload the request.");
  if(pcDbCode(line.Scenario)!==pcDbCode(scenarios.get(old.ScenarioKey))||pcDbCode(line["Record stage"])!==pcDbCode(old.RecordStage))throw Error("The scenario or record stage of an existing line cannot be changed here.");
  const lineStatus=pcDbBlank(line["Line status"])?"PENDING":pcDbActiveLookup(lookups,"tblStatuses",line["Line status"],"StatusCode","StatusName");
  if(lineStatus!==old.LineStatus||(old.RecordStage==="Quoted"&&lineStatus!=="PENDING"))throw Error("Component confirmation or cancellation requires a separate workflow.");
  const candidate={...old};
  const room=config.roomTypes.find(x=>pcDbCode(x.RoomName)===pcDbCode(line["Room type"])),basis=pcValidationRateBasis(config,line["Rate basis"]);
  if(!room&&!pcDbBlank(line["Room type"]))throw Error("Unknown room type in revision.");if(!basis&&!pcDbBlank(line["Rate basis"]))throw Error("Unknown rate basis in revision.");
  candidate.RoomCode=room?.RoomCode||"";candidate.RateBasis=basis?.RateBasisCode||"";
  for(const [field,key] of Object.entries(PC_ROOM_DRAFT_FIELDS))if(PC_REV_ROOM_EDIT.includes(key))candidate[key]=pcDbNorm(line[field]);
  const changed=!pcRevisionFieldsSame(old,candidate,PC_REV_ROOM_EDIT);
  if(old.RecordStage!=="Quoted"){
   if(changed)throw Error("The original Requested lines are protected, as are Confirmed lines. Only Quoted lines can be revised in this release.");return old;
  }
  if(changed){candidate.UpdatedAt=now;candidate.DefaultTracking=pcRevisionTracking(line["Default tracking"],PC_QUANTITY_FIELDS.map(n=>pcDbNorm(line[n])),old.DefaultTracking,pcReadDefaultTracking);candidate.RateTracking=pcRevisionTracking(line["Rate tracking"],PC_PRICE_FIELDS.map(n=>pcDbNorm(line[n])),old.RateTracking,pcReadRateTracking);}
  return candidate;
 });
 const changes=pcRevisionChanges(before,after);
 if(!changes.length)return null;
 // When there is a commercial revision, store the current suggested tariff
 // context on quoted lines. Selling prices and manual benefits remain explicit.
 after.rooms=after.rooms.map(next=>{
  if(next.RecordStage!=="Quoted")return next;
  const line=roomRows.get(next.RoomLineKey),calculated={RateYear:line["Rate year"],SeasonCode:line.Season,BracketCode:line["Rate bracket"],SuggestedRORate:line["Suggested RO rate"]};
  const candidate={...next,...Object.fromEntries(Object.entries(calculated).map(([k,v])=>[k,pcDbNorm(v)]))};
  if(!pcRevisionFieldsSame(next,candidate,PC_REV_ROOM_CALCULATED))candidate.UpdatedAt=now;
  return candidate;
 });
 const n=current.number+1,history={HistoryKey:uuid(),RequestKey:r.RequestKey,ArrangementKey:"",ScenarioKey:"",EntityType:"Request",EntityKey:r.RequestKey,ChangeType:"OFFER_REVISION",FieldName:"Offer revision",PreviousValue:pcRevisionRef(current.number),NewValue:pcRevisionRef(n),EffectiveDate:today,ChangeNotes:changes.length+" commercial field change(s); full snapshots retained in save journal.",ChangedBy:r.SalespersonCode,ChangedAt:now};
 const plan={v:2,kind:PC_REV_KIND,saveToken:uuid(),previousToken:current.token,revisionNumber:n,createdAt:now,after,changes,history,assessment:input.assessment||{}};
 return pcRevisionValidatePayload(plan,current);
}
async function pcRevisionReplaceRecord(context,name,before,after){
 if(pcRevisionRecordSame(name,before,after))return;
 const spec=PC_REQUEST_DB_SCHEMA[name],key=before[spec.key],info=await pcDbRead(context,name),matches=info.records.filter(r=>!r.blank&&r.record[spec.key]===key);
 if(matches.length!==1)throw Error("Cannot uniquely identify existing "+name+" record.");
 if(pcRevisionRecordSame(name,matches[0].record,after))return;
 if(!pcRevisionRecordSame(name,matches[0].record,before))throw Error("Existing "+name+" record was modified outside the prepared revision; no overwrite.");
 const target=info.body.getRow(matches[0].i);target.load("values,formulas");await context.sync();
 if(!pcDbSame(target.values[0],pcDbArray(name,before))||target.formulas[0].some(pcIsFormula))throw Error("Existing "+name+" record changed during revision preflight.");
 target.values=[pcDbArray(name,after)];await context.sync();
 const check=await pcDbRead(context,name),verified=check.records.filter(x=>!x.blank&&x.record[spec.key]===key);
 if(verified.length!==1||!pcRevisionRecordSame(name,verified[0].record,after))throw Error("Revision write verification failed: "+name);
}
async function pcRevisionExecutePlan(context,plan){
 const db=await pcDbReadReady(context),rows=pcDbRecords(db.tblSaveJournal),pending=rows.filter(j=>j.State!=="COMMITTED");
 if(pending.length!==1||pending[0].SaveToken!==plan.saveToken)throw Error("The prepared revision journal is not uniquely pending.");
 const chain=pcRevisionResolveChain(rows,plan.after.request.RequestKey,true);
 if(!chain.pending||!pcDbSame(chain.pending,plan))throw Error("Prepared revision payload no longer matches the original journal.");
 pcRevisionVerifyRegister(db,chain);pcRevisionVerifyHistory(db,chain);pcRevisionAssertCurrent(db,chain.snapshot,plan.after);
 const prev=pcRevisionTableState(chain.snapshot),next=pcRevisionTableState(plan.after);
 for(const name of Object.keys(prev)){const target=pcRevisionMapByKey(name,next[name]);for(const record of prev[name])await pcRevisionReplaceRecord(context,name,record,target.get(record[PC_REQUEST_DB_SCHEMA[name].key]));}
 await pcDbInsertRecord(context,"tblChangeHistory",plan.history);
 const check=await pcDbReadReady(context);pcRevisionAssertCurrent(check,plan.after);pcRevisionVerifyRegister(check,chain);
 if(pcDbRecords(check.tblChangeHistory).filter(h=>pcRevisionRecordSame("tblChangeHistory",h,plan.history)).length!==1)throw Error("Revision history verification failed.");
 await pcDbUpdateState(context,"tblSaveJournal",plan.saveToken,"COMMITTED","Offer revision verified: "+pcRevisionRef(plan.revisionNumber));
 const committed=pcRevisionFindState(await pcDbReadReady(context),plan.after.request.RequestID);if(committed.token!==plan.saveToken||committed.number!==plan.revisionNumber)throw Error("Committed revision could not be verified. Reload the request before continuing.");
 return plan;
}
async function pcRevisionDraftContext(context){
 const source=await pcVerifyAccommodationWriteContext(context),sheet=context.workbook.worksheets.getItemOrNullObject(PC_CHANGE_TITLE);await context.sync();
 if(sheet.isNullObject)throw Error("Load a saved request into CHANGE INPUT first.");
 const title=sheet.getRange("B2"),label=sheet.getRange("B4"),marker=sheet.getRange("AS35:AV35"),table=sheet.tables.getItemOrNullObject(PC_CHANGE_TABLE);
 title.load("values");label.load("values");marker.load("values,formulas");await context.sync();
 if(table.isNullObject||title.values[0][0]!==PC_CHANGE_TITLE||label.values[0][0]!==PC_CHANGE_LABEL)throw Error("CHANGE INPUT has not been loaded using the revision-enabled release. Reload it first.");
 const header=table.getHeaderRowRange();header.load("values");await context.sync();if(!pcDbHeadersMatch(header.values[0],PC_WORKSPACE_HEADERS))throw Error("CHANGE INPUT accommodation table schema does not match the approved layout.");
 const m=marker.values[0];if(m[0]!=="Loaded revision token"||!pcDbIsUuid(m[1])||m[2]!=="Loaded revision"||!Number.isSafeInteger(m[3])||m[3]<1||marker.formulas[0].some(pcIsFormula))throw Error("CHANGE INPUT has no valid loaded revision token. Reload the request first.");
 return {sheet,table,config:source.config,changeDraft:true,token:m[1],number:m[3]};
}
async function pcRevisionSetMarker(context,sheet,token,number){
 const range=sheet.getRange("AS35:AV35");range.load("values,formulas");await context.sync();const m=range.values[0];
 const recognized=m.every(pcDbBlank)||(m[0]==="Loaded revision token"&&m[2]==="Loaded revision");
 if(!recognized||range.formulas[0].some(pcIsFormula))throw Error("CHANGE INPUT technical marker space is occupied. No metadata overwritten.");
 const target=["Loaded revision token",token,"Loaded revision",number];range.values=[target];await context.sync();range.load("values");await context.sync();if(!pcDbSame(range.values[0],target))throw Error("Loaded revision marker could not be verified.");
}
async function pcSaveProjectCOfferRevision(){
 if(PC_ACCOMMODATION_STATE.eventRegistration)throw Error("Stop accommodation monitoring first.");
 let journalStarted=false;
 try{return await Excel.run(async context=>{
  const verified=await pcRevisionDraftContext(context),db=await pcDbReadReady(context);
  if(pcDbRecords(db.tblSaveJournal).some(j=>j.State!=="COMMITTED"))throw Error("An interrupted save exists. Use Resume Interrupted Save first.");
  const input=await pcDbCaptureInput(context,verified),lookups=await pcDbReadLookups(context),chain=pcRevisionFindState(db,input.form.RequestID);
  if(chain.token!==verified.token||chain.number!==verified.number)throw Error("This draft is based on an older saved revision. Reload the latest request before saving.");
  const plan=pcRevisionBuildPlan(input,chain,lookups,verified.config);
  if(!plan)return {noChanges:true,id:input.form.RequestID,number:chain.number};
  const latest=await pcDbCaptureInput(context,verified);
  if(latest.signature!==input.signature||latest.form.RequestID!==input.form.RequestID)throw Error("The draft changed during save preparation; retry.");
  const marker=verified.sheet.getRange("AS35:AV35");marker.load("values");await context.sync();if(marker.values[0][1]!==chain.token||marker.values[0][3]!==chain.number)throw Error("The loaded revision changed during save preparation.");
  journalStarted=true;await pcDbInsertRecord(context,"tblSaveJournal",{SaveToken:plan.saveToken,RequestKey:plan.after.request.RequestKey,RequestID:plan.after.request.RequestID,State:"PREPARED",PayloadJSON:JSON.stringify(plan),CreatedAt:plan.createdAt,UpdatedAt:plan.createdAt,Notes:"Offer revision "+pcRevisionRef(plan.revisionNumber)});
  await pcRevisionExecutePlan(context,plan);
  let markerUpdated=false;try{const current=await pcDbCaptureInput(context,verified);if(current.signature===input.signature&&current.form.RequestID===input.form.RequestID){await pcRevisionSetMarker(context,verified.sheet,plan.saveToken,plan.revisionNumber);markerUpdated=true;}}catch(_){/* committed revision remains valid; reload the draft */}
  return {revision:plan,markerUpdated};
 });}catch(error){if(journalStarted)throw Error((error.message||String(error))+"\n\nA revision journal may already exist. Use Resume Interrupted Save before trying again.");throw error;}
}
function pcFormatOfferRevisionSave(result){
 if(result.noChanges)return "NO COMMERCIAL CHANGES\n\nRequest: "+result.id+"\nCurrent revision: "+pcRevisionRef(result.number)+"\nNo new revision or commercial ID generated.";
 const p=result.revision;return "OFFER REVISION SAVED AND VERIFIED\n\nRequest ID: "+p.after.request.RequestID+"\nRevision: "+pcRevisionRef(p.revisionNumber)+"\nPrevious revision: "+pcRevisionRef(p.revisionNumber-1)+"\nCommercial changes: "+p.changes.length+"\nAccommodation lines: "+p.after.rooms.length+"\n\nOriginal offer and earlier versions preserved. No new commercial ID issued.\n\n"+(result.markerUpdated?"CHANGE INPUT now references the saved revision.":"Reload CHANGE INPUT before saving another revision.");
}
async function pcViewProjectCOfferHistory(id,revision){return await Excel.run(async context=>{
 await pcVerifyAccommodationWriteContext(context);const state=pcRevisionFindState(await pcDbReadReady(context),id),requested=String(revision??"").trim().toUpperCase();
 if(requested){const match=requested.match(/^R?(\d+)$/);const entry=match&&state.history.find(h=>h.number===Number(match[1]));if(!entry)throw Error("Offer revision not found: "+requested);return "HISTORICAL OFFER — "+pcRevisionRef(entry.number)+"\n\n"+pcFormatSavedRequest(pcRevisionResult(state,entry.snapshot,entry.number,entry.token));}
 const lines=["OFFER HISTORY — "+state.snapshot.request.RequestID,"","Current revision: "+pcRevisionRef(state.number),""];
 for(const entry of state.history){lines.push(pcRevisionRef(entry.number)+" — "+String(entry.at).slice(0,10)+(entry.number===state.number?" (current)":""));if(!entry.changes.length)lines.push("Initial saved request");else for(const c of entry.changes)lines.push(c.entity+" / "+c.field+": "+(pcDbBlank(c.from)?"(blank)":c.from)+" → "+(pcDbBlank(c.to)?"(blank)":c.to));lines.push("");}
 if(state.outcomes.length){
  lines.push("COMMERCIAL OUTCOMES","");
  for(const entry of state.outcomes){lines.push(pcDbDateText(entry.date)+" — "+pcOutcomeLabel(entry.action)+" ("+pcRevisionRef(entry.revisionNumber)+")",entry.from+" → "+entry.to);if(entry.scenario)lines.push("Scenario: "+entry.scenario);if(entry.reason)lines.push("Reason: "+entry.reason);if(entry.notes)lines.push("Notes: "+entry.notes);lines.push("");}
 }
 return lines.join("\n")+"Read-only history. No worksheet data modified.";
 });}

/* Quoted-only CHANGE INPUT automation. A saved selling price is a
   commercial commitment, so existing nonblank prices are locked by default.
   Explicit selected-row reset remains available. */
function pcRevisionProtectPriceInput(input){
 const current=PC_PRICE_FIELDS.map(f=>pcDbNorm(input[f])),previous=pcReadRateTracking(input[PC_RATE_TRACKING]);
 return {...input,[PC_RATE_TRACKING]:JSON.stringify({v:1,fields:current.map((v,i)=>({manual:!pcDbBlank(v)||Boolean(previous&&(previous[i].manual||previous[i].last!==v)),last:v}))})};
}
function pcRevisionIsQuotedRow(headers,row){const status=headers.indexOf("Line status");return pcDbCode(row[headers.indexOf("Record stage")])==="QUOTED"&&pcDbIsUuid(row[headers.indexOf("Room line key")])&&(status<0||["PENDING","OFFER/PENDING",""].includes(pcDbCode(row[status])));}
async function pcRevisionAssertQuotedSelected(context,verified,selected){
 if(!verified.changeDraft)return;
 const body=verified.table.getDataBodyRange(),header=verified.table.getHeaderRowRange(),intersection=selected.getIntersectionOrNullObject(body);
 header.load("values");body.load("values,rowIndex");await context.sync();
 if(intersection.isNullObject)throw Error("Select one existing quoted room row in CHANGE INPUT.");
 intersection.load("rowIndex,rowCount");await context.sync();
 if(intersection.rowCount!==1||!pcRevisionIsQuotedRow(header.values[0],body.values[intersection.rowIndex-body.rowIndex]))throw Error("Only existing Quoted room lines can be recalculated; Requested lines remain protected.");
}
async function pcReconcileChangeDraft(context,verified,changedRange){
 const table=verified.table,body=table.getDataBodyRange(),header=table.getHeaderRowRange(),inter=changedRange.getIntersectionOrNullObject(body);header.load("values");body.load("values,rowIndex,rowCount");await context.sync();if(inter.isNullObject)return null;
 inter.load("rowIndex,rowCount");await context.sync();const indices=[];for(let i=inter.rowIndex-body.rowIndex;i<inter.rowIndex-body.rowIndex+inter.rowCount;i++)if(pcRevisionIsQuotedRow(header.values[0],body.values[i]))indices.push(i);
 if(!indices.length)return null;
 const results=[];for(const i of indices){const rowIntersection=changedRange.getIntersectionOrNullObject(body.getRow(i));await context.sync();if(!rowIntersection.isNullObject){const r=await pcReconcileAccommodationRange(context,verified,rowIntersection);if(r)results.push(r);}}
 const pricing=await pcReconcileRoomPricing(context,verified,changedRange,false,Boolean(results.length));if(!results.length&&!pricing)return null;
 return {affectedFields:[...new Set([...results.flatMap(r=>r.affectedFields),...(pricing?.affectedFields||[])])],reconciledRows:results.flatMap(r=>r.reconciledRows),pricingRows:pricing?.pricingRows||[]};
}
