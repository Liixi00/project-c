/* PROJECT C — Draft workspace and ID administration v0.4.1.1.
   No database record is changed by a workspace operation. */
const PC_WORKSPACE_HEADERS = ["Line","Scenario","Record stage","Room type","Bed configuration","Occupancy","Room quantity","Arrival date","Departure date","Rate basis","Line status","Room nights","Quantity type","Min. room quantity","Max. room quantity","Date flexibility","Adults per room","Children per room","Extra beds per room","Paying BF guests per room","Complimentary rooms","Complimentary BF rooms","Complimentary extra bed rooms","Taxable guests per room","Room notes","Rate year","Season","Rate bracket","Suggested RO rate","Quoted RO rate","Breakfast rate","Extra bed rate","Accommodation VAT","Breakfast VAT","City tax rate","Nights","Total guests","Accommodation revenue","Breakfast revenue","Extra bed revenue","Total gross revenue","Total net revenue","Total city tax","Component key","Room line key","Default tracking","Rate tracking"];
const PC_CHANGE_TITLE="CHANGE INPUT";
const PC_CHANGE_LEGACY_LABEL="PROJECT C — Revision draft (saving not yet enabled)";
const PC_CHANGE_LABEL="PROJECT C — Offer revision draft";
const PC_CHANGE_TABLE="tblChangeInputRooms";
const PC_DRAFT_TEXT_MERGES={RequestID:["D9:F9",1,3],Salesperson:["D10:F10",1,3],RequestType:["D11:F11",1,3],Status:["D14:F14",1,3],ClientName:["J9:M9",1,4],ClientType:["J10:M10",1,4],GroupName:["J11:M11",1,4],ContactName:["J12:M12",1,4],ContactEmail:["J13:M13",1,4],ContactPhone:["J14:M14",1,4],Country:["J15:M15",1,4],GeneralNotes:["B18:M20",3,12]};
const PC_ROOM_DRAFT_FIELDS={"Bed configuration":"BedConfiguration","Occupancy":"Occupancy","Room quantity":"RoomQuantity","Arrival date":"ArrivalDate","Departure date":"DepartureDate","Quantity type":"QuantityType","Min. room quantity":"MinRoomQuantity","Max. room quantity":"MaxRoomQuantity","Date flexibility":"DateFlexibility","Adults per room":"AdultsPerRoom","Children per room":"ChildrenPerRoom","Extra beds per room":"ExtraBedsPerRoom","Paying BF guests per room":"BreakfastPayingGuestsPerRoom","Complimentary rooms":"ComplimentaryRooms","Complimentary BF rooms":"ComplimentaryBreakfastRooms","Complimentary extra bed rooms":"ComplimentaryExtraBedRooms","Taxable guests per room":"TaxableGuestsPerRoom","Room notes":"RoomNotes","Quoted RO rate":"QuotedRORate","Breakfast rate":"BreakfastRate","Extra bed rate":"ExtraBedRate","Accommodation VAT":"AccommodationVATRate","Breakfast VAT":"BreakfastVATRate","City tax rate":"CityTaxRate","Component key":"ComponentKey","Room line key":"RoomLineKey","Default tracking":"DefaultTracking","Rate tracking":"RateTracking"};
function pcWorkspaceBlankForm(){return Object.fromEntries(Object.keys(PC_REQUEST_FORM).map(k=>[k,k==="Status"?"Offer/Pending":""]));}
function pcWorkspaceRoomRows(count){return Array.from({length:count},(_,i)=>({Line:i+1,Scenario:"S01","Record stage":"Quoted"}));}
function pcWorkspaceLookup(lookups,table,code,codeName,displayName){
 if(pcDbBlank(code))return "";
 const matches=lookups[table].records.filter(x=>pcDbCode(x[codeName])===pcDbCode(code));
 if(matches.length!==1)throw Error("Saved code no longer has a unique configuration entry: "+code);
 return matches[0][displayName];
}
function pcWorkspaceBuildDraft(data,config,lookups){
 const r=data.request,form=pcWorkspaceBlankForm();
 for(const field of Object.keys(form))if(Object.hasOwn(r,field))form[field]=pcDbNorm(r[field]);
 form.Salesperson=pcWorkspaceLookup(lookups,"tblSalespeople",r.SalespersonCode,"SalespersonCode","SalespersonName");
 form.RequestType=pcWorkspaceLookup(lookups,"tblRequestTypes",r.RequestTypeCode,"RequestTypeCode","RequestTypeName");
 form.ClientType=pcWorkspaceLookup(lookups,"tblClientTypes",r.ClientTypeCode,"ClientTypeCode","ClientTypeName");
 form.Status=pcWorkspaceLookup(lookups,"tblStatuses",r.StatusCode,"StatusCode","StatusName");
 const scenarioByKey=new Map(data.scenarios.map(s=>[s.ScenarioKey,s]));
 const rows=data.rooms.map((r,i)=>{
  const scenario=scenarioByKey.get(r.ScenarioKey);
  if(!scenario)throw Error("Saved accommodation scenario is missing.");
  const room=config.roomTypes.filter(x=>pcDbCode(x.RoomCode)===pcDbCode(r.RoomCode));
  const rate=config.rateBasis.filter(x=>pcDbCode(x.RateBasisCode)===pcDbCode(r.RateBasis));
  if(!pcDbBlank(r.RoomCode)&&room.length!==1)throw Error("Saved room code unavailable: "+r.RoomCode);
  if(!pcDbBlank(r.RateBasis)&&rate.length!==1)throw Error("Saved rate basis unavailable: "+r.RateBasis);
  const item={Line:r.LineNumber||i+1,Scenario:scenario.ScenarioName,"Record stage":r.RecordStage,"Room type":room[0]?.RoomName||"","Rate basis":rate[0]?.RateBasisName||"","Line status":pcWorkspaceLookup(lookups,"tblStatuses",r.LineStatus,"StatusCode","StatusName")};
  for(const [field,key] of Object.entries(PC_ROOM_DRAFT_FIELDS))item[field]=pcDbNorm(r[key]);
  return item;
 });
 return {form,rows};
}
function pcWorkspaceSourcePlan(headers,values,formulas){
 if(!pcDbHeadersMatch(headers,PC_WORKSPACE_HEADERS))throw Error("Unexpected accommodation table layout. No draft changes were made.");
 const plan=pcBuildRoomLinePlan(headers,values,formulas,0);
 const allowed=new Set([...PC_VALIDATION_FORMULAS,"Line"]);
 if(PC_VALIDATION_FORMULAS.some(h=>!plan.template[headers.indexOf(h)])||plan.template.some((f,i)=>f&&!allowed.has(headers[i])))throw Error("Unexpected formula in an editable accommodation field. No values were cleared.");
 return plan.template;
}
function pcWorkspaceTranslateFormula(formula){return formula?.replace(/\btblInputRooms\b/gi,PC_CHANGE_TABLE)||null;}
function pcWorkspaceColumnData(headers,template,rows,count){
 if(rows.length>count||count<1)throw Error("Not enough room lines in the draft table.");
 const padded=pcWorkspaceRoomRows(count).map((blank,i)=>rows[i]||blank);
 return headers.map((header,i)=>template[i]?null:padded.map(row=>[pcDbNorm(row[header])]));
}
async function pcWorkspaceSnapshot(verified,context){
 const {sheet,table}=verified,body=table.getDataBodyRange(),header=table.getHeaderRowRange();
 const fields=Object.entries(PC_REQUEST_FORM).map(([name,address])=>({name,cell:sheet.getRange(address)}));
 fields.forEach(x=>x.cell.load("values,formulas"));
 header.load("values");body.load("values,formulasR1C1,rowIndex,columnIndex,rowCount,columnCount");
 table.load("showTotals");await context.sync();
 if(table.showTotals)throw Error("Accommodation totals row must be disabled.");
 if(body.rowCount<1||body.rowCount>500)throw Error("Draft accommodation table must have 1–500 rows.");
 if(body.rowIndex!==37||body.columnIndex!==1)throw Error("Accommodation table is not in the agreed location B37:AV.");
 const template=pcWorkspaceSourcePlan(header.values[0],body.values,body.formulasR1C1);
 for(const f of fields)if(pcIsFormula(f.cell.formulas[0][0]))throw Error("Unexpected formula in request field "+f.name+". No draft changes made.");
 return {headers:header.values[0].slice(),values:body.values.map(r=>r.slice()),formulas:body.formulasR1C1.map(r=>r.slice()),template,body,header,fields,count:body.rowCount,form:Object.fromEntries(fields.map(f=>[f.name,pcDbNorm(f.cell.values[0][0])]))};
}
function pcWorkspaceVerifyData(snapshot,expectedForm,expectedColumns,template){
 for(const field of Object.keys(expectedForm))if(snapshot.form[field]!==expectedForm[field])throw Error("Request field verification failed: "+field);
 for(let c=0;c<snapshot.headers.length;c++)for(let r=0;r<snapshot.count;r++){
  if(template[c]){if(snapshot.formulas[r][c]!==template[c])throw Error("Calculated formula verification failed: "+snapshot.headers[c]);}
  else if(pcIsFormula(snapshot.formulas[r][c])||pcDbNorm(snapshot.values[r][c])!==expectedColumns[c][r][0])throw Error("Draft room value verification failed: "+snapshot.headers[c]+" row "+(r+38));
 }
}
function pcWorkspaceDependentPlans(body,headers,rows,config){
 const result=[];
 for(let r=0;r<rows.length;r++){
  const options=pcAccommodationOptions(config,rows[r]["Room type"]||"");
  for(const [name,allowed] of [["Bed configuration",options.beds],["Occupancy",options.occupancies]]){
   const index=headers.indexOf(name);
   const cell=body.getCell(r,index),dv=cell.dataValidation;
   const col=name==="Bed configuration"?"F":"G";
   const rule=allowed.length?{list:{inCellDropDown:true,source:allowed.join(",")}}:{custom:{formula:"=LEN("+col+(r+38)+")=0"}};
   result.push({dv,rule,name,row:r+38});
  }
 }
 return result;
}
function pcWorkspaceApplyDependentRules(plans){for(const p of plans){p.dv.rule=p.rule;p.dv.ignoreBlanks=true;p.dv.errorAlert={showAlert:true,style:"Stop",title:"Invalid accommodation entry",message:"Select a permitted option after choosing a room type."};}}
function pcWorkspaceSameDependentRule(actual,expected){
 if(expected.list)return actual?.list?.source===expected.list.source&&actual.list.inCellDropDown===true;
 return String(actual?.custom?.formula||"").replace(/\$/g,"").toUpperCase()===expected.custom.formula.toUpperCase();
}
async function pcWorkspaceWriteDraft(context,verified,snapshot,form,rows,template,writeFormulas=false){
 const {sheet,table,config}=verified,body=snapshot.body,count=snapshot.count;
 // A final preflight rejects concurrent changes before any value is cleared.
 const latest=await pcWorkspaceSnapshot(verified,context);
 if(latest.count!==count||!pcDbSame(latest.form,snapshot.form)||!pcSameRoomRows(latest.values,latest.formulas,snapshot.values,snapshot.formulas))throw Error("The form changed during preparation. Retry after finishing your edits.");
 const expected=pcWorkspaceColumnData(snapshot.headers,template,rows,count);
 const padded=pcWorkspaceRoomRows(count).map((blank,i)=>rows[i]||blank);
 const dependent=pcWorkspaceDependentPlans(body,snapshot.headers,padded,config);
 for(const f of snapshot.fields){
  // Excel may interpret plus-prefixed phone numbers as formulas. Text format is intentional.
  if(writeFormulas&&PC_DRAFT_TEXT_MERGES[f.name]){const [address,r,c]=PC_DRAFT_TEXT_MERGES[f.name];sheet.getRange(address).numberFormat=Array.from({length:r},()=>Array(c).fill("@"));}
  f.cell.values=[[form[f.name]]];
 }
 for(let c=0;c<snapshot.headers.length;c++){
  const range=table.columns.getItem(snapshot.headers[c]).getDataBodyRange();
  if(template[c]){
   if(writeFormulas)range.formulasR1C1=Array.from({length:count},()=>[template[c]]);
  }else{
   if(writeFormulas&&["Room notes","Component key","Room line key","Default tracking","Rate tracking"].includes(snapshot.headers[c]))range.numberFormat=Array.from({length:count},()=>["@"]);
   range.values=expected[c];
  }
 }
 pcWorkspaceApplyDependentRules(dependent);
 await context.sync();
 for(const p of dependent)p.dv.load("rule,ignoreBlanks");
 await context.sync();
 for(const p of dependent)if(!pcWorkspaceSameDependentRule(p.dv.rule,p.rule)||p.dv.ignoreBlanks!==true)throw Error("Dependent dropdown verification failed: "+p.name+" row "+p.row);
 const check=await pcWorkspaceSnapshot(verified,context);
 pcWorkspaceVerifyData(check,form,expected,template);
 sheet.activate();sheet.getRange("D10").select();await context.sync();
 return {rows:count};
}
// Stage-specific diagnostics: intentionally omit Office.js statement/value
// traces because the form may contain private customer details.
function pcWorkspaceDiagnostic(stage,error){
 const message=error?.message||String(error),code=error?.code||"",location=error?.debugInfo?.errorLocation||"";
 return Error("Step: "+stage+"\n"+message+(code?"\nExcel error code: "+code:"")+(location?"\nExcel operation: "+location:""));
}
async function pcWorkspaceStep(stage,fn){try{return await fn();}catch(error){throw pcWorkspaceDiagnostic(stage,error);}}
function pcWorkspaceTextSensitive(value){
 return typeof value==="string"&&value!==""&&(/^[+@=-]/.test(value)||/^[0-9][0-9.,:/ -]*$/.test(value));
}
// Do not reapply a 2-D number-format matrix to a merged input. Only the
// anchor of a genuinely text-sensitive cell may need a text format.
async function pcWorkspaceSetChangeFields(context,snap,form){
 const changed=snap.fields.filter(f=>snap.form[f.name]!==form[f.name]);
 for(const f of changed)if(!["RequestDate","OfferDate"].includes(f.name)&&pcWorkspaceTextSensitive(form[f.name]))f.cell.load("numberFormat");
 await context.sync();
 for(const f of changed)if(!["RequestDate","OfferDate"].includes(f.name)&&pcWorkspaceTextSensitive(form[f.name])&&f.cell.numberFormat[0][0]!=="@")f.cell.numberFormat=[["@"]];
 await context.sync();
 for(const f of changed)f.cell.values=[[form[f.name]]];
 await context.sync();
}
async function pcWorkspaceWriteChangeDraft(context,verified,snapshot,form,rows,template){
 const {table,config}=verified,count=snapshot.count;
 const latest=await pcWorkspaceStep("Preflight existing draft values",()=>pcWorkspaceSnapshot(verified,context));
 if(latest.count!==count||!pcDbSame(latest.form,snapshot.form)||!pcSameRoomRows(latest.values,latest.formulas,snapshot.values,snapshot.formulas))throw Error("The form changed during preparation. Retry after finishing your edits.");
 const expected=pcWorkspaceColumnData(snapshot.headers,template,rows,count);
 const padded=pcWorkspaceRoomRows(count).map((blank,i)=>rows[i]||blank);
 const dependent=pcWorkspaceDependentPlans(latest.body,snapshot.headers,padded,config);
 await pcWorkspaceStep("Write client and request information",()=>pcWorkspaceSetChangeFields(context,latest,form));
 // Excel's copied table already has the desired formats. Leave those alone.
 // Write only columns whose input values actually differ from the saved plan.
 await pcWorkspaceStep("Write accommodation input values",async()=>{
  for(let c=0;c<snapshot.headers.length;c++)if(!template[c]&&expected[c].some((v,r)=>v[0]!==pcDbNorm(latest.values[r][c])))table.columns.getItem(snapshot.headers[c]).getDataBodyRange().values=expected[c];
  await context.sync();
 });
 // Most copied formulas already refer to the renamed change table. They
 // must not be rewritten as a whole-column R1C1 array unnecessarily.
 for(let c=0;c<snapshot.headers.length;c++)if(template[c]){
  const different=latest.formulas.map((r,i)=>r[c]!==template[c]?i:-1).filter(i=>i>=0);
  if(different.length)await pcWorkspaceStep("Repair calculated formula: "+snapshot.headers[c],async()=>{
   for(const r of different)latest.body.getCell(r,c).formulasR1C1=[[template[c]]];
   await context.sync();
  });
 }
 await pcWorkspaceStep("Read dependent dropdowns",async()=>{for(const p of dependent)p.dv.load("rule,ignoreBlanks,errorAlert");await context.sync();});
 const changedRules=dependent.filter(p=>!pcWorkspaceSameDependentRule(p.dv.rule,p.rule)||p.dv.ignoreBlanks!==true||!p.dv.errorAlert?.showAlert||String(p.dv.errorAlert.style).toLowerCase()!=="stop");
 if(changedRules.length)await pcWorkspaceStep("Update dependent dropdowns",async()=>{pcWorkspaceApplyDependentRules(changedRules);await context.sync();});
 await pcWorkspaceStep("Verify dependent dropdowns",async()=>{
  for(const p of dependent)p.dv.load("rule,ignoreBlanks");await context.sync();
  for(const p of dependent)if(!pcWorkspaceSameDependentRule(p.dv.rule,p.rule)||p.dv.ignoreBlanks!==true)throw Error("Dependent dropdown verification failed: "+p.name+" row "+p.row);
 });
 await pcWorkspaceStep("Verify all loaded request and room values",async()=>{
  const check=await pcWorkspaceSnapshot(verified,context);pcWorkspaceVerifyData(check,form,expected,template);
 });
 return {rows:count};
}
async function pcActivateProjectCChangeDraft(){
 return await pcWorkspaceStep("Activate CHANGE INPUT worksheet",()=>Excel.run(async context=>{
  const sheet=context.workbook.worksheets.getItemOrNullObject(PC_CHANGE_TITLE);await context.sync();
  if(sheet.isNullObject)throw Error("Load a saved request using the Request Database section first.");
  // Activation is intentionally isolated from data writes and does not rely
  // on selecting a merged range, which is not supported on every Excel host.
  sheet.activate();await context.sync();
  const active=context.workbook.worksheets.getActiveWorksheet();active.load("name");await context.sync();
  if(active.name!==PC_CHANGE_TITLE)throw Error("Excel did not activate CHANGE INPUT. Select its worksheet tab manually.");
  return true;
 }));
}
async function pcWorkspaceNoPending(context){
 const db=await pcDbReadReady(context);
 if(pcDbRecords(db.tblSaveJournal).some(j=>j.State!=="COMMITTED"))throw Error("An interrupted save exists. Resume Interrupted Save before changing the draft.");
 return db;
}
async function pcStartProjectCNewDraft(){
 if(PC_ACCOMMODATION_STATE.eventRegistration)throw Error("Stop accommodation monitoring first.");
 return await Excel.run(async context=>{
  const verified=await pcVerifyAccommodationWriteContext(context);await pcWorkspaceNoPending(context);
  const original=await pcWorkspaceSnapshot(verified,context);
  const result=await pcWorkspaceWriteDraft(context,verified,original,pcWorkspaceBlankForm(),pcWorkspaceRoomRows(original.count),original.template);
  return {...result,previousID:original.form.RequestID};
 });
}
async function pcWorkspaceExpandChangeTable(context,verified,required,template){
 const {sheet,table}=verified;
 let snapshot=await pcWorkspaceSnapshot(verified,context);
 if(required<=snapshot.count)return snapshot;
 if(required>500)throw Error("More than 500 saved room lines; automatic draft loading is blocked.");
 const destination=sheet.getRangeByIndexes(37+snapshot.count,1,required-snapshot.count,snapshot.headers.length);
 destination.load("values,formulas");const merges=destination.getMergedAreasOrNullObject();await context.sync();
 if(!merges.isNullObject||destination.values.some((row,r)=>row.some((v,c)=>!pcIsBlankCell(v,destination.formulas[r][c]))))throw Error("The space beneath CHANGE INPUT is occupied. No rows were shifted.");
 const validation=[];for(let c=0;c<snapshot.headers.length;c++){
  if(template[c]||["Bed configuration","Occupancy"].includes(snapshot.headers[c]))continue;
  const dv=snapshot.body.getCell(0,c).dataValidation;dv.load("rule,ignoreBlanks,errorAlert,prompt");validation.push({c,dv});
 }
 await context.sync();
 // Precompute translated validation rules before altering worksheet geometry.
 const rules=[];for(let r=snapshot.count;r<required;r++)for(const p of validation)rules.push({r,c:p.c,rule:pcCopyValidationRule(p.dv.rule,r),ignoreBlanks:p.dv.ignoreBlanks,errorAlert:p.dv.errorAlert,prompt:p.dv.prompt});
 table.resize(sheet.getRangeByIndexes(36,1,required+1,snapshot.headers.length));await context.sync();
 const body=table.getDataBodyRange();body.load("values,formulasR1C1,rowCount");await context.sync();
 if(body.rowCount!==required||!pcSameRoomRows(body.values,body.formulasR1C1,snapshot.values,snapshot.formulas))throw Error("Change table expansion could not be verified.");
 for(let r=snapshot.count;r<required;r++){
  const target=body.getRow(r);target.copyFrom(body.getRow(0),"Formats");
  for(let c=0;c<snapshot.headers.length;c++){
   if(template[c])target.getCell(0,c).formulasR1C1=[[template[c]]];
   else if(!pcIsBlankCell(body.values[r][c],body.formulasR1C1[r][c]))throw Error("Excel inserted an unexpected value in the expanded draft.");
  }
 }
 for(const p of rules){const dv=body.getCell(p.r,p.c).dataValidation;if(p.rule){dv.rule=p.rule;if(typeof p.ignoreBlanks==="boolean")dv.ignoreBlanks=p.ignoreBlanks;if(p.errorAlert)dv.errorAlert=p.errorAlert;if(p.prompt)dv.prompt=p.prompt;}else dv.clear();}
 await context.sync();return await pcWorkspaceSnapshot(verified,context);
}
async function pcOpenProjectCChangeDraft(id){
 if(PC_ACCOMMODATION_STATE.eventRegistration)throw Error("Stop accommodation monitoring first.");
 // This verifier reads the committed database independently. No DB writes.
 const data=await pcWorkspaceStep("Read committed request",()=>pcFindProjectCSavedRequest(id));
 return await Excel.run(async context=>{
  const source=await pcWorkspaceStep("Verify workbook and OFFER INPUT",()=>pcVerifyAccommodationWriteContext(context));await pcWorkspaceStep("Check save journal",()=>pcWorkspaceNoPending(context));
  const original=await pcWorkspaceStep("Read OFFER INPUT formulas and data",()=>pcWorkspaceSnapshot(source,context)),lookups=await pcWorkspaceStep("Read configuration lookups",()=>pcDbReadLookups(context));
  const draft=await pcWorkspaceStep("Map saved request to draft",()=>pcWorkspaceBuildDraft(data,source.config,lookups));
  if(draft.rows.length>500)throw Error("Too many saved room lines for the draft.");
  let sheet=context.workbook.worksheets.getItemOrNullObject(PC_CHANGE_TITLE),created=false;
  await pcWorkspaceStep("Locate CHANGE INPUT",()=>context.sync());let table;
  if(sheet.isNullObject){
   await pcWorkspaceStep("Create and label CHANGE INPUT",async()=>{
   if(!Office.context.requirements.isSetSupported("ExcelApi","1.7"))throw Error("Copying the form requires ExcelApi 1.7 or later.");
   source.sheet.tables.load("items/name");await context.sync();
   if(source.sheet.tables.items.length!==1)throw Error("OFFER INPUT contains unexpected tables. No sheet copied.");
   sheet=source.sheet.copy("After",source.sheet);sheet.name=PC_CHANGE_TITLE;
   await context.sync();sheet.tables.load("items/name");await context.sync();
   if(sheet.tables.items.length!==1)throw Error("The copied worksheet does not contain exactly one accommodation table. Inspect it before retrying.");
   table=sheet.tables.items[0];table.name=PC_CHANGE_TABLE;
   sheet.getRange("B2").values=[[PC_CHANGE_TITLE]];sheet.getRange("B4").values=[[PC_CHANGE_LABEL]];
   await context.sync();created=true;
   });
  }else{
   await pcWorkspaceStep("Verify existing CHANGE INPUT identity",async()=>{
   const title=sheet.getRange("B2"),label=sheet.getRange("B4");title.load("values");label.load("values");sheet.tables.load("items/name");await context.sync();
   if(title.values[0][0]!==PC_CHANGE_TITLE||![PC_CHANGE_LABEL,PC_CHANGE_LEGACY_LABEL].includes(label.values[0][0])||sheet.tables.items.length!==1||sheet.tables.items[0].name!==PC_CHANGE_TABLE)throw Error("Existing CHANGE INPUT is not recognized as a Project C revision draft. No content overwritten.");
   table=sheet.tables.items[0];
   });
  }
  const verified={sheet,table,config:source.config};
  if(typeof pcRevisionSetMarker==="function"){await pcWorkspaceStep("Invalidate prior draft revision marker",()=>pcRevisionSetMarker(context,sheet,"LOADING",0));}
  const template=original.template.map(pcWorkspaceTranslateFormula);
  let snap=await pcWorkspaceStep("Read CHANGE INPUT layout",()=>pcWorkspaceSnapshot(verified,context));
  // Copied formulas may be renamed differently by Excel; derive the authoritative template from OFFER INPUT.
  if(snap.template.some((f,i)=>Boolean(f)!==Boolean(template[i])))throw Error("The copied draft formula layout does not match OFFER INPUT.");
  snap=await pcWorkspaceStep("Check draft room-line capacity",()=>pcWorkspaceExpandChangeTable(context,verified,Math.max(draft.rows.length,1),snap.template));
  await pcWorkspaceWriteChangeDraft(context,verified,snap,draft.form,draft.rows,template);
  // Verify original worksheet input/formulas are unchanged (formula results may recalculate).
  const after=await pcWorkspaceStep("Verify OFFER INPUT unchanged",()=>pcWorkspaceSnapshot(source,context));
  if(after.count!==original.count||!pcDbSame(after.form,original.form)||!pcSameRoomRows(after.values,after.formulas,original.values,original.formulas))throw Error("Original OFFER INPUT changed during load. Review the workbook before continuing.");
  if(typeof pcRevisionSetMarker==="function"){
   await pcWorkspaceStep("Attach verified revision marker",async()=>{if(!pcDbIsUuid(data.revisionToken)||!Number.isSafeInteger(data.revisionNumber))throw Error("The saved revision reference is missing.");await pcRevisionSetMarker(context,sheet,data.revisionToken,data.revisionNumber);sheet.getRange("B4").values=[[PC_CHANGE_LABEL]];await context.sync();});
  }
  return {id:data.request.RequestID,rooms:draft.rows.length,created,revisionNumber:data.revisionNumber||1,status:data.request.StatusCode,arrangementStatus:data.arrangements[0]?.StatusCode};
 });
}
async function pcWorkspaceReadCounters(context){
 await pcVerifyAccommodationWriteContext(context);
 const lookups=await pcDbReadLookups(context),db=await pcDbReadReady(context),legacy=await pcDbLegacyMaximums(context);
 const people=lookups.tblSalespeople.records.filter(p=>pcDbCode(p.SalespersonCode));
 return {people,legacy,requests:pcDbRecords(db.tblRequests),register:pcDbRecords(db.tblIDRegister),journals:pcDbRecords(db.tblSaveJournal)};
}
function pcWorkspaceCounterReport(state){
 return state.people.map(p=>{const code=pcDbCode(p.SalespersonCode);const next=pcDbNextID(code,"",state.legacy,state.people,state.requests,state.register,state.journals);return {code,name:p.SalespersonName,configured:pcDbBlank(p.LastIssuedNumber)?0:Number(p.LastIssuedNumber),minimum:next.number-1,next:next.id,active:pcDbCode(p.Active)==="YES"};});
}
async function pcShowProjectCIDCounters(){return await Excel.run(async context=>pcWorkspaceCounterReport(await pcWorkspaceReadCounters(context)));}
function pcWorkspaceCounterUpdatePlan(state,rawCode,rawNumber){
 const code=pcDbCode(rawCode),str=String(rawNumber??"").trim();
 if(!/^\d+$/.test(str)||!Number.isSafeInteger(Number(str)))throw Error("Enter a whole last-issued number (for example 114).");
 const number=Number(str),row=pcWorkspaceCounterReport(state).find(p=>p.code===code);
 if(!row||!row.active)throw Error("Choose an active two-letter salesperson code.");
 if(state.journals.some(j=>j.State!=="COMMITTED"))throw Error("Resume interrupted saves before changing counters.");
 if(number<row.minimum)throw Error("Counter cannot be lower than "+row.minimum+". Previously issued IDs must not be reused.");
 if(!Number.isSafeInteger(number+1))throw Error("ID sequence exhausted.");
 return {code,number,old:row.configured,next:code+String(number+1).padStart(3,"0")};
}
async function pcUpdateProjectCIDCounter(code,number){
 if(PC_ACCOMMODATION_STATE.eventRegistration)throw Error("Stop accommodation monitoring first.");
 return await Excel.run(async context=>{
  const plan=pcWorkspaceCounterUpdatePlan(await pcWorkspaceReadCounters(context),code,number);
  await pcDbSetCounter(context,plan.code,plan.number);
  const after=pcWorkspaceCounterReport(await pcWorkspaceReadCounters(context)).find(r=>r.code===plan.code);
  if(!after||after.configured!==plan.number||after.minimum!==plan.number)throw Error("Updated ID counter could not be verified. Review before saving a request.");
  return plan;
 });
}
