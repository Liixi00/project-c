/* PROJECT C request database schema verified against the supplied development workbook. */
const PC_REQUEST_DB_SCHEMA = {
  "tblRequests": {
    "sheet": "DB_REQUESTS",
    "key": "RequestKey",
    "base": [
      "RequestKey",
      "RequestID",
      "SalespersonCode",
      "ClientName",
      "ClientTypeCode",
      "GroupName",
      "ContactName",
      "ContactEmail",
      "ContactPhone",
      "Country",
      "RequestTypeCode",
      "StatusCode",
      "LostReasonCode",
      "StatusDetails",
      "RequestDate",
      "OfferDate",
      "ConfirmationDate",
      "LostDate",
      "CancellationDate",
      "GeneralNotes",
      "CreatedAt",
      "UpdatedAt"
    ],
    "headers": [
      "RequestKey",
      "RequestID",
      "SalespersonCode",
      "ClientName",
      "ClientTypeCode",
      "GroupName",
      "ContactName",
      "ContactEmail",
      "ContactPhone",
      "Country",
      "RequestTypeCode",
      "StatusCode",
      "LostReasonCode",
      "StatusDetails",
      "RequestDate",
      "OfferDate",
      "ConfirmationDate",
      "LostDate",
      "CancellationDate",
      "GeneralNotes",
      "CreatedAt",
      "UpdatedAt"
    ]
  },
  "tblScenarios": {
    "sheet": "DB_ALTERNATIVES",
    "key": "ScenarioKey",
    "base": [
      "ScenarioKey",
      "RequestKey",
      "ScenarioNumber",
      "ScenarioName",
      "ScenarioState",
      "IsPrimary",
      "RequestedStartDate",
      "RequestedEndDate",
      "DateFlexibility",
      "ScenarioNotes",
      "CreatedAt",
      "UpdatedAt"
    ],
    "headers": [
      "ScenarioKey",
      "RequestKey",
      "ScenarioNumber",
      "ScenarioName",
      "ScenarioState",
      "IsPrimary",
      "RequestedStartDate",
      "RequestedEndDate",
      "DateFlexibility",
      "ScenarioNotes",
      "CreatedAt",
      "UpdatedAt",
      "ArrangementKey"
    ]
  },
  "tblRoomLines": {
    "sheet": "DB_ROOMS",
    "key": "RoomLineKey",
    "base": [
      "RoomLineKey",
      "ScenarioKey",
      "LineNumber",
      "RecordStage",
      "LineStatus",
      "RoomCode",
      "BedConfiguration",
      "Occupancy",
      "ArrivalDate",
      "DepartureDate",
      "DateFlexibility",
      "RoomQuantity",
      "QuantityType",
      "AdultsPerRoom",
      "ChildrenPerRoom",
      "RateBasis",
      "ExtraBedsPerRoom",
      "BreakfastPayingGuestsPerRoom",
      "ComplimentaryRooms",
      "RateYear",
      "SeasonCode",
      "BracketCode",
      "SuggestedRORate",
      "QuotedRORate",
      "ExtraBedRate",
      "BreakfastRate",
      "AccommodationVATRate",
      "BreakfastVATRate",
      "CityTaxRate",
      "TaxableGuestsPerRoom",
      "RoomNotes",
      "CreatedAt",
      "UpdatedAt",
      "ComponentKey",
      "MinRoomQuantity",
      "MaxRoomQuantity",
      "ComplimentaryBreakfastRooms",
      "ComplimentaryExtraBedRooms",
      "ConfirmationDate",
      "LostDate",
      "LostReasonCode",
      "CancellationDate",
      "StatusDetails"
    ],
    "headers": [
      "RoomLineKey",
      "ScenarioKey",
      "LineNumber",
      "RecordStage",
      "LineStatus",
      "RoomCode",
      "BedConfiguration",
      "Occupancy",
      "ArrivalDate",
      "DepartureDate",
      "DateFlexibility",
      "RoomQuantity",
      "QuantityType",
      "AdultsPerRoom",
      "ChildrenPerRoom",
      "RateBasis",
      "ExtraBedsPerRoom",
      "BreakfastPayingGuestsPerRoom",
      "ComplimentaryRooms",
      "RateYear",
      "SeasonCode",
      "BracketCode",
      "SuggestedRORate",
      "QuotedRORate",
      "ExtraBedRate",
      "BreakfastRate",
      "AccommodationVATRate",
      "BreakfastVATRate",
      "CityTaxRate",
      "TaxableGuestsPerRoom",
      "RoomNotes",
      "CreatedAt",
      "UpdatedAt",
      "ComponentKey",
      "MinRoomQuantity",
      "MaxRoomQuantity",
      "ComplimentaryBreakfastRooms",
      "ComplimentaryExtraBedRooms",
      "ConfirmationDate",
      "LostDate",
      "LostReasonCode",
      "CancellationDate",
      "StatusDetails",
      "ArrangementKey",
      "DefaultTracking",
      "RateTracking"
    ]
  },
  "tblEventLines": {
    "sheet": "DB_EVENTS",
    "key": "EventLineKey",
    "base": [
      "EventLineKey",
      "ScenarioKey",
      "LineNumber",
      "RecordStage",
      "LineStatus",
      "EventName",
      "EventType",
      "VenueCode",
      "Layout",
      "StartDate",
      "EndDate",
      "StartTime",
      "EndTime",
      "DateFlexibility",
      "ParticipantQuantity",
      "ParticipantQuantityType",
      "MinParticipants",
      "MaxParticipants",
      "SetupNotes",
      "EventNotes",
      "CreatedAt",
      "UpdatedAt",
      "ComponentKey",
      "ConfirmationDate",
      "LostDate",
      "LostReasonCode",
      "CancellationDate",
      "StatusDetails"
    ],
    "headers": [
      "EventLineKey",
      "ScenarioKey",
      "LineNumber",
      "RecordStage",
      "LineStatus",
      "EventName",
      "EventType",
      "VenueCode",
      "Layout",
      "StartDate",
      "EndDate",
      "StartTime",
      "EndTime",
      "DateFlexibility",
      "ParticipantQuantity",
      "ParticipantQuantityType",
      "MinParticipants",
      "MaxParticipants",
      "SetupNotes",
      "EventNotes",
      "CreatedAt",
      "UpdatedAt",
      "ComponentKey",
      "ConfirmationDate",
      "LostDate",
      "LostReasonCode",
      "CancellationDate",
      "StatusDetails",
      "ArrangementKey"
    ]
  },
  "tblServiceLines": {
    "sheet": "DB_SERVICES",
    "key": "ServiceLineKey",
    "base": [
      "ServiceLineKey",
      "ScenarioKey",
      "EventLineKey",
      "LineNumber",
      "RecordStage",
      "LineStatus",
      "ServiceCode",
      "ServiceName",
      "RevenueCategoryCode",
      "VenueCode",
      "ServiceStartDate",
      "ServiceEndDate",
      "ServiceTime",
      "DateFlexibility",
      "PricingUnit",
      "Quantity",
      "QuantityType",
      "MinQuantity",
      "MaxQuantity",
      "Occurrences",
      "ComplimentaryQuantity",
      "UnitPrice",
      "VATRate",
      "ServiceNotes",
      "CreatedAt",
      "UpdatedAt",
      "ComponentKey",
      "ConfirmationDate",
      "LostDate",
      "LostReasonCode",
      "CancellationDate",
      "StatusDetails",
      "ScheduleType",
      "ServiceDates"
    ],
    "headers": [
      "ServiceLineKey",
      "ScenarioKey",
      "EventLineKey",
      "LineNumber",
      "RecordStage",
      "LineStatus",
      "ServiceCode",
      "ServiceName",
      "RevenueCategoryCode",
      "VenueCode",
      "ServiceStartDate",
      "ServiceEndDate",
      "ServiceTime",
      "DateFlexibility",
      "PricingUnit",
      "Quantity",
      "QuantityType",
      "MinQuantity",
      "MaxQuantity",
      "Occurrences",
      "ComplimentaryQuantity",
      "UnitPrice",
      "VATRate",
      "ServiceNotes",
      "CreatedAt",
      "UpdatedAt",
      "ComponentKey",
      "ConfirmationDate",
      "LostDate",
      "LostReasonCode",
      "CancellationDate",
      "StatusDetails",
      "ScheduleType",
      "ServiceDates",
      "ArrangementKey"
    ]
  },
  "tblChangeHistory": {
    "sheet": "DB_HISTORY",
    "key": "HistoryKey",
    "base": [
      "HistoryKey",
      "RequestKey",
      "ScenarioKey",
      "EntityType",
      "EntityKey",
      "ChangeType",
      "FieldName",
      "PreviousValue",
      "NewValue",
      "EffectiveDate",
      "ChangeNotes",
      "ChangedBy",
      "ChangedAt"
    ],
    "headers": [
      "HistoryKey",
      "RequestKey",
      "ScenarioKey",
      "EntityType",
      "EntityKey",
      "ChangeType",
      "FieldName",
      "PreviousValue",
      "NewValue",
      "EffectiveDate",
      "ChangeNotes",
      "ChangedBy",
      "ChangedAt",
      "ArrangementKey"
    ]
  },
  "tblArrangements": {
    "sheet": "DB_ARRANGEMENTS",
    "key": "ArrangementKey",
    "base": null,
    "headers": [
      "ArrangementKey",
      "RequestKey",
      "ArrangementNumber",
      "ArrangementReference",
      "ArrangementName",
      "GroupName",
      "ArrangementType",
      "StatusCode",
      "OptionDeadlineMode",
      "OptionDeadline",
      "ConfirmationDate",
      "LostDate",
      "LostReasonCode",
      "CancellationDate",
      "ArrangementNotes",
      "CreatedAt",
      "UpdatedAt",
      "CreatedBy",
      "UpdatedBy",
      "RecordVersion"
    ]
  },
  "tblIDRegister": {
    "sheet": "DB_ID_REGISTER",
    "key": "RequestID",
    "base": null,
    "headers": [
      "RequestID",
      "SalespersonCode",
      "SequenceNumber",
      "RequestKey",
      "SaveToken",
      "State",
      "CreatedAt"
    ]
  },
  "tblSaveJournal": {
    "sheet": "DB_SAVE_JOURNAL",
    "key": "SaveToken",
    "base": null,
    "headers": [
      "SaveToken",
      "RequestKey",
      "RequestID",
      "State",
      "PayloadJSON",
      "CreatedAt",
      "UpdatedAt",
      "Notes"
    ]
  }
};
/* PROJECT C — REQUEST DATABASE
   v0.4.0 | additive development schema, new pending request save,
   idempotent recovery journal, and read-only request retrieval. */

const PC_REQUEST_FORM={
 RequestID:"D9",Salesperson:"D10",RequestType:"D11",RequestDate:"D12",OfferDate:"D13",Status:"D14",
 ClientName:"J9",ClientType:"J10",GroupName:"J11",ContactName:"J12",ContactEmail:"J13",
 ContactPhone:"J14",Country:"J15",GeneralNotes:"B18"
};
const PC_REQUEST_LOOKUPS={
 tblSalespeople:["SalespersonCode","SalespersonName","LastIssuedNumber","Active"],
 tblClientTypes:["ClientTypeCode","ClientTypeName","Active"],
 tblRequestTypes:["RequestTypeCode","RequestTypeName","Active"],
 tblStatuses:["StatusCode","StatusName","HexColor","Active"]
};
const PC_LEGACY_ID_TABLES=[
 ["Ianuarie","Ianuarie"],["Februarie","Februarie"],["Martie","Martie"],["Aprilie","Aprilie"],
 ["Mai","Mai"],["Iunie","Iunie"],["Iulie","Iulie"],["August","August"],
 ["Septembrie","Septembrie"],["Octombrie","O"],["Noiembrie","Noiembrie"],["Decembrie","Decembrie"]
];
const PC_DB_NUMBERS=new Set(["ArrangementNumber","RecordVersion","ScenarioNumber","LineNumber","SequenceNumber",
 "RoomQuantity","MinRoomQuantity","MaxRoomQuantity","AdultsPerRoom","ChildrenPerRoom","ExtraBedsPerRoom",
 "BreakfastPayingGuestsPerRoom","ComplimentaryRooms","ComplimentaryBreakfastRooms","ComplimentaryExtraBedRooms",
 "RateYear","SuggestedRORate","QuotedRORate","ExtraBedRate","BreakfastRate","AccommodationVATRate",
 "BreakfastVATRate","CityTaxRate","TaxableGuestsPerRoom"]);
const PC_DB_DATES=new Set(["RequestDate","OfferDate","ConfirmationDate","LostDate","CancellationDate",
 "RequestedStartDate","RequestedEndDate","ArrivalDate","DepartureDate","OptionDeadline","EffectiveDate"]);
const PC_DB_VAT=new Set(["AccommodationVATRate","BreakfastVATRate","VATRate"]);
const pcDbBlank=v=>v===""||v===null||v===undefined;
const pcDbNorm=v=>pcDbBlank(v)?"":v;
const pcDbSame=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
const pcDbCode=v=>String(v??"").trim().toUpperCase();
const pcDbText=v=>pcDbBlank(v)?"":String(v);
const pcDbUuid=()=> {
 if (typeof crypto!=="undefined"&&typeof crypto.randomUUID==="function") return crypto.randomUUID();
 if (typeof crypto==="undefined"||typeof crypto.getRandomValues!=="function") throw Error("Secure UUID generation unavailable.");
 const a=crypto.getRandomValues(new Uint8Array(16));a[6]=(a[6]&15)|64;a[8]=(a[8]&63)|128;
 const h=[...a].map(x=>x.toString(16).padStart(2,"0")).join("");
 return h.slice(0,8)+"-"+h.slice(8,12)+"-"+h.slice(12,16)+"-"+h.slice(16,20)+"-"+h.slice(20);
};
const pcDbIsUuid=v=>typeof v==="string"&&/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(v);
const pcDbTimestamp=()=>new Date().toISOString();
const pcDbToday=()=>{const d=new Date();return Math.round((Date.UTC(d.getFullYear(),d.getMonth(),d.getDate())-Date.UTC(1899,11,30))/86400000);};
function pcDbFormat(name) {
 if(PC_DB_DATES.has(name))return "dd-mmm-yyyy";
 if(PC_DB_VAT.has(name))return "0.00%";
 if(PC_DB_NUMBERS.has(name))return "General";
 return "@";
}
function pcDbRecord(headers,values) {return Object.fromEntries(headers.map((h,i)=>[h,pcDbNorm(values[i])]));}
function pcDbArray(name,record) {
 const spec=PC_REQUEST_DB_SCHEMA[name];
 for(const k of Object.keys(record))if(!spec.headers.includes(k))throw Error("Unsupported "+name+" field: "+k);
 return spec.headers.map(h=>{
  const v=pcDbNorm(record[h]);
  if(typeof v==="number"&&(!Number.isFinite(v)))throw Error("Invalid number in "+h);
  if(!["string","number","boolean"].includes(typeof v))throw Error("Invalid cell value in "+h);
  if(typeof v==="string"&&v.length>30000)throw Error("Value exceeds safe Excel storage size in "+h);
  if(typeof v==="string"&&/^\s*=/.test(v))throw Error("Formula-like text is not safe in database field "+h);
  return v;
 });
}
function pcDbHeadersMatch(actual,expected){return pcDbSame(actual,expected);}
function pcDbRowExists(row){return row.some(v=>!pcDbBlank(v));}

async function pcDbLocate(context,name,optional=false) {
 const spec=PC_REQUEST_DB_SCHEMA[name];
 const sheet=context.workbook.worksheets.getItemOrNullObject(spec.sheet);
 await context.sync();
 if(sheet.isNullObject){if(optional)return null;throw Error("Missing "+spec.sheet+". Prepare Request Database first.");}
 const table=sheet.tables.getItemOrNullObject(name);
 await context.sync();
 if(table.isNullObject){if(optional)return {sheet,table:null};throw Error("Missing "+name+". Prepare Request Database first.");}
 return {sheet,table};
}
async function pcDbRead(context,name,allowPrefix=false) {
 const {sheet,table}=await pcDbLocate(context,name);
 const h=table.getHeaderRowRange(),b=table.getDataBodyRange(),r=table.getRange();
 h.load("values");b.load("values,formulas,rowIndex,columnIndex,rowCount,columnCount");r.load("rowIndex,columnIndex,rowCount,columnCount");
 table.load("showTotals");
 await context.sync();
 const headers=h.values[0],spec=PC_REQUEST_DB_SCHEMA[name];
 const shape=allowPrefix&&spec.base?headers.length>=spec.base.length&&headers.length<=spec.headers.length&&
   pcDbHeadersMatch(headers,spec.headers.slice(0,headers.length)):pcDbHeadersMatch(headers,spec.headers);
 if(!shape)throw Error("Unexpected columns in "+name+". No database writes performed in this step.");
 if(table.showTotals)throw Error("Disable totals row in "+name+" before using Project C.");
 if(b.formulas.some(row=>row.some(v=>typeof v==="string"&&v.startsWith("="))))throw Error("Unexpected formula in "+name+"; database writes blocked.");
 const records=b.values.map((row,i)=>({i,record:pcDbRecord(headers,row),blank:!pcDbRowExists(row)}));
 const seen=new Set();
 for(const x of records.filter(r=>!r.blank)){
  const key=x.record[spec.key];
  if(pcDbBlank(key)||seen.has(String(key)))throw Error("Missing or duplicate technical key in "+name+". Review the database before further writes.");
  seen.add(String(key));
 }
 return {sheet,table,headers,body:b,range:r,records};
}
async function pcDbReadLookups(context) {
 const sheet=context.workbook.worksheets.getItem("CONFIG"),out={};
 for(const [name,expected] of Object.entries(PC_REQUEST_LOOKUPS)){
  const table=sheet.tables.getItem(name),h=table.getHeaderRowRange(),b=table.getDataBodyRange();
  h.load("values");b.load("values");await context.sync();
  const headers=h.values[0];
  if(!pcDbHeadersMatch(headers,expected))throw Error("Unexpected CONFIG schema: "+name);
  out[name]={table,records:b.values.map((r,i)=>({i,...pcDbRecord(headers,r)}))};
 }
 return out;
}
function pcDbActiveLookup(lookups,name,value,codeField,nameField,required=true){
 if(!pcDbCode(value)){if(required)throw Error("Choose "+nameField.replace(/Name$/,"")+" on OFFER INPUT.");return "";}
 const matches=lookups[name].records.filter(r=>pcDbCode(r.Active)==="YES"&&
  (pcDbCode(r[codeField])===pcDbCode(value)||pcDbCode(r[nameField])===pcDbCode(value)));
 if(matches.length!==1)throw Error("Unknown or ambiguous "+nameField+": "+value);
 return matches[0][codeField];
}
function pcDbSequence(id,prefix) {
 const m=String(id??"").trim().toUpperCase().match(/^([A-Z]{2})([0-9]+)$/);
 if(!m||m[1]!==prefix)return 0;
 const n=Number(m[2]);return Number.isSafeInteger(n)&&n>0?n:0;
}
async function pcDbLegacyMaximums(context) {
 const sheets=context.workbook.worksheets,refs=PC_LEGACY_ID_TABLES.map(([sn,tn])=>({sn,tn,sheet:sheets.getItemOrNullObject(sn)}));
 await context.sync();
 const tables=refs.filter(x=>!x.sheet.isNullObject).map(x=>({...x,table:x.sheet.tables.getItemOrNullObject(x.tn)}));
 await context.sync();
 const maxima={};
 // If a known sheet still exists but its table was renamed, block rather than guess.
 for(const x of tables)if(x.table.isNullObject)throw Error("Legacy ID table not found on "+x.sn+". Verify ID numbering before saving.");
 const cols=tables.map(x=>x.table.columns.getItem("ID").getDataBodyRange());
 cols.forEach(c=>c.load("values"));await context.sync();
 for(const c of cols)for(const row of c.values)for(const m of String(row[0]??"").toUpperCase().matchAll(/\b([A-Z]{2})([0-9]+)\b/g)){
  const n=Number(m[2]);if(Number.isSafeInteger(n)&&n>0)maxima[m[1]]=Math.max(maxima[m[1]]||0,n);
 }
 return maxima;
}
function pcDbNextID(prefix,manual,legacyMax,persons,requests,registered,journals) {
 const person=persons.find(p=>p.SalespersonCode===prefix);
 if(!person)throw Error("Salesperson counter is unavailable.");
 const raw=person.LastIssuedNumber;
 const counter=pcDbBlank(raw)?0:Number(raw);
 if(!Number.isSafeInteger(counter)||counter<0)throw Error("Invalid salesperson ID counter for "+prefix);
 let high=Math.max(counter,legacyMax[prefix]||0);
 for(const r of [...requests,...registered,...journals])high=Math.max(high,pcDbSequence(r.RequestID,prefix));
 if(!pcDbBlank(manual)){
  const id=pcDbCode(manual),num=pcDbSequence(id,prefix);
  if(!num||num<=high)throw Error("Manual new ID must use "+prefix+" and exceed the last reserved/legacy number "+high+".");
  return {id:prefix+String(num).padStart(3,"0"),number:num};
 }
 if(!Number.isSafeInteger(high+1))throw Error("ID sequence exhausted.");
 return {id:prefix+String(high+1).padStart(3,"0"),number:high+1};
}
async function pcDbSetCounter(context,code,number) {
 const look=await pcDbReadLookups(context),match=look.tblSalespeople.records.filter(r=>r.SalespersonCode===code);
 if(match.length!==1)throw Error("Salesperson counter missing: "+code);
 const p=match[0],current=pcDbBlank(p.LastIssuedNumber)?0:Number(p.LastIssuedNumber);
 if(!Number.isSafeInteger(current)||current<0)throw Error("Invalid ID counter for "+code);
 if(number<=current)return;
 const cell=look.tblSalespeople.table.columns.getItem("LastIssuedNumber").getDataBodyRange().getCell(p.i,0);
 cell.values=[[number]];await context.sync();cell.load("values");await context.sync();
 if(cell.values[0][0]!==number)throw Error("Counter verification failed for "+code);
}

// Additive migration only, against the inspected empty baseline. Re-running
// after interrupted preparation is safe; no populated legacy DB is migrated.
async function pcPrepareProjectCRequestDB(){
 return await Excel.run(async context=>{
  await pcVerifyAccommodationWriteContext(context);
  const oldNames=Object.keys(PC_REQUEST_DB_SCHEMA).filter(n=>PC_REQUEST_DB_SCHEMA[n].base);
  const before={};
  for(const name of oldNames)before[name]=await pcDbRead(context,name,true);
  const needColumns=oldNames.some(name=>before[name].headers.length!==PC_REQUEST_DB_SCHEMA[name].headers.length);
  if(needColumns&&oldNames.some(name=>before[name].records.some(r=>!r.blank)))
   throw Error("Original database contains records. Automatic schema migration is blocked.");
  // Preflight all extension spaces before modifying any old table.
  for(const name of oldNames){
   const b=before[name],extra=PC_REQUEST_DB_SCHEMA[name].headers.length-b.headers.length;
   if(!extra)continue;
   const dest=b.sheet.getRangeByIndexes(b.range.rowIndex,b.range.columnIndex+b.range.columnCount,b.range.rowCount,extra);
   dest.load("values,formulas");await context.sync();
   if(dest.values.some((row,i)=>row.some((v,j)=>!pcDbBlank(v)||!pcDbBlank(dest.formulas[i][j]))))
    throw Error("Adjacent cells are occupied beside "+name+". No columns added.");
  }
  // Inspect prospective new sheet names before creating them.
  for(const [name,spec] of Object.entries(PC_REQUEST_DB_SCHEMA))if(!spec.base){
   const found=await pcDbLocate(context,name,true);
   if(found?.table){await pcDbRead(context,name);continue;}
   if(found?.sheet){
    const used=found.sheet.getUsedRangeOrNullObject(true);await context.sync();
    if(!used.isNullObject){
     used.load("values,formulas,rowIndex,columnIndex,rowCount,columnCount");await context.sync();
     if(used.rowIndex!==0||used.columnIndex!==0||used.rowCount!==1||!pcDbHeadersMatch(used.values[0],spec.headers))
      throw Error("Unexpected existing content on "+spec.sheet+". No new table created.");
    }
   }
  }
  const maxima=await pcDbLegacyMaximums(context);
  const look=await pcDbReadLookups(context);
  const created=[],extended=[];
  for(const name of oldNames){
   const b=before[name],spec=PC_REQUEST_DB_SCHEMA[name];
   for(const h of spec.headers.slice(b.headers.length)){
    b.table.columns.add(-1,null,h);await context.sync();extended.push(name+"."+h);
   }
   await pcDbRead(context,name);
  }
  for(const [name,spec] of Object.entries(PC_REQUEST_DB_SCHEMA))if(!spec.base){
   const found=await pcDbLocate(context,name,true);if(found?.table)continue;
   const sheet=found?.sheet||context.workbook.worksheets.add(spec.sheet);
   const header=sheet.getRangeByIndexes(0,0,1,spec.headers.length);
   header.values=[spec.headers];await context.sync();
   const table=sheet.tables.add(sheet.getRangeByIndexes(0,0,2,spec.headers.length),true);
   table.name=name;await context.sync();
   await pcDbRead(context,name);created.push(spec.sheet);
  }
  // Seed the existing high-water counters monotonically; old calendar records
  // are not copied or modified, and old IDs are never reissued as new requests.
  const seeded=[];
  for(const p of look.tblSalespeople.records){
   const code=pcDbCode(p.SalespersonCode);if(!code)continue;
   const current=pcDbBlank(p.LastIssuedNumber)?0:Number(p.LastIssuedNumber);
   if(!Number.isSafeInteger(current)||current<0)throw Error("Invalid existing ID counter for "+code);
   const maximum=Math.max(current,maxima[code]||0);
   if(maximum>current){await pcDbSetCounter(context,code,maximum);seeded.push(code+" "+maximum);}
  }
  for(const name of Object.keys(PC_REQUEST_DB_SCHEMA))await pcDbRead(context,name);
  return {created,extended,seeded,maxima};
 });
}

async function pcDbReadReady(context) {
 const all={};for(const name of Object.keys(PC_REQUEST_DB_SCHEMA))all[name]=await pcDbRead(context,name);
 return all;
}
function pcDbRecords(info){return info.records.filter(r=>!r.blank).map(r=>r.record);}
async function pcDbInsertRecord(context,name,record) {
 const info=await pcDbRead(context,name),spec=PC_REQUEST_DB_SCHEMA[name],expected=pcDbArray(name,record);
 const key=record[spec.key];
 if(pcDbBlank(key))throw Error("Missing key for "+name);
 const matches=info.records.filter(r=>!r.blank&&String(r.record[spec.key])===String(key));
 if(matches.length>1)throw Error("Duplicate key in "+name+": "+key);
 if(matches.length===1){
  const found=pcDbArray(name,matches[0].record);
  if(name==="tblIDRegister"&&matches[0].record.State==="ISSUED")found[spec.headers.indexOf("State")]="RESERVED";
  if(!pcDbSame(found,expected))throw Error("Existing "+name+" row does not match the saved journal; manual review required.");
  return;
 }
 let slot=info.records.find(r=>r.blank);
 if(!slot){
  // The DB sheets are dedicated. Do not insert into occupied cells below.
  const next=info.sheet.getRangeByIndexes(info.range.rowIndex+info.range.rowCount,info.range.columnIndex,1,info.range.columnCount);
  next.load("values,formulas");await context.sync();
  if(next.values[0].some((v,i)=>!pcDbBlank(v)||!pcDbBlank(next.formulas[0][i])))throw Error("No empty space below "+name);
  info.table.rows.add(-1);await context.sync();
  const refreshed=await pcDbRead(context,name);slot=refreshed.records.find(r=>r.blank);
  if(!slot)throw Error("Could not allocate a blank row in "+name);
  info.body=refreshed.body;
 }
 const target=info.body.getRow(slot.i);
 target.load("values,formulas");await context.sync();
 if(target.values[0].some((v,i)=>!pcDbBlank(v)||!pcDbBlank(target.formulas[0][i])))
  throw Error("The intended blank row in "+name+" changed during save. No overwrite attempted.");
 target.numberFormat=[spec.headers.map(pcDbFormat)];
 target.values=[expected];await context.sync();
 const check=await pcDbRead(context,name),found=check.records.filter(r=>!r.blank&&String(r.record[spec.key])===String(key));
 if(found.length!==1||!pcDbSame(pcDbArray(name,found[0].record),expected))throw Error("Write verification failed for "+name+" key "+key);
}
async function pcDbUpdateState(context,name,key,state,notes=""){
 const info=await pcDbRead(context,name),spec=PC_REQUEST_DB_SCHEMA[name],matches=info.records.filter(r=>!r.blank&&r.record[spec.key]===key);
 if(matches.length!==1)throw Error("Cannot identify "+name+" state row.");
 const cell=info.body.getCell(matches[0].i,spec.headers.indexOf("State"));
 cell.values=[[state]];
 if(name==="tblSaveJournal"){
  info.body.getCell(matches[0].i,spec.headers.indexOf("UpdatedAt")).values=[[pcDbTimestamp()]];
  info.body.getCell(matches[0].i,spec.headers.indexOf("Notes")).values=[[notes]];
 }
 await context.sync();
 const check=await pcDbRead(context,name);
 if(check.records.filter(r=>!r.blank&&r.record[spec.key]===key&&r.record.State===state).length!==1)
  throw Error("State verification failed for "+name);
}

async function pcDbCaptureInput(context,verified) {
 const fields=Object.entries(PC_REQUEST_FORM).map(([name,address])=>({name,cell:verified.sheet.getRange(address)}));
 const header=verified.table.getHeaderRowRange(),body=verified.table.getDataBodyRange();
 fields.forEach(x=>x.cell.load("values,formulas"));
 header.load("values");body.load("values,formulas,rowIndex");
 await context.sync();
 const form={};
 for(const x of fields){
  if(typeof x.cell.formulas[0][0]==="string"&&x.cell.formulas[0][0].startsWith("="))throw Error("Unexpected formula in request field "+x.name);
  form[x.name]=pcDbNorm(x.cell.values[0][0]);
 }
 const headers=header.values[0],values=body.values;
 const result=pcValidateAccommodationSnapshot(verified.config,headers,values,body.formulas,body.rowIndex+1);
 if(result.issues.some(i=>i.severity==="error"))throw Error("Accommodation validation has invalid entries. Correct them before saving.\n"+pcFormatAccommodationValidation(result));
 const rooms=result.lines.filter(l=>l.used).map(l=>({row:l.row,...pcDbRecord(headers,values[l.row-body.rowIndex-1])}));
 const signature=JSON.stringify({form:{...form,RequestID:""},rooms});
 return {form,rooms,signature,assessment:pcAccommodationValidationCounts(result)};
}
function pcDbMakePlan(input,lookups,config,idInfo,uuid=pcDbUuid,now=pcDbTimestamp(),today=pcDbToday()) {
 const f=input.form;
 const salesperson=pcDbActiveLookup(lookups,"tblSalespeople",f.Salesperson,"SalespersonCode","SalespersonName");
 const requestType=pcDbActiveLookup(lookups,"tblRequestTypes",f.RequestType,"RequestTypeCode","RequestTypeName");
 const status=pcDbActiveLookup(lookups,"tblStatuses",f.Status,"StatusCode","StatusName");
 if(status!=="PENDING")throw Error("This release saves new Offer/Pending requests only. Confirmations and cancellations will use Change Input.");
 const clientType=pcDbActiveLookup(lookups,"tblClientTypes",f.ClientType,"ClientTypeCode","ClientTypeName",false);
 if(!pcDbText(f.ClientName).trim()&&!pcDbText(f.GroupName).trim())throw Error("Enter Company / Agency or Group name.");
 if(!pcValidStayDate(f.RequestDate))throw Error("Enter a valid request date.");
 if(!pcDbBlank(f.OfferDate)&&(!pcValidStayDate(f.OfferDate)||f.OfferDate<f.RequestDate))throw Error("Offer date must be on or after the request date.");
 const requestKey=uuid(),arrangementKey=uuid(),saveToken=uuid();
 const request={RequestKey:requestKey,RequestID:idInfo.id,SalespersonCode:salesperson,
  ClientName:pcDbText(f.ClientName),ClientTypeCode:clientType,GroupName:pcDbText(f.GroupName),
  ContactName:pcDbText(f.ContactName),ContactEmail:pcDbText(f.ContactEmail),ContactPhone:pcDbText(f.ContactPhone),Country:pcDbText(f.Country),
  RequestTypeCode:requestType,StatusCode:status,RequestDate:f.RequestDate,OfferDate:f.OfferDate,
  GeneralNotes:pcDbText(f.GeneralNotes),CreatedAt:now,UpdatedAt:now};
 const arrangement={ArrangementKey:arrangementKey,RequestKey:requestKey,ArrangementNumber:1,ArrangementReference:"A01",
  GroupName:pcDbText(f.GroupName),ArrangementType:requestType,StatusCode:"PENDING",OptionDeadlineMode:"Shared",
  CreatedAt:now,UpdatedAt:now,CreatedBy:salesperson,UpdatedBy:salesperson,RecordVersion:1};
 const byScenario=new Map();
 for(const line of input.rooms){
  const m=pcDbCode(line.Scenario).match(/^S(\d+)$/);
  if(!m||!Number.isSafeInteger(Number(m[1]))||Number(m[1])<1)throw Error("Row "+line.row+": enter a scenario reference such as S01.");
  const number=Number(m[1]);
  if(!byScenario.has(number))byScenario.set(number,[]);
  byScenario.get(number).push(line);
 }
 if(!byScenario.size)byScenario.set(1,[]);
 const scenarioNumbers=[...byScenario.keys()].sort((a,b)=>a-b),primary=scenarioNumbers.includes(1)?1:scenarioNumbers[0];
 const scenarios=[],rooms=[];
 for(const n of scenarioNumbers){
  const scenarioKey=uuid(),lines=byScenario.get(n);
  scenarios.push({ScenarioKey:scenarioKey,RequestKey:requestKey,ArrangementKey:arrangementKey,ScenarioNumber:n,
   ScenarioName:"S"+String(n).padStart(2,"0"),ScenarioState:"Working",IsPrimary:n===primary?"YES":"NO",
   CreatedAt:now,UpdatedAt:now});
  let lineNumber=0;
  for(const l of lines){
   const stage=pcDbCode(l["Record stage"]);if(!["REQUESTED","QUOTED"].includes(stage))throw Error("Row "+l.row+": new pending save requires Requested or Quoted stage.");
   const lineStatus=pcDbBlank(l["Line status"])?"PENDING":pcDbActiveLookup(lookups,"tblStatuses",l["Line status"],"StatusCode","StatusName");
   if(lineStatus!=="PENDING")throw Error("Row "+l.row+": confirmed/lost components require the later Change Input workflow.");
   if(!pcDbBlank(l["Room line key"])||!pcDbBlank(l["Component key"]))throw Error("Row "+l.row+": existing technical IDs found. New-request saving cannot duplicate a saved line.");
   const room=config.roomTypes.find(r=>pcDbCode(r.RoomName)===pcDbCode(l["Room type"]));
   const basis=pcValidationRateBasis(config,l["Rate basis"]);
   const map={BedConfiguration:"Bed configuration",Occupancy:"Occupancy",ArrivalDate:"Arrival date",DepartureDate:"Departure date",
    DateFlexibility:"Date flexibility",RoomQuantity:"Room quantity",QuantityType:"Quantity type",AdultsPerRoom:"Adults per room",
    ChildrenPerRoom:"Children per room",ExtraBedsPerRoom:"Extra beds per room",BreakfastPayingGuestsPerRoom:"Paying BF guests per room",
    ComplimentaryRooms:"Complimentary rooms",RateYear:"Rate year",SeasonCode:"Season",BracketCode:"Rate bracket",
    SuggestedRORate:"Suggested RO rate",QuotedRORate:"Quoted RO rate",ExtraBedRate:"Extra bed rate",BreakfastRate:"Breakfast rate",
    AccommodationVATRate:"Accommodation VAT",BreakfastVATRate:"Breakfast VAT",CityTaxRate:"City tax rate",TaxableGuestsPerRoom:"Taxable guests per room",
    RoomNotes:"Room notes",MinRoomQuantity:"Min. room quantity",MaxRoomQuantity:"Max. room quantity",
    ComplimentaryBreakfastRooms:"Complimentary BF rooms",ComplimentaryExtraBedRooms:"Complimentary extra bed rooms",
    DefaultTracking:"Default tracking",RateTracking:"Rate tracking"};
   const rec={RoomLineKey:uuid(),ScenarioKey:scenarioKey,ArrangementKey:arrangementKey,LineNumber:++lineNumber,
    RecordStage:stage==="REQUESTED"?"Requested":"Quoted",LineStatus:"PENDING",
    RoomCode:room?.RoomCode||"",RateBasis:basis?.RateBasisCode||"",CreatedAt:now,UpdatedAt:now,ComponentKey:uuid()};
   for(const [db,field] of Object.entries(map))rec[db]=pcDbNorm(l[field]);
   rooms.push(rec);
  }
 }
 const history={HistoryKey:uuid(),RequestKey:requestKey,ArrangementKey:"",ScenarioKey:"",
  EntityType:"Request",EntityKey:requestKey,ChangeType:"CREATE",NewValue:idInfo.id,EffectiveDate:today,
  ChangeNotes:"New pending request saved from OFFER INPUT",ChangedBy:salesperson,ChangedAt:now};
 const register={RequestID:idInfo.id,SalespersonCode:salesperson,SequenceNumber:idInfo.number,
  RequestKey:requestKey,SaveToken:saveToken,State:"RESERVED",CreatedAt:now};
 const plan={v:1,saveToken,signature:input.signature,assessment:input.assessment,request,arrangement,scenarios,rooms,history,register};
 pcDbValidatePlan(plan);
 if(JSON.stringify(plan).length>30000)throw Error("Request is too large for the current safe-save journal limit. No database records written.");
 return plan;
}
function pcDbValidatePlan(plan){
 if(!plan||plan.v!==1||!pcDbIsUuid(plan.saveToken)||!plan.request||!plan.arrangement||
  !Array.isArray(plan.scenarios)||!plan.scenarios.length||!Array.isArray(plan.rooms)||!plan.history||!plan.register||
  typeof plan.signature!=="string")throw Error("Invalid save-journal payload.");
 const {request:r,arrangement:a,register:g,history:h}=plan;
 if(!pcDbIsUuid(r.RequestKey)||!pcDbIsUuid(a.ArrangementKey)||a.RequestKey!==r.RequestKey||a.ArrangementReference!=="A01"||
  a.ArrangementNumber!==1||r.StatusCode!=="PENDING"||a.StatusCode!=="PENDING"||
  !pcDbSequence(r.RequestID,r.SalespersonCode)||g.RequestID!==r.RequestID||g.RequestKey!==r.RequestKey||
  g.SaveToken!==plan.saveToken||g.SalespersonCode!==r.SalespersonCode||g.SequenceNumber!==pcDbSequence(r.RequestID,r.SalespersonCode)||
  g.State!=="RESERVED"||!pcDbIsUuid(h.HistoryKey)||h.RequestKey!==r.RequestKey||!pcDbBlank(h.ArrangementKey)||h.EntityKey!==r.RequestKey)
  throw Error("Inconsistent request or arrangement relationships in save journal.");
 const sk=new Set(),numbers=new Set(),rk=new Set(),ck=new Set();
 for(const s of plan.scenarios){
  if(!pcDbIsUuid(s.ScenarioKey)||sk.has(s.ScenarioKey)||numbers.has(s.ScenarioNumber)||s.RequestKey!==r.RequestKey||s.ArrangementKey!==a.ArrangementKey)
   throw Error("Inconsistent scenario relationship in save journal.");
  sk.add(s.ScenarioKey);numbers.add(s.ScenarioNumber);pcDbArray("tblScenarios",s);
 }
 for(const l of plan.rooms){
  if(!pcDbIsUuid(l.RoomLineKey)||!pcDbIsUuid(l.ComponentKey)||rk.has(l.RoomLineKey)||ck.has(l.ComponentKey)||
   !sk.has(l.ScenarioKey)||l.ArrangementKey!==a.ArrangementKey||!["Requested","Quoted"].includes(l.RecordStage)||l.LineStatus!=="PENDING")
   throw Error("Inconsistent room relationship in save journal.");
  rk.add(l.RoomLineKey);ck.add(l.ComponentKey);pcDbArray("tblRoomLines",l);
 }
 for(const [name,record] of [["tblRequests",r],["tblArrangements",a],["tblIDRegister",g],["tblChangeHistory",h]])pcDbArray(name,record);
 return plan;
}
async function pcDbExecutePlan(context,plan){
 pcDbValidatePlan(plan);
 const current=await pcDbReadReady(context);
 // No two RequestKeys may claim the same commercial ID.
 for(const r of [...pcDbRecords(current.tblRequests),...pcDbRecords(current.tblIDRegister)])
  if(pcDbCode(r.RequestID)===pcDbCode(plan.request.RequestID)&&r.RequestKey!==plan.request.RequestKey)
   throw Error("Request ID conflict; no automatic overwrite.");
 await pcDbInsertRecord(context,"tblIDRegister",plan.register);
 await pcDbSetCounter(context,plan.register.SalespersonCode,plan.register.SequenceNumber);
 await pcDbInsertRecord(context,"tblRequests",plan.request);
 await pcDbInsertRecord(context,"tblArrangements",plan.arrangement);
 for(const s of plan.scenarios)await pcDbInsertRecord(context,"tblScenarios",s);
 for(const l of plan.rooms)await pcDbInsertRecord(context,"tblRoomLines",l);
 await pcDbInsertRecord(context,"tblChangeHistory",plan.history);
 // Re-verify every staged record by key and full values. This call is idempotent.
 await pcDbInsertRecord(context,"tblRequests",plan.request);
 await pcDbInsertRecord(context,"tblArrangements",plan.arrangement);
 for(const s of plan.scenarios)await pcDbInsertRecord(context,"tblScenarios",s);
 for(const l of plan.rooms)await pcDbInsertRecord(context,"tblRoomLines",l);
 await pcDbInsertRecord(context,"tblChangeHistory",plan.history);
 await pcDbUpdateState(context,"tblIDRegister",plan.request.RequestID,"ISSUED");
 await pcDbUpdateState(context,"tblSaveJournal",plan.saveToken,"COMMITTED","Records verified.");
 return plan;
}
async function pcSaveProjectCNewRequest(){
 let journalStarted=false;
 try{
  return await Excel.run(async context=>{
   const verified=await pcVerifyAccommodationWriteContext(context);
   const db=await pcDbReadReady(context);
   const journals=pcDbRecords(db.tblSaveJournal);
   if(journals.some(j=>j.State!=="COMMITTED"))throw Error("An interrupted request save exists. Use Resume Interrupted Save first.");
   const input=await pcDbCaptureInput(context,verified),lookups=await pcDbReadLookups(context);
   const existing=pcDbRecords(db.tblRequests);
   if(!pcDbBlank(input.form.RequestID)&&existing.some(r=>pcDbCode(r.RequestID)===pcDbCode(input.form.RequestID)))
    throw Error("This Request ID already exists. New Request Save cannot overwrite it. Use Find Saved Request.");
   // Detect replay even if an interrupted task pane could not write the assigned ID.
   for(const j of journals){
    let previous;try{previous=JSON.parse(j.PayloadJSON);}catch(_){throw Error("A committed save journal is unreadable. Review it before saving again.");}
    if(previous.signature===input.signature)throw Error("This same input has already been saved as "+j.RequestID+". No duplicate created.");
   }
   const code=pcDbActiveLookup(lookups,"tblSalespeople",input.form.Salesperson,"SalespersonCode","SalespersonName");
   // The existing system setting explicitly governs manual ID entry.
   if(!pcDbBlank(input.form.RequestID)){
    const sheet=context.workbook.worksheets.getItem("CONFIG"),t=sheet.tables.getItem("tblSystemSettings");
    const b=t.getDataBodyRange();b.load("values");await context.sync();
    const settings=b.values.filter(r=>r[0]==="MANUAL_ID_OVERRIDE");
    if(settings.length!==1||pcDbCode(settings[0][2])!=="YES")throw Error("Manual ID entry is disabled in CONFIG.");
   }
   const high=await pcDbLegacyMaximums(context),id=pcDbNextID(code,input.form.RequestID,high,
    lookups.tblSalespeople.records,existing,pcDbRecords(db.tblIDRegister),journals);
   const plan=pcDbMakePlan(input,lookups,verified.config,id);
   // Last source verification before the persistent journal is written.
   const latest=await pcDbCaptureInput(context,verified);
   if(latest.signature!==input.signature||latest.form.RequestID!==input.form.RequestID)throw Error("Input changed during save preparation; retry.");
   const now=plan.request.CreatedAt;
   journalStarted=true;
   await pcDbInsertRecord(context,"tblSaveJournal",{SaveToken:plan.saveToken,RequestKey:plan.request.RequestKey,
    RequestID:plan.request.RequestID,State:"PREPARED",PayloadJSON:JSON.stringify(plan),CreatedAt:now,UpdatedAt:now,Notes:""});
   await pcDbExecutePlan(context,plan);
   let idWritten=false;
   // An offer form change during a long save must not attach an ID to a different draft.
   try{
    const after=await pcDbCaptureInput(context,verified);
    if(after.signature===input.signature&&after.form.RequestID===input.form.RequestID){
     const idCell=verified.sheet.getRange("D9");idCell.values=[[plan.request.RequestID]];await context.sync();idCell.load("values");await context.sync();
     idWritten=idCell.values[0][0]===plan.request.RequestID;
    }
   }catch(_){/* committed records remain valid even if the form changed */}
   return {plan,idWritten};
  });
 }catch(error){
  if(journalStarted)throw Error((error.message||String(error))+"\n\nA save journal may already exist. Do not create a duplicate. Use Resume Interrupted Save or Find Saved Request.");
  throw error;
 }
}
async function pcResumeProjectCRequestSave(){
 return await Excel.run(async context=>{
  await pcVerifyAccommodationWriteContext(context);
  const all=await pcDbReadReady(context),pending=pcDbRecords(all.tblSaveJournal).filter(j=>j.State!=="COMMITTED");
  if(!pending.length)return null;
  if(pending.length!==1)throw Error("Multiple uncommitted journals found; manual review required.");
  const j=pending[0];let plan;
  try{plan=JSON.parse(j.PayloadJSON);}catch(_){throw Error("Uncommitted journal is unreadable. Do not create a new request.");}
  if(plan?.v===3){
   if(typeof pcOutcomeExecutePlan!=="function")throw Error("Commercial outcome module is not loaded. Do not retry until it is available.");
   await pcOutcomeExecutePlan(context,plan);return {outcome:plan};
  }
  if(plan?.v===2){
   if(typeof pcRevisionExecutePlan!=="function")throw Error("Offer revision module is not loaded. Do not retry until it is available.");
   await pcRevisionExecutePlan(context,plan);return {revision:plan,markerUpdated:false};
  }
  pcDbValidatePlan(plan);
  if(j.SaveToken!==plan.saveToken||j.RequestKey!==plan.request.RequestKey||j.RequestID!==plan.request.RequestID)
   throw Error("Journal identity does not match the saved payload.");
  await pcDbExecutePlan(context,plan);
  return {plan,idWritten:false};
 });
}
async function pcFindProjectCSavedRequest(id){
 if(typeof pcRevisionFindSavedRequest==="function")return await pcRevisionFindSavedRequest(id);
 return await Excel.run(async context=>{
  await pcVerifyAccommodationWriteContext(context);
  const db=await pcDbReadReady(context),key=pcDbCode(id);
  if(!key)throw Error("Enter a Request ID.");
  const matches=pcDbRecords(db.tblRequests).filter(r=>pcDbCode(r.RequestID)===key);
  if(matches.length!==1)throw Error(matches.length?"Duplicate Request ID; manual review required.":"No saved request found: "+key);
  const request=matches[0],journals=pcDbRecords(db.tblSaveJournal).filter(j=>j.RequestKey===request.RequestKey&&j.State==="COMMITTED");
  if(journals.length!==1)throw Error("Request is not verified as committed. Use Resume Interrupted Save.");
  const arrangements=pcDbRecords(db.tblArrangements).filter(a=>a.RequestKey===request.RequestKey);
  const aks=new Set(arrangements.map(a=>a.ArrangementKey));
  const scenarios=pcDbRecords(db.tblScenarios).filter(s=>s.RequestKey===request.RequestKey&&aks.has(s.ArrangementKey));
  const sks=new Set(scenarios.map(s=>s.ScenarioKey));
  const rooms=pcDbRecords(db.tblRoomLines).filter(r=>sks.has(r.ScenarioKey)&&aks.has(r.ArrangementKey));
  let saved;try{saved=pcDbValidatePlan(JSON.parse(journals[0].PayloadJSON));}
  catch(_){throw Error("The committed request journal is unreadable; manual review required.");}
  // Until Change Input and revisions are implemented, stored records must
  // match the verified initial save. Never report a partial retrieval as complete.
  if(!pcDbSame(pcDbArray("tblRequests",request),pcDbArray("tblRequests",saved.request))||
    arrangements.length!==1||!pcDbSame(pcDbArray("tblArrangements",arrangements[0]),pcDbArray("tblArrangements",saved.arrangement))||
    scenarios.length!==saved.scenarios.length||rooms.length!==saved.rooms.length||
    saved.scenarios.some(x=>!scenarios.some(y=>pcDbSame(pcDbArray("tblScenarios",x),pcDbArray("tblScenarios",y))))||
    saved.rooms.some(x=>!rooms.some(y=>pcDbSame(pcDbArray("tblRoomLines",x),pcDbArray("tblRoomLines",y))))) {
   throw Error("Saved records no longer match their committed journal. Review database integrity before use.");
  }
  return {request,arrangements,scenarios,rooms};
 });
}
function pcDbDateText(n){return pcValidStayDate(n)?new Date(Date.UTC(1899,11,30)+n*86400000).toISOString().slice(0,10):"(unknown)";}
function pcFormatRequestSave(result) {
 if(result.outcome&&typeof pcFormatOutcomeSave==="function")return pcFormatOutcomeSave(result);
 if(result.revision&&typeof pcFormatOfferRevisionSave==="function")return pcFormatOfferRevisionSave(result);
 const p=result.plan,a=p.assessment||{};
 return "REQUEST SAVED AND VERIFIED\n\nRequest ID: "+p.request.RequestID+"\nArrangement: A01\nScenarios: "+p.scenarios.length+
  "\nAccommodation lines: "+p.rooms.length+"\nStatus: Offer/Pending\n\nIncomplete items at save: "+(a.incomplete||0)+
  "\nReview warnings: "+(a.review||0)+"\n\n"+(result.idWritten?"Request ID written to OFFER INPUT.":"Saved ID: "+p.request.RequestID+" (input form not changed).")+
  "\nNo legacy calendar rows modified. This is a new pending request, not a confirmed commitment.";
}
function pcFormatSavedRequest(data){
 const r=data.request,lines=["SAVED REQUEST — "+r.RequestID,"",...(data.revisionNumber?["Offer revision: R"+String(data.revisionNumber).padStart(2,"0")]:[]),"Status: "+r.StatusCode,...(pcValidStayDate(r.ConfirmationDate)?["First confirmation: "+pcDbDateText(r.ConfirmationDate)]:[]),...(pcValidStayDate(r.LostDate)?["Lost date: "+pcDbDateText(r.LostDate)]:[]),...(pcValidStayDate(r.CancellationDate)?["Cancellation date: "+pcDbDateText(r.CancellationDate)]:[]),...(r.LostReasonCode?["Lost reason: "+r.LostReasonCode]:[]),
  "Salesperson: "+r.SalespersonCode,"Client: "+(r.ClientName||"(not supplied)"),"Group: "+(r.GroupName||"(not supplied)"),
  "Request type: "+r.RequestTypeCode,"Request date: "+pcDbDateText(r.RequestDate),"Offer date: "+pcDbDateText(r.OfferDate),
  "Contact: "+(r.ContactName||"(not supplied)"),"Email: "+(r.ContactEmail||"(not supplied)"),
  "Phone: "+(r.ContactPhone||"(not supplied)"),"Country: "+(r.Country||"(not supplied)"),"Notes: "+(r.GeneralNotes||"(none)"),""];
 for(const a of data.arrangements){
  lines.push(a.ArrangementReference+" — "+(a.GroupName||a.ArrangementType)+" ["+a.StatusCode+"]");
  for(const s of data.scenarios.filter(s=>s.ArrangementKey===a.ArrangementKey)){
   lines.push("  "+s.ScenarioName+" ("+s.ScenarioState+")");
   for(const l of data.rooms.filter(l=>l.ScenarioKey===s.ScenarioKey&&l.ArrangementKey===a.ArrangementKey)){
    const value=v=>pcDbBlank(v)?"?":String(v);
    lines.push("    "+l.RecordStage+" ["+l.LineStatus+"] | "+value(l.RoomQuantity)+" × "+value(l.RoomCode)+" "+value(l.Occupancy)+" / "+value(l.RateBasis),
      "    "+pcDbDateText(l.ArrivalDate)+" to "+pcDbDateText(l.DepartureDate)+" | RO: "+value(l.QuotedRORate)+" EUR, BF: "+value(l.BreakfastRate)+" EUR, extra bed: "+value(l.ExtraBedRate)+" EUR",
      "    Adults/children: "+value(l.AdultsPerRoom)+"/"+value(l.ChildrenPerRoom)+", paying BF: "+value(l.BreakfastPayingGuestsPerRoom)+", complimentary rooms: "+value(l.ComplimentaryRooms));
   }
  }
 }
 lines.push("","Read-only retrieval. OFFER INPUT and database records were not modified.");
 return lines.join("\n");
}
