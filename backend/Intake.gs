// Storefront backend. Set OWNER_PASSWORD in Apps Script Script Properties.
const EMAIL="layerthefavorite@gmail.com";
const FOLDER_NAME="Layer the Favorite site";
const SPREADSHEET_ID="1H8XydHr-gezb5AHvteDBpLKdmxUVpvkR6A4l63Hqotk";
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function folder(){const it=DriveApp.getFoldersByName(FOLDER_NAME);return it.hasNext()?it.next():DriveApp.createFolder(FOLDER_NAME)}
function dataFile(){const f=folder(),it=f.getFilesByName("site.json");return it.hasNext()?it.next():f.createFile("site.json",'{"p":{},"hero":null}')}
function doGet(){return out(JSON.parse(dataFile().getBlob().getDataAsString()))}
function norm(v){return String(v||"").toLowerCase().replace(/[’']/g,"").replace(/\s+/g," ").trim()}
function safe(v){const s=String(v==null?"":v);return /^[\s]*[=+@-]/.test(s)?"'"+s:s}
function saveRequest(d){
 const f=d.fields||{},id=String(d.requestId||"");
 if(!["order_inquiry","custom_request"].includes(d.kind)||!/^[a-f0-9-]{36}$/i.test(id)||!String(f.name||"").trim()||!String(f.contact||"").trim()||!String(f.item||"").trim()||!Number.isInteger(Number(f.qty))||Number(f.qty)<1)throw Error("Invalid request");
 if(JSON.stringify(d).length>50000)throw Error("Request too large");
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 let rowNumber;
 try{
 const sheet=SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Form Responses");
 const headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getDisplayValues()[0].map(norm);
 const labels=["Timestamp","1. Your name","Email Address","What's the best way to contact you?","4. Tell me what you'd like!- Please remember to include all details, if there is a picture please include that too","How many would you like?","Approximate size","What colors would you like?- I will show you examples before I print to confirm colors","When do you need it?","What price range are you hoping to stay within?","Anything else I should know?","Before submitting"];
 const cols=labels.map(v=>headers.indexOf(norm(v)));
 if(cols.some(i=>i<0))throw Error("Required sheet headers missing");
 const marker="Website request "+id;
 if(sheet.getLastRow()>1){
 const hit=sheet.getRange(2,cols[11]+1,sheet.getLastRow()-1,1).createTextFinder(marker).matchEntireCell(true).findNext();
 if(hit)return {ok:true,formRow:hit.getRow(),requestId:id,duplicate:true};
 }
 const values=[new Date(),f.name,f.contact,f.pref||d.kind,f.item,f.qty,f.size,f.colors,f.date,f.budget,f.notes,marker];
 const row=new Array(headers.length).fill("");
 cols.forEach((c,i)=>row[c]=i===0?values[i]:safe(values[i]));
 sheet.appendRow(row);SpreadsheetApp.flush();rowNumber=sheet.getLastRow();
 }finally{lock.releaseLock()}
 let emailSent=true;
 try{MailApp.sendEmail(EMAIL,"Website "+d.kind+" — "+String(f.name).replace(/[\r\n]/g," ").slice(0,100),String(d.message||"").slice(0,20000)+"\n\nReference: "+id+"\nForm Responses row: "+rowNumber)}catch(e){emailSent=false;console.error("Inquiry saved; notification failed")}
 return {ok:true,formRow:rowNumber,requestId:id,emailSent};
}
function doPost(e){
 try{
 const d=JSON.parse(e.postData.contents||"{}");
 if(d.kind)return out(saveRequest(d));
 const password=PropertiesService.getScriptProperties().getProperty("OWNER_PASSWORD");
 if(!password||d.password!==password)return out({error:"Wrong password"});
 if(d.action==="check")return out({ok:true});
 if(d.action==="save"){dataFile().setContent(JSON.stringify(d.site));return out({ok:true})}
 if(d.action==="upload"){const blob=Utilities.newBlob(Utilities.base64Decode(d.data),"image/jpeg",d.name||"photo.jpg");const file=folder().createFile(blob);file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);return out({url:"https://lh3.googleusercontent.com/d/"+file.getId()})}
 return out({error:"Unknown action"});
 }catch(e){console.error(String(e));return out({ok:false,error:"Request could not be processed"})}
}
