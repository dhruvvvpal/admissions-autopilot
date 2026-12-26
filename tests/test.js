const fs=require('fs'),vm=require('vm'),assert=require('assert');
const sheets={},mails=[],props={};let failMail=0,n=0,paid=false;
function mk(){const d=[];return{d,getDataRange:()=>({getValues:()=>d.map(r=>r.slice())}),
 appendRow:r=>d.push(r.slice()),setFrozenRows(){},
 getRange:(r,c)=>({setValue:v=>d[r-1][c-1]=v,setValues:vs=>vs.forEach((x,i)=>d[r-1+i]=x.slice())})}}
const chain={timeBased:()=>chain,everyHours:()=>chain,create(){}};
const ctx={console,
 SpreadsheetApp:{getActive:()=>({getSheetByName:k=>sheets[k]||null,insertSheet:k=>sheets[k]=mk(),rename(){},deleteSheet(){}})},
 ScriptApp:{getProjectTriggers:()=>[],newTrigger:()=>chain,getService:()=>({getUrl:()=>'https://x/exec'})},
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]||null})},
 LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},
 Utilities:{getUuid:()=>'t'+(++n),sleep(){},formatDate:d=>d.toISOString().slice(0,10),base64Encode:s=>Buffer.from(s).toString('base64')},
 MailApp:{sendEmail:(to,s)=>{if(failMail>0){failMail--;throw new Error('quota')}mails.push([to,s])}},
 UrlFetchApp:{fetch:(u,o)=>({getResponseCode:()=>200,getContentText:()=>JSON.stringify(
   o.method==='post'?{id:'pl_1',short_url:'https://rzp/x'}:{status:paid?'paid':'created',short_url:'https://rzp/x'})})}};
vm.createContext(ctx);vm.runInContext(fs.readFileSync(__dirname+"/../src/Code.gs",'utf8'),ctx);
const run=c=>vm.runInContext(c,ctx);
ctx.setup();
const app=(o={})=>ctx.submitApplication({name:'Test User',email:'a@example.com',phone:'9999999999',course:'Robotics',...o});
const L=()=>sheets.Leads.d, col=h=>run(`COL['${h}']`);
assert(!app({email:'bad'}).ok);assert(!app({phone:'12'}).ok);assert(!app({course:'X'}).ok);assert(!app({website:'spam'}).ok);
assert.strictEqual(L().length,1);
assert(app().ok);assert.strictEqual(mails.length,1);
assert(!app({email:'A@example.com'}).ok,'duplicate');
assert(ctx.simulatePayment('t1').ok);assert(ctx.simulatePayment('t1').ok);
assert.strictEqual(mails.length,2,'onboarding once');
assert.strictEqual(L()[1][col('Mentor')],'Mentor B');
assert(!ctx.simulatePayment('nope').ok);
failMail=3;assert(app({email:'b@example.com'}).ok);assert.strictEqual(L()[2][col('WelcomeSent')],'');
ctx.hourlyJob();assert(L()[2][col('WelcomeSent')],'retried');
L()[2][col('Timestamp')]=new Date(Date.now()-2*864e5);
let m=mails.length;ctx.hourlyJob();ctx.hourlyJob();assert.strictEqual(mails.length,m+1,'one reminder');
sheets.Mentors.d[2][3]=1;ctx.simulatePayment('t2');assert.strictEqual(L()[2][col('Mentor')],'Unassigned');
assert(app({email:'c@example.com',name:'=HYPERLINK()'}).ok);assert(L()[3][col('Name')].startsWith("'"));
props.RAZORPAY_KEY_ID='rzp_test_abc';props.RAZORPAY_KEY_SECRET='s';
assert(!ctx.simulatePayment('t3').ok,'no simulation with keys');
run("createPaymentLink_('t3')");run("reconcile_('t3')");assert.strictEqual(L()[3][col('Status')],'Applied');
paid=true;run("reconcile_('t3')");assert.strictEqual(L()[3][col('Status')],'Enrolled');
sheets.Mentors.d[2][1]='mb@example.com';let k=mails.length;ctx.hourlyJob();
assert(mails.slice(k).some(x=>x[0]==='mb@example.com'),'mentor told');
k=mails.length;ctx.hourlyJob();assert.strictEqual(mails.length,k,'no repeats');
assert.strictEqual(L()[2][col('Mentor')],'Unassigned');sheets.Mentors.d[2][3]=5;ctx.hourlyJob();
assert.strictEqual(L()[2][col('Mentor')],'Mentor B','assigned later');
assert(mails.slice(k).some(x=>x[1]==='Your mentor is confirmed'));
const Z=sheets.Enrollments.d;assert.strictEqual(Z.length-1,L().slice(1).filter(r=>r[col('Status')]==='Enrolled'&&r[col('Mentor')]!=='Unassigned').length,'one session row per matched student');assert(Z[1][5].endsWith('T17:00:00+05:30'));
console.log('all tests passed');
