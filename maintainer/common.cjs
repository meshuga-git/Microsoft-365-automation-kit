'use strict';

/** Shared native-flow construction. This is a build tool, not a staff runtime. */
const {action,workflow,manualTrigger}=require('./flow-package.cjs');
const q=s=>"'"+String(s).replaceAll("'","''")+"'";
const ok=name=>name?{[name]:['Succeeded']}:{};
const done=name=>({[name]:['Succeeded','Failed','TimedOut','Skipped']});
const fail=name=>({[name]:['Failed','TimedOut']});
const expr=s=>s.startsWith('@')?s:'@'+s;
const compose=(inputs,after)=>({type:'Compose',inputs,runAfter:typeof after==='string'?ok(after):(after||{})});
const cond=(expression,actions,otherwise={},after)=>({type:'If',expression:expr(expression),actions,else:{actions:otherwise},runAfter:typeof after==='string'?ok(after):(after||{})});
const each=(source,actions,after)=>({type:'Foreach',foreach:expr(source),actions,runAfter:typeof after==='string'?ok(after):(after||{}),runtimeConfiguration:{concurrency:{repetitions:1}}});
const scope=(actions,after)=>({type:'Scope',actions,runAfter:typeof after==='string'?ok(after):(after||{})});
const set=(name,value,after)=>({type:'SetVariable',inputs:{name,value},runAfter:typeof after==='string'?ok(after):(after||{})});
const append=(name,value,after)=>({type:'AppendToArrayVariable',inputs:{name,value},runAfter:typeof after==='string'?ok(after):(after||{})});
const init=(name,type,value,after)=>({type:'InitializeVariable',inputs:{variables:[{name,type,value}]},runAfter:typeof after==='string'?ok(after):(after||{})});
const query=(from,where,after)=>({type:'Query',inputs:{from:expr(from),where:expr(where)},runAfter:typeof after==='string'?ok(after):(after||{})});
const stop=(message,status='Failed',after)=>({type:'Terminate',inputs:status==='Failed'?{runStatus:status,runError:{code:'FAK_HOLD',message}}:{runStatus:status},runAfter:typeof after==='string'?ok(after):(after||{})});
const recurrence=(minutes=15)=>({type:'Recurrence',recurrence:{frequency:'Minute',interval:minutes},runtimeConfiguration:{concurrency:{runs:1}}});
const c=k=>`outputs('Configuration')?['${k}']`;
const d=n=>`body('${n}')?['d']`;
const rows=n=>`${d(n)}?['results']`;
const etag=n=>`${d(n)}?['__metadata']?['etag']`;
const item=n=>`items('${n}')`;
const li=list=>`_api/web/lists/getbytitle('${list}')`;
function eqFilter(field,value){return `concat(${q(field+' eq ')},decodeUriComponent('%27'),replace(string(${value}),decodeUriComponent('%27'),decodeUriComponent('%27%27')),decodeUriComponent('%27'))`;}
function andFilter(...parts){return 'concat('+parts.join(", ' and ', ")+')';}
function listQuery(list,filter,top=101,select,order){
  const tail=`&$top=${top}${select?'&$select='+select:''}${order?'&$orderby='+order:''}`;
  return filter?expr(`concat(${q(li(list)+'/items?$filter=')},uriComponent(${filter}),${q(tail)})`):li(list)+`/items?$top=${top}${select?'&$select='+select:''}${order?'&$orderby='+order:''}`;
}
function rowUri(list,id){return expr(`concat(${q(li(list)+'/items(')},string(${id}),')')`);}
function http(uri,method='GET',body,after,headers={}){
  const p={dataset:expr(c('siteUrl')),'parameters/method':method,'parameters/uri':uri,'parameters/headers':{Accept:'application/json;odata=verbose',...headers}};
  if(body!==undefined){p['parameters/body']=body;if(!p['parameters/headers']['Content-Type'])p['parameters/headers']['Content-Type']='application/json;odata=nometadata';}
  return action('shared_sharepointonline','HttpRequest',p,typeof after==='string'?ok(after):(after||{}),{retryPolicy:{type:method==='GET'?'exponential':'none',...(method==='GET'?{count:3,interval:'PT10S'}:{})}});
}
function write(actions,name,uri,data,after,match){
  actions[name+'_Payload']=compose(data,after);
  const headers=match?{'IF-MATCH':expr(match),'X-HTTP-Method':'MERGE'}:{};
  actions[name]=http(uri,'POST',expr(`string(outputs('${name}_Payload'))`),name+'_Payload',headers);
  return name;
}
function readSettings(actions,config,after){
  actions.Configuration=compose(config,after);
  actions.Read_settings=http(listQuery('FAK-Settings',eqFilter('Title',q('Control')),2), 'GET',undefined,'Configuration');
  actions.Settings=compose(expr(`first(${rows('Read_settings')})`),'Read_settings');
  actions.Check_workspace=cond(`or(not(equals(length(${rows('Read_settings')}),1)),not(equals(outputs('Settings')?['WorkspaceKey'],${c('workspaceKey')})))`,{Wrong_workspace:stop('This package does not own this SharePoint workspace. Check the configuration and import a matching package.')},{},'Settings');
  return 'Check_workspace';
}
function ownedFilter(extra){return andFilter(eqFilter('WorkspaceKey',c('workspaceKey')),extra);}
function safeGetList(list,extra,top=101,select,order){return listQuery(list,ownedFilter(extra),top,select,order);}
module.exports={action,workflow,manualTrigger,q,ok,done,fail,expr,compose,cond,each,scope,set,append,init,query,stop,recurrence,c,d,rows,etag,item,li,eqFilter,andFilter,listQuery,rowUri,http,write,readSettings,ownedFilter,safeGetList};
