'use strict';
const H=require('./common.cjs');
const S=require('./schema.cjs');
const {q,ok,fail,done,expr,compose,cond,each,scope,set,append,init,query,stop,c,d,rows,li,eqFilter,listQuery,http,workflow,manualTrigger}=H;

function setup(config){
  const schema=S.makeSchema(config);
  const definitions=[...schema.lists.map(x=>({...x,library:false})),...schema.libraries.map(x=>({...x,library:true}))].map(list=>({
    title:list.title,description:list.description,body:S.createListBody(list,list.library),library:list.library,
    titleUnique:!!list.titleUnique,
    fields:list.fields.map(field=>({name:field.name,type:field.type,unique:!!field.unique,indexed:!!field.indexed,required:!!field.required,defaultValue:field.default===undefined?null:String(typeof field.default==='boolean'?(field.default?1:0):field.default),body:S.createFieldBody(list.title,field)})),
    views:list.views.map((v,i)=>({name:v.name,body:{parameters:{__metadata:{type:'SP.ViewCreationInformation'},Title:v.name,ViewFields:{results:v.fields},Query:v.query,RowLimit:v.rowLimit,Paged:v.paged,ViewTypeKind:1,PersonalView:false,SetAsDefaultView:i===0}}})),
    seeds:(list.seeds||[]).map(seed=>({keyField:list.titleUnique?'Title':list.fields.find(x=>x.unique)?.name,keyValue:seed[list.titleUnique?'Title':list.fields.find(x=>x.unique)?.name],body:seed}))
  }));
  const a={Configuration:compose(config),Initialize_problems:init('SetupProblems','array',[],'Configuration'),Initialize_list_problems:init('ListProblems','array',[],'Initialize_problems'),Schema:compose(definitions,'Initialize_list_problems')};
  a.Read_existing_lists=http("_api/web/lists?$select=Title,Description,BaseTemplate,EnableVersioning&$filter=startswith(Title,'FAK-')&$top=101",'GET',undefined,'Schema');
  a.Foreign_lists=query(rows('Read_existing_lists'),`not(endsWith(coalesce(item()?['Description'],''),concat('FAK workspace ',${c('workspaceKey')})))`,'Read_existing_lists');
  a.Refuse_foreign_workspace=cond(`or(greater(length(${rows('Read_existing_lists')}),100),not(empty(${d('Read_existing_lists')}?['__next'])),greater(length(body('Foreign_lists')),0))`,{Stop_foreign_workspace:stop('Existing FAK resources belong to a different or unknown workspace. Use a new test site; this setup will not overwrite them.')},{},'Foreign_lists');
  const ls={
    Reset_list_problems:set('ListProblems',[]),
    Find_list:query(rows('Read_existing_lists'),"equals(item()?['Title'],items('Each_list')?['title'])",'Reset_list_problems'),
    Create_missing_list:cond("equals(length(body('Find_list')),0)",{
      Create_list:http('_api/web/lists','POST',"@string(items('Each_list')?['body'])",undefined,{'Content-Type':'application/json;odata=verbose'})
    },{},'Find_list'),
    Read_fields:http("@concat('_api/web/lists/getbytitle(''',items('Each_list')?['title'],''')/fields?$select=InternalName,TypeAsString,EnforceUniqueValues,Indexed,Required,DefaultValue&$top=501')",'GET',undefined,'Create_missing_list')
  };
  ls.Check_field_page=cond(`or(greater(length(${rows('Read_fields')}),500),not(empty(${d('Read_fields')}?['__next'])))`,{Incomplete_field_inventory:append('ListProblems','Field inventory exceeds the supported limit; no schema edits were attempted.')},{},'Read_fields');
  ls.Existing_list_record=compose("@first(if(empty(body('Find_list')),createArray(json('{}')),body('Find_list')))",'Check_field_page');
  ls.Check_existing_list=cond("and(greater(length(body('Find_list')),0),or(not(equals(outputs('Existing_list_record')?['BaseTemplate'],if(items('Each_list')?['library'],101,100))),not(equals(outputs('Existing_list_record')?['EnableVersioning'],true))))",{Existing_list_problem:append('ListProblems','The existing owned list has an unexpected template or versioning setting. Review it before resuming setup.')},{},'Existing_list_record');
  ls.Find_title_field=query(rows('Read_fields'),"equals(item()?['InternalName'],'Title')",'Check_existing_list');
  ls.Check_title_field=cond("or(not(equals(length(body('Find_title_field')),1)),not(equals(first(body('Find_title_field'))?['TypeAsString'],'Text')))",{Invalid_title_field:append('ListProblems','The built-in Title field is missing or has an unexpected type.')},{},'Find_title_field');
  ls.Check_existing_fields=each("items('Each_list')?['fields']",{
    Find_expected_field:query(rows('Read_fields'),"equals(item()?['InternalName'],items('Check_existing_fields')?['name'])"),
    Existing_field_record:compose("@first(if(empty(body('Find_expected_field')),createArray(json('{}')),body('Find_expected_field')))",'Find_expected_field'),
    Existing_field_mismatch:cond("and(greater(length(body('Find_expected_field')),0),or(not(equals(length(body('Find_expected_field')),1)),not(equals(outputs('Existing_field_record')?['TypeAsString'],items('Check_existing_fields')?['type'])),not(equals(outputs('Existing_field_record')?['EnforceUniqueValues'],items('Check_existing_fields')?['unique'])),and(equals(items('Check_existing_fields')?['indexed'],true),not(equals(outputs('Existing_field_record')?['Indexed'],true))),not(equals(outputs('Existing_field_record')?['Required'],items('Check_existing_fields')?['required'])),and(equals(items('Check_existing_fields')?['name'],'WorkspaceKey'),not(equals(outputs('Existing_field_record')?['DefaultValue'],outputs('Configuration')?['workspaceKey'])))))",{
      Record_field_mismatch:append('ListProblems',"@concat(items('Check_existing_fields')?['name'],': existing type, unique/indexed/required constraint or workspace default does not match this schema. It was not changed.')")
    },{},'Existing_field_record')
  },'Check_title_field');
  const provision={};
  provision.Title_unique=cond("equals(items('Each_list')?['titleUnique'],true)",{
    Index_title:http("@concat('_api/web/lists/getbytitle(''',items('Each_list')?['title'],''')/fields/getbyinternalnameortitle(''Title'')')",'POST','{"Indexed":true}',undefined,{'IF-MATCH':'*','X-HTTP-Method':'MERGE'}),
    Enforce_title_unique:http("@concat('_api/web/lists/getbytitle(''',items('Each_list')?['title'],''')/fields/getbyinternalnameortitle(''Title'')')",'POST','{"EnforceUniqueValues":true}','Index_title',{'IF-MATCH':'*','X-HTTP-Method':'MERGE'})
  });
  provision.Each_field=each("items('Each_list')?['fields']",{
    Field_found:query(rows('Read_fields'),"equals(item()?['InternalName'],items('Each_field')?['name'])"),
    Create_missing_field:cond("equals(length(body('Field_found')),0)",{
      Create_field:http("@concat('_api/web/lists/getbytitle(''',items('Each_list')?['title'],''')/fields/createFieldAsXml')",'POST',"@string(items('Each_field')?['body'])",undefined,{'Content-Type':'application/json;odata=verbose'})
    },{},'Field_found')
  },'Title_unique');
  provision.Read_views=http("@concat('_api/web/lists/getbytitle(''',items('Each_list')?['title'],''')/views?$select=Title&$top=101')",'GET',undefined,'Each_field');
  provision.Check_view_page=cond(`or(greater(length(${rows('Read_views')}),100),not(empty(${d('Read_views')}?['__next'])))`,{Incomplete_view_inventory:append('ListProblems','View inventory exceeds the supported limit; views and seeds were not changed.')},{},'Read_views');
  const viewsAndSeeds={};
  viewsAndSeeds.Each_view=each("items('Each_list')?['views']",{
    View_found:query(rows('Read_views'),"equals(item()?['Title'],items('Each_view')?['name'])"),
    Create_missing_view:cond("equals(length(body('View_found')),0)",{
      Create_view:http("@concat('_api/web/lists/getbytitle(''',items('Each_list')?['title'],''')/views/add')",'POST',"@string(items('Each_view')?['body'])",undefined,{'Content-Type':'application/json;odata=verbose'})
    },{},'View_found')
  });
  viewsAndSeeds.Each_seed=each("items('Each_list')?['seeds']",{
    Seed_found:http("@concat('_api/web/lists/getbytitle(''',items('Each_list')?['title'],''')/items?$filter=',uriComponent(concat(items('Each_seed')?['keyField'],' eq ',decodeUriComponent('%27'),replace(string(items('Each_seed')?['keyValue']),decodeUriComponent('%27'),decodeUriComponent('%27%27')),decodeUriComponent('%27'))),'&$top=2')"),
    Create_missing_seed:cond(`equals(length(${rows('Seed_found')}),0)`,{
      Create_seed:http("@concat('_api/web/lists/getbytitle(''',items('Each_list')?['title'],''')/items')",'POST',"@string(items('Each_seed')?['body'])")
    },{Validate_existing_seed:cond(`or(not(equals(length(${rows('Seed_found')}),1)),not(equals(first(${rows('Seed_found')})?['WorkspaceKey'],${c('workspaceKey')})))`,{Foreign_seed:append('ListProblems',"@concat(items('Each_seed')?['keyField'],': an existing seed record has a different ownership marker. It was not changed.')")})},'Seed_found')
  },'Each_view');
  provision.Provision_views_and_seeds=cond("equals(length(variables('ListProblems')),0)",viewsAndSeeds,{},'Check_view_page');
  ls.Provision_valid_shape=cond("equals(length(variables('ListProblems')),0)",provision,{},'Check_existing_fields');
  ls.Record_schema_problems=cond("greater(length(variables('ListProblems')),0)",{
    Append_schema_problem:append('SetupProblems',"@concat(items('Each_list')?['title'],': ',join(variables('ListProblems'),' | '))")
  },{},'Provision_valid_shape');
  const per={Provision_list:scope(ls),Record_setup_problem:append('SetupProblems',"@concat(items('Each_list')?['title'],': setup stopped. Open this run and inspect the failed action. Do not enable workers until setup succeeds.')",fail('Provision_list'))};
  a.Each_list=each("outputs('Schema')",per,'Refuse_foreign_workspace');
  a.Setup_result=cond("or(greater(length(variables('SetupProblems')),0),not(equals(actions('Each_list')?['status'],'Succeeded')))",{
    Stop_incomplete_setup:stop("@concat('Setup is incomplete. ',join(variables('SetupProblems'),' | '),' Review this run before enabling workers.')")
  },{Setup_complete:compose('Workspace provisioning is complete. New installations start with publishing disabled. Existing control values were preserved. Open FAK-Settings and FAK-Roles, then follow the Quick Start.')},done('Each_list'));
  return {key:'01-setup',displayName:'FAK 01 — Set up test workspace',description:'Create isolated SharePoint lists, views and libraries. No Planner tasks or mail drafts are created. Re-entry only uses this deployment marker.',definition:workflow(a,manualTrigger())};
}
module.exports={setup};
