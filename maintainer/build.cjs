'use strict';

/** Optional maintainer build: Node.js 24, built-in modules only. */
const fs=require('node:fs');
const path=require('node:path');
const {createHash}=require('node:crypto');
const {buildPackage,zip}=require('./flow-package.cjs');
const {setup}=require('./setup.cjs');
const {prepareEngagements}=require('./engagements.cjs');
const {plannerWorker,recoverTask}=require('./planner.cjs');
const {stageExcel,draftWorker}=require('./mail.cjs');
const {recurrenceProposals}=require('./recurrence.cjs');
const {TEMPLATE_SEEDS}=require('./schema.cjs');

const version='3.0.0-prototype';
const root=path.resolve(process.env.FAK_KIT_DIR||path.join(__dirname,fs.existsSync(path.join(__dirname,'..','QUICK-START.md'))?'..':'../native-kit/firm-automation-kit'));
const genericConfig={siteUrl:'$$SITE_URL$$',tenantHost:'$$TENANT_HOST$$',sitePath:'$$SITE_PATH$$',siteRelativePath:'$$SITE_PATH$$',workspaceKey:'00000000-0000-0000-0000-000000000000',ownerEmail:'$$OWNER_EMAIL$$',groupId:'$$GROUP_ID$$',planId:'$$PLAN_ID$$',bucketName:'$$BUCKET_NAME$$',excelDrive:'$$EXCEL_DRIVE$$'};
function descriptors(config=genericConfig){return [setup(config),prepareEngagements(config),plannerWorker(config),stageExcel(config),draftWorker(config),recurrenceProposals(config),recoverTask(config)];}
const escape=s=>String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;');
function markdownHtml(md){
  const inline=s=>escape(s).replace(/\[([^\]]+)\]\((https:\/\/[^\s)]+)\)/g,'<a href="$2" target="_blank" rel="noopener noreferrer">$1</a>').replace(/\*\*([^*]+)\*\*/g,'<strong>$1</strong>').replace(/`([^`]+)`/g,'<code>$1</code>');
  const lines=md.split(/\r?\n/),out=[];let list='',code=false;
  const close=()=>{if(list){out.push(`</${list}>`);list='';}};
  for(let i=0;i<lines.length;i++){
    const line=lines[i];if(/^```/.test(line)){close();out.push(code?'</code></pre>':'<pre><code>');code=!code;continue;}
    if(code){out.push(escape(line)+'\n');continue;}if(!line.trim()){close();continue;}
    const h=/^(#{1,4}) (.*)$/.exec(line);if(h){close();out.push(`<h${h[1].length}>${inline(h[2])}</h${h[1].length}>`);continue;}
    if(line.startsWith('|')&&/^\|[\s:|-]+\|$/.test(lines[i+1]||'')){
      close();const cells=r=>r.trim().slice(1,-1).split('|').map(x=>x.trim());out.push('<table><thead><tr>'+cells(line).map(x=>'<th>'+inline(x)+'</th>').join('')+'</tr></thead><tbody>');i++;
      while((lines[i+1]||'').startsWith('|'))out.push('<tr>'+cells(lines[++i]).map(x=>'<td>'+inline(x)+'</td>').join('')+'</tr>');out.push('</tbody></table>');continue;
    }
    const li=/^\s*(?:(\d+)\.|[-*])\s+(.*)$/.exec(line);if(li){const kind=li[1]?'ol':'ul';if(kind!==list){close();list=kind;out.push(`<${kind}${li[1]?` start="${li[1]}"`:''}>`);}out.push('<li>'+inline(li[2])+'</li>');continue;}
    close();out.push('<p>'+inline(line)+'</p>');
  }close();return out.join('\n');
}
function build(){
  fs.mkdirSync(path.join(root,'packages'),{recursive:true});fs.mkdirSync(path.join(root,'examples'),{recursive:true});
  const specs=descriptors();const packages=[];const hashes=[];
  for(const spec of specs){
    const built=buildPackage(spec);
    const files=JSON.parse(JSON.stringify(built.files).replaceAll('00000000-0000-0000-0000-000000000000','$$WORKSPACE_KEY$$').replaceAll('$$owner_email$$','$$OWNER_EMAIL$$'));
    const data=zip(files);fs.writeFileSync(path.join(root,'packages',spec.key+'.zip'),data);
    packages.push({key:spec.key,displayName:spec.displayName,files});
    hashes.push({file:'packages/'+spec.key+'.zip',sha256:createHash('sha256').update(data).digest('hex'),actionCount:built.validation.actionCount,connectors:built.validation.connectors});
  }
  const guides=['QUICK-START.md','GUIDE.md','TESTING.md'].filter(f=>fs.existsSync(path.join(root,f))).map(f=>markdownHtml(fs.readFileSync(path.join(root,f),'utf8'))).join('\n<hr>\n');
  const payload={version,packages,guideHtml:guides};
  const html=fs.readFileSync(path.join(__dirname,'configurator.html'),'utf8').replace('/*__KIT_PAYLOAD__*/',()=>JSON.stringify(payload).replaceAll('<','\\u003c'));
  if(html.includes('/*__KIT_PAYLOAD__*/'))throw new Error('The configurator payload was not injected.');
  fs.writeFileSync(path.join(root,'START-HERE.html'),html);
  const columns=['TemplateKey','TemplateCode','TemplateVersion','TaskCode','Sequence','DependsOn','OffsetDays','RoleCode','TaskTitle','Instructions','Enabled'];
  const csvValue=v=>'"'+String(v??'').replaceAll('"','""')+'"';
  fs.writeFileSync(path.join(root,'examples','Audit-Templates.csv'),'\ufeff'+[columns,...TEMPLATE_SEEDS.map(row=>columns.map(c=>row[c]))].map(row=>row.map(csvValue).join(',')).join('\r\n')+'\r\n');
  const sourceWorkbook=path.resolve(__dirname,'../outputs/native-kit/Mail-Template.xlsx');
  if(fs.existsSync(sourceWorkbook))fs.copyFileSync(sourceWorkbook,path.join(root,'examples','Mail-Template.xlsx'));
  fs.writeFileSync(path.join(root,'packages','PACKAGE-EVIDENCE.json'),JSON.stringify({version,buildDate:'2026-12-12',packageKind:'Generated Power Automate non-solution package',liveTenantImport:'NOT_RUN',files:hashes},null,2)+'\n');
  console.log(JSON.stringify({kit:root,packages:packages.length,version},null,2));
  return {root,specs,packages};
}
if(require.main===module)build();
module.exports={build,descriptors,genericConfig,markdownHtml,version,root};
