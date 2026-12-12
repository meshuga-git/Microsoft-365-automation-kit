'use strict';
const path=require('node:path');
const {evaluateNative}=require('./evaluate-native.cjs');
const {descriptors}=require('./build.cjs');
if(Number(process.versions.node.split('.')[0])<24){console.error('The optional maintainer evaluation requires Node.js 24 or later. Staff can use START-HERE.html without Node.');process.exitCode=1;}
else evaluateNative(descriptors(),{outputPath:path.join(__dirname,'evaluation.json')}).then(report=>{
  console.log(`Native-kit local checks: ${report.overall.passed}/${report.overall.total} passed (${report.overall.percent}%).`);
  console.log(`Critical failures: ${report.overall.criticalFailures}. Live Microsoft 365 import/execution: NOT RUN.`);
  console.log('Detailed results: '+path.join(__dirname,'evaluation.json'));
  process.exitCode=report.overall.passedGate?0:1;
}).catch(error=>{console.error(error.stack);process.exitCode=1;});
