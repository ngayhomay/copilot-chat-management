'use strict';
// Real MV3 runner bundles offline renderer dependencies and verifies downloads.
const path=require('node:path');
const {spawn}=require('node:child_process');
const child=spawn('uv',['run',path.join(__dirname,'extension_checks.py')],{stdio:'inherit'});
child.on('error',error=>{console.error(error);process.exitCode=1;});
child.on('exit',code=>{process.exitCode=code??1;});
