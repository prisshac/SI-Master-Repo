'use strict';
const CDN='https://cdn.jsdelivr.net/pyodide/v0.27.7/full/';
const report=message=>self.postMessage({type:'status',message});
self.onmessage=async ({data:{roster,doc,config}})=>{
 try{
   importScripts(CDN+'pyodide.js');const py=await loadPyodide({indexURL:CDN,stdout:()=>{},stderr:()=>{}});await py.loadPackage('lxml');
   py.FS.mkdirTree('/work/templates');
   async function load(name,optional=false){const r=await fetch(name,{cache:'no-cache'});if(!r.ok){if(optional&&r.status===404)return false;throw Error('Could not load '+name);}py.FS.writeFile('/work/'+name,new Uint8Array(await r.arrayBuffer()));return true;}
   await Promise.all(['generator.py','timekeeping.py','observation.py','templates/observation-layout.json','templates/observation-signup-styles.xml','templates/observation-signup-theme.xml','templates/observation-tracker-styles.xml','templates/observation-tracker-theme.xml','templates/accountability.xlsx','templates/timekeeping.xlsx','templates/planning.xlsx'].map(f=>load(f)));
   if(!doc)await load('templates/One on One Agendas and Eval.docx',true);
   py.FS.writeFile('/work/roster.xlsx',new Uint8Array(roster));if(doc)py.FS.writeFile('/work/agenda.docx',new Uint8Array(doc));
   py.FS.writeFile('/work/settings.json',new TextEncoder().encode(JSON.stringify(config)));
   report('Validating roster and building semester resources…');
   const result=await py.runPythonAsync(`import sys, json\nfrom pathlib import Path\nsys.path.insert(0, '/work')\nimport generator\nsettings=json.loads(Path('/work/settings.json').read_text())\nsettings['agenda_path']=Path('/work/agenda.docx') if Path('/work/agenda.docx').exists() else None\ntry:\n result=generator.generate(Path('/work/roster.xlsx'), **settings, output_path=Path('/work/result.zip'))\nexcept generator.RosterFormatError as e:\n result={'format_error':str(e)}\njson.dumps(result)`);
   const parsed=JSON.parse(result);if(parsed.format_error){self.postMessage({type:'error',format:true,message:parsed.format_error});return;}const zip=py.FS.readFile('/work/result.zip');self.postMessage({type:'done',result:parsed,zip:zip.buffer},[zip.buffer]);
 }catch(e){self.postMessage({type:'error',message:String(e.message||e)});}
};
