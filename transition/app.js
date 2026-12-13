'use strict';
const $=id=>document.getElementById(id);
const linkKeys=['planning','timekeeping','timecards','cancellation','no_show','reflection','points','observation_backend','correction_backend','point_system'];
let worker=null,downloadBlob=null,downloadName='';
const status=(msg,error=false)=>{$('status').textContent=msg;$('status').classList.toggle('error',error);};
async function init(){
  try{
    const r=await fetch('config.json',{cache:'no-cache'});if(!r.ok)throw Error('Cannot load config.json');const c=await r.json();
    $('sheet').value=c.defaultSheet||'Courses, Sessions, Meetings';$('accWeeks').value=c.accountabilityWeeks??15;$('timeWeeks').value=c.timekeepingLastWeek??16;$('compStart').value=c.competitionStart??3;$('includeCoords').checked=c.includeCoordinatorsInPlanning??true;
    for(const [id,key,def] of [['silHigh','silHighMinutes',840],['coordHigh','coordinatorHighMinutes',950],['coordWeeks','coordinatorLastWeek',''],['compEnd','competitionLastWeek',''],['competitionPoints','competitionPoints',2],['escalation','escalationContact','program supervisor'],['reviewer','coordinatorReviewer','program supervisor'],['minPoints','accountabilityMinPoints',-30],['maxPoints','accountabilityMaxPoints',30],['obsSlots','coordinatorObservationSlots',2]]) $(id).value=c[key]??def;
    $('excluded').value=(c.excludedAverageWeeks??[]).join(', ');$('completeCompetition').checked=c.requireCompleteCompetitionWeek??true;
    for(const k of linkKeys)$(k).value=c.links?.[k]||'';
    $('generate').disabled=false;status('Ready. Select the roster and enter the semester.');
  }catch(e){status('Setup error: '+e.message+'. Open the site via GitHub Pages or a local HTTP server.',true);}
}
function finish(){ $('generate').disabled=false; if(worker){worker.terminate();worker=null;} }
$('semester').addEventListener('input',()=>{$('semester').value=$('semester').value.toUpperCase().trim();});
$('form').addEventListener('submit',async ev=>{
  ev.preventDefault(); $('formatError').hidden=true; $('results').hidden=true;downloadBlob=null;$('generate').disabled=true;
  try{
    const file=$('roster').files[0];if(!file||!file.name.toLowerCase().endsWith('.xlsx'))throw Error('Select an .xlsx roster.');if(file.size>25*1024*1024)throw Error('Roster exceeds 25 MB.');
    const agenda=$('agenda').files[0];if(agenda&&(!agenda.name.toLowerCase().endsWith('.docx')||agenda.size>25*1024*1024))throw Error('Select a valid agenda .docx under 25 MB.');
    const excluded=$('excluded').value.trim();if(excluded&&!/^\d+(\s*,\s*\d+)*$/.test(excluded))throw Error('Excluded weeks must be comma-separated integers.');
    const config={semester:$('semester').value,sheet:$('sheet').value.trim(),acc_weeks:Number($('accWeeks').value),time_weeks:Number($('timeWeeks').value),competition_start:Number($('compStart').value),exclude_weeks:excluded?[...new Set(excluded.split(',').map(Number))].sort((a,b)=>a-b):[],include_coordinators:$('includeCoords').checked,sil_high_minutes:Number($('silHigh').value),coordinator_high_minutes:Number($('coordHigh').value),coordinator_weeks:$('coordWeeks').value===''?null:Number($('coordWeeks').value),competition_end:$('compEnd').value===''?null:Number($('compEnd').value),competition_points:Number($('competitionPoints').value),require_complete_competition:$('completeCompetition').checked,escalation_contact:$('escalation').value.trim(),coordinator_reviewer:$('reviewer').value.trim(),accountability_min_points:Number($('minPoints').value),accountability_max_points:Number($('maxPoints').value),coordinator_observation_slots:Number($('obsSlots').value),overrides:Object.fromEntries(linkKeys.map(k=>[k,$(k).value.trim()]))};
    const roster=await file.arrayBuffer();const doc=agenda?await agenda.arrayBuffer():null;
    worker=new Worker('worker.js?v=4');worker.onmessage=({data:m})=>{
      if(m.type==='status'){status(m.message);return;}
      if(m.type==='error'){status(m.message,true);if(m.format){$('formatError').textContent=m.message+' Review the required columns above, download the example, and update the worksheet name if needed.';$('formatError').hidden=false;$('rosterHelp').scrollIntoView({behavior:'smooth',block:'center'});}finish();return;}
      if(m.type==='done'){
        downloadBlob=new Blob([m.zip],{type:'application/zip'});downloadName=m.result.semester+' SI Semester Resources.zip';
        $('stats').replaceChildren();for(const [label,value] of [['SILs',m.result.sils],['Coordinators',m.result.coordinators],['Planning folders',m.result.planning_folders],['Accountability rows',m.result.accountability_rows],['SIL weekly records',m.result.sil_timekeeping_rows],['Coordinator weekly records',m.result.coordinator_timekeeping_rows],['Observation SILs',m.result.observation_sils],['Coordinator observation slots',m.result.observation_coordinator_slots],['Leadership / peer tracker rows',m.result.observation_round_rows]]){const d=document.createElement('div');d.className='stat';const a=document.createElement('strong');a.textContent=value;const b=document.createElement('span');b.textContent=label;d.append(a,b);$('stats').append(d);}
        $('warnings').replaceChildren();for(const w of m.result.warnings){const li=document.createElement('li');li.textContent=w;$('warnings').append(li);}$('warningBox').hidden=!m.result.warnings.length;
        document.querySelectorAll('.verify').forEach(c=>c.checked=false);$('results').hidden=false;status('Generation complete. Download your ZIP below.');finish();$('results').scrollIntoView({behavior:'smooth',block:'start'});
      }
    };worker.onerror=ev=>{status('Browser runtime error: '+ev.message,true);finish();};
    status('Loading browser Python runtime and templates…');worker.postMessage({roster,doc,config},doc?[roster,doc]:[roster]);
  }catch(e){status(e.message,true);finish();}
});
$('download').addEventListener('click',()=>{if(!downloadBlob)return;const url=URL.createObjectURL(downloadBlob);const a=document.createElement('a');a.href=url;a.download=downloadName;a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);});
init();
