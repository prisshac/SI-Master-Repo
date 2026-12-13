"""SI semester generator. Works in desktop Python and Pyodide; no roster network calls."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from copy import deepcopy
from collections import Counter
from urllib.parse import quote, urlparse
import json, re, tempfile, posixpath
import timekeeping as t
import observation as obs
from lxml import etree as E
M,R,P=t.M,t.R,t.P
BASE='https://mailuc.sharepoint.com/sites/g-SupplementalInstructionLeaders/Shared%20Documents/.Semester%20Resources'
DEFAULT_SHEET='Courses, Sessions, Meetings'
REQUIRED_HEADERS=('SIL','SIL Email','Role','Coordinator','SI Course','Instructor','SI Session Time','SI Session Location')
class RosterFormatError(ValueError): pass
FORM_LABELS={'no_show':'SI Session Attendance Check Form.xlsx','cancellation':'SI Session Cancellation or Exam_Extended Review Request.xlsx','reflection':'Weekly Reflection Submission.xlsx','points':'Coordinator Points Submission Form – Fill out form'}
# Direct document paths recovered from the FS26 Links tab; no old sharing identifiers.
FORM_DEFAULTS={
    'no_show': BASE+'/Reusable%20Resources%20(formerly%20named%20Common%20Semester%20Resources)/SI%20Session%20Attendance%20Check%20Form/SI%20Session%20Attendance%20Check%20Form.xlsx',
    'cancellation': BASE+'/Reusable%20Resources%20(formerly%20named%20Common%20Semester%20Resources)/SI%20Session%20Cancel%20or%20Extended%20Review%20Request/SI%20Session%20Cancellation%20or%20Exam_Extended%20Review%20Request.xlsx',
    'reflection': 'https://mailuc.sharepoint.com/sites/g-SupplementalInstructionLeaders/Shared%20Documents/Weekly%20Reflection%20Submission.xlsx',
    'points': 'https://forms.cloud.microsoft/r/szim4LEPq7',
}
TIMEKEEPING_LINK_DEFAULTS={"correction_backend":t.CORRECTION_FORM_BACKEND_URL,"point_system":t.POINT_SYSTEM_URL}
TEMPLATES=Path(__file__).resolve().parent/'templates'

def semester_links(sem, overrides=None):
    root=f'{BASE}/.{sem}'
    defaults={'planning':f'{root}/{sem}%20Planning%20Sheet%20Submissions',
              'timekeeping':f'{root}/{sem}%20Trackers/{sem}%20Timekeeping%20Tracker/{sem}%20Timekeeping%20Tracker.xlsx',
              'observation_backend':obs.BACKEND,
              'timecards':f'https://mailuc.sharepoint.com/sites/g-learningcommons/Shared%20Documents/General/Time%20Cards/Time%20Cards%20{sem[2:]}{sem[:2]}/Supplemental%20Instruction',
              **FORM_DEFAULTS, **TIMEKEEPING_LINK_DEFAULTS}
    for key,val in (overrides or {}).items():
        if key not in defaults: raise ValueError(f'Unknown link field: {key}')
        if str(val).strip():
            defaults[key]=str(val).strip().replace('{semester}',sem).replace('{yyterm}',sem[2:]+sem[:2]).replace('{semester_root}',root)
    for key,val in defaults.items():
        if val and (urlparse(val).scheme!='https' or not urlparse(val).netloc): raise ValueError(f'{key}: enter a full HTTPS URL.')
    return defaults

def read_roster(path,sheet):
    required=tuple(x.casefold() for x in REQUIRED_HEADERS)
    try:
        z=ZipFile(path)
    except Exception as e: raise RosterFormatError('The uploaded file is not a readable .xlsx workbook. Download the example roster and save your roster as Excel Workbook (.xlsx).') from e
    with z:
        if sum(i.file_size for i in z.infolist())>100_000_000: raise RosterFormatError('Roster is too large.')
        try: paths=t.sheet_paths(z)
        except Exception as e: raise RosterFormatError('The file is not a valid Excel .xlsx workbook.') from e
        if sheet not in paths: raise RosterFormatError(f'Worksheet {sheet!r} not found. Available worksheets: {", ".join(paths)}. Enter the correct worksheet name in the website.')
        ss=t.shared(z); rr=t.rows(t.xml(z,paths[sheet])); header=None; best={}
        for i,row in rr.items():
            if i>10: break
            entries=[(str(t.value(c,ss) or '').replace('\xa0',' ').strip().casefold(),k) for k,c in t.cells(row).items()]
            h=dict(entries)
            if len(set(required)&h.keys())>len(set(required)&best.keys()):best=h
            if set(required)<=h.keys():
                duplicates=[x for x in required if sum(n==x for n,k in entries)>1]
                if duplicates:raise RosterFormatError('Duplicate required headers: '+', '.join(duplicates))
                header=i;break
        if header is None: raise RosterFormatError('Missing required column headers: '+', '.join(x for x in REQUIRED_HEADERS if x.casefold() not in best)+'. Check the example roster. Headers must be together in one of the first 10 rows.')
        people={}
        for i,row in rr.items():
            if i<=header: continue
            c=t.cells(row); d={k:str(t.value(c.get(h[k]),ss) or '').strip() for k in required}
            if not any(d.values()): continue
            if 'preferred name' in h:d['preferred name']=str(t.value(c.get(h['preferred name']),ss) or '').strip()
            if any(d[k].startswith('#') for k in required):raise RosterFormatError(f'Excel error in roster row {i}. Refresh and save the workbook in Excel.')
            if any(not d[k] for k in ('sil','role','sil email')):raise RosterFormatError(f'Incomplete roster row {i}: SIL, Role and SIL Email are required.')
            if d['role'].casefold() not in ('coordinator','new sil','returning sil','sil'):raise RosterFormatError(f'Unrecognized role in row {i}: {d["role"]}. Use Coordinator, New SIL, Returning SIL or SIL.')
            if d['role'].casefold()!='coordinator' and any(not d[k] for k in ('coordinator','si course','instructor','si session time','si session location')):raise RosterFormatError(f'Incomplete SIL row {i}. Enter coordinator, course, instructor, session time and location (use N/A where appropriate).')
            if obs.host(d) and any(not d[k] or d[k].casefold() in ('n/a','na','none','-') for k in ('si course','instructor')):raise RosterFormatError(f'Incomplete session host row {i}: course and instructor are required.')
            key=d['sil'].casefold()
            if key in people:raise RosterFormatError(f'Duplicate name: {d["sil"]}. This generator expects one roster row per person.')
            people[key]=d
    coords=sorted([d['sil'] for d in people.values() if d['role'].casefold()=='coordinator'],key=str.casefold)
    lookup={n.casefold():n for n in coords}
    sils=sorted([d for d in people.values() if d['role'].casefold()!='coordinator'],key=lambda x:x['sil'].casefold())
    if not sils or not coords:raise RosterFormatError('Roster must include SILs and coordinators.')
    for d in sils:
        if d['coordinator'].casefold() not in lookup:raise RosterFormatError(f'Unknown coordinator for {d["sil"]}. Check spelling and ensure the coordinator has a roster row.')
        d['coordinator']=lookup[d['coordinator'].casefold()]
    return sils,coords,sorted(people.values(),key=lambda x:x['sil'].casefold())

def pack(src,dst,changes,remove=()):
    with ZipFile(src) as z, ZipFile(dst,'w',ZIP_DEFLATED) as w:
        for part in z.namelist():
            if part not in changes and part not in remove: w.writestr(part,z.read(part))
        for part,data in changes.items(): w.writestr(part,t.dump(data) if not isinstance(data,bytes) else data)

def accountability(src,dst,sils,weeks,links,min_points=-30,max_points=30):
    with ZipFile(src) as z:
        part=t.sheet_paths(z)['Accountability']; root=t.xml(z,part); rr=t.rows(root); sample=rr[3]; data=t.clear_rows(root,2)
        for d in sils:
            for w in range(1,weeks+1):
                i=len(data)+1; row=t.new_row(data,i,22)
                vals=[w,d['sil'],d['coordinator'],d['si course'].split()[0],d['si course'],d['instructor'],d['si session time']]
                for j in range(1,24):
                    c=t.col(j); t.set_cell(row,c,vals[j-1] if j<=7 else None,f'SUM(Q{i}:T{i})' if j==21 else None,t.style_at(sample,c))
        end=len(data);root.find(M+'dimension').set('ref',f'A1:W{end}');root.find(M+'autoFilter').set('ref',f'A1:W{end}')
        rr[2].set('ht','130');rr[2].set('customHeight','1')
        merges=E.Element(M+'mergeCells',count='3')
        for ref in ('H2:I2','J2:K2','Q2:R2'): E.SubElement(merges,M+'mergeCell',ref=ref)
        af=root.find(M+'autoFilter');root.insert(root.index(af)+1,merges)
        for cf in root.findall(M+'conditionalFormatting'): cf.set('sqref',re.sub(r'(\$?[A-Z]+)\d+$',rf'\g<1>{end}',cf.get('sqref')))
        # Named ranges make cross-sheet Excel list validation portable.
        wb=t.xml(z,'xl/workbook.xml'); dns=wb.find(M+'definedNames')
        if dns is None:
            dns=E.Element(M+'definedNames'); wb.insert(wb.index(wb.find(M+'sheets'))+1,dns)
        for dv in root.findall('.//'+M+'dataValidation'):
            dv.set('sqref',re.sub(r'(\$?[A-Z]+)\d+$',rf'\g<1>{end}',dv.get('sqref')))
            f=dv.find(M+'formula1')
            if dv.get('type')=='list':
                col=re.search(r'\$([A-Z]+)\$1',f.text).group(1); name='SI_List_'+col
                if not any(x.get('name')==name for x in dns): E.SubElement(dns,M+'definedName',name=name).text=f.text.lstrip('=')
                f.text=name
            if dv.get('type')=='whole':
                f.text=str(min_points);dv.find(M+'formula2').text=str(max_points)
                dv.set('prompt',f'Enter an integer between {min_points} and {max_points}.')
                dv.set('error',f'Points must be an integer from {min_points} to {max_points}.')
            dv.set('showDropDown','0');dv.set('showErrorMessage','1')
        # Create a real Links worksheet with clickable hyperlinks.
        sheets=wb.find(M+'sheets'); rels=t.xml(z,'xl/_rels/workbook.xml.rels'); types=t.xml(z,'[Content_Types].xml')
        rid='rIdSIResources';E.SubElement(sheets,M+'sheet',name='Links',sheetId='3',attrib={R+'id':rid})
        E.SubElement(rels,P+'Relationship',Id=rid,Type=R[1:-1]+'/worksheet',Target='/xl/worksheets/sheet3.xml')
        E.SubElement(types,'{http://schemas.openxmlformats.org/package/2006/content-types}Override',PartName='/xl/worksheets/sheet3.xml',ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
        lr=E.Element(M+'worksheet',nsmap={None:M[1:-1],'r':R[1:-1]});E.SubElement(lr,M+'dimension',ref='A1:B8');cols=E.SubElement(lr,M+'cols');E.SubElement(cols,M+'col',min='1',max='1',width='53',customWidth='1');E.SubElement(cols,M+'col',min='2',max='2',width='95',customWidth='1')
        ld=E.SubElement(lr,M+'sheetData'); hs=E.SubElement(lr,M+'hyperlinks'); lrels=E.Element(P+'Relationships',nsmap={None:P[1:-1]})
        entries=[('Planning Sheet Submissions',links['planning']),('Timekeeping tracker workbook',links['timekeeping']),('Supplemental Instruction Timecards',links['timecards']),*((label,links[key]) for key,label in FORM_LABELS.items())]
        row=t.new_row(ld,1,28);t.set_cell(row,'A','Resource',style=t.style_at(rr[1],'A'));t.set_cell(row,'B','Open link / verify access',style=t.style_at(rr[1],'A'))
        for i,(label,url) in enumerate(entries,2):
            row=t.new_row(ld,i,30);t.set_cell(row,'A',label,style=t.style_at(sample,'A'));t.set_cell(row,'B','Open '+label if url else 'LINK REQUIRED — add the correct URL',style=t.style_at(sample,'A'))
            if url:
                id=f'rId{i}';E.SubElement(hs,M+'hyperlink',ref=f'B{i}',attrib={R+'id':id});E.SubElement(lrels,P+'Relationship',Id=id,Type=R[1:-1]+'/hyperlink',Target=url,TargetMode='External')
        pack(src,dst,{part:root,'xl/workbook.xml':wb,'xl/_rels/workbook.xml.rels':rels,'[Content_Types].xml':types,'xl/worksheets/sheet3.xml':lr,'xl/worksheets/_rels/sheet3.xml.rels':lrels})

def planning(src,dst,sem,url):
    with ZipFile(src) as z:
        part=next(iter(t.sheet_paths(z).values()));root=t.xml(z,part);t.convert_strings(root,t.shared(z)); rr=t.rows(root)
        t.replace_cell(rr[1],'D',f'{sem} Planning Sheet Folder')
        relpath=posixpath.join(posixpath.dirname(part),'_rels',posixpath.basename(part)+'.rels');rels=t.xml(z,relpath)
        hid=next(h.get(R+'id') for h in root.findall('.//'+M+'hyperlink') if h.get('ref')=='D1')
        next(r for r in rels if r.get('Id')==hid).set('Target',url)
        pack(src,dst,{part:root,relpath:rels})

def safe(s):
    out=re.sub(r'[<>:"/\\|?*\x00-\x1f]','-',s).strip(' .')
    if not out: raise ValueError('Invalid folder name.')
    return out

def generate(roster_path,semester,sheet=DEFAULT_SHEET,acc_weeks=15,time_weeks=16,competition_start=3,exclude_weeks=(),include_coordinators=True,overrides=None,agenda_path=None,output_path=None,
             sil_high_minutes=840,coordinator_high_minutes=950,coordinator_weeks=None,competition_end=None,
             competition_points=2,require_complete_competition=True,escalation_contact='program supervisor',
             coordinator_reviewer='program supervisor',accountability_min_points=-30,accountability_max_points=30,
             coordinator_observation_slots=2):
    sem=str(semester).strip().upper()
    if not re.fullmatch(r'(FS|SS)\d{2}',sem): raise ValueError('Semester must look like SS27 or FS27.')
    def integer(name,value,lo,hi):
        if type(value) is not int or not lo<=value<=hi:raise ValueError(f'{name} must be an integer from {lo} to {hi}.')
    coordinator_weeks=time_weeks if coordinator_weeks is None else coordinator_weeks
    for name,value,lo,hi in [('Accountability weeks',acc_weeks,1,30),('SIL last week',time_weeks,3,30),('Coordinator last week',coordinator_weeks,3,30),('SIL HIGH threshold',sil_high_minutes,0,10080),('Coordinator HIGH threshold',coordinator_high_minutes,0,10080),('Competition points',competition_points,0,1000),('Minimum accountability points',accountability_min_points,-1000,1000),('Maximum accountability points',accountability_max_points,-1000,1000),('Coordinator observation slots',coordinator_observation_slots,1,20)]:integer(name,value,lo,hi)
    shared_last=min(time_weeks,coordinator_weeks)
    competition_end=shared_last if competition_end is None else competition_end
    integer('Competition first week',competition_start,0,shared_last)
    integer('Competition last week',competition_end,competition_start,shared_last)
    if accountability_min_points>accountability_max_points:raise ValueError('Minimum accountability points must not exceed maximum points.')
    if any(type(w) is not int or w<1 or w>coordinator_weeks for w in exclude_weeks) or set(exclude_weeks)==set(range(1,coordinator_weeks+1)):raise ValueError('Invalid coordinator average exclusions: select weeks 1 through the coordinator last week, leaving at least one week included.')
    if type(require_complete_competition) is not bool:raise ValueError('Invalid competition completion setting.')
    for name,value in [('Escalation contact',escalation_contact),('Coordinator reviewer',coordinator_reviewer)]:
        if not isinstance(value,str) or not value.strip() or len(value)>150:raise ValueError(f'{name} must contain 1–150 characters.')
    sils,coords,people=read_roster(roster_path,sheet); links=semester_links(sem,overrides)
    if agenda_path:
        with ZipFile(agenda_path) as z:
            if 'word/document.xml' not in z.namelist(): raise ValueError('Agenda must be a valid DOCX.')
    elif (TEMPLATES/'One on One Agendas and Eval.docx').exists(): agenda_path=TEMPLATES/'One on One Agendas and Eval.docx'
    warnings=[f'{label}: no URL supplied; marked LINK REQUIRED.' for key,label in FORM_LABELS.items() if not links[key]]
    if not agenda_path: warnings.append('Word agenda/evaluation template not included. Upload it or add it to templates once.')
    warnings.append('SharePoint paths follow the FS26 Links tab and confirmed folder convention. Verify access and new semester destinations. Microsoft Forms and response backends are not modified.')
    if not output_path: output_path=Path(f'{sem} SI Semester Resources.zip')
    with tempfile.TemporaryDirectory() as work:
        work=Path(work); acc=work/f'{sem} SI Accountability Tracker.xlsx'; time=work/f'{sem} Timekeeping Tracker.xlsx'; ps=work/'planning.xlsx'
        accountability(TEMPLATES/'accountability.xlsx',acc,sils,acc_weeks,links,accountability_min_points,accountability_max_points)
        t.OLD_SEMESTER='FS00';t.NEW_SEMESTER=sem;t.TIMECARDS_URL=links['timecards'];t.SIL_WEEKS=tuple(range(time_weeks+1));t.COORDINATOR_WEEKS=tuple(range(coordinator_weeks+1));t.COMPETITION_WEEKS=tuple(range(competition_start,competition_end+1));t.AVERAGE_EXCLUDED_WEEKS=tuple(sorted(set(exclude_weeks)))
        t.SIL_HIGH_MINUTES=sil_high_minutes;t.COORDINATOR_HIGH_MINUTES=coordinator_high_minutes;t.ESCALATION_CONTACT=escalation_contact.strip();t.COORDINATOR_REVIEWER=coordinator_reviewer.strip();t.REQUIRE_COMPLETE_COMPETITION_WEEK=require_complete_competition;t.COMPETITION_POINTS=competition_points;t.CORRECTION_FORM_BACKEND_URL=links['correction_backend'];t.POINT_SYSTEM_URL=links['point_system']
        old_roster=t.roster;t.roster=lambda _: ([(d['sil'],d['coordinator']) for d in sils],coords)
        try: t.build(TEMPLATES/'timekeeping.xlsx',Path(roster_path),time)
        finally: t.roster=old_roster
        planning(TEMPLATES/'planning.xlsx',ps,sem,links['planning'])
        targets=[d for d in (people if include_coordinators else sils) if obs.host(d)]; folders=set(); root=f'{sem} Planning Sheet Submissions'
        signup,obtracker,obs_stats=obs.generate_observations(work,sem,sils,coords,people,links['observation_backend'],coordinator_observation_slots)
        warnings.append('Observation workbooks use the FS26 response backend schema: Current semester, key BE, date F and scores O/W/AH/AM/AV. Verify the live backend, refresh links in Excel, and confirm one real response before relying on calculated results. Add Pro Staff/GA to Leadership emails; assign observers and dates manually. Preferred names are blank when the roster has no Preferred Name column.')
        checklist=f'''{sem} — BEFORE SHARING\n\nACCOUNTABILITY TRACKER\n- Open Links and check all destinations (planning, timekeeping, timecards, attendance check, cancellation/exam review, reflection, coordinator points). Fill any LINK REQUIRED entries.\n- Check row 2 merges H2:I2, J2:K2, Q2:R2; check dropdowns and weekly roster.\n\nTIMEKEEPING TRACKER\n- Open {sem} SILs, cell N2. Check the timecards folder link. Check N3/N4, week settings, HIGH thresholds and supervisor names.\n\nPLANNING SHEETS\n- Open any individual folder and Excel file. Confirm filename contains {sem}, and D1 opens the correct {sem} Planning Sheet Submissions folder. Check agenda document if supplied.\n\nOBSERVATIONS\n- Upload both observation workbooks to the same {sem} Observations folder. Open the sign-up and tracker in desktop Excel and trust/update workbook links only if authorized. Verify the Observation Forms backend and peer sign-up links; if necessary use Data > Workbook Links > Change Source.\n- Check all host names, contacts, days, locations, round counts and scoring rubric. Confirm no non-teaching coordinator has observation slots. Add leadership/GA/staff names and emails, fill preferred names if needed, assign observers and planned dates.\n- Check one actual form submission against both date/completion and points formulas. The backend helper key is host name + observer name + round (no separators); if the same observer observes the same host twice in a round, the key is not unique. Review extra observations and duplicate assignments manually.\n- Do not archive or clear live backends through this tool.\n\nOpen files in desktop Excel to recalculate. Keep roster and generated resources private; upload to authorized SharePoint folders only.\n\nWARNINGS\n'''+ '\n'.join('- '+x for x in warnings)
        with ZipFile(output_path,'w',ZIP_DEFLATED) as out:
            out.write(acc,acc.name);out.write(time,time.name)
            for p in (signup,obtracker):out.write(p,f'{sem} Observations/{p.name}')
            for d in targets:
                first,last=d['sil'].split()[0],d['sil'].split()[-1]; inst=d['instructor'].split()[-1];folder=safe(f'{first} - {d["si course"]} - {inst}')
                if folder.casefold() in folders:raise ValueError(f'Planning folder collision: {folder}')
                folders.add(folder.casefold());prefix=f'{root}/{folder}'
                out.write(ps,f'{prefix}/{safe(first+" "+last[0]+". PS "+sem)}.xlsx')
                if agenda_path:out.write(agenda_path,f'{prefix}/One on One Agendas and Eval.docx')
            settings_summary=f'\n\nSETTINGS USED\n- Accountability weeks: {acc_weeks}; points entry range: {accountability_min_points} to {accountability_max_points}\n- SIL weeks: 0–{time_weeks}; HIGH above {sil_high_minutes} minutes\n- Coordinator weeks: 0–{coordinator_weeks}; HIGH above {coordinator_high_minutes} minutes\n- Coordinator running-average excluded weeks: {list(exclude_weeks)}\n- Competition weeks: {competition_start}–{competition_end}; complete team required: {require_complete_competition}; manual points label: {competition_points}\n- Escalation contact: {escalation_contact}; coordinator reviewer: {coordinator_reviewer}\n- Coordinator observation slots per round: {coordinator_observation_slots}\n- Include teaching coordinators in planning: {include_coordinators}\n'
            out.writestr('READ BEFORE SHARING.txt',checklist+settings_summary+"\n\nMICROSOFT FORMS\n- Use the lists in Microsoft Forms Setup. Review the host and observer choices, add Pro Staff/GA and any missing non-hosting coordinators, and update the existing forms manually. Archive and reset responses only after approval.\n")
            hosts=[d['sil'] for d in people if obs.host(d)]
            prefix='Microsoft Forms Setup/'
            out.writestr(prefix+'01 - Observation form - session hosts.txt','\n'.join(hosts)+'\n')
            out.writestr(prefix+'02 - Observation form - observer options (roster only).txt','\n'.join(d['sil'] for d in people)+'\n')
            out.writestr(prefix+'03 - Coordinator options.txt','\n'.join(coords)+'\n')
            out.writestr(prefix+'Instructions.txt',f'{sem} MICROSOFT FORMS SETUP\n\n01: Paste into the Observation form SI Leader Name question. Include SILs and coordinators hosting sessions.\n02: Review the roster-derived observer options. Add Pro Staff, GA and any non-hosting coordinators not in the roster, then alphabetize.\n03: Use for the Observation form coordinator question, Attendance Check, SI Session Cancel or Extended Review Request, and Weekly Reflection Submission.\n\nThe existing Forms and response backends are not modified by this tool. Follow the Semester Transition Checklist to archive the old response sheet and reset the current sheet only after verifying the archive and obtaining authorization.\n')
        with ZipFile(output_path) as z:
            if z.testzip():raise ValueError('ZIP validation failed.')
    return {'semester':sem,'sils':len(sils),'coordinators':len(coords),'planning_folders':len(targets),'accountability_rows':len(sils)*acc_weeks,'sil_timekeeping_rows':len(sils)*(time_weeks+1),'coordinator_timekeeping_rows':len(coords)*(coordinator_weeks+1),'agenda_included':bool(agenda_path),'warnings':warnings,'links':links,**obs_stats}
