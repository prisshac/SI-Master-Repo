"""Create a new SI timekeeping tracker from the previous semester's Excel file.
Install once: py -m pip install lxml
Run: py create_timekeeping_tracker.py
Optional: py create_timekeeping_tracker.py --directory "C:\\some\\folder"
The roster is read from its saved Excel values; no SharePoint access is needed.
"""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from collections import Counter
from copy import deepcopy
import argparse
import re
import posixpath
from lxml import etree as ET

# ============================================================================
# SEMESTER SETTINGS -- edit only this section each semester.
# ============================================================================
OLD_SEMESTER = "FS26"
NEW_SEMESTER = "SS27"
DIRECTORY = Path(r"C:\Users\chawl\Downloads")
# Filenames derive from the semester codes. FS = fall, SS = spring.
OLD_TRACKER_FILENAME = f"{OLD_SEMESTER} Timekeeping Tracker.xlsx"
NEW_ROSTER_FILENAME = f"{NEW_SEMESTER} Courses, Sessions, & Meetings.xlsx"
OUTPUT_FILENAME = f"{NEW_SEMESTER} Timekeeping Tracker.xlsx"
SIL_WEEKS = tuple(range(0, 17))  # 0 = training; includes week 16
COORDINATOR_WEEKS = tuple(range(0, 17))
COMPETITION_WEEKS = tuple(range(3, 17))
AVERAGE_EXCLUDED_WEEKS = ()  # e.g. (9,) if spring break should not count
SIL_HIGH_MINUTES = 840
COORDINATOR_HIGH_MINUTES = 950
COORDINATOR_ROLE = "Coordinator"
SIL_ROLES = ("New SIL", "Returning SIL", "SIL")
ESCALATION_CONTACT = "program supervisor"  # replace with actual name if desired
COORDINATOR_REVIEWER = "program supervisor"
# Timecards use the folder convention YYFS / YYSS (e.g. 27SS).
# A direct folder URL avoids old semester sharing tokens and access-denied redirects.
TIMECARDS_URL = (
    "https://mailuc.sharepoint.com/sites/g-learningcommons/"
    "Shared%20Documents/General/Time%20Cards/"
    f"Time%20Cards%20{NEW_SEMESTER[2:]}{NEW_SEMESTER[:2]}/Supplemental%20Instruction"
)
# These two resources stay the same across semesters. Change only if relocated.
CORRECTION_FORM_BACKEND_URL = "https://mailuc.sharepoint.com/:x:/s/g-learningcommons/EWDP287xVs1CnHGwzS31VacB1mgzNkBv5kCTfGTd38j-qQ?e=b5XpMr"
# The original workbook stores this as a relative SharePoint link; use its absolute equivalent.
POINT_SYSTEM_URL = "https://mailuc.sharepoint.com/:w:/s/g-learningcommons/ESRcW9DN8tBFvkV8z6jNIaYB4jUlBkw7GBo8-Pvj4TsSHA"
# Don't treat missing weekly error-form counts as zero in the competition.
REQUIRE_COMPLETE_COMPETITION_WEEK = True
COMPETITION_POINTS = 2
OVERWRITE_OUTPUT = False
# ============================================================================

M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
P = "{http://schemas.openxmlformats.org/package/2006/relationships}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

def xml(z, part):
    return ET.fromstring(z.read(part))

def dump(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)

def col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s

def idx(s):
    n = 0
    for c in s:
        n = n * 26 + ord(c) - 64
    return n

def cells(row):
    return {re.match(r"[A-Z]+", c.get("r")).group(): c for c in row.findall(M+"c")}

def rows(root):
    return {int(r.get("r")): r for r in root.find(M+"sheetData")}

def shared(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    return list(xml(z, "xl/sharedStrings.xml"))

def value(c, strings):
    if c is None:
        return None
    v = c.findtext(M+"v")
    if c.get("t") == "s" and v is not None:
        return "".join(t.text or "" for t in strings[int(v)].iter(M+"t"))
    if c.get("t") == "inlineStr":
        return "".join(t.text or "" for t in c.iter(M+"t"))
    return v

def sheet_paths(z):
    wb = xml(z, "xl/workbook.xml")
    rels = {r.get("Id"): r.get("Target") for r in xml(z, "xl/_rels/workbook.xml.rels")}
    def resolve(t):
        return t.lstrip("/") if t.startswith("/") else posixpath.normpath("xl/" + t)
    return {s.get("name"): resolve(rels[s.get(R+"id")]) for s in wb.find(M+"sheets")}

def roster(path):
    with ZipFile(path) as z:
        strings = shared(z)
        found = []
        for name, part in sheet_paths(z).items():
            for r, row in rows(xml(z, part)).items():
                if r > 10:
                    break
                h = {str(value(c, strings) or "").strip().casefold(): k for k,c in cells(row).items()}
                if {"sil", "role", "coordinator"} <= h.keys():
                    found.append((name, part, r, h))
                    break
        if len(found) != 1:
            raise ValueError("Expected one roster sheet with SIL, Role, Coordinator headers.")
        name, part, header, h = found[0]
        people = {}
        for r, row in rows(xml(z, part)).items():
            if r <= header:
                continue
            c = cells(row)
            n, role, coord = (str(value(c.get(h[k]), strings) or "").strip() for k in ("sil", "role", "coordinator"))
            if not n and not role and not coord:
                continue
            if not n or not role or role.startswith("#") or not coord or coord.startswith("#"):
                raise ValueError(f"Incomplete or uncached roster data at {name}, row {r}. Open the roster in Excel, refresh and save it.")
            if role.casefold() not in {x.casefold() for x in (COORDINATOR_ROLE, *SIL_ROLES)}:
                raise ValueError(f"Unknown role at row {r}: {role!r}. Review SIL_ROLES.")
            if n.casefold() in people:
                raise ValueError(f"Duplicate roster name: {n}")
            people[n.casefold()] = (n, role, coord)
    coordinators = sorted((n for n,role,c in people.values() if role.casefold()==COORDINATOR_ROLE.casefold()), key=str.casefold)
    lookup = {n.casefold(): n for n in coordinators}
    sils = []
    for n, role, c in people.values():
        if role.casefold() != COORDINATOR_ROLE.casefold():
            if c.casefold() not in lookup:
                raise ValueError(f"Unknown coordinator {c!r} for {n}.")
            sils.append((n, lookup[c.casefold()]))
    if not sils or not coordinators:
        raise ValueError("Roster must contain both SILs and coordinators.")
    return sorted(sils, key=lambda x:x[0].casefold()), coordinators

def set_cell(row, c, val=None, formula=None, style=None):
    cell = ET.SubElement(row, M+"c", r=f"{c}{row.get('r')}")
    if style is not None:
        cell.set("s", str(style))
    if formula is not None:
        ET.SubElement(cell, M+"f").text = formula
        ET.SubElement(cell, M+"v")
    elif isinstance(val, (int,float)):
        ET.SubElement(cell, M+"v").text = str(val)
    elif val is not None:
        cell.set("t", "inlineStr")
        t = ET.SubElement(ET.SubElement(cell, M+"is"), M+"t")
        t.set(XML_SPACE,"preserve")
        t.text = str(val)
    return cell

def replace_cell(row, column, val, style=None):
    old = cells(row).get(column)
    if old is not None:
        if style is None: style = old.get("s")
        row.remove(old)
    set_cell(row,column,val,style=style)
    row[:] = sorted(row, key=lambda c:idx(re.match(r"[A-Z]+",c.get("r")).group()))

def new_row(data, number, height=15):
    return ET.SubElement(data,M+"row",r=str(number),ht=str(height),customHeight="1")

def style_at(row, c, fallback=None):
    x = cells(row).get(c)
    return x.get("s",fallback) if x is not None else fallback

def clear_rows(root, after):
    d=root.find(M+"sheetData")
    for r in list(d):
        if int(r.get("r")) > after: d.remove(r)
        else: r.attrib.pop("hidden",None)
    return d

def setup_sheet(root, last_col, last_row, filter_ref=None):
    root.find(M+"dimension").set("ref",f"A1:{last_col}{last_row}")
    pr=root.find(M+"sheetPr")
    if pr is not None: pr.attrib.pop("filterMode",None)
    for tag in ("legacyDrawing", "legacyDrawingHF", "hyperlinks"):
        for el in root.findall(M+tag): root.remove(el)
    af=root.find(M+"autoFilter")
    if af is not None:
        if filter_ref:
            af.set("ref",filter_ref)
            for child in list(af): af.remove(child)
        else: root.remove(af)
    elif filter_ref:
        af=ET.Element(M+"autoFilter",ref=filter_ref)
        d=root.find(M+"sheetData"); root.insert(root.index(d)+1,af)
    for view in root.iter(M+"sheetView"):
        for selection in view.findall(M+"selection"):
            selection.set("activeCell", "A1"); selection.set("sqref", "A1")
        view.attrib.pop("topLeftCell",None)

def convert_strings(root, strings):
    # Use inline strings so discarded historical records are not retained in the shared-string table.
    for c in root.iter(M+"c"):
        if c.get("t") != "s": continue
        v=c.find(M+"v")
        if v is None or v.text is None: continue
        source=strings[int(v.text)]
        c.remove(v); c.set("t","inlineStr")
        dest=ET.SubElement(c,M+"is")
        for child in source: dest.append(deepcopy(child))

def validate_settings():
    for sem in (OLD_SEMESTER,NEW_SEMESTER):
        if not re.fullmatch(r"(?:FS|SS)\d{2}",sem): raise ValueError("Semester codes must be FSyy or SSyy.")
    if OLD_SEMESTER==NEW_SEMESTER: raise ValueError("Old and new semester must differ.")
    for w in (SIL_WEEKS,COORDINATOR_WEEKS,COMPETITION_WEEKS):
        if not w or tuple(sorted(set(w)))!=tuple(w) or min(w)<0: raise ValueError("Week lists must be nonempty, unique, sorted, nonnegative.")
    if not set(COMPETITION_WEEKS)<=set(SIL_WEEKS)&set(COORDINATOR_WEEKS): raise ValueError("Every competition week must exist in both logs.")
    if not set(AVERAGE_EXCLUDED_WEEKS)<=set(COORDINATOR_WEEKS): raise ValueError("Excluded average weeks must be in the coordinator log.")
    for u in (TIMECARDS_URL,CORRECTION_FORM_BACKEND_URL,POINT_SYSTEM_URL):
        if u and not u.startswith("https://"): raise ValueError("Use complete https:// SharePoint links.")

def build(old, new, out):
    validate_settings()
    if out.resolve() in {old.resolve(),new.resolve()}: raise ValueError("Output cannot overwrite either input.")
    if out.exists() and not OVERWRITE_OUTPUT: raise FileExistsError(f"Output already exists: {out}. Set OVERWRITE_OUTPUT=True to replace it.")
    sils, coords=roster(new); n=len(sils); k=len(coords)
    teams=Counter(c for _,c in sils)
    print(f"Roster: {n} SILs and {k} coordinators")
    for c in coords: print(f"  {c}: {teams[c]} SILs + 1 coordinator")
    with ZipFile(old) as z:
        paths=sheet_paths(z)
        wanted=[f"{OLD_SEMESTER} SILs",f"{OLD_SEMESTER} Coordinators","Timekeeping Competition!","Finals Week Work","Timecard Comment templates","Error message templates"]
        if set(paths)!=set(wanted): raise ValueError(f"Unexpected template sheets: {list(paths)}. Review the template before proceeding.")
        roots=[xml(z,paths[x]) for x in wanted]
        strings=shared(z)
        for root in roots: convert_strings(root,strings)
        sil, co, comp, finals, _, _ = roots
        sr,cr,pr=rows(sil),rows(co),rows(comp)
        if value(cells(sr[7]).get('A'),[])!='SIL' or value(cells(cr[1]).get('A'),[])!='Coordinator': raise ValueError("Tracker headers changed.")
        # Pull style IDs from the existing workbook instead of hard-coding them.
        ss={col(i):style_at(sr[46] if 46 in sr else sr[8],col(i),style_at(sr[8],col(i))) for i in range(1,14)}
        # Prefer a normal late-week row for clean entry formatting, not old flagged cells.
        normal=next((r for r in sr.values() if int(r.get('r'))>7 and value(cells(r).get('C'),[])=='15' and cells(r).get('M') is not None and cells(r)['M'].find(M+'f') is not None),sr[8])
        for c in ('C','D','E','F','G','I','J','K','M'):
            ss[c]=style_at(normal,c,ss[c])
        cs={col(i):style_at(cr[10] if 10 in cr else cr[2],col(i),style_at(cr[2],col(i))) for i in range(1,11)}
        # Keep sheet protection, but make intended manual-input cells editable.
        styles=xml(z,'xl/styles.xml'); xfs=styles.find(M+'cellXfs'); unlocked={}
        def unlock(s):
            i=int(s or 0)
            if i not in unlocked:
                xf=deepcopy(xfs[i]); xf.set('applyProtection','1')
                prot=xf.find(M+'protection')
                if prot is None: prot=ET.SubElement(xf,M+'protection')
                prot.set('locked','0'); unlocked[i]=len(xfs); xfs.append(xf)
                xfs.set('count',str(len(xfs)))
            return unlocked[i]
        # 1. SIL weekly tracker, same week-block structure and example rows.
        d=clear_rows(sil,7)
        for rn in (1,7):
            replace_cell(sr[rn],'K',f'Date resolved *note: comment @{ESCALATION_CONTACT} if not resolved a week later')
        replace_cell(sr[3],'A','Example')
        for rn in (2,3,4): replace_cell(sr[rn],'L','yes, example entry')
        links=[(2,f'{NEW_SEMESTER} Timecards',TIMECARDS_URL),(3,'Correction Form Back End',CORRECTION_FORM_BACKEND_URL),(4,'Point System',POINT_SYSTEM_URL)]
        for rn,label,url in links: replace_cell(sr[rn],'N',label if url else label+' (link needed)')
        rnum=8
        for wi,w in enumerate(SIL_WEEKS):
            for name,coord in sils:
                row=new_row(d,rnum)
                for c in 'ABCDEFGHIJKLM':
                    v={'A':name,'B':coord,'C':w}.get(c)
                    f=f'IF(D{rnum}="","",IF(D{rnum}>{SIL_HIGH_MINUTES},"HIGH","OK"))' if c=='M' else None
                    set_cell(row,c,v,f,ss[c])
                rnum+=1
            if wi<len(SIL_WEEKS)-1: new_row(d,rnum); rnum+=1
        sil_end=rnum-1; setup_sheet(sil,'O',sil_end,f'A7:M{sil_end}')
        # Recreate configured hyperlinks; the timecards link uses the new semester folder.
        linkrels=ET.Element(P+'Relationships',nsmap={None:P[1:-1]})
        active=[(rn,url) for rn,_,url in links if url]
        if active:
            h=ET.Element(M+'hyperlinks')
            for j,(rn,url) in enumerate(active,1):
                rid=f'rId{j}'; ET.SubElement(h,M+'hyperlink',ref=f'N{rn}',attrib={R+'id':rid})
                ET.SubElement(linkrels,P+'Relationship',Id=rid,Type=R[1:-1]+'/hyperlink',Target=url,TargetMode='External')
            margin=sil.find(M+'pageMargins'); sil.insert(sil.index(margin),h)
        # 2. Coordinator log and dynamically sized hours summary.
        label_rows={value(cells(r).get('B'),[]):r for r in cr.values() if value(cells(r).get('B'),[]) in ('Average hours worked:','Avg hrs/week','Week','Total hrs')}
        if not {'Average hours worked:','Avg hrs/week','Week','Total hrs'}<=label_rows.keys(): raise ValueError('Coordinator summary layout changed.')
        av,mer,head,tot=(label_rows[x] for x in ('Average hours worked:','Avg hrs/week','Week','Total hrs'))
        sample=cr[int(head.get('r'))+1]; lastsample=cr[int(tot.get('r'))-1]
        d=clear_rows(co,1); replace_cell(cr[1],'F',f'Date {COORDINATOR_REVIEWER} sent email *send to Coordinator')
        rownum=2; coord_rows={}
        for w in COORDINATOR_WEEKS:
            for name in coords:
                row=new_row(d,rownum); coord_rows[(w,name)]=rownum
                for c in 'ABCDEFGHIJ':
                    f=f'IF(C{rownum}="","",IF(C{rownum}>{COORDINATOR_HIGH_MINUTES},"HIGH","OK"))' if c=='J' else None
                    s=unlock(cs[c]) if c in 'CDEFGHI' else cs[c]
                    set_cell(row,c,{'A':name,'B':w}.get(c),f,s)
                rownum+=1
        co_end=rownum-1; avg_r=co_end+4; merge_r=avg_r+1; head_r=avg_r+2
        avgweeks=[w for w in COORDINATOR_WEEKS if w!=0 and w not in AVERAGE_EXCLUDED_WEEKS]
        if not avgweeks: raise ValueError('No eligible coordinator average weeks.')
        total_r=head_r+len(avgweeks)+1; last_col=col(k+2)
        row=new_row(d,avg_r); set_cell(row,'B','Average hours worked:',style=style_at(av,'B'))
        # Preserve overall mean of logged hours, including training, as in the old tracker.
        set_cell(row,'C',formula=f'IF(COUNT(C2:C{co_end})=0,"",AVERAGE(C2:C{co_end})/60)',style=style_at(av,'C'))
        row=new_row(d,merge_r); set_cell(row,'B','Avg hrs/week',style=style_at(mer,'B'))
        for j in range(3,k+3): set_cell(row,col(j),style=style_at(mer,'C'))
        row=new_row(d,head_r,30); set_cell(row,'B','Week',style=style_at(head,'B'))
        for j,name in enumerate(coords,3): set_cell(row,col(j),name,style=style_at(head,'C'))
        for i,w in enumerate(avgweeks):
            rn=head_r+i+1; row=new_row(d,rn); set_cell(row,'B',w,style=style_at(sample,'B'))
            for j,name in enumerate(coords,3):
                refs=[f'$C${coord_rows[(v,name)]}' for v in avgweeks[:i+1]]
                ref=','.join(refs)
                f=f'IF(COUNT({ref})<{len(refs)},"N/A",SUM({ref})/{len(refs)}/60)'
                set_cell(row,col(j),formula=f,style=style_at(lastsample if i==len(avgweeks)-1 else sample,'C'))
        row=new_row(d,total_r); set_cell(row,'B','Total hrs',style=style_at(tot,'B'))
        for j,name in enumerate(coords,3):
            refs=','.join(f'$C${coord_rows[(w,name)]}' for w in COORDINATOR_WEEKS)
            set_cell(row,col(j),formula=f'IF(COUNT({refs})=0,"",SUM({refs})/60)',style=style_at(tot,'C'))
        setup_sheet(co,col(max(10,k+2)),total_r,f'A1:J{co_end}')
        merges=co.find(M+'mergeCells'); merges[0].set('ref',f'B{merge_r}:{last_col}{merge_r}')
        for cf in co.findall(M+'conditionalFormatting'):
            if cf.get('sqref').startswith('J1:'): cf.set('sqref',f'J1:J{co_end}')
            else:
                cf.set('sqref',f'C{head_r+1}:{last_col}{total_r-1}')
                cf.find('.//'+M+'formula').text=f'ISNUMBER(C{head_r+1})'
        # 3. Competition: actual team sizes, full ranges, dynamic columns, and totals.
        old_team_last=idx(next(c for c in cells(pr[2]) if str(value(cells(pr[2])[c],[]) or '').startswith('Points entered')))-1
        old_points=col(old_team_last+1)
        old_total=next(r for r in pr.values() if value(cells(r).get('A'),[])=='Total')
        old_raw=next(r for r in pr.values() if value(cells(r).get('A'),[])=='Raw Total')
        old_names=next(r for r in pr.values() if value(cells(r).get('A'),[])=='Coordinator')
        d=clear_rows(comp,0); last=col(k+1); points=col(k+2); total=3+len(COMPETITION_WEEKS); raw=total+1; names=total+2
        def team_style(template,j):
            return style_at(template,col(2+(j-2)%max(1,old_team_last-1)),style_at(template,'B'))
        row=new_row(d,1,20); set_cell(row,'A','Week',style=style_at(pr[1],'A'))
        set_cell(row,'B','Average # of error forms',style=style_at(pr[1],'B'))
        for j in range(3,k+2): set_cell(row,col(j),style=style_at(pr[1],'C'))
        row=new_row(d,2,34); set_cell(row,'A',style=style_at(pr[2],'A'))
        for j,name in enumerate(coords,2): set_cell(row,col(j),name.split()[0]+"'s team",style=team_style(pr[2],j))
        set_cell(row,points,f'Points entered into the Points System? ({COMPETITION_POINTS})',style=style_at(pr[2],old_points))
        sname=f"'{NEW_SEMESTER} SILs'!"; cname=f"'{NEW_SEMESTER} Coordinators'!"
        S=lambda c:f'{sname}${c}$8:${c}${sil_end}'
        C=lambda c:f'{cname}${c}$2:${c}${co_end}'
        for i,w in enumerate(COMPETITION_WEEKS,3):
            row=new_row(d,i); set_cell(row,'A',w,style=style_at(pr[3],'A'))
            for j,name in enumerate(coords,2):
                l=col(j); team=f'{l}${names}'; week=f'$A{i}'
                size=f'COUNTIFS({S("B")},{team},{S("C")},{week})+COUNTIFS({C("A")},{team},{C("B")},{week})'
                num=f'SUMIFS({S("E")},{S("B")},{team},{S("C")},{week})+SUMIFS({C("D")},{C("A")},{team},{C("B")},{week})'
                # Count entered nonnegative counts by team/week, not by row position,
                # so filtering or sorting the SIL log does not invalidate the formula.
                entered=f'COUNTIFS({S("B")},{team},{S("C")},{week},{S("E")},">=0",{S("E")},"<>")+COUNTIFS({C("A")},{team},{C("B")},{week},{C("D")},">=0",{C("D")},"<>")'
                expr=f'IFERROR(({num})/({size}),"")'
                f=f'IF(({entered})<({size}),"",{expr})' if REQUIRE_COMPLETE_COMPETITION_WEEK else expr
                set_cell(row,l,formula=f,style=team_style(pr[3],j))
            set_cell(row,points,style=unlock(style_at(pr[3],old_points)))
        for rn,label,template in ((total,'Total',old_total),(raw,'Raw Total',old_raw),(names,'Coordinator',old_names)):
            row=new_row(d,rn,30 if rn==names else 15); set_cell(row,'A',label,style=style_at(template,'A'))
            for j,name in enumerate(coords,2):
                l=col(j); rg=f'{l}3:{l}{total-1}'; f=None
                if rn==total: f=f'IF(COUNT({rg})=0,"",SUM({rg}))'
                if rn==raw: f=f'IF({l}{total}="","",{l}{total}*{teams[name]+1})'
                set_cell(row,l,name if rn==names else None,f,team_style(template,j))
        setup_sheet(comp,points,names)
        merges=comp.find(M+'mergeCells'); merges[0].set('ref',f'B1:{last}1')
        cf=comp.find(M+'conditionalFormatting'); cf.set('sqref',f'B3:{last}{total}')
        cf.find('.//'+M+'formula').text=f'AND(COUNT($B3:${last}3)={k},ISNUMBER(B3),B3=MIN($B3:${last}3))'
        cols=comp.find(M+'cols'); old_widths={int(c.get('min')):dict(c.attrib) for c in cols}
        cols[:]=[]
        for j in range(1,k+3):
            a=dict(old_widths.get(1 if j==1 else idx(old_points) if j==k+2 else 2,{})); a.update(min=str(j),max=str(j),width=str(39 if j==k+2 else 12 if j==1 else 23),customWidth='1'); ET.SubElement(cols,M+'col',**a)
        # 4. Finals week: fill the previously empty roster list; preserve templates 5 and 6.
        d=clear_rows(finals,1)
        for i,(name,_) in enumerate(sils,2):
            row=new_row(d,i); set_cell(row,'A',name); set_cell(row,'B')
        setup_sheet(finals,'B',n+1)
        # Update sheet names and filter definitions; discard old calculation/SharePoint history.
        wb=xml(z,'xl/workbook.xml')
        for sh in wb.find(M+'sheets'): sh.set('name',sh.get('name').replace(OLD_SEMESTER,NEW_SEMESTER))
        dns=wb.find(M+'definedNames')
        if dns is not None:
            for dn in dns:
                if dn.get('name')=='_xlnm._FilterDatabase':
                    if dn.get('localSheetId')=='0': dn.text=f"'{NEW_SEMESTER} SILs'!$A$7:$M${sil_end}"
                    elif dn.get('localSheetId')=='1': dn.text=f"'{NEW_SEMESTER} Coordinators'!$A$1:$J${co_end}"
                elif dn.text: dn.text=dn.text.replace(OLD_SEMESTER,NEW_SEMESTER)
        for child in list(wb):
            if ET.QName(child).localname in ('AlternateContent','revisionPtr','externalReferences'): wb.remove(child)
        calc=wb.find(M+'calcPr')
        if calc is None: calc=ET.SubElement(wb,M+'calcPr')
        calc.set('calcMode','auto'); calc.set('fullCalcOnLoad','1'); calc.set('forceFullCalc','1')
        # Remove obsolete comments, cached personal data, calculation chain and SharePoint custom metadata.
        remove={p for p in z.namelist() if p.startswith(('xl/comments','xl/threadedComments/','xl/persons/','xl/drawings/','customXml/','xl/externalLinks/','xl/worksheets/_rels/')) or p in ('xl/sharedStrings.xml','xl/calcChain.xml','docProps/custom.xml')}
        # This template has only legacy VML/comment relationships and the three known hyperlinks.
        for part in z.namelist():
            if part.startswith('xl/worksheets/_rels/'):
                for rel in xml(z,part):
                    if rel.get('Type').rsplit('/',1)[-1] not in ('hyperlink','comments','threadedComment','vmlDrawing'):
                        raise ValueError(f'Unsupported worksheet relationship in template: {part}')
        rels=xml(z,'xl/_rels/workbook.xml.rels')
        for rel in list(rels):
            target=posixpath.normpath('xl/'+rel.get('Target'))
            if target in remove: rels.remove(rel)
        mainrels=xml(z,'_rels/.rels')
        for rel in list(mainrels):
            if rel.get('Target').lstrip('/') in remove: mainrels.remove(rel)
        types=xml(z,'[Content_Types].xml')
        for item in list(types):
            if item.get('PartName','').lstrip('/') in remove or item.get('Extension')=='vml': types.remove(item)
        changes={paths[name]:dump(root) for name,root in zip(wanted,roots)}
        changes.update({'xl/workbook.xml':dump(wb),'xl/styles.xml':dump(styles),'xl/_rels/workbook.xml.rels':dump(rels),'_rels/.rels':dump(mainrels),'[Content_Types].xml':dump(types)})
        if active:
            p=paths[wanted[0]]; relpath=posixpath.join(posixpath.dirname(p),'_rels',posixpath.basename(p)+'.rels'); changes[relpath]=dump(linkrels)
        # Write atomically after validation; leave original files untouched.
        tmp=out.with_suffix('.tmp.xlsx')
        try:
            with ZipFile(tmp,'w',ZIP_DEFLATED) as target:
                for part in z.namelist():
                    if part not in remove and part not in changes: target.writestr(part,z.read(part))
                for part,data in changes.items(): target.writestr(part,data)
            with ZipFile(tmp) as check:
                assert check.testzip() is None
                for p in changes: xml(check,p)
                assert len(sheet_paths(check))==6
                assert len([r for r in rows(xml(check,paths[wanted[0]])).values() if int(r.get('r'))>=8 and value(cells(r).get('A'),[])])==n*len(SIL_WEEKS)
                assert co_end-1==k*len(COORDINATOR_WEEKS)
            tmp.replace(out)
        finally:
            if tmp.exists(): tmp.unlink()
    print(f'Created {out}\nSIL weekly records: {n*len(SIL_WEEKS)}; coordinator weekly records: {k*len(COORDINATOR_WEEKS)}')
    for _,label,url in links:
        if not url: print(f'WARNING: {label} hyperlink needs the new semester URL.')
    print('Open in desktop Excel to recalculate; review semester weeks, supervisor names, links, and competition policy before sharing.')

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--directory',type=Path,default=DIRECTORY,help='Folder containing both inputs and receiving the output.')
    a=parser.parse_args(); build(a.directory/OLD_TRACKER_FILENAME,a.directory/NEW_ROSTER_FILENAME,a.directory/OUTPUT_FILENAME)

if __name__=='__main__':
    main()
