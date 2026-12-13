"""Generate clean observation workbooks; no historical response caches or names."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as E
import json,re
import timekeeping as t
M,R,P=t.M,t.R,t.P
CT='{http://schemas.openxmlformats.org/package/2006/content-types}'
T=Path(__file__).resolve().parent/'templates'
BACKEND='https://mailuc.sharepoint.com/sites/g-SupplementalInstructionLeaders/Shared%20Documents/.Semester%20Resources/Reusable%20Resources%20(formerly%20named%20Common%20Semester%20Resources)/Observation%20Forms/SI%20Leader%20Observation%20Form%20(Peer,%20Leadership%20Obs).xlsx'
REL=R[1:-1]+'/'
MAIN='application/vnd.openxmlformats-officedocument.spreadsheetml.'

def rels():return E.Element(P+'Relationships',nsmap={None:P[1:-1]})
def rel(root,id,kind,target,external=False):
    a=dict(Id=id,Type=REL+kind,Target=target)
    if external:a['TargetMode']='External'
    E.SubElement(root,P+'Relationship',**a)
def worksheet(widths,dim,freeze=True):
    r=E.Element(M+'worksheet',nsmap={None:M[1:-1],'r':R[1:-1]});E.SubElement(r,M+'dimension',ref=dim)
    views=E.SubElement(r,M+'sheetViews');v=E.SubElement(views,M+'sheetView',workbookViewId='0')
    if freeze:E.SubElement(v,M+'pane',ySplit='1',topLeftCell='A2',activePane='bottomLeft',state='frozen');E.SubElement(v,M+'selection',pane='bottomLeft',activeCell='A2',sqref='A2')
    E.SubElement(r,M+'sheetFormatPr',defaultRowHeight='15')
    if widths:
        cols=E.SubElement(r,M+'cols')
        for c,w in sorted(widths.items(),key=lambda a:t.idx(a[0])): E.SubElement(cols,M+'col',min=str(t.idx(c)),max=str(t.idx(c)),width=str(min(75,max(5,w))),customWidth='1')
    E.SubElement(r,M+'sheetData');return r

def build_sheet(info,records,filters=True,extra_headers=None):
    headers=dict(info['headers']);headers.update(extra_headers or {});end=max(map(t.idx,headers));last=len(records)+1
    r=worksheet(info['widths'],f'A1:{t.col(end)}{last}');data=r.find(M+'sheetData');header=t.new_row(data,1,54)
    for j in range(1,end+1):
        c=t.col(j);t.set_cell(header,c,headers.get(c),style=info['header_styles'].get(c,'0'))
    for i,(vals,forms) in enumerate(records,2):
        row=t.new_row(data,i,23)
        for j in range(1,end+1):
            c=t.col(j);t.set_cell(row,c,vals.get(c),forms.get(c),info['styles'].get(c,'0'))
    if filters:E.SubElement(r,M+'autoFilter',ref=f'A1:{t.col(end)}{last}')
    return r

def static_sheet(info):
    rows=info['static_rows'];cols=[t.idx(c) for row in rows for c in row['cells']];r=worksheet(info['widths'],f'A1:{t.col(max(cols))}{max(x["r"] for x in rows)}',False);data=r.find(M+'sheetData')
    for item in rows:
        row=t.new_row(data,item['r'],item['ht'])
        for c,(val,style) in item['cells'].items():
            if val and 'round 2 (unless' in val:val=val.replace('round 2 (unless','the current round (unless')
            t.set_cell(row,c,val,style=style)
    if info['merges']:
        merges=E.SubElement(r,M+'mergeCells',count=str(len(info['merges'])))
        for ref in info['merges']:E.SubElement(merges,M+'mergeCell',ref=ref)
    return r

def basic_sheet(headers,records,widths=None):
    info={'headers':{t.col(i):v for i,v in enumerate(headers,1)},'widths':widths or {t.col(i):26 for i in range(1,len(headers)+1)},'styles':{},'header_styles':{}}
    return build_sheet(info,[(dict(zip(info['headers'],r)),{}) for r in records])

def validation(root,ref,name):
    dvs=root.find(M+'dataValidations')
    if dvs is None:dvs=E.SubElement(root,M+'dataValidations',count='0')
    dv=E.SubElement(dvs,M+'dataValidation',type='list',allowBlank='1',showDropDown='0',showErrorMessage='0',sqref=ref);E.SubElement(dv,M+'formula1').text=name;dvs.set('count',str(len(dvs)))

def conditional_available(root,ref):
    # dxf is added to the styles file by write_book. Insert before validation.
    cf=E.Element(M+'conditionalFormatting',sqref=ref);rule=E.SubElement(cf,M+'cfRule',type='expression',dxfId='SI_YELLOW',priority='1');E.SubElement(rule,M+'formula').text='H2=""'
    dv=root.find(M+'dataValidations');root.insert(root.index(dv),cf) if dv is not None else root.append(cf)

def write_book(path,kind,sheets,external=(),names=(),hidden=()):
    wb=E.Element(M+'workbook',nsmap={None:M[1:-1],'r':R[1:-1]});E.SubElement(wb,M+'workbookPr',updateLinks='userSet');views=E.SubElement(wb,M+'bookViews');E.SubElement(views,M+'workbookView',activeTab='0');ss=E.SubElement(wb,M+'sheets');wr=rels();rr=rels();rel(rr,'rId1','officeDocument','xl/workbook.xml')
    types=E.Element(CT+'Types',nsmap={None:CT[1:-1]});E.SubElement(types,CT+'Default',Extension='rels',ContentType='application/vnd.openxmlformats-package.relationships+xml');E.SubElement(types,CT+'Default',Extension='xml',ContentType='application/xml')
    def over(part,typ):E.SubElement(types,CT+'Override',PartName='/'+part,ContentType=typ)
    over('xl/workbook.xml',MAIN+'sheet.main+xml');over('xl/styles.xml',MAIN+'styles+xml');over('xl/theme/theme1.xml','application/vnd.openxmlformats-officedocument.theme+xml')
    parts={};styles=E.fromstring((T/f'observation-{kind}-styles.xml').read_bytes());dxfs=styles.find(M+'dxfs')
    if dxfs is None:dxfs=E.Element(M+'dxfs',count='0');styles.insert(styles.index(styles.find(M+'cellStyles'))+1,dxfs)
    yellow=len(dxfs);dxf=E.SubElement(dxfs,M+'dxf');fill=E.SubElement(dxf,M+'fill');pat=E.SubElement(fill,M+'patternFill',patternType='solid');E.SubElement(pat,M+'fgColor',rgb='FFFFFF00');E.SubElement(pat,M+'bgColor',indexed='64');dxfs.set('count',str(len(dxfs)))
    for i,(name,root) in enumerate(sheets,1):
        rid=f'rId{i}';a={'name':name,'sheetId':str(i),R+'id':rid}
        if name in hidden:a['state']='hidden'
        E.SubElement(ss,M+'sheet',attrib=a);part=f'xl/worksheets/sheet{i}.xml';rel(wr,rid,'worksheet',f'worksheets/sheet{i}.xml');over(part,MAIN+'worksheet+xml')
        for cf in root.findall('.//'+M+'cfRule'):
            if cf.get('dxfId')=='SI_YELLOW':cf.set('dxfId',str(yellow))
        parts[part]=root
    rel(wr,'rIdStyles','styles','styles.xml');rel(wr,'rIdTheme','theme','theme/theme1.xml');parts['xl/styles.xml']=styles;parts['xl/theme/theme1.xml']=(T/f'observation-{kind}-theme.xml').read_bytes()
    if external:
        refs=E.SubElement(wb,M+'externalReferences')
        for i,(target,sheetnames) in enumerate(external,1):
            rid=f'rIdExternal{i}';E.SubElement(refs,M+'externalReference',attrib={R+'id':rid});rel(wr,rid,'externalLink',f'externalLinks/externalLink{i}.xml');part=f'xl/externalLinks/externalLink{i}.xml';over(part,MAIN+'externalLink+xml')
            er=E.Element(M+'externalLink',nsmap={None:M[1:-1],'r':R[1:-1]});book=E.SubElement(er,M+'externalBook',attrib={R+'id':'rId1'});sn=E.SubElement(book,M+'sheetNames')
            for name in sheetnames:E.SubElement(sn,M+'sheetName',val=name)
            E.SubElement(book,M+'sheetDataSet');parts[part]=er;lr=rels();rel(lr,'rId1','externalLinkPath',target,True);parts[f'xl/externalLinks/_rels/externalLink{i}.xml.rels']=lr
    if names:
        ns=E.SubElement(wb,M+'definedNames')
        for name,formula in names:E.SubElement(ns,M+'definedName',name=name).text=formula
    E.SubElement(wb,M+'calcPr',calcId='191029',fullCalcOnLoad='1',forceFullCalc='1');parts.update({'xl/workbook.xml':wb,'xl/_rels/workbook.xml.rels':wr,'_rels/.rels':rr,'[Content_Types].xml':types})
    with ZipFile(path,'w',ZIP_DEFLATED) as out:
        for p,data in parts.items():out.writestr(p,data if isinstance(data,bytes) else t.dump(data))

def lookup(key,col,link=1):
    # Same backend identifier and response columns as the supplied FS26 formulas.
    # No match or missing date/score -> blank; a genuine link error remains visible.
    x=f'_xlfn.XLOOKUP({key},\'[{link}]Current semester\'!$BE:$BE,\'[{link}]Current semester\'!${col}:${col},"")'
    return f'IF({key}="","",IF({x}=0,"",{x}))'
def email(name,table='Roster lookup',col='B'):
    return f'IF({name}="","",_xlfn.XLOOKUP({name},\'{table}\'!$A:$A,\'{table}\'!${col}:${col},""))'
def key(a,b,round_):return f'IF(OR({a}="",{b}=""),"",{a}&{b}&{round_})'
def completed(date,k):return f'IF({k}="","",IF({date}="","NO","YES"))'
def days(s):return ' / '.join(dict.fromkeys(re.findall(r'(?<![A-Za-z])(?:Th|Sa|Su|M|T|W|F|R)+(?=\s*\d)',s,re.I)))
def host(d):return bool(d['si session time']) and d['si session time'].casefold() not in ('n/a','na','none','tbd','-')
def generate_observations(work,sem,sils,coords,people,backend=BACKEND,coordinator_slots=2):
    layouts=json.loads((T/'observation-layout.json').read_text());host_sils=[d for d in sils if host(d)];host_coords=[d for d in people if d['sil'] in coords and host(d)];people_rows=[(d['sil'],d['sil email'],d['coordinator']) for d in people];names=[('SI_Observers',f"'Roster lookup'!$A$2:$A${len(people)+1}")]
    signup=work/f'{sem} Observation Sign Up.xlsx';tracker=work/f'{sem} Observation Tracker.xlsx';sheets=[('Instructions',static_sheet(layouts['signup']['Instructions']))]
    for n in (1,2):
        name=f'Peer Observations Round {n}';info=layouts['signup'][name];info['headers'].pop('O',None);records=[]
        for i,d in enumerate(host_sils,2):
            vals={'A':d['sil'],'B':d['sil email'],'C':d['si course'],'D':d['si session time'],'E':days(d['si session time']),'F':d['si session location']}
            f={'N':key(f'A{i}',f'H{i}',n),'L':lookup(f'N{i}','F'),'M':completed(f'L{i}',f'N{i}')};records.append((vals,f))
        root=build_sheet(info,records);last=len(records)+1
        if records:validation(root,f'H2:H{last}','SI_Observers');conditional_available(root,f'H2:H{last}')
        sheets.append((name,root))
    sheets.append(('Roster lookup',basic_sheet(['Name','Email','Coordinator'],people_rows)))
    write_book(signup,'signup',sheets,[(backend,['Current semester'])],names,['Roster lookup'])
    sheets=[('Key',static_sheet(layouts['tracker']['Key']))];records=[]
    # Configurable slots per teaching coordinator per round; default matches FS26.
    for n in (1,2):
        for d in host_coords:
            for _ in range(coordinator_slots):
                i=len(records)+2;v={'A':d['sil'],'D':n,'E':d['si course'],'F':d['sil email'],'G':d['si session time'],'H':d['si session location']};f={'C':email(f'B{i}'),'M':key(f'A{i}',f'B{i}',f'D{i}'),'J':lookup(f'M{i}','F'),'K':completed(f'J{i}',f'M{i}')};records.append((v,f))
    r=build_sheet(layouts['tracker']['Coordinator Observations'],records)
    if records:validation(r,f'B2:B{len(records)+1}','SI_Observers')
    sheets.append(('Coordinator Observations',r))
    for category in ('Leadership','Peer'):
        for n in (1,2):
            name=f'{category} Observations {n}';info=layouts['tracker'][name];records=[]
            for i,d in enumerate(host_sils,2):
                v={'B':d['sil'],'C':d.get('preferred name') or '', 'F':n,'G':d['si course'],'H':d['sil email'],'I':d['si session time'],'J':d['si session location']}
                f={'AA':key(f'B{i}',f'D{i}',f'F{i}'),'M':lookup(f'AA{i}','F'),'N':completed(f'M{i}',f'AA{i}')}
                if category=='Leadership':v['A']=d['coordinator'];f['E']=email(f'D{i}','Leadership emails')
                else:
                    x=f'_xlfn.XLOOKUP(B{i},\'[2]Peer Observations Round {n}\'!$A:$A,\'[2]Peer Observations Round {n}\'!$H:$H,"")';f['D']=f'IF({x}=0,"",{x})';f['A']=email(f'D{i}',col='C');f['E']=email(f'D{i}')
                for c,backendcol in zip('OQSUW',['O','W','AH','AM','AV']):f[c]=lookup(f'AA{i}',backendcol)
                for c,s,lo,hi,mn,mx in [('P','O',4,5,3,6),('R','Q',9,12,7,14),('T','S',24,34,10,40),('V','U',6,8,4,10),('X','W',6,8,4,10)]:
                    x=f'{s}{i}';f[c]=f'IF({x}="","",IF(OR(NOT(ISNUMBER({x})),{x}<{mn},{x}>{mx}),"CHECK",IF({x}<={lo},0,IF({x}<={hi},1,2))))'
                refs=','.join(f'{c}{i}' for c in 'PRTVX');f['Y']=f'IF(COUNT({refs})=5,SUM({refs}),"")';records.append((v,f))
            r=build_sheet(info,records)
            if records and category=='Leadership':validation(r,f'D2:D{len(records)+1}','SI_Leaders')
            sheets.append((name,r))
    leaders=[(d['sil'],d['sil email']) for d in people if d['sil'] in coords];sheets.append(('Leadership emails',basic_sheet(['Leader Name','Email'],leaders)));sheets.append(('Roster lookup',basic_sheet(['Name','Email','Coordinator'],people_rows)))
    names.append(('SI_Leaders',"'Leadership emails'!$A$2:$A$100"))
    write_book(tracker,'tracker',sheets,[(backend,['Current semester']),(signup.name,['Peer Observations Round 1','Peer Observations Round 2'])],names,['Roster lookup'])
    return signup,tracker,{'observation_sils':len(host_sils),'observation_coordinator_slots':len(host_coords)*2*coordinator_slots,'observation_round_rows':len(host_sils)*4}
