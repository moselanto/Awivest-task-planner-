#!/usr/bin/env python3
"""AWIVEST Task Planner - build script.

Source of truth: the CSV files in data/ plus data/config.json.
Edit them (on GitHub or locally), commit, and the GitHub Action rebuilds:
  docs/AWIVEST-Report-of-Work-Done.docx
  docs/AWIVEST-Task-Planner.xlsx
  data/planner.json  (used by the web planner, index.html)
  README.md
Run locally:  pip install -r scripts/requirements.txt && python scripts/build.py
"""
import os, csv, json, collections, datetime as dt
from zoneinfo import ZoneInfo
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name as CN
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ROOT=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA=os.path.join(ROOT,'data'); OUT=os.path.join(ROOT,'docs'); os.makedirs(OUT,exist_ok=True)
LOGO=os.path.join(ROOT,'assets','awi-logo.png')
NOW=dt.datetime.now(ZoneInfo('Africa/Nairobi'))
TODAY_LONG=f"{NOW.day} {NOW.strftime('%B %Y')}"
_m=dt.datetime(NOW.year,NOW.month,NOW.day)-dt.timedelta(days=NOW.weekday())
WEEK0=_m-dt.timedelta(weeks=1)
REPO='moselanto/Awivest-task-planner-'

def _csv(name):
    with open(os.path.join(DATA,name),newline='',encoding='utf-8-sig') as f:
        return [r for r in csv.DictReader(f) if any((v or '').strip() for v in r.values())]

def load_data():
    cfg=json.load(open(os.path.join(DATA,'config.json'),encoding='utf-8'))
    S=cfg['services']; W=cfg['workstreams']
    D=[]
    for i,r in enumerate(sorted(_csv('deliverables.csv'),key=lambda r:r['date'])):
        sl=(r.get('service_line') or '').strip()
        idx=S.index(sl)+1 if sl in S else (int(sl) if sl.isdigit() else 5)
        D.append(dict(id=(r.get('id') or '').strip() or f"D-{i+1:03d}",date=r['date'].strip(),title=r['title'].strip(),
                      workstream=r['workstream'].strip(),service_line=idx,description=(r.get('description') or '').strip(),
                      status=(r.get('status') or '').strip(),ref=(r.get('repository_folder') or '').strip()))
    T=[dict(id=r['id'],title=r['title'],workstream=r['workstream'],owner=r['owner'],priority=r['priority'],
            start=r['start'],due=r['due'],status=r['status'],notes=r.get('notes') or '') for r in _csv('tasks.csv')]
    P=[[r['id'],r['module'],r['category'],r['status'],float(r.get('percent_complete') or 0)] for r in _csv('portal-modules.csv')]
    return dict(deliverables=D,tasks=T,services=S,portal=P,workstreams=W)

def load_social():
    p=os.path.join(DATA,'social-media-posts.csv')
    return sorted(_csv('social-media-posts.csv'),key=lambda r:r['date']) if os.path.exists(p) else []

AWI_OWNERS=('agnes','treasurer','director','board','member')
def split_actions(T):
    open_=[t for t in T if t['status']!='Done & Delivered']
    them=[t for t in open_ if any(k in t['owner'].lower() for k in AWI_OWNERS) or t['status'] in ('Awaiting Feedback','Blocked')]
    me=[t for t in open_ if t not in them]
    return sorted(them,key=lambda t:t['due']), sorted(me,key=lambda t:t['due'])

def load_register():
    R=[]
    for r in _csv('document-register.csv'):
        loc=(r.get('location') or '').strip(); restricted=loc.lower().startswith('withheld')
        R.append(dict(date=r['date'],email_subject=r['email_subject'],filename=r['filename'],size=int(r.get('size_bytes') or 0),
                      path=loc,folder=('' if restricted else loc.rsplit('/',1)[0]),restricted=restricted))
    return sorted(R,key=lambda r:(r['date'],r['filename']))

def build_xlsx():

    J=load_data()
    D,T,S,P,W=J['deliverables'],J['tasks'],J['services'],J['portal'],list(J['workstreams'].values())
    DOCS=load_register()
    PUR,MAG,LIM,DARK,LIGHT='#782B70','#EB068C','#A6CE39','#3D1538','#F5EAF3'
    d=lambda s:dt.datetime.strptime(s,'%Y-%m-%d')
    wb=xlsxwriter.Workbook(os.path.join(OUT,'AWIVEST-Task-Planner.xlsx'))
    wb.set_properties({'title':'AWIVEST Task Planner 2026','subject':'Work done and forward plan, January-December 2026','author':'Moses Njeru Munyi','company':'Awivest Enterprises Limited (African Women Investors)','comments':'Auto-built '+TODAY_LONG})
    F=lambda **k: wb.add_format({'font_name':'Calibri','font_size':10,'valign':'vcenter',**k})
    title=F(bold=True,font_size=18,font_color=PUR); sub=F(italic=True,font_color='#666666')
    hdr=F(bold=True,font_color='white',bg_color=PUR,border=1,border_color='#BFBFBF',text_wrap=True,align='center')
    sec=F(bold=True,font_color='white',bg_color=MAG,font_size=11)
    cell=F(border=1,border_color='#D9D9D9',text_wrap=True,valign='top'); cellc=F(border=1,border_color='#D9D9D9',align='center',text_wrap=True)
    cellb=F(border=1,border_color='#D9D9D9',text_wrap=True,bold=True,valign='top')
    datef=F(border=1,border_color='#D9D9D9',num_format='dd mmm yyyy',align='center')
    pct=F(border=1,border_color='#D9D9D9',num_format='0%',align='center')
    kpiL=F(bold=True,font_color='white',bg_color=PUR,align='center',text_wrap=True,font_size=9)
    kpiV=F(bold=True,font_size=22,font_color=PUR,bg_color=LIGHT,align='center',num_format='0',border=2,border_color=PUR)
    kpiP=F(bold=True,font_size=22,font_color=PUR,bg_color=LIGHT,align='center',num_format='0%',border=2,border_color=PUR)
    bold=F(bold=True); body=F(text_wrap=True,valign='top')
    STAT=["Not Started","In Progress","Draft Shared","Awaiting Feedback","Blocked","Done & Delivered"]
    DSTAT=["Delivered","Delivered - awaiting feedback","Delivered - awaiting approval","Completed","Ready - pending approval","Pending - with directors","In progress - testing","Ongoing"]
    PRI=["High","Medium","Low"]; OWN=sorted(set(t['owner'] for t in T)|{"Moses","Agnes"})
    def header(ws,t,s):
        ws.hide_gridlines(2); ws.write(0,0,t,title); ws.write(1,0,s,sub)
        ws.set_header('&L&"Calibri,Bold"&10AWIVEST&C&10'+t.title()[:60]+'&R&9Confidential'); ws.set_footer('&L&8Prepared by Moses Njeru Munyi&C&8Page &P of &N&R&8Printed &D')
        ws.set_paper(9); ws.set_landscape(); ws.set_margins(0.4,0.4,0.6,0.6)
    # Lists
    L=wb.add_worksheet('Lists')
    for c,(h,vals) in enumerate([("Task Status",STAT),("Priority",PRI),("Owner",OWN),("Workstream",W),("Deliverable Status",DSTAT),("Agnes Status",["Reviewing","Approved","Needs Changes","On Hold"]),("Service Line",S)]):
        L.write(0,c,h,hdr); L.write_column(1,c,vals,cell); L.set_column(c,c,30)
    rng=lambda col,n: f"=Lists!${col}$2:${col}${n+1}"
    # Work Log
    WL=wb.add_worksheet('Work Log'); header(WL,'REGISTER OF WORK DONE - JANUARY TO DECEMBER 2026','Every deliverable submitted to the Chairlady. Add new rows inside the table; the Dashboard updates automatically. Repository path shows where the file is stored on GitHub.')
    cols=['Ref','Date','Month','Deliverable','Workstream','Service Line (INV-1427)','Description / Outcome','Status','Repository / Link','Agnes Status','Agnes Comment']
    n=len(D); r0=3
    WL.add_table(r0,0,r0+n,len(cols)-1,{'name':'WorkLog','style':'Table Style Light 9','columns':[{'header':h,'header_format':hdr} for h in cols]})
    for i,x in enumerate(D):
        r=r0+1+i
        WL.write(r,0,x['id'],cellc); WL.write_datetime(r,1,d(x['date']),datef); WL.write_formula(r,2,f'=TEXT(B{r+1},"mmm yyyy")',cellc)
        WL.write(r,3,x['title'],cellb); WL.write(r,4,x['workstream'],cell); WL.write(r,5,S[x['service_line']-1],cell)
        WL.write(r,6,x['description'],cell); WL.write(r,7,x['status'],cellc); WL.write(r,8,x.get('ref',''),cell); WL.write_blank(r,9,None,cellc); WL.write_blank(r,10,None,cell)
    last=r0+n
    for c,col,k in [(4,'D',len(W)),(5,'G',len(S)),(7,'E',len(DSTAT)),(9,'F',4)]: WL.data_validation(r0+1,c,last+300,c,{'validate':'list','source':rng(col,k)})
    for txt,col in [("awaiting",'#FFF2CC'),("pending",'#FCE4D6'),("Pending",'#FCE4D6'),("Completed",'#E2EFDA'),("Delivered",'#E2EFDA'),("progress",'#DDEBF7'),("Ongoing",'#DDEBF7')]:
        WL.conditional_format(r0+1,7,last,7,{'type':'text','criteria':'containing','value':txt,'format':wb.add_format({'bg_color':col})})
    for c,w in zip(range(11),[7,11,10,40,24,24,58,18,34,13,26]): WL.set_column(c,c,w)
    WL.freeze_panes(r0+1,4); WL.fit_to_pages(1,0); WL.repeat_rows(r0)
    # Task Planner
    TP=wb.add_worksheet('Task Planner'); header(TP,'FORWARD PLAN & TIMELINE - DECEMBER 2026 TO MARCH 2027','Choose a Status: Progress, Days Left, Health and the timeline bar update automatically.')
    TP.write(1,10,'Today:',bold); TP.write_formula(1,11,'=TODAY()',F(num_format='dd mmm yyyy',bold=True,font_color=MAG))
    tc=['Ref','Task','Workstream','Owner','Priority','Start','Due','Status','Progress','Days Left','Health','Notes / Dependency','Agnes Status','Agnes Comment']
    r0=3; n=len(T); last=r0+n+60
    weeks=[WEEK0+dt.timedelta(weeks=k) for k in range(18)]
    TP.write(r0-1,len(tc),'TIMELINE (week commencing)',F(bold=True,font_color=PUR))
    for k,wk in enumerate(weeks): TP.write_datetime(r0,len(tc)+k,wk,F(bold=True,font_color='white',bg_color=DARK,num_format='dd mmm',align='center',rotation=90,border=1))
    for c,h in enumerate(tc): TP.write(r0,c,h,hdr)
    pf=lambda R:f'=IF(H{R}="","",IF(H{R}="Done & Delivered",1,IF(H{R}="Awaiting Feedback",0.8,IF(H{R}="Draft Shared",0.65,IF(H{R}="In Progress",0.5,IF(H{R}="Blocked",0.25,0))))))'
    df=lambda R:f'=IF(OR(G{R}="",H{R}="Done & Delivered"),"",G{R}-TODAY())'
    hf=lambda R:f'=IF(H{R}="","",IF(H{R}="Done & Delivered","Done",IF(H{R}="Blocked","Blocked",IF(G{R}="","",IF(G{R}<TODAY(),"Overdue",IF(G{R}-TODAY()<=7,"Due soon","On track"))))))'
    for k in range(r0+1,last):
        R=k+1; i=k-r0-1
        if i<n:
            t=T[i]; TP.write(k,0,t['id'],cellc); TP.write(k,1,t['title'],cellb); TP.write(k,2,t['workstream'],cell); TP.write(k,3,t['owner'],cellc); TP.write(k,4,t['priority'],cellc)
            TP.write_datetime(k,5,d(t['start']),datef); TP.write_datetime(k,6,d(t['due']),datef); TP.write(k,7,t['status'],cellc); TP.write(k,11,t['notes'],cell)
        else:
            for c in (0,1,2,3,4,7,11): TP.write_blank(k,c,None,cell)
            for c in (5,6): TP.write_blank(k,c,None,datef)
        TP.write_formula(k,8,pf(R),pct); TP.write_formula(k,9,df(R),cellc); TP.write_formula(k,10,hf(R),cellc); TP.write_blank(k,12,None,cellc); TP.write_blank(k,13,None,cell)
        for j in range(len(weeks)): TP.write_blank(k,len(tc)+j,None,F(border=1,border_color='#EEEEEE'))
    for c,col,kk in [(7,'A',len(STAT)),(4,'B',3),(3,'C',len(OWN)),(2,'D',len(W)),(12,'F',4)]: TP.data_validation(r0+1,c,last,c,{'validate':'list','source':rng(col,kk)})
    TP.data_validation(r0+1,5,last,6,{'validate':'date','criteria':'>','value':dt.datetime(2025,1,1)})
    SC={"Done & Delivered":'#C6EFCE',"In Progress":'#DDEBF7',"Draft Shared":'#E4DFEC',"Awaiting Feedback":'#FFF2CC',"Blocked":'#F8CBAD',"Not Started":'#EDEDED'}
    for s,cc in SC.items(): TP.conditional_format(r0+1,7,last,7,{'type':'cell','criteria':'==','value':f'"{s}"','format':wb.add_format({'bg_color':cc})})
    for s,cc,fc in [("Overdue",'#C00000','white'),("Due soon",'#FFC000','black'),("On track",LIM,'black'),("Done",'#548235','white'),("Blocked",'#7F7F7F','white')]:
        TP.conditional_format(r0+1,10,last,10,{'type':'cell','criteria':'==','value':f'"{s}"','format':wb.add_format({'bg_color':cc,'font_color':fc,'bold':True})})
    TP.conditional_format(r0+1,4,last,4,{'type':'cell','criteria':'==','value':'"High"','format':wb.add_format({'font_color':MAG,'bold':True})})
    TP.conditional_format(r0+1,8,last,8,{'type':'data_bar','bar_color':PUR,'bar_solid':True,'min_type':'num','min_value':0,'max_type':'num','max_value':1})
    g0=CN(len(tc)); g1=CN(len(tc)+len(weeks)-1)
    TP.conditional_format(f'{g0}{r0+2}:{g1}{last}',{'type':'formula','criteria':f'=AND($F{r0+2}<>"",{g0}${r0+1}+6>=$F{r0+2},{g0}${r0+1}<=$G{r0+2},$H{r0+2}="Done & Delivered")','format':wb.add_format({'bg_color':LIM})})
    TP.conditional_format(f'{g0}{r0+2}:{g1}{last}',{'type':'formula','criteria':f'=AND($F{r0+2}<>"",{g0}${r0+1}+6>=$F{r0+2},{g0}${r0+1}<=$G{r0+2})','format':wb.add_format({'bg_color':PUR})})
    TP.conditional_format(f'{g0}{r0+1}:{g1}{r0+1}',{'type':'formula','criteria':f'=AND(TODAY()>={g0}{r0+1},TODAY()<{g0}{r0+1}+7)','format':wb.add_format({'bg_color':MAG})})
    for c,w in zip(range(14),[7,44,24,15,9,11,11,17,9,9,10,36,13,24]): TP.set_column(c,c,w)
    TP.set_column(len(tc),len(tc)+len(weeks)-1,3.2); TP.set_row(r0,58); TP.freeze_panes(r0+1,2); TP.autofilter(r0,0,last-1,len(tc)-1); TP.fit_to_pages(1,0); TP.repeat_rows(r0)
    TPR=f"'Task Planner'!$H${r0+2}:$H${last}"; TPK=f"'Task Planner'!$K${r0+2}:$K${last}"; TPI=f"'Task Planner'!$I${r0+2}:$I${last}"
    # Portal
    PB=wb.add_worksheet('Members Portal'); header(PB,'AWIVEST MEMBERS PORTAL - BUILD STATUS','github.com/awiportal/membersportal  |  Live test site: membersportal-lac.vercel.app  |  Built June - November 2026  |  Status: ready, pending the Chairlady\'s approval')
    PB.write(2,0,'Overall completion:',bold); PB.write_formula(2,1,f'=AVERAGE(E6:E{5+len(P)})',F(bold=True,num_format='0%',font_color=MAG,font_size=14))
    for c,h in enumerate(['Module ID','Module','Category','Status','% Complete']): PB.write(4,c,h,hdr)
    for i,p in enumerate(P):
        for c,v in enumerate(p): PB.write(5+i,c,v,pct if c==4 else (cellc if c in (0,3) else cell))
    PB.data_validation(5,4,5+len(P)+20,4,{'validate':'decimal','criteria':'between','minimum':0,'maximum':1})
    PB.conditional_format(5,4,5+len(P),4,{'type':'data_bar','bar_color':MAG,'bar_solid':True,'min_type':'num','min_value':0,'max_type':'num','max_value':1})
    r=7+len(P); PB.merge_range(r,0,r,4,'KEY MILESTONES',sec)
    ms=[("Jun 2026","Proposal, prototype and WordPress plugin v1 (registration, KYC, PandaDoc e-sign, dashboard)"),("16 Jul 2026","Standalone Next.js + Supabase portal started: secure database (row-level security), roles, onboarding wizard"),("Sep 2026","Testing stage with real member data; in-house e-signature replaces PandaDoc; documentation & board walkthrough"),("12 Oct 2026","Security hardening: admin-only balance edits, atomic payouts, Treasurer read-only, CVE fix, CI pipeline"),("17-18 Oct 2026","Production release: Next.js 16 / React 19, signing chain, password reset, WCAG AA accessibility, senior-friendly navigation"),("Nov 2026","Ready for go-live; awaiting the Chairlady's acceptance test, T&Cs and NDA"),("2027","M-PESA (Daraja) payments after Paybill approval")]
    for i,(a,b) in enumerate(ms): PB.write(r+1+i,0,a,cellc); PB.merge_range(r+1+i,1,r+1+i,4,b,cell)
    PB.set_column('A:A',14); PB.set_column('B:B',50); PB.set_column('C:D',18); PB.set_column('E:E',12)
    ch=wb.add_chart({'type':'bar'}); ch.add_series({'name':'% Complete','categories':f"='Members Portal'!$B$6:$B${5+len(P)}",'values':f"='Members Portal'!$E$6:$E${5+len(P)}",'fill':{'color':PUR},'data_labels':{'value':True,'num_format':'0%'}})
    ch.set_title({'name':'Module completion','name_font':{'color':PUR,'size':11}}); ch.set_x_axis({'max':1,'num_format':'0%'}); ch.set_y_axis({'reverse':True}); ch.set_legend({'none':True}); ch.set_size({'width':640,'height':460})
    PB.insert_chart('G5',ch)
    # Registrations
    RG=wb.add_worksheet('Registrations'); header(RG,'CORPORATE REGISTRATIONS - SAFARICOM LINES, M-PESA PAYBILL, KOFISI','Status of each registration handled for AWIVEST.')
    RG.merge_range(3,0,3,5,'1. SAFARICOM CORPORATE LINES - COMPLETED (3 lines registered and active, 2 Aug 2026)',F(bold=True,font_color='white',bg_color='#548235',font_size=11))
    for c,h in enumerate(['Line','Type','Purpose','Status','SIM collected','Configured']): RG.write(4,c,h,hdr)
    for i in range(3): RG.write_row(5+i,0,[f'L{i+1}','Corporate Postpaid',f'AWIVEST corporate line {i+1}','Active','Yes','Yes'],cellc)
    RG.write(8,0,'Process: documents gathered, letter of introduction signed, Safaricom shop visit, verification, OTP, SIM activation and configuration - all steps done.',sub)
    RG.merge_range(10,0,10,5,'2. M-PESA PAYBILL (AWIVEST ENTERPRISES LIMITED) - PENDING (awaiting directors\' documents)',F(bold=True,font_color='white',bg_color='#C65911',font_size=11))
    for c,h in enumerate(['Ref','Requirement','Responsible','Status','Notes','']): RG.write(11,c,h,hdr)
    pb=[("PB-01","Signed application form + Terms and Conditions","Directors","Pending","Form prepared"),("PB-02","Certificate of Incorporation","Moses","Verified","On file"),("PB-03","M-Pesa Authorisation Form signed by 2 directors + stamp","Directors","Pending","Pre-filled; awaiting signatures"),("PB-04","Directors'/shareholders' KRA PINs","Directors","Pending","Some on file"),("PB-05","Company KRA PIN","Moses","Verified","On file"),("PB-06","CR12 (under 90 days)","Directors","Pending","Refresh before submission"),("PB-07","IDs for all directors/shareholders","Directors","Pending","One ID on file"),("PB-08","Beneficial Ownership (BOF1)","Directors","Pending","Form on file"),("PB-09","Bank letter / cancelled cheque","Directors","Pending","Business account"),("PB-10","Paybill Standard Tariff form","Moses","Pending","Form on file"),("PB-11","Board Resolution - M-Pesa Paybill","Directors","Pending","Drafted 2 Aug 2026")]
    for i,row in enumerate(pb): RG.write_row(12+i,0,list(row)+[''],cell)
    RG.conditional_format(12,3,12+len(pb),3,{'type':'cell','criteria':'==','value':'"Pending"','format':wb.add_format({'bg_color':'#FCE4D6','bold':True})})
    RG.conditional_format(12,3,12+len(pb),3,{'type':'cell','criteria':'==','value':'"Verified"','format':wb.add_format({'bg_color':'#E2EFDA'})})
    rr=13+len(pb); RG.write(rr,0,'Readiness:',bold); RG.write_formula(rr,1,f'=COUNTIF(D13:D{12+len(pb)},"Verified")/COUNTA(D13:D{12+len(pb)})',F(num_format='0%',bold=True,font_color=MAG))
    rr+=2; RG.merge_range(rr,0,rr,5,'3. KOFISI OFFICE - ONBOARDING COMPLETED (Keystone Park, 25 Aug 2026); renewal addendum to 18 Feb 2027 pending signature',F(bold=True,font_color='white',bg_color=PUR,font_size=11))
    for c,h in enumerate(['Ref','Item','Owner','Status','Notes','']): RG.write(rr+1,c,h,hdr)
    kf=[("KF-01","Onboarding & registration","Moses","Done","25 Aug 2026"),("KF-02","Company documents submitted","Moses","Done","25 Aug 2026"),("KF-03","Office space & desks confirmed","Moses","Done","25 Aug 2026"),("KF-04","Biometric access","Moses","Done","25 Aug 2026"),("KF-05","Deposit + 3 months' rent","Agnes","Done","Paid Aug 2026"),("KF-06","Renewal addendum (17 Nov 2026 - 18 Feb 2027)","Agnes","Pending","Awaiting signature"),("KF-07","Approved members' list to KOFISI","Moses","Pending",""),("KF-08","AWIVEST logo files for KOFISI screens","Moses","Pending",""),("KF-09","Ongoing office management: regular visits and checks, mail, receipts, rent reminders, events","Moses","Ongoing","Since Aug 2026")]
    for i,row in enumerate(kf): RG.write_row(rr+2+i,0,list(row)+[''],cell)
    for c,w in zip(range(6),[8,46,16,12,30,4]): RG.set_column(c,c,w)
    # Services
    SV=wb.add_worksheet('Services Map'); header(SV,'SERVICES (INVOICE INV-1427) MAPPED TO DELIVERABLES','Counts update automatically from the Work Log.')
    for c,h in enumerate(['#','Service line','Scope (per INV-1427)','Deliverables']): SV.write(3,c,h,hdr)
    scope=["Management, updating and maintenance of the AWI website and social media pages.","Post office errands, KOFISI office coordination and general office support.","Design of flyers, posters, presentations and other AWI communication materials.","Research, reporting and strategic support, including NSE listing research.","Preparation of governance, policy and operational documents and presentations.","Design and development of the AWI members' portal.","Automated workflows that simplify repetitive tasks and improve efficiency.","Set-up and management of AWI email accounts, M-PESA Paybill and other digital systems."]
    for i,s in enumerate(S):
        r=4+i; SV.write(r,0,i+1,cellc); SV.write(r,1,s,cellb); SV.write(r,2,scope[i],cell); SV.write_formula(r,3,f'=COUNTIF(WorkLog[Service Line (INV-1427)],B{r+1})',cellc)
    SV.write(12,1,'Total',bold); SV.write_formula(12,3,'=SUM(D5:D12)',F(bold=True,align='center'))
    SV.merge_range(14,0,14,3,'PAYMENT RECEIVED',sec)
    SV.write_row(15,0,['','Invoice INV-1427 (16 Oct 2026)','Professional services fee received 15 Oct 2026 (Remitly / M-PESA). Balance due: nil. Engagement terms pending formalisation.'],cell); SV.write(15,3,75000,F(border=1,num_format='"KES "#,##0',align='center'))
    SV.set_column('A:A',5); SV.set_column('B:B',34); SV.set_column('C:C',72); SV.set_column('D:D',14)
    ch=wb.add_chart({'type':'pie'}); ch.add_series({'categories':"='Services Map'!$B$5:$B$12",'values':"='Services Map'!$D$5:$D$12",'data_labels':{'percentage':True},'points':[{'fill':{'color':c}} for c in [PUR,MAG,LIM,DARK,'#B4A7D6','#F4B6D6','#D5E8A8','#7F7F7F']]})
    ch.set_title({'name':'Deliverables by service line','name_font':{'color':PUR,'size':11}}); ch.set_size({'width':560,'height':360}); SV.insert_chart('B18',ch)
    # Follow-up sheet (easy view)
    FU=wb.add_worksheet('Follow-Up'); header(FU,'FOLLOW-UP LIST - WHAT IS NEEDED AND FROM WHOM','Plain-language action list, sorted by due date. Red = overdue, amber = due within 7 days. Update the status in data/tasks.csv; this sheet rebuilds automatically.')
    them,me=split_actions(T)
    def fu_block(r,title,items,colour):
        FU.merge_range(r,0,r,6,title,F(bold=True,font_color='white',bg_color=colour,font_size=12))
        for c,h in enumerate(['#','What is needed','Who','Due','Days left','Status','Notes']): FU.write(r+1,c,h,hdr)
        for i,t in enumerate(items):
            rr=r+2+i; FU.write(rr,0,i+1,cellc); FU.write(rr,1,t['title'],cellb); FU.write(rr,2,t['owner'],cellc)
            FU.write_datetime(rr,3,d(t['due']),datef); FU.write_formula(rr,4,f'=D{rr+1}-TODAY()',cellc); FU.write(rr,5,t['status'],cellc); FU.write(rr,6,t['notes'],cell)
        if items:
            FU.conditional_format(r+2,4,r+1+len(items),4,{'type':'cell','criteria':'<','value':0,'format':wb.add_format({'bg_color':'#C00000','font_color':'white','bold':True})})
            FU.conditional_format(r+2,4,r+1+len(items),4,{'type':'cell','criteria':'between','minimum':0,'maximum':7,'format':wb.add_format({'bg_color':'#FFC000','bold':True})})
        return r+3+len(items)
    r=fu_block(3,f'A. WAITING FOR THE CHAIRLADY / DIRECTORS / TREASURER  ({len(them)} items)',them,MAG)
    fu_block(r+1,f'B. MOSES - IN PROGRESS AND NEXT  ({len(me)} items)',me,PUR)
    for c,w_ in zip(range(7),[5,52,16,12,10,18,44]): FU.set_column(c,c,w_)
    FU.set_tab_color(MAG); FU.fit_to_pages(1,0)
    # Social media register
    SMP=load_social()
    SM=wb.add_worksheet('Social Media'); header(SM,'SOCIAL MEDIA POSTS REGISTER - 2026','Every post published on the AWIVEST pages (Facebook, Instagram, LinkedIn, X). Source: data/social-media-posts.csv - add a row for each new post.')
    SM.write(2,0,'Posts recorded:',bold); SM.write_formula(2,1,'=COUNTA(A6:A1000)',F(bold=True,font_color=MAG,font_size=14))
    for c,h in enumerate(['Date','Occasion / topic','Platforms','Summary','Source / verification']): SM.write(4,c,h,hdr)
    for i,p in enumerate(SMP):
        r=5+i; SM.write_datetime(r,0,d(p['date']),datef); SM.write(r,1,p['occasion'],cellb); SM.write(r,2,p['platforms'],cellc); SM.write(r,3,p['summary'],cell); SM.write(r,4,p['source'],cell)
    SM.conditional_format(5,4,5+len(SMP),4,{'type':'text','criteria':'containing','value':'confirm','format':wb.add_format({'bg_color':'#FFF2CC'})})
    SM.conditional_format(5,1,5+len(SMP),1,{'type':'text','criteria':'containing','value':'confirm','format':wb.add_format({'bg_color':'#FFF2CC'})})
    for c,w_ in zip(range(5),[12,40,16,60,32]): SM.set_column(c,c,w_)
    SM.freeze_panes(5,0); SM.fit_to_pages(1,0); SM.repeat_rows(4)
    # Document register
    DR=wb.add_worksheet('Document Register'); header(DR,'DOCUMENT REGISTER - FILES IN THE REPOSITORY','Every file submitted to the Chairlady, stored in github.com/moselanto/Awivest-task-planner- under deliverables/.')
    dc=['#','Date sent','Email / deliverable','File name','Repository path']
    for c,h in enumerate(dc): DR.write(3,c,h,hdr)
    for i,x in enumerate(DOCS):
        r=4+i; DR.write(r,0,i+1,cellc); DR.write_datetime(r,1,d(x['date']),datef); DR.write(r,2,x['email_subject'],cell); DR.write(r,3,x['filename'],cellb); DR.write(r,4,x['path'],cell)
    if DOCS: DR.autofilter(3,0,3+len(DOCS),4)
    for c,w in zip(range(5),[5,12,48,44,70]): DR.set_column(c,c,w)
    DR.freeze_panes(4,0)
    # Dashboard
    DB=wb.add_worksheet('Dashboard'); DB.hide_gridlines(2); DB.set_tab_color(MAG); DB.set_paper(9); DB.set_landscape(); DB.fit_to_pages(1,1)
    DB.insert_image('B1',LOGO,{'x_scale':0.5,'y_scale':0.5})
    DB.write('F2','AWIVEST PROGRAMME DASHBOARD 2026',title); DB.write('F3','Digital, Strategic & Administrative Support  |  January - December 2026  |  Updates automatically',sub)
    DB.write('F4','As at:',bold); DB.write_formula('G4','=TODAY()',F(num_format='dd mmm yyyy',bold=True,font_color=MAG))
    k=[("Deliverables 2026",'=COUNTA(WorkLog[Ref])',kpiV),("Files in repository",f"=MAX(0,COUNTA('Document Register'!D5:D500))",kpiV),("Open tasks",f'=COUNTA({TPR})-COUNTIF({TPR},"Done & Delivered")',kpiV),("Awaiting Chairlady",f'=COUNTIF({TPR},"Awaiting Feedback")',kpiV),("Overdue",f'=COUNTIF({TPK},"Overdue")',kpiV),("Plan completion",f'=IFERROR(AVERAGE({TPI}),0)',kpiP),("Members Portal","='Members Portal'!B3",kpiP)]
    for i,(lab,f,fm) in enumerate(k):
        c=1+i*2; DB.merge_range(6,c,6,c+1,lab,kpiL); DB.merge_range(7,c,8,c+1,None,fm); DB.write_formula(7,c,f,fm)
    DB.set_row(6,28); DB.set_row(7,24); DB.set_row(8,24)
    DB.write('B11','DELIVERABLES BY MONTH',sec); DB.write('C11','',sec)
    for i in range(12):
        r=11+i; DB.write_datetime(r,1,dt.datetime(2026,i+1,1),F(num_format='mmm yyyy',border=1,border_color='#D9D9D9'))
        DB.write_formula(r,2,f'=COUNTIFS(WorkLog[Date],">="&B{r+1},WorkLog[Date],"<"&DATE(YEAR(B{r+1}),MONTH(B{r+1})+1,1))',cellc)
    DB.write('B25','BY WORKSTREAM',sec); DB.write('C25','',sec)
    for i,w in enumerate(W): DB.write(25+i,1,w,cell); DB.write_formula(25+i,2,f'=COUNTIF(WorkLog[Workstream],B{26+i})',cellc)
    DB.write('B33','TASK STATUS',sec); DB.write('C33','',sec)
    for i,s in enumerate(STAT): DB.write(33+i,1,s,cell); DB.write_formula(33+i,2,f'=COUNTIF({TPR},B{34+i})',cellc)
    DB.write('B41','TASK HEALTH',sec); DB.write('C41','',sec)
    for i,s in enumerate(["Overdue","Due soon","On track","Blocked","Done"]): DB.write(41+i,1,s,cell); DB.write_formula(41+i,2,f'=COUNTIF({TPK},B{42+i})',cellc)
    DB.set_column('A:A',2); DB.set_column('B:B',32); DB.set_column('C:C',9); DB.set_column('D:O',11)
    def chart(t,typ,cats,vals,pos,color=None,points=None,leg=False,rev=False,fmt=None):
        c=wb.add_chart({'type':typ}); s={'name':t,'categories':cats,'values':vals,'data_labels':{'value':True}}
        if color: s['fill']={'color':color}
        if points: s['points']=[{'fill':{'color':p}} for p in points]
        c.add_series(s); c.set_title({'name':t,'name_font':{'color':PUR,'size':11}}); c.set_legend({'position':'right'} if leg else {'none':True})
        if rev: c.set_y_axis({'reverse':True})
        if fmt: c.set_x_axis({'num_format':fmt})
        c.set_size({'width':480,'height':300}); DB.insert_chart(pos,c)
    chart('Deliverables per month','column','=Dashboard!$B$12:$B$23','=Dashboard!$C$12:$C$23','E11',PUR,fmt='mmm')
    chart('Deliverables by workstream','bar','=Dashboard!$B$26:$B$31','=Dashboard!$C$26:$C$31','K11',MAG,rev=True)
    chart('Forward plan: task status','doughnut','=Dashboard!$B$34:$B$39','=Dashboard!$C$34:$C$39','E27',points=['#BFBFBF','#5B9BD5','#B4A7D6','#FFC000','#C00000',LIM],leg=True)
    chart('Task health (live)','column','=Dashboard!$B$42:$B$46','=Dashboard!$C$42:$C$46','K27',points=['#C00000','#FFC000',LIM,'#7F7F7F','#548235'])
    # Guide
    G=wb.add_worksheet('Cover & Guide'); G.hide_gridlines(2); G.set_paper(9)
    G.insert_image('B2',LOGO,{'x_scale':0.6,'y_scale':0.6})
    G.write('B9','AWIVEST TASK PLANNER 2026',F(bold=True,font_size=26,font_color=PUR))
    G.write('B10','Register of work done (January - December 2026), forward plan and live programme status',F(font_size=12,font_color=MAG,bold=True))
    info=[("Client","Awivest Enterprises Limited (African Women Investors)"),("Prepared for","Dr. Agnes Odinga, Founder & Chairlady"),("Prepared by","Moses Njeru Munyi - Digital, Technical & Administrative Services"),("Version / date","Auto-built from the repository  |  "+TODAY_LONG),("Repository","https://github.com/moselanto/Awivest-task-planner-"),("Classification","Confidential - AWIVEST internal use")]
    for i,(a,b) in enumerate(info): G.write(11+i,1,a,bold); G.write(11+i,2,b,body)
    rows=[("SHEETS",None),("Follow-Up","START HERE: one simple list of what is needed, from whom and by when."),("Dashboard","KPIs and four live charts."),("Task Planner","Forward plan with owner, priority, dates, status, health flag and 18-week timeline."),("Work Log","Register of every deliverable in 2026 with repository path and the Chairlady's review columns."),("Members Portal","Module status and milestones for github.com/awiportal/membersportal."),("Registrations","Safaricom lines (completed), M-PESA Paybill (pending) and KOFISI office."),("Services Map","The eight service lines on invoice INV-1427 with live counts."),("Document Register","Every file sent to the Chairlady and where it is stored in the repository."),("Lists","Dropdown options. Edit here to update every dropdown."),
    ("WEEKLY ROUTINE",None),("1","Log each new submission in the Work Log and save the file in the repository."),("2","Update task Status and Due dates; add new tasks in the blank rows."),("3","Review the Dashboard: clear anything Overdue or Due soon first."),("4","Commit the updated workbook to GitHub with a short message."),
    ("STATUS KEY",None),("Not Started 0%","Planned but not begun."),("In Progress 50%","Being worked on."),("Blocked 25%","Waiting on documents or decisions outside Moses's control."),("Draft Shared 65%","Draft sent for review."),("Awaiting Feedback 80%","Delivered; awaiting the Chairlady's review or approval."),("Done & Delivered 100%","Complete and handed over.")]
    r=18
    for a,b in rows:
        if b is None: G.merge_range(r,1,r,2,a,sec)
        else: G.write(r,1,a,bold); G.write(r,2,b,body)
        r+=1
    G.set_column('A:A',2); G.set_column('B:B',24); G.set_column('C:C',95)
    order=['Cover & Guide','Follow-Up','Dashboard','Task Planner','Work Log','Members Portal','Social Media','Registrations','Services Map','Document Register','Lists']
    wb.worksheets_objs.sort(key=lambda s:order.index(s.name)); G.activate(); G.set_first_sheet(); L.hide()
    wb.close(); print('xlsx ok', len(DOCS))


def build_docx():

    J=load_data(); D,T,S,P=J['deliverables'],J['tasks'],J['services'],J['portal']; W=list(J['workstreams'].values())
    REG=load_register()
    PUR=RGBColor(0x78,0x2B,0x70); MAG=RGBColor(0xEB,0x06,0x8C); GREY=RGBColor(0x59,0x59,0x59)
    fmt=lambda s: dt.datetime.strptime(s,'%Y-%m-%d').strftime('%d %b %Y')
    doc=Document()
    for s in doc.sections: s.page_height=Cm(29.7); s.page_width=Cm(21); s.left_margin=s.right_margin=Cm(2.2); s.top_margin=Cm(2); s.bottom_margin=Cm(2)
    st=doc.styles['Normal']; st.font.name='Calibri'; st.font.size=Pt(10.5); st.element.rPr.rFonts.set(qn('w:eastAsia'),'Calibri'); st.paragraph_format.space_after=Pt(6); st.paragraph_format.line_spacing=1.1
    for n,sz,c in [('Heading 1',16,PUR),('Heading 2',12.5,MAG),('Heading 3',11,PUR)]:
        h=doc.styles[n]; h.font.name='Calibri'; h.font.size=Pt(sz); h.font.color.rgb=c; h.font.bold=True
        rf=h.element.rPr.rFonts; [rf.set(qn(a),'Calibri') for a in ('w:ascii','w:hAnsi','w:eastAsia','w:cs')]
        h.paragraph_format.space_before=Pt(14 if n=='Heading 1' else 10); h.paragraph_format.space_after=Pt(6)
    def shade(cell,hexc):
        tcPr=cell._tc.get_or_add_tcPr(); sh=OxmlElement('w:shd'); sh.set(qn('w:val'),'clear'); sh.set(qn('w:color'),'auto'); sh.set(qn('w:fill'),hexc); tcPr.append(sh)
    def table(headers,rows,widths,zebra=True,size=9,hdr=True):
        t=doc.add_table(rows=1 if hdr else 0,cols=len(widths)); t.style='Table Grid'; t.alignment=WD_TABLE_ALIGNMENT.CENTER
        if hdr:
            for i,h in enumerate(headers):
                c=t.rows[0].cells[i]; c.text=''; r=c.paragraphs[0].add_run(h); r.bold=True; r.font.color.rgb=RGBColor(255,255,255); r.font.size=Pt(size); shade(c,'782B70')
            trPr=t.rows[0]._tr.get_or_add_trPr(); e=OxmlElement('w:tblHeader'); e.set(qn('w:val'),'true'); trPr.append(e)
        for k,row in enumerate(rows):
            cells=t.add_row().cells
            for i,v in enumerate(row):
                cells[i].text=''; p=cells[i].paragraphs[0]; p.paragraph_format.space_after=Pt(0); r=p.add_run(str(v)); r.font.size=Pt(size)
                if not hdr and i==0: r.bold=True; shade(cells[i],'F5EAF3')
                elif zebra and k%2: shade(cells[i],'FBF5FA')
        for row in t.rows:
            for i,w in enumerate(widths): row.cells[i].width=Cm(w)
        doc.add_paragraph().paragraph_format.space_after=Pt(2); return t
    def para(text,bold=False,italic=False,size=None,color=None,align=None,after=6):
        p=doc.add_paragraph(); r=p.add_run(text); r.bold=bold; r.italic=italic
        if size: r.font.size=Pt(size)
        if color: r.font.color.rgb=color
        if align is not None: p.alignment=align
        p.paragraph_format.space_after=Pt(after); return p
    def bullet(text,lead=None):
        p=doc.add_paragraph(style='List Bullet')
        if lead: r=p.add_run(lead); r.bold=True
        p.add_run(text); p.paragraph_format.space_after=Pt(2)
    def field(p,code):
        r=p.add_run(); f=OxmlElement('w:fldChar'); f.set(qn('w:fldCharType'),'begin'); r._r.append(f)
        r=p.add_run(); it=OxmlElement('w:instrText'); it.set(qn('xml:space'),'preserve'); it.text=code; r._r.append(it)
        r=p.add_run(); f=OxmlElement('w:fldChar'); f.set(qn('w:fldCharType'),'separate'); r._r.append(f)
        r=p.add_run('Right-click and choose Update Field to build the table of contents.' if 'TOC' in code else '1'); r.italic='TOC' in code
        r=p.add_run(); f=OxmlElement('w:fldChar'); f.set(qn('w:fldCharType'),'end'); r._r.append(f)
    # ---- Cover
    sec=doc.sections[0]; sec.different_first_page_header_footer=True
    p=doc.add_paragraph(); p.add_run().add_picture(LOGO,width=Cm(8))
    for _ in range(4): doc.add_paragraph()
    para('REPORT OF WORK DONE',True,size=30,color=PUR,after=0)
    para('Digital, Strategic and Administrative Support',True,size=15,color=MAG,after=0)
    para('Awivest Enterprises Limited (African Women Investors)',size=13,color=GREY,after=2)
    para('Reporting period: 1 January 2026 to '+TODAY_LONG,size=12,after=24)
    table([],[["Prepared for","Dr. Agnes Odinga, PhD, MBA - Founder & Chairlady"],["Prepared by","Moses Njeru Munyi - Digital, Technical & Administrative Services"],["Report date",TODAY_LONG],["Version","Live - rebuilt "+TODAY_LONG],["Classification","Confidential - AWIVEST internal use"],["Repository","github.com/moselanto/Awivest-task-planner-"]],[4.2,12.4],hdr=False,size=10)
    doc.add_page_break()
    # ---- Document control + TOC
    doc.add_heading('Document control',1)
    table(['Version','Date','Description','Author'],[["1.0","7 Dec 2026","First draft covering June - December 2026","M. N. Munyi"],["2.x","Auto","Rebuilt automatically from the repository data on every update; extended to January - December 2026; Members Portal, Safaricom and Paybill status; document register","M. N. Munyi"]],[1.8,2.6,9.4,2.8])
    table(['Role','Name','Action'],[["Author","Moses Njeru Munyi","Prepared"],["Reviewer / approver","Dr. Agnes Odinga, Founder & Chairlady","Review and approve"],["Distribution","AWIVEST Board of Directors; Treasurer","For information"]],[4,7.6,5])
    doc.add_heading('Contents',1); field(doc.add_paragraph(),'TOC \\o "1-2" \\h \\z \\u'); doc.add_page_break()
    # ---- 1 Exec summary
    cw=collections.Counter(x['workstream'] for x in D); cs=collections.Counter(x['status'] for x in D)
    done=sum(v for k,v in cs.items() if k.startswith('Delivered') or k=='Completed'); aw=sum(v for k,v in cs.items() if 'awaiting' in k or 'pending' in k.lower())
    pub=sum(1 for r in REG if not r.get('restricted')); restr=sum(1 for r in REG if r.get('restricted'))
    them,me=split_actions(T)
    cs0=collections.Counter(x['status'] for x in D)
    n_done=sum(v for k,v in cs0.items() if k.startswith('Delivered') or k in ('Completed',))
    n_wait=sum(v for k,v in cs0.items() if 'awaiting' in k.lower() or 'pending' in k.lower())
    n_on=sum(v for k,v in cs0.items() if k in ('Ongoing',) or 'progress' in k.lower())
    doc.add_heading('At a glance',1)
    para('This page summarises the whole report: what has been done, what is in progress, and what is needed from the Chairlady to move forward. Details follow in the sections below.',italic=True,size=10)
    t=doc.add_table(rows=2,cols=3); t.alignment=WD_TABLE_ALIGNMENT.CENTER
    for i,(lab,val,col) in enumerate([("Done and delivered",n_done,'A6CE39'),("Ongoing / in progress",n_on,'782B70'),("Waiting for review or approval",n_wait,'EB068C')]):
        c=t.rows[0].cells[i]; c.text=''; r_=c.paragraphs[0].add_run(str(val)); r_.bold=True; r_.font.size=Pt(26); r_.font.color.rgb=RGBColor(255,255,255); c.paragraphs[0].alignment=WD_ALIGN_PARAGRAPH.CENTER; shade(c,col)
        c=t.rows[1].cells[i]; c.text=''; r_=c.paragraphs[0].add_run(lab); r_.bold=True; r_.font.size=Pt(10); c.paragraphs[0].alignment=WD_ALIGN_PARAGRAPH.CENTER; shade(c,'F5EAF3')
        for row in t.rows: row.cells[i].width=Cm(5.5)
    doc.add_paragraph()
    doc.add_heading('What is needed from the Chairlady, directors and Treasurer',2)
    table(['#','What is needed','Who','By'],[[i+1,x['title'],x['owner'],fmt(x['due'])] for i,x in enumerate(them)],[0.8,10.6,3,2.2],size=9)
    doc.add_heading('What Moses is doing next',2)
    table(['#','Task','By','Status'],[[i+1,x['title'],fmt(x['due']),x['status']] for i,x in enumerate(me)],[0.8,10.6,2.2,3],size=9)
    para('How to follow up: the same lists are on the Follow-Up sheet of the Task Planner, sorted by due date, with overdue items in red and items due within 7 days in amber.',italic=True,size=9)
    doc.add_page_break()
    doc.add_heading('1. Executive summary',1)
    para(f'Following the AWI Wealth & Investment Summit in December 2025, and at the Chairlady\'s request at our most recent meeting, this report sets out the work carried out for AWIVEST between January and December 2026. It is compiled from the emails, documents, WhatsApp updates and code repositories produced over the year.')
    para(f'In total, {len(D)} deliverables were produced across six workstreams. {done} have been delivered or completed, and {aw} are awaiting the Chairlady\'s review, approval or action by the directors. {len(REG)} supporting files are catalogued in the document register.')
    table([],[["Deliverables in 2026",str(len(D))],["Delivered or completed",str(done)],["Awaiting review, approval or directors",str(aw)],["Files catalogued",str(len(REG))],["Members Portal","Built June - November 2026; ready, pending the Chairlady's approval"],["Safaricom corporate lines","Completed - 3 lines registered and active"],["M-PESA Paybill","Pending - awaiting directors' documents"]],[7,9.6],hdr=False,size=10)
    doc.add_heading('Key achievements',2)
    for a,b in [("Members Portal: ","a secure, standalone investor portal (Next.js and Supabase) with KYC onboarding, statements, withdrawals, an in-house e-signature and signing chain, a staff console and bank-grade security controls; ready for go-live pending approval."),
     ("Accurate member records: ","balances reconciled to the audited December 2025 and July 2026 statements; compiled statement 2018 - July 2026."),
     ("Governance and compliance: ","Business Plan 2026-2031, Governance & Investment Framework, Data Protection Policy, AML/KYC policy and response to the CMA's proposed investor verification rules."),
     ("Strategy and investment: ","NSE road map analysis, corporate structure presentation for the NSE meeting, Special Funds decision workbook, investment strategy options paper, and online Investment Calculator and Fund Scenario Planner."),
     ("Operations: ","three Safaricom corporate lines, company email accounts, office secured at KOFISI, Google Drive records structure, M-PESA Paybill application prepared."),
     ("Website: ","redesigned prototype, full rebuild on staging and SEO, AEO, GEO and schema on the live site; ready to go live on the Chairlady's approval."),
     ("Office: ","KOFISI office managed on AWIVEST's behalf, with regular checks and coordination, plus other tasks assigned by the Chairlady."),
     ("Finance and reporting: ","Annual, Financial and Welfare Reports 2026; Expense Register 2026 and Expenditure Report FY2026 (KES 395,124.45 across 9 fully receipted payments to 28 November); 2027 planning templates (Corporate Calendar 2027, Budget Plan and Budget workbook FY2027).")]: bullet(b,a)
    table(['Workstream','Deliverables','Share'],[[w,cw[w],f"{cw[w]/len(D):.0%}"] for w in W]+[["Total",len(D),"100%"]],[10,3.3,3.3])
    # ---- 2 Background & scope
    doc.add_heading('2. Background, scope and approach',1)
    doc.add_heading('2.1 Background',2)
    para('AWIVEST (African Women Investors) is a women\'s investment collective founded in 2018 and led by Dr. Agnes Odinga. After supporting the AWI Wealth & Investment Summit in December 2025 (presentations, branding, name tags, programme and event materials), the engagement continued in 2026 with post-event work and, from June, a broad programme to digitise, formalise and grow the organisation.')
    doc.add_heading('2.2 Scope of services',2)
    scope=["Management, updating and maintenance of the AWI website and social media pages.","Post office errands, KOFISI office coordination and general office support.","Design of flyers, posters, presentations and other AWI communication materials.","Research, reporting and strategic support, including NSE listing research.","Preparation of governance, policy and operational documents and presentations.","Design and development of the AWI members' portal.","Automated workflows that simplify repetitive tasks and improve efficiency.","Set-up and management of AWI email accounts, M-PESA Paybill and other digital systems."]
    cl=collections.Counter(x['service_line'] for x in D)
    table(['#','Service line (INV-1427)','Scope','Items'],[[i+1,S[i],scope[i],cl[i+1]] for i in range(8)],[0.8,4.3,9.9,1.6])
    doc.add_heading('2.3 Approach and sources',2)
    para('Each deliverable is dated by the day it was sent to the Chairlady. Sources: sent emails and attachments, the WhatsApp conversation, the AWI Task Tracker, the Safaricom registration tracker and the awiportal/membersportal code repository. Status reflects the position at '+TODAY_LONG+'.')
    # ---- 3 Portal
    doc.add_heading('3. AWIVEST Members Portal (June - November 2026)',1)
    para('The Members Portal is the largest single deliverable of 2026. It replaces manual records and the earlier website plugin with a secure, members-only system that will grow into the full AWI Management System.')
    table([],[["Repository","github.com/awiportal/membersportal (private)"],["Test site","membersportal-lac.vercel.app (to move to investors-portal.awivest.com at launch)"],["Technology","Next.js 16 and React 19 on Vercel; Supabase (Postgres, Auth, Storage) with row-level security; Resend email; Sentry monitoring"],["Users","Investors; Secretary, Treasurer, Admin and Chairlady (staff console); Auditor (read-only)"],["Status","Ready for go-live - pending the Chairlady's acceptance test, Terms & Conditions and NDA"]],[3.6,13],hdr=False,size=9.5)
    doc.add_heading('3.1 Features delivered',2)
    for b in ["Sign-up and sign-in with password plus emailed one-time code; authenticator step-up for Admin and Chairlady; self-service password reset.","Onboarding wizard with personal details, next of kin and beneficiaries, KYC uploads and agreements.","Member dashboard, portfolio and returns, PDF statements, contributions and goals, dividends, planning tools, welfare, meetings, forms and notifications.","Withdrawals with segregated review, decision and atomic payout so a payment can never be debited twice.","In-house e-signature with an Investor - Secretary - Chairlady signing chain (replaced the paid PandaDoc subscription).","Staff console: approvals, member register, KYC review, fund data, reports and CSV/XLSX exports, exits and settlements.","Security: row-level security on all tables, audit log, rate limits, Content-Security-Policy and security headers, CI pipeline (type-check, tests, build).","Accessibility (WCAG AA) and senior-friendly navigation with larger text and icons."]: bullet(b)
    doc.add_heading('3.2 Milestones',2)
    table(['Date','Milestone'],[["Jun 2026","Proposal, user-flow review, prototype and WordPress plugin v1"],["16 Jul 2026","Standalone portal started: secure database, roles and onboarding"],["Sep 2026","Testing with real member data; in-house signing; documentation and board walkthrough"],["12 Oct 2026","Security hardening and automated CI pipeline"],["17-18 Oct 2026","Production release: upgrades, signing chain, password reset, accessibility, navigation v7.1"],["Nov 2026","Ready for go-live, pending approval"]],[3.4,13.2])
    doc.add_heading('3.3 Module status',2)
    table(['ID','Module','Status','Complete'],[[p[0],p[1],p[3],f"{p[4]:.0%}"] for p in P],[1.6,9.4,3.4,2.2])
    # ---- 4 Registrations
    doc.add_heading('4. AWIVEST website redesign (December 2026)',1)
    para('The AWIVEST website has been redesigned in three stages: an approved-style prototype shared with the Chairlady for review, a full WordPress rebuild that replicates the prototype on a staging site, and search optimisation of the live site. The staging site moves to awivest.com as soon as the Chairlady approves the prototype.')
    table([],[["Prototype (for review)","awivest.com/preview-d973dd74/?v=1207 - shared with the Chairlady for review on phone and desktop; requested changes applied (latest version 7 Dec 2026)"],["Rebuild (code)","github.com/moselanto/awivest.com - lightweight parent and child theme replicating the prototype; AWIVEST Core security and performance plugin; hardened Investor Portal and Calculator plugins; full documentation and security audit"],["Staging site","staging.awivest.com - all pages built and verified; ready to move to the live domain"],["Live site","awivest.com - SEO, AEO (answer-engine), GEO (generative-engine) optimisation and structured data (schema) completed"],["Status","Ready - waiting for the Chairlady's go-ahead on the prototype, then staging moves to live"]],[3.6,13],hdr=False,size=9.5)
    doc.add_heading('Work completed on the website',2)
    for bb in ["Prototype designed and refined through several review rounds (new headings, Alternative Assets, wording and layout changes requested by the Chairlady).",
               "Prototype ported into a WordPress child theme: Home, About, Investments, Events, Gallery, Contact (with WPForms) and Investor Portal pages; legacy Conferences and Wealth Summit 25 pages preserved pixel-identical to live.",
               "Speed: critical CSS, WebP images, lazy loading and asset trimming - mobile load time on heavy pages cut from about 7 seconds to about 4 seconds, page weight 2.8 MB to 2.0 MB, layout shift on Contact eliminated, icon fonts cut from 1,045 KB to 6 KB.",
               "Security: hardened HTTPS and security headers behind Sucuri, staging guard, protected inventory endpoint for monthly update checks.",
               "Search visibility on the live site: SEO (titles, meta, sitemap), AEO for answer engines, GEO for AI search assistants (including llms.txt) and schema structured data for the organisation, pages and events."]: bullet(bb)
    doc.add_heading('Next steps',2)
    for bb in ["Chairlady approves the prototype.","Move staging.awivest.com to awivest.com (with backup and rollback plan).","Post-launch checks: links, forms, speed, Search Console and schema validation."]: bullet(bb)

    SMP=load_social()
    doc.add_heading('Social media management',2)
    para(f'Moses manages the AWIVEST pages on Facebook, Instagram, LinkedIn and X: designing the graphics, writing the captions and publishing posts for key dates and AWIVEST news. {len(SMP)} posts from January 2026 to date are recorded below; the full register is kept in the Task Planner (Social Media sheet).')
    table(['Date','Occasion / topic','Platforms','Summary'],[[fmt(p['date']),p['occasion'],p['platforms'],p['summary']] for p in SMP],[2.3,4.6,2.4,7.3],size=8.5)

    doc.add_heading('5. Corporate registrations and office',1)
    table(['Registration','Status','Detail'],[["Safaricom corporate lines","Completed","Three corporate postpaid lines registered, collected, configured and active (2 Aug 2026)."],["M-PESA Paybill (AWIVEST ENTERPRISES LIMITED)","Pending","Application pack prepared (application form, authorisation form, tariff, BOF1, board resolution). Awaiting signed forms, director IDs/KRA PINs, current CR12 and bank letter from the directors."],["KOFISI office","Completed / ongoing management","Office secured at KOFISI; onboarding at Keystone Park on 25 Aug 2026. Moses is AWIVEST's point of contact at KOFISI: regular office visits and checks, mail and deliveries, ETR receipts, rent reminders, renewals and events. Renewal addendum to 18 Feb 2027 awaiting signature."],["Company email","Completed","Four awivest.com accounts with setup guide (2 Aug 2026)."]],[4.6,3,9])
    # ---- 5 by workstream
    doc.add_heading('6. Work done by workstream',1)
    for i,w in enumerate(W):
        doc.add_heading(f'6.{i+1} {w}',2)
        table(['Date','Deliverable','Description and outcome','Status'],[[fmt(x['date']),x['title'],x['description'],x['status']] for x in D if x['workstream']==w],[2.2,4.6,7.3,2.5],size=8.5)
    # ---- 6 timeline
    doc.add_heading('7. Monthly timeline',1)
    m=collections.OrderedDict()
    for x in D: m.setdefault(dt.datetime.strptime(x['date'],'%Y-%m-%d').strftime('%B %Y'),[]).append(x['title'])
    table(['Month','Items','Highlights'],[[k,len(v),'; '.join(v[:4])+(' and more' if len(v)>4 else '')] for k,v in m.items()],[3,1.4,12.2],size=8.5)
    # ---- 7 payments
    doc.add_heading('8. Payments and engagement',1)
    table([],[["Invoice","INV-1427, 16 October 2026 - Professional Services Fee"],["Amount","KES 75,000.00 received in full on 15 October 2026; balance due KES 0.00"],["Note","As instructed by the Chairlady, the amount is to be refunded and credited to her investment account (Treasurer's records)."],["Engagement","Paid pending formalisation; the proposed monthly retainer awaits members' approval."]],[3.6,13],hdr=False,size=9.5)
    # ---- 8 open items
    doc.add_heading('9. Open items and next steps',1)
    op=[t for t in T if t['status']!='Done & Delivered']
    table(['Task','Owner','Due','Status'],[[t['title'],t['owner'],fmt(t['due']),t['status']] for t in sorted(op,key=lambda t:t['due'])],[9.2,3,2.2,2.2],size=8.5)
    doc.add_heading('Recommendations',2)
    for a,b in [("Approve the Members Portal for go-live: ","complete the Chairlady's acceptance test and adopt the Membership Agreement, T&Cs and NDA so members can be onboarded in January 2027."),("Close the M-PESA Paybill: ","directors to sign and submit the outstanding documents; Paybill then enables online contributions in the portal."),("Finalise year-end reporting: ","confirm exiting members' payouts and the Treasurer's year-end data so the 2026 reports can be closed at 31 December."),("Approve the website and adopt policies: ","publish the improved website and adopt the governance stack by board resolution."),("Formalise the engagement: ","agree the retainer so support continues on a defined basis.")]: bullet(b,a)
    # ---- 9 conclusion
    doc.add_heading('10. Conclusion',1)
    para('Thank you, Dr. Agnes, for the trust and the opportunity to support AWI throughout 2026. AWIVEST now has a modern members\' portal, reconciled records, a full governance framework, registered corporate lines and a clear investment toolkit. The priority for the coming weeks is to complete the approvals listed above and take the portal and website live.')
    para('The live Task Planner and the GitHub repository will be updated weekly so progress is always visible. I would be glad to walk you through this report at your convenience.')
    doc.add_heading('Sign-off',2)
    table(['Prepared by','Reviewed and approved by'],[["Moses Njeru Munyi\n\nSignature: ______________________\n\nDate: "+TODAY_LONG,"Dr. Agnes Odinga, Founder & Chairlady\n\nSignature: ______________________\n\nDate: ______________________"]],[8.3,8.3],zebra=False,size=10)
    # ---- Appendices (landscape)
    ns=doc.add_section(); ns.orientation=WD_ORIENT.LANDSCAPE; ns.page_width=Cm(29.7); ns.page_height=Cm(21)
    doc.add_heading('Appendix A - Register of deliverables',1)
    table(['Ref','Date','Deliverable','Workstream','Service line','Status'],[[x['id'],fmt(x['date']),x['title'],x['workstream'],S[x['service_line']-1],x['status']] for x in D],[1.4,2.3,9.5,5,4.6,3.2],size=8)
    doc.add_heading('Appendix B - Document register',1)
    para(f'{pub} files are stored in the repository under deliverables/. {restr} files containing identity documents, member-level financial data, bank details or internal minutes are withheld from the public repository and held in the Content Library.',italic=True,size=9)
    table(['#','Date','Email / deliverable','File','Location'],[[i+1,fmt(r['date']),r['email_subject'],r['filename'],('Repository' if not r.get('restricted') else 'Withheld (restricted)')] for i,r in enumerate(REG)],[0.9,2.3,9,9.3,4.5],size=8)
    # headers/footers
    for i,s in enumerate(doc.sections):
        s.header.is_linked_to_previous=False if i else s.header.is_linked_to_previous
        hp=s.header.paragraphs[0]; hp.text=''; r=hp.add_run('AWIVEST  |  Report of Work Done 2026'); r.font.size=Pt(8); r.font.color.rgb=PUR; hp.add_run('\tConfidential').font.size=Pt(8)
        fp=s.footer.paragraphs[0]; fp.text=''; fp.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=fp.add_run('Prepared by Moses Njeru Munyi  |  Page '); r.font.size=Pt(8); r.font.color.rgb=GREY; field(fp,'PAGE')
    doc.core_properties.title='AWIVEST Report of Work Done 2026'; doc.core_properties.author='Moses Njeru Munyi'
    doc.save(os.path.join(OUT,'AWIVEST-Report-of-Work-Done.docx')); print('docx ok',len(D),done,aw,pub,restr)


def _u(p): 
    from urllib.parse import quote
    return quote(p)

def build_readme():
    J=load_data(); REG=load_register(); D=J['deliverables']
    cw=collections.Counter(x['workstream'] for x in D)
    pub=[r for r in REG if not r['restricted']]; rs=[r for r in REG if r['restricted']]
    rel=f"https://github.com/{REPO}/releases/latest/download"
    L=[]; a=L.append
    a('<p align="center"><img src="assets/awi-logo.png" alt="African Women Investors" height="90"></p>\n')
    a('<h1 align="center">AWIVEST Task Planner</h1>')
    a('<p align="center"><b>Report of work done, forward plan and document register</b><br>Awivest Enterprises Limited (African Women Investors)<br>'
      f'Prepared by Moses Njeru Munyi for Dr. Agnes Odinga, Founder &amp; Chairlady<br>Last rebuilt automatically: {TODAY_LONG}</p>\n')
    a('## Download the latest versions\n')
    a('These files are rebuilt automatically every time the data in this repository changes, so the links below always give the current version.\n')
    a('| File | Download |\n|---|---|')
    a(f'| Report of Work Done (Word) | [Download]({rel}/AWIVEST-Report-of-Work-Done.docx) &middot; [view in repo](docs/AWIVEST-Report-of-Work-Done.docx) |')
    a(f'| Task Planner (Excel) | [Download]({rel}/AWIVEST-Task-Planner.xlsx) &middot; [view in repo](docs/AWIVEST-Task-Planner.xlsx) |')
    a(f'| Interactive web planner | [index.html](index.html) (or the GitHub Pages site) |\n')
    a('## How to update (everything else rebuilds itself)\n')
    a('1. Edit a file in `data/` on GitHub (pencil icon) or in Excel, then commit:')
    a('   - `data/deliverables.csv` - add a row for each new submission')
    a('   - `data/tasks.csv` - change task status, dates, owners; add new tasks')
    a('   - `data/portal-modules.csv` - members portal progress')
    a('   - `data/document-register.csv` - add files you put under `deliverables/`')
    a('   - `data/social-media-posts.csv` - add a row for every post published')
    a('   - `data/config.json` - workstreams and service lines')
    a('2. The **Build report and planner** action runs automatically (Actions tab, about 1 minute).')
    a('3. It rebuilds the Word report, the Excel planner, `data/planner.json` and this README, commits them, and publishes them to the **latest** release, so the download links above update.\n')
    a('Status values for tasks: `Not Started`, `In Progress`, `Draft Shared`, `Awaiting Feedback`, `Blocked`, `Done & Delivered`.\n')
    them,me=split_actions(J['tasks'])
    a('## What needs action now\n')
    a(f'### A. Waiting for the Chairlady / directors / Treasurer ({len(them)})\n')
    a('| # | What is needed | Who | By |\n|---|---|---|---|')
    for i,t in enumerate(them): a(f"| {i+1} | {t['title']} | {t['owner']} | {t['due']} |")
    a(f'\n### B. Moses - in progress and next ({len(me)})\n')
    a('| # | Task | By | Status |\n|---|---|---|---|')
    for i,t in enumerate(me): a(f"| {i+1} | {t['title']} | {t['due']} | {t['status']} |")
    a('')
    a('## At a glance\n')
    a('| Measure | Value |\n|---|---|')
    a(f'| Deliverables, 2026 | **{len(D)}** |')
    a(f'| Files in this repository (`deliverables/`) | **{len(pub)}** |')
    a(f'| Files withheld (sensitive, held privately) | {len(rs)} |')
    a(f'| Social media posts recorded (`data/social-media-posts.csv`) | {len(load_social())} |')
    a(f'| Open tasks | {sum(1 for t in J["tasks"] if t["status"]!="Done & Delivered")} |')
    a(f'| Members Portal build | {sum(p[4] for p in J["portal"])/max(1,len(J["portal"])):.0%} |\n')
    a('| Workstream | Deliverables |\n|---|---|')
    for w in J['workstreams'].values(): a(f'| {w} | {cw[w]} |')
    a('\n## Open tasks\n\n| Due | Task | Owner | Status |\n|---|---|---|---|')
    for t in sorted(J['tasks'],key=lambda t:t['due']):
        if t['status']!='Done & Delivered': a(f"| {t['due']} | {t['title']} | {t['owner']} | {t['status']} |")
    a('\n## Work done\n\n| Date | Deliverable | Status |\n|---|---|---|')
    for x in D: a(f"| {x['date']} | {x['title']} | {x['status']} |")
    a('\n## Document register\n\nFiles marked *withheld* contain identity documents, member-level financial data, bank details or internal minutes and are not published here.\n')
    a('| Date | Email / deliverable | File |\n|---|---|---|')
    for r in REG:
        f=f"{r['filename']} *(withheld)*" if r['restricted'] else f"[{r['filename']}]({_u(r['path'])})"
        a(f"| {r['date']} | {r['email_subject']} | {f} |")
    a('\n## Repository structure\n\n```\nREADME.md                  this overview (auto-generated)\nindex.html                 interactive web planner\ndocs/                      Report of Work Done (Word) and Task Planner (Excel) - auto-generated\ndeliverables/              every file sent to the Chairlady, one folder per email\ndata/                      source data (CSV + config.json); planner.json is generated\nscripts/build.py           the build script\n.github/workflows/         the automatic build\nassets/                    AWI logo\n```\n')
    a('*Confidential: prepared for AWIVEST internal use.*\n')
    open(os.path.join(ROOT,'README.md'),'w',encoding='utf-8').write("\n".join(L))
    print('README ok')

def write_planner_json():
    J=load_data()
    json.dump(J,open(os.path.join(DATA,'planner.json'),'w',encoding='utf-8'),indent=1,ensure_ascii=False)
    print('planner.json ok')

if __name__=='__main__':
    write_planner_json(); build_xlsx(); build_docx(); build_readme()
