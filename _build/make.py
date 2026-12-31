from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor as C
from pptx.enum.shapes import MSO_SHAPE as S, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from lxml import etree

NAVY=C(0x12,0x2B,0x4A); TEAL=C(0x0E,0x8A,0x8A); AMB=C(0xE8,0x9B,0x1C); RED=C(0xC0,0x39,0x2B)
GRN=C(0x2E,0x8B,0x57); LIGHT=C(0xF2,0xF5,0xF8); GREY=C(0x5A,0x66,0x72); WHITE=C(255,255,255)
PALE=C(0xBF,0xE3,0xE3)
F="Calibri"
prs=Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
blank=prs.slide_layouts[6]

def box(sl,x,y,w,h,fill=LIGHT,shape=S.ROUNDED_RECTANGLE):
    s=sl.shapes.add_shape(shape,Inches(x),Inches(y),Inches(w),Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb=fill
    s.line.fill.background()
    s.shadow.inherit=False
    if shape==S.ROUNDED_RECTANGLE: s.adjustments[0]=0.08
    return s
def txt(sl,x,y,w,h,t,size=16,color=NAVY,bold=False,align=PP_ALIGN.LEFT,anchor=MSO_ANCHOR.TOP,font=F,shape=None):
    s=shape or sl.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h))
    tf=s.text_frame; tf.word_wrap=True; tf.vertical_anchor=anchor
    tf.margin_left=tf.margin_right=Inches(0.08); tf.margin_top=tf.margin_bottom=Inches(0.04)
    lines=t if isinstance(t,list) else [t]
    for i,l in enumerate(lines):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment=align; r=p.add_run(); r.text=l
        r.font.size=Pt(size); r.font.bold=bold; r.font.color.rgb=color; r.font.name=font
    return s
def card(sl,x,y,w,h,title,body=None,fill=LIGHT,tcol=NAVY,bcol=GREY,tsize=17,bsize=14,accent=TEAL):
    box(sl,x,y,w,h,fill)
    box(sl,x,y,0.09,h,accent,shape=S.RECTANGLE)
    txt(sl,x+0.2,y+0.08,w-0.3,0.45,title,tsize,tcol,True,anchor=MSO_ANCHOR.MIDDLE if not body and h<1 else MSO_ANCHOR.TOP)
    if body: txt(sl,x+0.2,y+0.55,w-0.3,h-0.6,body,bsize,bcol)
def code(sl,x,y,w,h,lines,size=12):
    b=box(sl,x,y,w,h,C(0x1E,0x25,0x2E)); b.adjustments[0]=0.04
    txt(sl,x+0.1,y+0.08,w-0.2,h-0.16,lines,size,C(0xE6,0xED,0xF3),font="Consolas")
def arrow(sl,x1,y1,x2,y2,color=GREY,wd=2):
    c=sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,Inches(x1),Inches(y1),Inches(x2),Inches(y2))
    c.line.color.rgb=color; c.line.width=Pt(wd)
    ln=c.line._get_or_add_ln()
    t=etree.SubElement(ln,'{http://schemas.openxmlformats.org/drawingml/2006/main}tailEnd'); t.set('type','triangle')
    return c
def pill(sl,x,y,w,h,t,fill=TEAL,size=14,color=WHITE,bold=True):
    s=box(sl,x,y,w,h,fill); s.adjustments[0]=0.3
    txt(sl,0,0,0,0,t,size,color,bold,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE,shape=s); return s
def label(sl,x,y,w,h,fill,lines,size=14,color=WHITE):
    s=box(sl,x,y,w,h,fill)
    txt(sl,0,0,0,0,lines,size,color,True,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE,shape=s); return s
def dot(sl,x,y,col,d=0.2):
    o=sl.shapes.add_shape(S.OVAL,Inches(x-d/2),Inches(y-d/2),Inches(d),Inches(d))
    o.fill.solid(); o.fill.fore_color.rgb=col; o.line.fill.background(); o.shadow.inherit=False
def table(sl,x,y,w,colw,rows,rh=0.5,size=13):
    t=sl.shapes.add_table(len(rows),len(rows[0]),Inches(x),Inches(y),Inches(w),Inches(rh*len(rows))).table
    for i,cw in enumerate(colw): t.columns[i].width=Inches(cw)
    for r,row in enumerate(rows):
        t.rows[r].height=Inches(rh)
        for c,v in enumerate(row):
            cell=t.cell(r,c); cell.text=""; p=cell.text_frame.paragraphs[0]; run=p.add_run(); run.text=v
            run.font.size=Pt(size); run.font.name=F; run.font.bold=(r==0)
            run.font.color.rgb=WHITE if r==0 else NAVY
            cell.fill.solid(); cell.fill.fore_color.rgb=NAVY if r==0 else (LIGHT if r%2 else WHITE)
            cell.vertical_anchor=MSO_ANCHOR.MIDDLE
            cell.margin_left=cell.margin_right=Inches(0.1)
    return t
n=[0]
def slide(title,notes,sub=None):
    sl=prs.slides.add_slide(blank); n[0]+=1
    box(sl,0,0,13.333,0.12,TEAL,shape=S.RECTANGLE)
    txt(sl,0.6,0.35,12.1,0.7,title,30,NAVY,True)
    if sub: txt(sl,0.6,1.0,12.1,0.4,sub,15,GREY)
    txt(sl,0.6,7.05,8,0.3,"PegasusDatabase  |  Versioning, Branching & Deployment",10,GREY)
    txt(sl,12.0,7.05,0.8,0.3,str(n[0]),10,GREY,align=PP_ALIGN.RIGHT)
    sl.notes_slide.notes_text_frame.text=notes
    return sl

# 1 Title
sl=prs.slides.add_slide(blank); n[0]+=1
box(sl,0,0,13.333,7.5,NAVY,shape=S.RECTANGLE); box(sl,0.8,3.55,1.6,0.07,AMB,shape=S.RECTANGLE)
txt(sl,0.8,1.6,11.5,1.0,"PegasusDatabase",54,WHITE,True)
txt(sl,0.8,2.6,11.5,0.9,"Versioning, Branching & Deployment Strategy",32,PALE)
txt(sl,0.8,3.85,11.5,0.5,"Developer & Pipeline Team Guide  |  V0.1",20,WHITE)
txt(sl,0.8,4.4,11.5,0.5,"Azure DevOps  •  Git  •  SSDT  •  DACPAC",18,PALE)
sl.notes_slide.notes_text_frame.text="Welcome. This deck presents the Git branching, versioning and deployment strategy for PegasusDatabase. Audience: developers working on the database project and the DevOps/pipeline team, plus technical leads validating release readiness. The goal is to replace ad-hoc version tracking with a reproducible workflow that supports multiple live versions across multiple countries."

# 2 Agenda
sl=slide("Agenda","Walk through the agenda briefly. The first half is about how developers use Git (versions, branches, fixes). The second half is about how one build is deployed to many countries and what the pipeline team must provide.")
items=[("1","Context & objectives"),("2","Version format & repository"),("3","Branching & development workflow"),("4","Release cut & hotfix merge-up"),("5","Country-specific post-deploy scripts"),("6","Idempotency & pipeline contract"),("7","Quick reference & summary")]
for i,(a,b) in enumerate(items):
    col=i//4; row=i%4; x=0.8+col*6.1; y=1.7+row*1.25
    pill(sl,x,y,0.7,0.7,a,TEAL,20); txt(sl,x+0.9,y+0.05,5,0.6,b,22,NAVY,anchor=MSO_ANCHOR.MIDDLE)

# 3 Context
sl=slide("Why We Need a Strategy","Today a single WinForms C# app runs in several countries, each on a different version. Some stored procedures were edited directly in production and never reported back: this is drift. The database lives in its own Visual Studio solution, with Git on Azure DevOps and pipelines owned by a dedicated team. The objectives on the right are what the rest of the deck delivers.","Current situation vs. objectives")
txt(sl,0.6,1.6,5.9,0.4,"CURRENT SITUATION",14,RED,True)
for i,t in enumerate(["One WinForms C# app, several countries","Countries run different versions in production","Production procedures edited without repo updates","Database project in its own VS solution","Git on Azure DevOps; dedicated pipeline team"]):
    card(sl,0.6,2.0+i*0.95,5.9,0.82,t,None,accent=RED,tsize=15)
txt(sl,6.9,1.6,5.9,0.4,"OBJECTIVES",14,GRN,True)
for i,t in enumerate(["Reproduce every production version from Git","Make country differences explicit and reviewable","One DACPAC deploys to N countries","Clear rule for fixing bugs across live versions","Detect and reconcile production drift"]):
    card(sl,6.9,2.0+i*0.95,5.9,0.82,t,None,accent=GRN,tsize=15)
arrow(sl,6.55,4.4,6.85,4.4,GREY,3)

# 4 Version
sl=slide("Version Format: v7.10.21365.01","Every tag and release branch uses this exact format with a leading v. Major is for breaking changes or milestones; Minor for backward-compatible features; Build is the build number; Revision is incremented for hotfixes. So v7.10.21365.02 is the first hotfix on v7.10.21365.01.","One pattern for tags and release branches")
parts=[("v7","Major","Breaking changes or major milestones",NAVY),("10","Minor","Backward-compatible new features",TEAL),("21365","Build","Build number",AMB),("01","Revision","Patch number; incremented for hotfixes",GRN)]
for i,(v,k,d,col) in enumerate(parts):
    x=0.9+i*3.0
    pill(sl,x,2.0,2.6,1.3,v,col,44)
    txt(sl,x,3.4,2.6,0.4,k,20,col,True,PP_ALIGN.CENTER); txt(sl,x,3.85,2.6,0.8,d,14,GREY,align=PP_ALIGN.CENTER)
code(sl,0.9,5.2,11.5,1.3,["Release branch : release/v7.10.21365.01","Release tag    : v7.10.21365.01","Hotfix tag      : v7.10.21365.02"],15)

# 5 Repo structure
sl=slide("Repository Mirrors the Database","The repository mirrors the database. /dbo is the single source of truth for the shared schema. Country-specific logic never lives in /dbo; it lives under PostDeploy/Countries. Each country has an orchestrator file that includes its sub-scripts with SQLCMD :r in a controlled order. PostDeploy.sql is the one mandatory SSDT entry point. The pipelines folder is owned by the pipeline team.","Shared schema in /dbo, country logic under /PostDeploy")
label(sl,0.6,1.6,12.1,0.6,NAVY,"PegasusDatabase/  (Git root)  •  PegasusDatabase.sln",16)
cols=[("dbo/","Shared schema (source of truth)",["Tables","Stored Procedures","Functions","Views","Types"],TEAL),
("PostDeploy/","Entry point + countries",["PostDeploy.sql (single entry)","Countries/Common.sql","Countries/<ISO>.sql","Countries/<ISO>/NN_*/"],AMB),
("PublishProfiles/","One per country",["MAR.publish.xml","AGLFF.publish.xml","RAS.publish.xml"],GRN),
("pipelines/","Owned by pipeline team",["azure-pipelines-build.yml","azure-pipelines-deploy.yml"],GREY)]
for i,(h,s,l,col) in enumerate(cols):
    x=0.6+i*3.05
    arrow(sl,x+1.45,2.2,x+1.45,2.55,col,2)
    label(sl,x,2.6,2.9,0.9,col,[h,s],14)
    box(sl,x,3.6,2.9,2.5,LIGHT)
    txt(sl,x+0.1,3.7,2.7,2.3,["• "+t for t in l],14,NAVY)
txt(sl,0.6,6.35,12.1,0.5,"Rule: country-specific logic never lives in /dbo.",16,RED,True)

# 6 Branch types
sl=slide("Branches Model Time, Not Countries","Branches model time (versions), never space (countries or environments). Country variations are handled by configuration: post-deploy scripts and publish profiles. Main is always releasable and reflects the NEXT release. Release branches stabilize one version and receive only bug fixes. Feature branches are short, days to two weeks. Hotfix branches are created from the oldest affected release.","Country variation = configuration, never branches")
table(sl,0.6,1.7,12.1,[3.2,6.1,2.8],[["Branch","Purpose","Lifetime"],
["main","Always releasable; content of the NEXT release","Permanent"],
["release/v7.10.21365.01","Stabilizes one version; bug fixes only","Until version retired"],
["feature/<name>","New development; merge only when ready and in scope","Days to 2 weeks"],
["hotfix/<name>","Fix on a live release, from oldest affected branch","Until merged up"]],0.75,15)
label(sl,0.6,5.7,12.1,0.9,NAVY,"Golden rule: merge up, never down. Fix the oldest affected version first, then merge up to main.",18)

# 7 Branch graph
sl=slide("One Release Line per Live Version","This simplified graph shows main as the always-next-release line. Each live version has its own release branch cut from main, with tags marking shipped builds. Hotfix tags increase the revision on the same branch. Older releases v7.08 and v7.09 are still live and supported.","Release branches cut from main; tags freeze shipped commits")
lanes=[("main",2.4,NAVY),("release/v7.08.21110.01",3.5,GREY),("release/v7.09.21280.01",4.6,GREY),("release/v7.10.21365.01",5.7,TEAL)]
for name,y,col in lanes:
    txt(sl,0.4,y-0.2,2.7,0.4,name,13,col,True)
    arrow(sl,3.2,y,12.6,y,col,3)
for x,y in [(4.2,3.5),(6.4,4.6),(8.6,5.7)]:
    arrow(sl,x,2.4,x,y,AMB,2); dot(sl,x,2.4,AMB)
for x,y,t in [(5.2,3.5,"v7.08.21110.01"),(7.4,4.6,"v7.09.21280.01"),(9.6,5.7,"v7.10.21365.01"),(11.4,5.7,"v7.10.21365.02")]:
    dot(sl,x,y,GRN); txt(sl,x-0.8,y+0.12,1.6,0.3,t,10,GRN,True,PP_ALIGN.CENTER)
txt(sl,9.8,1.5,3.0,0.4,"● cut from main",12,AMB,True); txt(sl,9.8,1.85,3.0,0.4,"● release tag",12,GRN,True)

# 8 Feature workflow
sl=slide("Merge to Main Only What Is Next","main contains only what is ready and in scope for the next release. Apply the three-question checklist before every PR to main. The timeline example: a feature for v7.11 finishes early on day 7 but waits; the v7.10 release is cut on day 10 so main stays clean; only on day 13 does the v7.11 feature merge. If a feature is too long-lived (over 2 weeks), consider merging behind a feature flag, used sparingly.","Three-question checklist before merging into main")
for i,(q,no) in enumerate([("Complete and tested?","Keep developing on the branch"),("Targeted at the NEXT release?","Hold until current release is cut"),("Welcome if cut tomorrow?","Do not merge. Wait.")]):
    x=0.6+i*4.1
    box(sl,x,1.6,3.9,1.7,LIGHT); pill(sl,x+0.15,1.75,0.5,0.5,str(i+1),TEAL,16)
    txt(sl,x+0.75,1.7,3.1,0.7,q,17,NAVY,True,anchor=MSO_ANCHOR.MIDDLE)
    txt(sl,x+0.15,2.6,3.6,0.6,"If No: "+no,13,RED)
txt(sl,0.6,3.55,12,0.4,"Example timeline: mixing features for different versions",16,NAVY,True)
arrow(sl,0.9,5.0,12.4,5.0,GREY,3)
ev=[(0.9,"Day 1","Feature A starts (v7.11)",GREY),(2.9,"Day 5","Feature B merged (v7.10, in scope)",GRN),(4.9,"Day 7","Feature A ready: does NOT merge",RED),(7.0,"Day 10","Cut release/v7.10 from main",AMB),(9.0,"Day 12","v7.10 deployed and tagged",TEAL),(11.0,"Day 13","Feature A merges into main",NAVY)]
for x,d,t,col in ev:
    dot(sl,x+0.9,5.0,col,0.26)
    txt(sl,x,4.4,1.8,0.4,d,14,col,True,PP_ALIGN.CENTER)
    txt(sl,x,5.3,1.8,1.2,t,12,GREY,align=PP_ALIGN.CENTER)

# 9 Release cut
sl=slide("Cutting a Release","Cutting a release means creating a release/* branch from main. After the cut only bug fixes are accepted. The tag is applied later, when the release actually ships. The pipeline builds the DACPAC from the tag and deploys it to each country. The branch is mutable and accumulates hotfix tags; tags are frozen snapshots.","Branch from main, stabilize, then tag")
steps=[("Verify main","Features merged, tests green"),("Cut branch","release/v7.10.21365.01"),("Stabilize","QA, smoke tests, country acceptance"),("Tag","v7.10.21365.01 on final commit"),("Build & deploy","DACPAC from tag, per country")]
for i,(a,b) in enumerate(steps):
    x=0.6+i*2.5
    box(sl,x,1.7,2.2,1.9,LIGHT); pill(sl,x+0.1,1.8,0.45,0.45,str(i+1),TEAL,14)
    txt(sl,x+0.1,2.3,2.0,0.45,a,16,NAVY,True); txt(sl,x+0.1,2.8,2.0,0.8,b,13,GREY)
    if i<4: arrow(sl,x+2.2,2.65,x+2.5,2.65,GREY,2)
table(sl,0.6,4.2,12.1,[4.2,1.4,6.5],[["Element","Mutable?","Role"],["release/v7.10.21365.01 (branch)","Yes","Living line that receives hotfixes .02, .03, ..."],["v7.10.21365.01 (tag)","No","Frozen snapshot of the initial release"],["v7.10.21365.02 (tag)","No","Frozen snapshot of the first hotfix"]],0.6,14)

# 10 Merge-up
sl=slide("Merge-Up: Fix Oldest First","Fix the bug on the oldest affected release first, then merge that branch into each newer release, finishing with main. Upward merges are usually clean because the fix does not depend on newer code. Cherry-picking from recent code to old branches often fails because the fix relies on code that does not exist in the older version. Tag each patched release with the next revision.","Cascade the fix upward through each release branch")
labs=[("release/v7.09.21280.01","hotfix, tag v7.09.21280.02",GREY,1.7),("release/v7.10.21365.01","merge up, tag v7.10.21365.02",TEAL,3.4),("main","merge up, push",NAVY,5.1)]
for l,s,col,y in labs:
    label(sl,1.0,y,5.4,1.0,col,[l,s],16)
for y in (2.7,4.4):
    arrow(sl,3.7,y,3.7,y+0.7,AMB,4)
    txt(sl,3.9,y+0.15,2.4,0.4,"merge up",13,AMB,True)
card(sl,7.2,1.7,5.5,1.4,"Why upward works","Fix does not depend on newer code, so merges are clean.",accent=GRN)
card(sl,7.2,3.4,5.5,1.4,"Why downward fails","Cherry-picks rely on code absent from older versions.",accent=RED)
card(sl,7.2,5.1,5.5,1.4,"Exception: cherry-pick -x","Small fix, one other branch only.",accent=AMB)

# 11 Decision table
sl=slide("Where to Start the Fix","Use this table to pick the starting branch. In every case except a bug found only in main, start on the oldest affected release and cascade up. Country-script changes rarely conflict; shared stored procedure changes may need conflict resolution. For a small self-contained fix hitting only one other branch, a cherry-pick with -x is acceptable so the origin commit is recorded.","Always start on the oldest affected release")
table(sl,0.6,1.7,12.1,[4.7,3.7,3.7],[["Situation","Start on","Then propagate"],
["Bug only in shipped v7.10.21365.01","release/v7.10.21365.01","main, if not fixed there"],
["Bug in v7.09 and v7.10 (both live)","release/v7.09.21280.01","v7.10 release, then main"],
["Bug in AGLFF.sql only","Oldest affected release","Merge up; rarely conflicts"],
["Bug in a shared stored procedure","Oldest affected release","Merge up; may conflict"],
["Bug found only in main","main directly","No cascade needed"]],0.8,14)

# 12 Anti-patterns
sl=slide("Four Anti-Patterns to Avoid","Walk each card. Fixing on main and cherry-picking everywhere causes frequent conflicts. Merging main into a release branch brings all new development into a stabilized release. Fixing independently per branch guarantees drift and cannot be audited. Rebasing a published release branch rewrites history that people and customers depend on, and is forbidden.","Each one breaks traceability or stability")
ap=[("Fix on main, cherry-pick everywhere","Frequent conflicts; fix may need newer code."),("Merge main into a release branch","Pulls all new development into a stabilized release."),("Fix the same bug on each branch","Guaranteed drift; no shared history; unauditable."),("Rebase a published release/* branch","Rewrites history others depend on. Forbidden.")]
for i,(a,b) in enumerate(ap):
    x=0.6+(i%2)*6.15; y=1.6+(i//2)*2.6
    box(sl,x,y,5.95,2.3,LIGHT); pill(sl,x+0.2,y+0.25,0.6,0.6,"X",RED,20)
    txt(sl,x+1.0,y+0.2,4.8,0.9,a,19,NAVY,True,anchor=MSO_ANCHOR.MIDDLE); txt(sl,x+1.0,y+1.2,4.8,1.0,b,15,GREY)

# 13 One DACPAC N countries
sl=slide("One DACPAC, Many Countries","SSDT allows one DACPAC to be deployed to many countries with different behavior driven by a SQLCMD variable. The build runs once per version and produces PegasusDatabase.dacpac. The deploy runs once per country, in parallel: sqlpackage publishes the DACPAC with the country's publish profile and /Variables:Country. The /dbo schema is identical everywhere; PostDeploy.sql includes Common.sql plus the selected country script.","Build once per version, deploy once per country")
label(sl,0.6,2.2,3.0,1.5,NAVY,["BUILD (once)",".sqlproj: /dbo + PostDeploy"],15)
arrow(sl,3.6,2.95,4.4,2.95,GREY,3)
label(sl,4.4,2.2,2.7,1.5,AMB,["PegasusDatabase.dacpac","(one artifact)"],15)
for i,c in enumerate(["MAR","AGLFF","RAS"]):
    y=1.5+i*1.2
    arrow(sl,7.1,2.95,8.2,y+0.45,GREY,2)
    label(sl,8.2,y,4.5,0.9,TEAL,"sqlpackage publish  Country="+c,14)
code(sl,0.6,5.3,12.1,1.4,["sqlpackage publish PegasusDatabase.dacpac","    /Profile:PublishProfiles/AGLFF.publish.xml /Variables:Country=AGLFF","-> /dbo schema identical for all; PostDeploy.sql runs Common.sql + AGLFF.sql"],13)

# 14 PostDeploy flow
sl=slide("PostDeploy.sql Is the Orchestrator","SSDT allows exactly one post-deployment script per project, so PostDeploy.sql acts as the orchestrator. It fails fast if the Country variable is missing, runs Common.sql, then the country file selected by $(Country). Each country file includes its numbered sub-scripts via :r in order: tables, functions, stored procedures, data. Create PostDeploy.sql once in Visual Studio via Add > Script > Post-Deployment Script. These files are hand-written, not generated, unless the optional automation is used.","One entry point includes Common plus the selected country")
label(sl,0.6,2.2,3.0,1.2,NAVY,["PostDeploy.sql","guard: $(Country) set?"],15)
arrow(sl,3.6,2.5,4.5,2.1,GREY,2); arrow(sl,3.6,3.1,4.5,3.7,GREY,2)
label(sl,4.5,1.7,2.8,0.8,GRN,"Common.sql (all countries)",14)
label(sl,4.5,3.3,2.8,0.8,TEAL,"Countries/$(Country).sql",14)
arrow(sl,7.3,3.7,8.0,3.7,GREY,2)
for i,(a,b) in enumerate([("01_TABLES","Tables"),("02_FUNCT","Functions"),("03_SP","Stored procs"),("04_DATA","Seed data")]):
    x=8.0+(i%2)*2.4; y=2.9+(i//2)*1.0
    b_=box(sl,x,y,2.25,0.8,LIGHT); txt(sl,0,0,0,0,[a,b],12,NAVY,True,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE,shape=b_)
code(sl,0.6,4.9,12.1,1.7,[":r .\\Countries\\Common.sql",":r .\\Countries\\$(Country).sql      -- selected at deploy time",":r .\\AGLFF\\01_TABLES\\01_TAXE.sql   -- inside the country orchestrator"],14)

# 15 Idempotency
sl=slide("Post-Deploy Scripts Must Be Idempotent","Post-deploy scripts run at every deployment, including every hotfix, so they must be safe to run repeatedly and ordered correctly. Use MERGE without WHEN MATCHED to preserve production-tuned values, or with WHEN MATCHED to force a standard value like SchemaVersion. Use CREATE OR ALTER for programmable objects. Guard destructive updates with existence checks. Seed test data only when Env is DEV or UAT.","They run at every deploy, so re-runs must be harmless")
st=["Config / parameters","Reference tables","Base data","Procs & functions","Test data (DEV/UAT)"]
for i,s in enumerate(st):
    x=0.6+i*2.5; pill(sl,x,1.6,2.2,0.9,f"{i+1}. {s}",AMB if i==4 else TEAL,14)
    if i<4: arrow(sl,x+2.2,2.05,x+2.5,2.05,GREY,2)
txt(sl,0.6,2.8,5,0.4,"Checklist",18,NAVY,True)
for i,t in enumerate(["CREATE OR ALTER for every programmable object","MERGE or IF NOT EXISTS for data inserts","Guard destructive updates with existence checks","No hardcoded environment values; use SQLCMD","Write as if run ten times in a row"]):
    txt(sl,0.6,3.3+i*0.65,5.8,0.6,"✓ "+t,15,GREY)
code(sl,6.6,2.8,6.1,3.9,["-- Preserve production edits","MERGE dbo.Config AS target","USING (VALUES ('VatRate','20.0'))","  AS source (Cle, Valeur)","  ON target.Cle = source.Cle","WHEN NOT MATCHED THEN","  INSERT (Cle, Valeur)","  VALUES (source.Cle, source.Valeur);","","CREATE OR ALTER PROCEDURE dbo.TAXSelectAll","..."],13)

# 16 Contract
sl=slide("Developer / Pipeline Contract","The contract is intentionally small. Developers deliver a buildable sqlproj at each tag, a publish profile per country, the list of SQLCMD variables, and this document. The pipeline team delivers a build pipeline producing the DACPAC on every push to main and every release tag, a deploy pipeline running sqlpackage per country, secure secret storage and approval gates before PROD. SchemaVersion is set automatically by the build and written to dbo.Config for auditing.","Developers deliver one DACPAC; pipeline deploys it")
card(sl,0.6,1.6,5.95,2.6,"Developers deliver",None,accent=TEAL)
txt(sl,0.8,2.15,5.6,2.0,["• Buildable .sqlproj at each tagged commit","• One publish profile per country","• Documented SQLCMD variables","• This document, kept current"],14,GREY)
card(sl,6.75,1.6,5.95,2.6,"Pipeline team delivers",None,accent=AMB)
txt(sl,6.95,2.15,5.6,2.0,["• Build producing the DACPAC (main, release/*)","• Deploy: sqlpackage per country","• Secrets in Key Vault / Variable Groups","• Approval gates before PROD"],14,GREY)
table(sl,0.6,4.5,12.1,[2.0,1.4,3.4,5.3],[["Variable","Required","Allowed values","Purpose"],["Country","Yes","MAR, AGLFF, RAS, ...","Selects country post-deploy script"],["Env","Yes","DEV, UAT, PROD","Guards DEV/UAT-only seed data"],["SchemaVersion","Auto","v7.10.21365.01","Set by build; audited in dbo.Config"]],0.5,13)

# 17 Pipeline YAML
sl=slide("Pipelines: Build Once, Deploy N x M","These YAML excerpts are indicative. The build pipeline triggers on main, release/* and v* tags, builds the sqlproj with VSBuild and publishes the DACPAC as an artifact. The deploy pipeline is parameterized by Country and Env and uses SqlAzureDacpacDeployment with the matching publish profile and SQLCMD variables. Do not commit the DACPAC; it is a build artifact.","Indicative Azure DevOps YAML (abridged)")
code(sl,0.6,1.6,5.95,5.0,["# azure-pipelines-build.yml","trigger:","  branches:","    include: [ main, 'release/*' ]","  tags: { include: [ 'v*' ] }","pool: { vmImage: 'windows-latest' }","steps:","  - task: VSBuild@1","    inputs:","      solution: '...PegasusDatabase.sqlproj'","      configuration: 'Release'","  - task: PublishBuildArtifacts@1","    inputs:","      ArtifactName: 'database'"],12)
code(sl,6.75,1.6,5.95,5.0,["# azure-pipelines-deploy.yml (excerpt)","parameters:","  - name: Country","    values: [ MAR, AGLFF, RAS ]","  - name: Env","    values: [ DEV, UAT, PROD ]","steps:","  - task: SqlAzureDacpacDeployment@1","    inputs:","      DacpacFile: '.../PegasusDatabase.dacpac'","      PublishProfile: '<Country>.publish.xml'","      AdditionalArguments:","        '/Variables:Country=<Country>","         /Variables:Env=<Env>'"],12)

# 18 Kickoff
sl=slide("Align in a 30-Minute Kickoff","Use these four topics for the kickoff meeting between developers and the pipeline team. Outcomes shown are typical, not mandated.","Four decisions to agree on")
table(sl,0.6,1.7,12.1,[4.6,2.2,5.3],[["Topic","Who decides","Typical outcome"],
["Build agent (VS Build Tools + SSDT, or dotnet)","Pipeline team","windows-latest with SSDT"],
["Secret storage","Pipeline team","Azure Key Vault via Variable Groups"],
["Deploy strategy: big bang vs waves","Product + Ops","Waves by country; 24h PROD observation"],
["Rollback policy","Pipeline + DBAs","DACPAC diff archived; redeploy previous DACPAC"]],0.85,14)

# 19 Do / Don't
sl=slide("Do / Do Not","Quick reference of the key rules. Developers should keep this slide handy. Highlight that country choice is driven by the SQLCMD Country variable, and never by branches or hardcoded logic in shared stored procedures.","Rules to remember")
dos=["Short-lived feature branches (under 2 weeks)","Merge to main only next-release work","Cut releases from main","Fix multi-version bugs on the OLDEST release","Merge up: v7.09 > v7.10 > main","Idempotent post-deploy scripts","Country logic under Countries/<ISO>/"]
donts=["Push directly to main without a PR","Merge v7.11 features while cutting v7.10","Cut a release from an unrelated branch","Fix on main and cherry-pick everywhere","Merge main down into a release","Scripts that assume first-run state","Branch by country or put it in /dbo"]
label(sl,0.6,1.5,5.95,0.55,GRN,"DO",16); label(sl,6.75,1.5,5.95,0.55,RED,"DO NOT",16)
for i,(a,b) in enumerate(zip(dos,donts)):
    y=2.2+i*0.66
    r=box(sl,0.6,y,5.95,0.56,LIGHT); txt(sl,0,0,0,0,"✓ "+a,13,NAVY,False,PP_ALIGN.LEFT,MSO_ANCHOR.MIDDLE,shape=r)
    r=box(sl,6.75,y,5.95,0.56,LIGHT); txt(sl,0,0,0,0,"✗ "+b,13,NAVY,False,PP_ALIGN.LEFT,MSO_ANCHOR.MIDDLE,shape=r)

# 20 Drift
sl=slide("Handling Production Drift","Some stored procedures were modified directly in production. Reconcile systematically: extract from each country, compare with the repository, and if the change should be kept, move it into the country's script folder. From then on any out-of-repo change shows in the next Schema Compare. If Schema Compare shows only comment or encoding differences, enable Ignore comments and whitespace, normalize files to UTF-8 with BOM and add a .gitattributes rule. If a country needs a structurally different schema, it is a separate product: use a separate repository and DACPAC, not a country branch.","Extract, compare, preserve, then detect with Schema Compare")
fl=["Extract SPs from each country","Compare with repository","Keep? Move to Countries/<ISO>/","Future drift shows in Schema Compare"]
for i,t in enumerate(fl):
    x=0.6+i*3.1; box(sl,x,1.7,2.8,1.6,LIGHT); pill(sl,x+0.1,1.8,0.45,0.45,str(i+1),TEAL,14); txt(sl,x+0.1,2.35,2.6,0.9,t,15,NAVY,True)
    if i<3: arrow(sl,x+2.8,2.5,x+3.1,2.5,GREY,2)
card(sl,0.6,3.8,5.95,2.6,"Schema Compare noise","Enable Ignore comments and whitespace. Normalize .sql files to UTF-8 with BOM. Add a .gitattributes rule.",accent=AMB,bsize=15)
card(sl,6.75,3.8,5.95,2.6,"Structurally different schema?","It is a separate product: use a separate repository and DACPAC. Never create country branches.",accent=RED,bsize=15)

# 21 Summary
sl=slide("Summary","Close by recalling the five key messages. Next steps: hold the 30-minute kickoff with the pipeline team, reconcile drift per country, and move existing country scripts under PostDeploy/Countries.","Five things to remember")
sm=[("Branches = time","Versions on branches; countries in configuration"),("Merge up","Fix the oldest version, cascade to main"),("One DACPAC","Built once, deployed per country via $(Country)"),("Idempotent","Post-deploy scripts safe to re-run"),("Reproducible","Every production version traceable in Git")]
for i,(a,b) in enumerate(sm):
    y=1.6+i*1.0; box(sl,0.6,y,12.1,0.88,LIGHT); pill(sl,0.75,y+0.14,0.6,0.6,str(i+1),TEAL,16)
    txt(sl,1.6,y,3.4,0.88,a,19,NAVY,True,anchor=MSO_ANCHOR.MIDDLE); txt(sl,5.0,y,7.6,0.88,b,16,GREY,anchor=MSO_ANCHOR.MIDDLE)

# 22 Q&A
sl=prs.slides.add_slide(blank); n[0]+=1
box(sl,0,0,13.333,7.5,NAVY,shape=S.RECTANGLE); box(sl,0.8,3.55,1.6,0.07,AMB,shape=S.RECTANGLE)
txt(sl,0.8,2.3,11,1.2,"Questions?",60,WHITE,True); txt(sl,0.8,3.85,11,0.6,"PegasusDatabase  |  Versioning, Branching & Deployment",20,PALE)
sl.notes_slide.notes_text_frame.text="Open the floor. Useful pointers: the FAQ in section 13 of the guide covers why not branch per country, what 'cut' means, where to put country-only scripts, and whether to commit the DACPAC (no)."
prs.save(r"C:\TuanHuy\Study\MakeDocument\tes.pptx")
print("slides",len(prs.slides))
