"""Public tender listing tracker; no login or CAPTCHA bypass."""
import os, re, json, hashlib, smtplib, ssl
from datetime import datetime, date
from zoneinfo import ZoneInfo
from pathlib import Path
from urllib.parse import urljoin, urlparse
from email.message import EmailMessage
import httpx
from bs4 import BeautifulSoup
from dateutil.parser import parse
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright

OUT = Path('output'); OUT.mkdir(exist_ok=True)
TODAY = datetime.now(ZoneInfo('Asia/Kolkata')).date()
PORTALS = [
 ('Nashik Municipal Corp','https://nmc.gov.in/home/quotation',False),
 ('Pune Municipal Corp','https://www.pmc.gov.in/',False),
 ('Mumbai Municipal (BMC)','https://portal.mcgm.gov.in/irj/portal/anonymous/qletenders_new',False),
 ('Chennai Corporation','https://chennaicorporation.gov.in/',False),
 ('NHAI','https://nhai.gov.in/#/tenderDetails',True),
 ('Indian Railways IREPS','https://www.ireps.gov.in/',True),
 ('DMRC','https://www.delhimetrorail.com/tenders',True),
 ('CMRL','https://chennaimetrorail.org/tender/',True),
 ('BMRCL','https://english.bmrc.co.in/Tenders',True),
 ('MMRC','https://www.mmrcl.com/en/tenders',True),
 ('Chennai Port','https://www.chennaiport.gov.in/tenders',True),
 ('JNPT','https://www.jnport.gov.in/tenders',True),
 ('CPPP','https://eprocure.gov.in/eprocure/app',False),
 ('Maharashtra eProcurement','https://mahatenders.gov.in/nicgep/app',False),
 ('Tamil Nadu eProcurement','https://tntenders.gov.in/nicgep/app',False),
]
TRANSPORT = r'transport(?:ation)?|highways?|expressways?|roads?|railways?|rail|metro|mrt|brt|bus(?:es)?|ports?|airports?|aviation|maritime|waterways?|logistics|multimodal|freight|corridors?|bridges?|mobility|transit|traffic|gati shakti|bharatmala|sagarmala|infrastructure|flyovers?|underpasses?|subways?|pedestrian|parking'
CONSULT = r'consult(?:ant[s]?|ancy|ing)|advis(?:or[s]?|er[s]?|ory)|feasibility|dpr|detailed project report|capacity building|capacity strengthening|institutional|technical assistance|ppp|public.private|bot|dbfot|hybrid annuity|concession|business model|business case|business plan|business strategy|revenue model|policy|regulatory|demand study|financial model|stud(?:y|ies)|assessment|preparation|survey|design|supervision|audit|project management|independent engineer|authority engineer|transaction advisory'
DATE = re.compile(r'\b(?:\d{1,2}[-/. ](?:[A-Za-z]{3,9}|\d{1,2})[-/. ]\d{4}|\d{4}-\d{2}-\d{2})\b')
CLOSE = r'closing|submission|last date|due date|bid end|end date'
TITLE = r'tender (?:title|name|description|subject)|work (?:name|description)|name of work|description|particulars|subject|^title$|^work$'
REF = r'tender (?:id|no|number|reference)|reference (?:no|number)|bid (?:id|no)|nit no|^reference$'
FIELDS = ['Key','Portal','Organisation','Tender ID','Tender Title','Bid Submission Date','Bid Opening Date','Pre-bid Meeting Date','Portal Link','Listing URL','Matched Keywords','Decision','First Seen','Last Seen','New Today','Raw Text']

def clean(s): return ' '.join(s.split())
def dt(s):
    m=DATE.search(s or '')
    if not m: return ''
    try: return parse(m.group(),dayfirst=not bool(re.match(r'\d{4}-',m.group()))).date().isoformat()
    except ValueError: return ''
def matches(pattern,s): return sorted(set(m.group().lower() for m in re.finditer(r'\b(?:'+pattern+r')\b',s,re.I)))
def link(el,base):
    if el is None: return ''
    for a in el.select('a[href]') if el.name!='a' else [el]:
        h=a.get('href','').strip()
        if h and not h.startswith(('#','javascript:','mailto:')):
            u=urljoin(base,h)
            if urlparse(u).scheme in ('https','http'): return u
    return ''
def classify(title,deadline,sector):
    t=matches(TRANSPORT,title); c=matches(CONSULT,title)
    if not c or not (t or sector): decision='Not relevant'
    elif deadline and deadline<TODAY.isoformat(): decision='Expired'
    elif not deadline: decision='Review deadline'
    else: decision='Active'
    return decision, ', '.join(t+c+(['Transport agency'] if sector and not t else []))
def extract(html,portal,base,sector):
    soup=BeautifulSoup(html,'html.parser'); rows={}
    def add(title,ref='',deadline='',opening='',prebid='',href='',raw='',org=''):
        title=clean(title)
        if len(title)<15 or re.fullmatch(r'(?:download|view|click here|tender notice|notice inviting tender)[\s\d.]*',title,re.I): return
        if not ref:
            m=re.search(r'\b20\d{2}_[A-Za-z0-9]+_\d+_\d+\b',raw or title); ref=m.group() if m else ''
        key=hashlib.sha256((portal+'|'+(ref or title.lower())).encode()).hexdigest()[:24]
        decision,kw=classify(title,deadline,sector)
        row=dict(zip(FIELDS,[key,portal,org or portal,ref,title,deadline,opening,prebid,href,base,kw,decision,str(TODAY),str(TODAY),'Yes',raw]))
        old=rows.get(key)
        if not old or (not old['Bid Submission Date'] and deadline): rows[key]=row
    for table in soup.select('table'):
        headers=[]
        for tr in table.select('tr'):
            cells=tr.find_all(['td','th'],recursive=False); vals=[clean(c.get_text(' ',strip=True)) for c in cells]
            if len(vals)<2: continue
            if any(re.search(TITLE,v,re.I) for v in vals) and (tr.find('th') or any(re.search(CLOSE+'|'+REF,v,re.I) for v in vals)) and all(len(v)<100 for v in vals): headers=vals; continue
            if not headers: continue
            def idx(pattern): return next((i for i,h in enumerate(headers) if re.search(pattern,h,re.I) and i<len(vals)),None)
            def field(pattern):
                i=idx(pattern); return vals[i] if i is not None else ''
            i=idx(TITLE)
            if i is None: continue
            add(vals[i],field(REF),dt(field(CLOSE)),dt(field(r'bid opening|opening date')),dt(field(r'pre.bid')),link(cells[i],base) or link(tr,base),' | '.join(vals),field(r'organisation|organization|department'))
    # Text-heavy public notices, including linked PDF titles. No deadline inference from unlabeled dates.
    for a in soup.select('a[href]'):
        if a.find_parent('table') or a.find_parent(['nav','footer','header']): continue
        title=clean(a.get_text(' ',strip=True)); href=link(a,base)
        if len(title)<25 or not href: continue
        if not (re.search(r'\b(tender|rfp|eoi|rfq|nit|quotation|bid|consultancy|consultant)\b',title,re.I) or (href.lower().split('?')[0].endswith('.pdf') and matches(CONSULT,title))): continue
        add(title,href=href,raw=title)
    return list(rows.values())

def fetch(client,browser,portal,url,sector):
    notes=[]; candidates=[]; final=url; status='No candidates — review parser or URL'
    for mode in ('HTTP','Browser'):
        try:
            if mode=='HTTP':
                r=client.get(url); r.raise_for_status(); html=r.text; final=str(r.url)
            else:
                page=browser.new_page()
                try:
                    response=page.goto(url,wait_until='domcontentloaded',timeout=35000)
                    if response and response.status>=400: raise RuntimeError(f'HTTP {response.status}')
                    page.wait_for_timeout(2500); html=page.content(); final=page.url
                finally: page.close()
            soup=BeautifulSoup(html,'html.parser')
            text=clean(soup.get_text(' ',strip=True)).lower()
            if any(x in text for x in ['access denied','verify you are human','checking your browser','service temporarily unavailable']):
                status='Restricted or unavailable'; notes.append(mode+': access restriction'); break
            candidates=extract(html,portal,final,sector)
            # Keep sanitized diagnostic metadata, not raw HTML/session tokens.
            notes.append(f'{mode}: {len(candidates)} candidates; {len(soup.select("table"))} tables')
            if candidates: status='Extracted — coverage not verified'; break
            if 'captcha' in text: status='CAPTCHA present — manual review'; break
            if mode=='HTTP' and not urlparse(final).fragment:
                # Discover one explicit public tender listing from a homepage.
                for a in soup.select('a[href]'):
                    label=clean(a.get_text(' ',strip=True)).lower(); u=link(a,final)
                    if label in ('tenders','latest tenders','current tenders','active tenders','tender notices','e-tenders') and u and u!=final and urlparse(u).netloc==urlparse(final).netloc:
                        url=u; notes.append('Discovered listing: '+u); break
        except Exception as e:
            notes.append(mode+': '+str(e)[:250]); status='Fetch or parser error'
    return candidates, {'Portal':portal,'Status':status,'Candidates':len(candidates),'Active':sum(r['Decision']=='Active' for r in candidates),'Review deadline':sum(r['Decision']=='Review deadline' for r in candidates),'Listing URL':final,'Details':'; '.join(notes)}

def report(sheets):
    wb=Workbook(); wb.remove(wb.active)
    for name,fields,rows in sheets:
        ws=wb.create_sheet(name); ws.append(fields)
        for row in rows:
            ws.append([row.get(f,'') for f in fields])
            for cell in ws[ws.max_row]:
                if isinstance(cell.value,str): cell.data_type='s' # prevent formula injection
        for c in ws[1]: c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='17365D')
        ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
        for i,f in enumerate(fields,1): ws.column_dimensions[get_column_letter(i)].width=65 if f in ('Tender Title','Raw Text','Details') else 34 if 'URL' in f or 'Link' in f else 22
        for row in ws.iter_rows(min_row=2):
            for c in row: c.alignment=Alignment(vertical='top',wrap_text=True)
    wb.save(OUT/'tender_report.xlsx')

def main():
    history_file=OUT/'history.json'; history=json.loads(history_file.read_text()) if history_file.exists() else {}
    all_rows=[]; statuses=[]
    with httpx.Client(follow_redirects=True,timeout=25,headers={'User-Agent':'TenderTracker/1.0 (public listings)'}) as client, sync_playwright() as p:
        browser=p.chromium.launch(headless=True)
        for portal,url,sector in PORTALS:
            rows,status=fetch(client,browser,portal,url,sector); statuses.append(status); print(status,flush=True)
            for row in rows:
                old=history.get(row['Key']); row['First Seen']=old['First Seen'] if old else str(TODAY); row['New Today']='Yes' if row['First Seen']==str(TODAY) else 'No'; history[row['Key']]=row
            all_rows.extend(rows)
        browser.close()
    history_file.write_text(json.dumps(history,ensure_ascii=False,indent=2),encoding='utf-8')
    fields=[f for f in FIELDS if f!='Key']; active=[r for r in all_rows if r['Decision']=='Active']; review=[r for r in all_rows if r['Decision']=='Review deadline']
    report([('Active Tenders',fields,active),('All Tenders',fields,all_rows),('Portal Status',list(statuses[0]),statuses),('Review Deadline',fields,review),('New Tenders',fields,[r for r in active+review if r['New Today']=='Yes']),('History',fields,list(history.values()))])
    print(f'Active: {len(active)}; needs deadline verification: {len(review)}; all: {len(all_rows)}')

def send_email():
    sender=os.environ.get('SMTP_USER'); password=os.environ.get('SMTP_PASSWORD'); recipient=os.environ.get('REPORT_TO')
    if not all((sender,password,recipient)): print('Email not configured; skipped'); return
    msg=EmailMessage(); msg['From']=sender; msg['To']=recipient; msg['Subject']=f'Transport tender report — {TODAY}'; msg.set_content('Daily tender report attached. Check Portal Status and Review Deadline for coverage limitations.')
    msg.add_attachment((OUT/'tender_report.xlsx').read_bytes(),maintype='application',subtype='vnd.openxmlformats-officedocument.spreadsheetml.sheet',filename=f'tender_report_{TODAY}.xlsx')
    with smtplib.SMTP_SSL('smtp.gmail.com',465,context=ssl.create_default_context(),timeout=30) as smtp: smtp.login(sender,password); smtp.send_message(msg)

if __name__=='__main__':
    import sys
    if '--email-only' in sys.argv: send_email()
    else: main()
