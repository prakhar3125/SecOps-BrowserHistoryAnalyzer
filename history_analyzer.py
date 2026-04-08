#!/usr/bin/env python3
"""
SecOps Browser History Analyzer — Single-file Python Edition v2
================================================================
No Node.js / npm required — only Python 3.8+ and Flask + openpyxl.

Install:  pip install flask openpyxl
Run:      python history_analyzer.py
Open:     http://localhost:8847
"""
# ─────────────────────────────────────────────
# Author  : Prakhar Sinha
# GitHub  : https://github.com/prakhar3125
# License : MIT
# ─────────────────────────────────────────────
import sqlite3, json, hashlib, datetime, os, sys, io, tempfile, webbrowser, gc, time
from threading import Timer, Thread

try:
    from flask import Flask, request, jsonify, Response, send_file
except ImportError:
    print("\n  Flask not found.  Run:  pip install flask\n"); sys.exit(1)

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("\n  openpyxl not found.  Run:  pip install openpyxl\n"); sys.exit(1)

CHROMIUM_EPOCH_OFFSET = 11644473600

TRANSITION_TYPES = {
    0:"LINK",1:"TYPED",2:"AUTO_BOOKMARK",3:"AUTO_SUBFRAME",4:"MANUAL_SUBFRAME",
    5:"GENERATED",6:"AUTO_TOPLEVEL",7:"FORM_SUBMIT",8:"RELOAD",9:"KEYWORD",10:"KEYWORD_GENERATED",
}
TRANSITION_QUALIFIERS = {
    0x01000000:"BLOCKED",0x02000000:"FORWARD_BACK",0x04000000:"FROM_ADDRESS_BAR",
    0x08000000:"HOME_PAGE",0x10000000:"FROM_API",0x20000000:"CHAIN_START",
    0x40000000:"CHAIN_END",0x80000000:"CLIENT_REDIRECT",
}
DOWNLOAD_STATES = {0:"IN_PROGRESS",1:"COMPLETE",2:"CANCELLED",3:"INTERRUPTED",4:"DANGEROUS"}
DANGER_TYPES = {
    0:"NOT_DANGEROUS",1:"DANGEROUS_FILE",2:"DANGEROUS_URL",3:"DANGEROUS_CONTENT",
    4:"MAYBE_DANGEROUS_CONTENT",5:"UNCOMMON_CONTENT",6:"USER_VALIDATED",7:"DANGEROUS_HOST",
    8:"POTENTIALLY_UNWANTED",9:"ALLOWLISTED_BY_POLICY",10:"ASYNC_SCANNING",
    11:"BLOCKED_PASSWORD_PROTECTED",12:"BLOCKED_TOO_LARGE",13:"SENSITIVE_CONTENT_WARNING",
    14:"SENSITIVE_CONTENT_BLOCK",15:"DEEP_SCANNED_SAFE",16:"DEEP_SCANNED_OPENED_DANGEROUS",17:"PROMPT_FOR_SCANNING",
}
VISIT_SOURCES = {0:"SYNCED",1:"BROWSED",2:"EXTENSION",3:"FIREFOX_IMPORTED",4:"IE_IMPORTED",5:"SAFARI_IMPORTED"}

def convert_timestamp(us):
    if not us: return {"utc":None,"ist":None,"unix_ms":None}
    try:
        unix_sec = us/1_000_000 - CHROMIUM_EPOCH_OFFSET
        unix_ms = int(unix_sec*1000)
        dt = datetime.datetime.utcfromtimestamp(unix_sec)
        utc_str = dt.strftime("%Y-%m-%dT%H:%M:%SZ")
        ist_dt = dt + datetime.timedelta(hours=5,minutes=30)
        ist_str = ist_dt.strftime("%Y-%m-%d %H:%M:%S IST")
        return {"utc":utc_str,"ist":ist_str,"unix_ms":unix_ms}
    except: return {"utc":None,"ist":None,"unix_ms":None}

def decode_transition(raw):
    core = (raw or 0) & 0xFF
    q = [name for mask,name in TRANSITION_QUALIFIERS.items() if (raw or 0) & mask]
    return {"raw":raw or 0,"core_type":TRANSITION_TYPES.get(core,f"UNKNOWN({core})"),"qualifiers":q}

def hex_from_blob(val):
    if not val: return ""
    if isinstance(val,(bytes,bytearray)): return val.hex()
    return str(val)

def sha256_file(data): return hashlib.sha256(data).hexdigest()

def now_ist_string():
    dt = datetime.datetime.utcnow() + datetime.timedelta(hours=5,minutes=30)
    return dt.strftime("%Y-%m-%d %H:%M:%S IST")

def query_all(cur,sql,params=None):
    try:
        cur.execute(sql,params) if params else cur.execute(sql)
        cols = [d[0] for d in cur.description] if cur.description else []
        return [dict(zip(cols,row)) for row in cur.fetchall()]
    except: return []

def table_exists(cur,name):
    try:
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?",(name,))
        return cur.fetchone() is not None
    except: return False

def fetch_urls(cur,cutoff):
    where = f"WHERE last_visit_time > {cutoff}" if cutoff else ""
    urls = {}
    for r in query_all(cur,f"SELECT id,url,title,visit_count,typed_count,last_visit_time,hidden FROM urls {where}"):
        urls[r["id"]] = {"url":r.get("url",""),"title":r.get("title",""),"visit_count":r.get("visit_count",0),
            "typed_count":r.get("typed_count",0),"last_visit_time":convert_timestamp(r.get("last_visit_time")),"hidden":bool(r.get("hidden"))}
    return urls

def fetch_visits(cur,cutoff):
    where = f"WHERE visit_time > {cutoff}" if cutoff else ""
    cur.execute("PRAGMA table_info(visits)")
    available = {row[1] for row in cur.fetchall()}
    base = ["id","url","visit_time","from_visit","transition","segment_id","visit_duration"]
    opt = ["external_referrer_url","incremented_omnibox_typed_score","opener_visit","originator_cache_guid",
           "originator_visit_id","originator_from_visit","originator_opener_visit","is_known_to_sync",
           "consider_for_ntp_most_visited","visited_link_id","app_id"]
    cols = base + [c for c in opt if c in available]
    visits = []
    for r in query_all(cur,f"SELECT {','.join(cols)} FROM visits {where} ORDER BY visit_time DESC"):
        dur = r.get("visit_duration",0) or 0
        visits.append({"visit_id":r["id"],"url_id":r["url"],"visit_time":convert_timestamp(r.get("visit_time")),
            "from_visit":r.get("from_visit",0) or 0,"external_referrer_url":r.get("external_referrer_url","") or "",
            "transition":decode_transition(r.get("transition")),"segment_id":r.get("segment_id",0) or 0,
            "visit_duration_us":dur,"visit_duration_sec":round(dur/1e6,2) if dur else 0,
            "incremented_omnibox_typed":bool(r.get("incremented_omnibox_typed_score")),
            "opener_visit":r.get("opener_visit",0) or 0,"originator_cache_guid":r.get("originator_cache_guid","") or "",
            "originator_visit_id":r.get("originator_visit_id",0) or 0,
            "originator_from_visit":r.get("originator_from_visit",0) or 0,
            "originator_opener_visit":r.get("originator_opener_visit",0) or 0,
            "is_known_to_sync":bool(r.get("is_known_to_sync")),"consider_for_ntp_most_visited":bool(r.get("consider_for_ntp_most_visited")),
            "visited_link_id":r.get("visited_link_id",0) or 0,"app_id":r.get("app_id","") or ""})
    return visits

def fetch_visit_sources(cur):
    if not table_exists(cur,"visit_source"): return {}
    return {r["id"]:VISIT_SOURCES.get(r["source"],f"UNKNOWN({r['source']})") for r in query_all(cur,"SELECT id,source FROM visit_source")}

def fetch_context_annotations(cur):
    if not table_exists(cur,"context_annotations"): return {}
    m = {}
    for r in query_all(cur,"SELECT visit_id,context_annotation_flags,duration_since_last_visit,page_end_reason,total_foreground_duration,browser_type,window_id,tab_id,task_id,root_task_id,parent_task_id,response_code FROM context_annotations"):
        fg = r.get("total_foreground_duration",0) or 0
        m[r["visit_id"]] = {"context_annotation_flags":r.get("context_annotation_flags",0) or 0,
            "duration_since_last_visit":r.get("duration_since_last_visit",0) or 0,
            "page_end_reason":r.get("page_end_reason",0) or 0,"total_foreground_duration_us":fg,
            "total_foreground_duration_sec":round(fg/1e6,2) if fg else 0,
            "browser_type":r.get("browser_type",0) or 0,"window_id":r.get("window_id",0) or 0,
            "tab_id":r.get("tab_id",0) or 0,"task_id":r.get("task_id",0) or 0,
            "root_task_id":r.get("root_task_id",0) or 0,"parent_task_id":r.get("parent_task_id",0) or 0,
            "http_response_code":r.get("response_code",0) or 0}
    return m

def fetch_content_annotations(cur):
    if not table_exists(cur,"content_annotations"): return {}
    m = {}
    for r in query_all(cur,"SELECT visit_id,visibility_score,floc_protected_score,categories,page_topics_model_version,annotation_flags,entities,related_searches,search_normalized_url,search_terms,alternative_title,page_language,password_state,has_url_keyed_image FROM content_annotations"):
        m[r["visit_id"]] = {"visibility_score":r.get("visibility_score",0) or 0,
            "floc_protected_score":r.get("floc_protected_score",0) or 0,"categories":r.get("categories","") or "",
            "page_topics_model_version":r.get("page_topics_model_version",0) or 0,
            "annotation_flags":r.get("annotation_flags",0) or 0,"entities":r.get("entities","") or "",
            "related_searches":r.get("related_searches","") or "","search_normalized_url":r.get("search_normalized_url","") or "",
            "search_terms":r.get("search_terms","") or "","alternative_title":r.get("alternative_title","") or "",
            "page_language":r.get("page_language","") or "","password_state":r.get("password_state",0) or 0,
            "has_url_keyed_image":bool(r.get("has_url_keyed_image"))}
    return m

def fetch_downloads(cur,cutoff):
    if not table_exists(cur,"downloads"): return []
    where = f"WHERE start_time > {cutoff}" if cutoff else ""
    has_chains = table_exists(cur,"downloads_url_chains")
    dls = []
    for r in query_all(cur,f"SELECT id,guid,current_path,target_path,start_time,end_time,last_access_time,received_bytes,total_bytes,state,danger_type,interrupt_reason,hash,opened,transient,referrer,site_url,tab_url,tab_referrer_url,http_method,by_ext_id,by_ext_name,by_web_app_id,etag,last_modified,mime_type,original_mime_type FROM downloads {where} ORDER BY start_time DESC"):
        chains = query_all(cur,"SELECT chain_index,url FROM downloads_url_chains WHERE id=? ORDER BY chain_index",(r["id"],)) if has_chains else []
        dls.append({"download_id":r["id"],"guid":r.get("guid","") or "","current_path":r.get("current_path","") or "",
            "target_path":r.get("target_path","") or "","start_time":convert_timestamp(r.get("start_time")),
            "end_time":convert_timestamp(r.get("end_time")),"last_access_time":convert_timestamp(r.get("last_access_time")),
            "received_bytes":r.get("received_bytes",0) or 0,"total_bytes":r.get("total_bytes",0) or 0,
            "state":DOWNLOAD_STATES.get(r.get("state",0),f"UNKNOWN({r.get('state')})"),"danger_type":DANGER_TYPES.get(r.get("danger_type",0),f"UNKNOWN({r.get('danger_type')})"),
            "interrupt_reason":r.get("interrupt_reason",0) or 0,"file_hash_hex":hex_from_blob(r.get("hash")),
            "opened":bool(r.get("opened")),"transient":bool(r.get("transient")),"referrer":r.get("referrer","") or "",
            "site_url":r.get("site_url","") or "","tab_url":r.get("tab_url","") or "",
            "tab_referrer_url":r.get("tab_referrer_url","") or "","http_method":r.get("http_method","") or "",
            "by_extension_id":r.get("by_ext_id","") or "","by_extension_name":r.get("by_ext_name","") or "",
            "by_web_app_id":r.get("by_web_app_id","") or "","etag":r.get("etag","") or "",
            "last_modified":r.get("last_modified","") or "","mime_type":r.get("mime_type","") or "",
            "original_mime_type":r.get("original_mime_type","") or "",
            "url_chain":[{"index":c["chain_index"],"url":c["url"]} for c in chains]})
    return dls

def fetch_keyword_searches(cur,cutoff):
    if not table_exists(cur,"keyword_search_terms"): return []
    ts_and = f"AND u.last_visit_time > {cutoff}" if cutoff else ""
    return [{"keyword_id":r["keyword_id"],"url_id":r["url_id"],"search_term":r.get("term","") or "",
        "normalized_term":r.get("normalized_term","") or "","search_url":r.get("url","") or "",
        "page_title":r.get("title","") or "","last_visit_time":convert_timestamp(r.get("last_visit_time"))}
        for r in query_all(cur,f"SELECT kst.keyword_id,kst.url_id,kst.term,kst.normalized_term,u.url,u.title,u.last_visit_time FROM keyword_search_terms kst JOIN urls u ON kst.url_id=u.id WHERE 1=1 {ts_and} ORDER BY u.last_visit_time DESC")]

def fetch_meta(cur):
    if not table_exists(cur,"meta"): return {}
    return {r["key"]:str(r["value"]) if r["value"] is not None else "" for r in query_all(cur,"SELECT key,value FROM meta")}

def build_visit_tree(visits,urls,visit_sources,ctx_map,cnt_map):
    enriched = {}
    for v in visits:
        vid = v["visit_id"]; ud = urls.get(v["url_id"],{})
        enriched[vid] = {**v,"url":ud.get("url",""),"title":ud.get("title",""),"url_visit_count":ud.get("visit_count",0),
            "url_typed_count":ud.get("typed_count",0),"url_hidden":ud.get("hidden",False),
            "visit_source":visit_sources.get(vid,"BROWSED"),"context":ctx_map.get(vid,{}),
            "content":cnt_map.get(vid,{}),"children":[],"depth":0}
    children_map = {}; roots = []
    for vid,data in enriched.items():
        parent = data["from_visit"]
        if not (parent and parent in enriched and parent != vid): parent = data["opener_visit"]
        if parent and parent in enriched and parent != vid:
            children_map.setdefault(parent,[]).append(vid)
        else: roots.append(vid)
    key_fn = lambda vid: enriched.get(vid,{}).get("visit_time",{}).get("unix_ms",0) or 0
    roots.sort(key=key_fn,reverse=True)
    for kids in children_map.values(): kids.sort(key=key_fn,reverse=True)
    queue = [(r,0) for r in roots]; qi = 0
    while qi < len(queue):
        nid,d = queue[qi]; qi += 1
        if nid in enriched:
            enriched[nid]["depth"] = d
            for ch in children_map.get(nid,[]): queue.append((ch,d+1))
    for nid,kids in children_map.items():
        if nid in enriched: enriched[nid]["children"] = kids
    return enriched,children_map,roots

def parse_history(file_bytes,hours=None):
    source_hash = sha256_file(file_bytes)
    tmp = tempfile.NamedTemporaryFile(delete=False,suffix=".db")
    tmp.write(file_bytes); tmp.close()
    conn = None
    try:
        conn = sqlite3.connect(f"file:{tmp.name}?mode=ro",uri=True)
        conn.row_factory = sqlite3.Row; cur = conn.cursor()
        if not table_exists(cur,"urls") or not table_exists(cur,"visits"):
            raise ValueError("Not a valid Chromium History SQLite file.")
        cutoff = None
        if hours:
            now_us = (datetime.datetime.utcnow().timestamp()+CHROMIUM_EPOCH_OFFSET)*1_000_000
            cutoff = int(now_us - hours*3_600_000_000)
        urls = fetch_urls(cur,cutoff); visits = fetch_visits(cur,cutoff)
        vsrc = fetch_visit_sources(cur); ctx = fetch_context_annotations(cur)
        cnt = fetch_content_annotations(cur); downloads = fetch_downloads(cur,cutoff)
        searches = fetch_keyword_searches(cur,cutoff); meta = fetch_meta(cur)
    finally:
        if conn:
            try: conn.close()
            except: pass
        try: os.unlink(tmp.name)
        except OSError: pass
    gc.collect()
    enriched,children_map,roots = build_visit_tree(visits,urls,vsrc,ctx,cnt)
    tc = {}
    for v in visits:
        t = v["transition"]["core_type"]; tc[t] = tc.get(t,0)+1
    return {
        "extraction_meta":{"extracted_at_utc":datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ"),
            "extracted_at_ist":now_ist_string(),"source_sha256":source_hash,"hours_filter":hours,
            "db_meta":meta,"extractor_version":"2.2.0-py"},
        "stats":{"total_url_records":len(urls),"total_visits":len(visits),"total_root_sessions":len(roots),
            "total_downloads":len(downloads),"dangerous_downloads":sum(1 for d in downloads if d["danger_type"] not in ("NOT_DANGEROUS","USER_VALIDATED")),
            "total_keyword_searches":len(searches),"unique_search_terms":len(set(s["search_term"] for s in searches)),
            "synced_visits":sum(1 for v in visits if v["is_known_to_sync"]),
            "visits_with_ext_referrer":sum(1 for v in visits if v["external_referrer_url"]),
            "transition_breakdown":tc,"db_version":meta.get("version","?"),"hours_filter":hours},
        "visits":list(enriched.values()),"root_visit_ids":roots,
        "children_map":{str(k):v for k,v in children_map.items()},
        "urls":{str(k):v for k,v in urls.items()},
        "downloads":downloads,"keyword_searches":searches}

# ═══════════════════════════════════════════════════════════
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 500*1024*1024
_current_data = {"data":None}

# ── Heartbeat: auto-shutdown when all browser tabs close ──
last_heartbeat = time.time()

@app.route("/heartbeat", methods=["POST"])
def heartbeat():
    global last_heartbeat
    last_heartbeat = time.time()
    return jsonify({"status":"alive"})

def shutdown_monitor():
    """Background thread: if no browser ping for 15s, kill the process."""
    while True:
        time.sleep(5)
        if time.time() - last_heartbeat > 15:
            print("\n  [!] No active browser tab detected. Auto-shutting down...")
            os._exit(0)

@app.route("/")
def index(): return HTML_PAGE

@app.route("/upload",methods=["POST"])
def upload():
    f = request.files.get("file")
    if not f: return jsonify({"error":"No file uploaded"}),400
    hours_str = request.form.get("hours","")
    hours = None
    if hours_str and hours_str != "null":
        try: hours = float(hours_str)
        except: pass
    try:
        file_bytes = f.read()
        if len(file_bytes) < 100: return jsonify({"error":"File too small."}),400
        if file_bytes[:16] != b'SQLite format 3\x00': return jsonify({"error":"Not a valid SQLite file."}),400
        result = parse_history(file_bytes,hours)
        _current_data["data"] = result
        json_bytes = json.dumps(result,ensure_ascii=False,separators=(',',':')).encode('utf-8')
        del result; gc.collect()
        return Response(json_bytes,mimetype='application/json')
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({"error":str(e)}),500

@app.route("/export")
def export_xlsx():
    data = _current_data.get("data")
    if not data: return "No data loaded",400
    wb = Workbook()
    hf = Font(name="Consolas",size=9,bold=True,color="FFFFFF")
    hfill = PatternFill(start_color="001437",end_color="001437",fill_type="solid")
    cf = Font(name="Consolas",size=9)
    tb = Border(bottom=Side(style="thin",color="0B2D6B"))
    ws = wb.active; ws.title = "Visits"
    vc = ["Visit ID","URL","Title","Time (IST)","Time (UTC)","Transition","Qualifiers","Duration (us)",
          "From Visit","Visit Source","Synced","HTTP Code","Tab ID","Window ID","Referrer","Search Terms","App ID","Orig GUID"]
    for ci,h in enumerate(vc,1):
        c=ws.cell(row=1,column=ci,value=h); c.font=hf; c.fill=hfill
    for ri,v in enumerate(data.get("visits",[]),2):
        tr=v.get("transition",{}); ctx=v.get("context",{}); cnt=v.get("content",{})
        vals = [v.get("visit_id"),v.get("url",""),v.get("title",""),(v.get("visit_time") or {}).get("ist",""),
            (v.get("visit_time") or {}).get("utc",""),tr.get("core_type",""),", ".join(tr.get("qualifiers",[])),
            v.get("visit_duration_us",0),v.get("from_visit",0),v.get("visit_source",""),
            "YES" if v.get("is_known_to_sync") else "no",ctx.get("http_response_code",""),
            ctx.get("tab_id",""),ctx.get("window_id",""),v.get("external_referrer_url",""),
            cnt.get("search_terms",""),v.get("app_id",""),v.get("originator_cache_guid","")]
        for ci,val in enumerate(vals,1):
            c=ws.cell(row=ri,column=ci,value=val); c.font=cf; c.border=tb
    for ci,w in enumerate([8,80,40,22,22,16,20,12,10,14,6,8,7,9,60,30,20,36],1):
        ws.column_dimensions[get_column_letter(ci)].width=w
    ws2 = wb.create_sheet("Downloads")
    dc = ["Download ID","Filename","Full Path","State","Start (IST)","Start (UTC)","End (IST)","End (UTC)",
          "Total Bytes","Recv Bytes","MIME","Orig MIME","Site URL","Tab URL","Referrer","HTTP Method",
          "By Extension","Hash (SHA256)","ETag"]
    for ci,h in enumerate(dc,1):
        c=ws2.cell(row=1,column=ci,value=h); c.font=hf; c.fill=hfill
    for ri,dl in enumerate(data.get("downloads",[]),2):
        fname=(dl.get("target_path","") or "").replace("\\","/").split("/")[-1] or ""
        vals = [dl.get("download_id"),fname,dl.get("target_path",""),dl.get("state",""),
            (dl.get("start_time") or {}).get("ist",""),(dl.get("start_time") or {}).get("utc",""),
            (dl.get("end_time") or {}).get("ist",""),(dl.get("end_time") or {}).get("utc",""),
            dl.get("total_bytes",0),dl.get("received_bytes",0),dl.get("mime_type",""),dl.get("original_mime_type",""),
            dl.get("site_url",""),dl.get("tab_url",""),dl.get("referrer",""),dl.get("http_method",""),
            dl.get("by_extension_name",""),dl.get("file_hash_hex",""),dl.get("etag","")]
        for ci,val in enumerate(vals,1):
            c=ws2.cell(row=ri,column=ci,value=val); c.font=cf; c.border=tb
    for ci,w in enumerate([11,40,70,12,22,22,22,22,12,12,30,30,60,60,60,10,24,66,20],1):
        ws2.column_dimensions[get_column_letter(ci)].width=w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    return send_file(buf,download_name=f"history_export_{ts}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


HTML_PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>SecOps Browser History Analyzer</title>
<style>
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
:root{
  --bg:#001437;--surf:#001d4a;--panel:#00102e;--card:#011f52;
  --hover:#022460;--bdr:#0b2d6b;--bdr2:#123580;--sel:#0a2e6e;
  --blue:#1da3dd;--red:#d94642;--green:#2ecc8a;--amber:#e8a020;
  --purple:#9b7ae8;--teal:#1ab8a8;
  --t0:#c8d8f0;--t1:#5a7da8;--t2:#2a4870;--t3:#152840;
  --mono:'Cascadia Code','JetBrains Mono','Fira Code','Consolas',monospace;
}
html,body{height:100%;overflow:hidden;background:var(--bg);color:var(--t0);font-family:var(--mono);font-size:11px}
button{font-family:var(--mono);cursor:pointer}input{font-family:var(--mono)}
::-webkit-scrollbar{width:6px;height:6px}::-webkit-scrollbar-track{background:var(--bg)}
::-webkit-scrollbar-thumb{background:var(--bdr2);border-radius:3px}::-webkit-scrollbar-thumb:hover{background:var(--blue)}

#landing{display:flex;flex-direction:column;align-items:center;justify-content:center;height:100%;position:relative}
#landing .grid-bg{position:absolute;inset:0;pointer-events:none;
  background-image:linear-gradient(rgba(11,45,107,.16) 1px,transparent 1px),linear-gradient(90deg,rgba(11,45,107,.16) 1px,transparent 1px);
  background-size:48px 48px;mask-image:radial-gradient(ellipse 70% 70% at 50% 50%,black 20%,transparent 80%);
  -webkit-mask-image:radial-gradient(ellipse 70% 70% at 50% 50%,black 20%,transparent 80%)}
#landing .glow{position:absolute;width:560px;height:360px;background:radial-gradient(ellipse,rgba(29,163,221,.06) 0%,transparent 70%);
  top:50%;left:50%;transform:translate(-50%,-55%);pointer-events:none}
.upload-card{width:480px;position:relative;border:1px solid var(--bdr);border-radius:10px;overflow:hidden;
  background:var(--panel);box-shadow:0 32px 80px rgba(0,4,20,.55);z-index:1}
.upload-zone{padding:32px 40px 28px;display:flex;flex-direction:column;align-items:center;gap:12px;
  cursor:pointer;border-bottom:1px solid var(--bdr);text-align:center}
.upload-zone:hover .upload-icon{border-color:rgba(29,163,221,.4);background:rgba(29,163,221,.1)}
.upload-icon{width:46px;height:46px;border-radius:10px;background:var(--card);border:1px solid rgba(18,53,128,.4);
  display:flex;align-items:center;justify-content:center;transition:all .2s}
.upload-title{font-size:12px;font-weight:700}.upload-sub{font-size:10px;color:var(--t2);line-height:1.8}
.upload-sub code{color:var(--blue);background:rgba(29,163,221,.08);padding:1px 6px;border-radius:3px;font-size:9px}
.time-section{padding:22px 32px 28px}
.time-label{display:flex;align-items:center;gap:8px;margin-bottom:18px}
.time-label span{font-size:9px;color:var(--t2);text-transform:uppercase;letter-spacing:1.4px}
.time-label div{flex:1;height:1px;background:var(--bdr)}
.preset-grid{display:grid;grid-template-columns:repeat(6,1fr);gap:6px}
.preset-btn{padding:7px 0;font-size:11px;background:var(--card);border:1px solid var(--bdr);color:var(--t2);
  border-radius:5px;text-align:center;transition:all .12s}
.preset-btn:hover{border-color:var(--blue);color:var(--t1)}
.preset-btn.on{background:rgba(29,163,221,.12);border-color:var(--blue);color:var(--blue);font-weight:700}
.scan-bar{position:absolute;top:0;left:0;right:0;height:2px;background:rgba(29,163,221,.12);z-index:5;overflow:hidden}
.scan-bar::after{content:'';display:block;height:100%;background:linear-gradient(90deg,transparent,var(--blue),transparent);animation:scan 1.4s ease-in-out infinite}
@keyframes scan{0%{width:0;margin-left:0}50%{width:60%;margin-left:20%}100%{width:0;margin-left:100%}}
.error-bar{margin-top:10px;width:480px;padding:10px 14px;background:rgba(217,70,66,.05);border:1px solid rgba(217,70,66,.15);
  border-radius:6px;font-size:10px;color:rgba(217,70,66,.73);line-height:1.6;z-index:1}
.upload-progress{position:absolute;bottom:0;left:0;right:0;padding:8px 16px;background:rgba(0,20,55,.95);
  border-top:1px solid var(--bdr);font-size:9px;color:var(--t1);z-index:6;display:none}

#dashboard{display:none;flex-direction:column;height:100%;overflow:hidden}
.topnav{display:flex;align-items:center;flex-shrink:0;background:var(--panel);border-bottom:1px solid var(--bdr);height:44px}
.topnav .logo{display:flex;align-items:center;gap:8px;padding:0 16px 0 14px;border-right:1px solid var(--bdr);height:100%;flex-shrink:0}
.topnav .logo span{font-size:11px;font-weight:700;white-space:nowrap}
.nav-tabs{display:flex;align-items:center;height:100%}
.nav-tab{display:flex;align-items:center;gap:6px;padding:0 14px;height:100%;background:none;border:none;
  border-bottom:2px solid transparent;border-top:2px solid transparent;color:var(--t2);font-size:11px;transition:color .12s}
.nav-tab:hover{color:var(--t1)}.nav-tab.active{color:var(--t0);border-bottom-color:var(--blue)}
.nav-right{margin-left:auto;display:flex;align-items:center;gap:8px;padding-right:12px}
.search-box{display:flex;align-items:center;gap:6px;background:var(--card);border:1px solid var(--bdr);border-radius:4px;padding:0 8px;height:26px}
.search-box input{background:none;border:none;outline:none;color:var(--t0);font-size:10px;width:190px;caret-color:var(--blue)}
.search-box .clear-btn{background:none;border:none;color:var(--t2);padding:0;display:flex;cursor:pointer;font-size:10px}
.nav-divider{width:1px;height:18px;background:var(--bdr)}
.btn-sm{padding:3px 10px;height:26px;font-size:10px;border-radius:4px;display:flex;align-items:center;gap:5px;transition:all .12s}
.btn-export{background:rgba(46,204,138,.08);border:1px solid rgba(46,204,138,.25);color:var(--green)}
.btn-export:hover{background:rgba(46,204,138,.16);border-color:rgba(46,204,138,.5)}
.btn-new{background:var(--card);border:1px solid var(--bdr2);color:var(--t1)}.btn-new:hover{border-color:var(--blue);color:var(--t0)}

.page-wrap{flex:1;display:flex;overflow:hidden;position:relative}
.page-main{flex:1;display:flex;flex-direction:column;overflow:hidden}
.page-toolbar{display:flex;align-items:center;gap:6px;padding:7px 14px;background:var(--surf);border-bottom:1px solid var(--bdr);flex-shrink:0;flex-wrap:wrap}
.page-toolbar .info{font-size:10px;color:var(--t2)}
.tb-btn{padding:3px 9px;background:var(--card);border:1px solid var(--bdr2);color:var(--t0);font-size:10px;border-radius:3px}
.tb-btn:hover{border-color:var(--blue)}

.table-scroll{flex:1;overflow:auto}
table{width:100%;border-collapse:collapse}
thead th{padding:7px 10px;text-align:left;font-size:10px;font-weight:700;color:var(--blue);background:var(--panel);
  border-bottom:1px solid var(--bdr);white-space:nowrap;position:sticky;top:0;z-index:1;user-select:none;position:relative}
thead th.sortable{cursor:pointer}
.col-resize{position:absolute;right:0;top:0;bottom:0;width:5px;cursor:col-resize;z-index:2;
  border-right:2px solid transparent;transition:border-color .1s}
.col-resize:hover,.col-resize.active{border-right-color:var(--blue)}
tbody td{padding:5px 10px;font-size:11px;border-bottom:1px solid var(--bdr);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
tbody tr{cursor:pointer;transition:background .08s}
tbody tr:hover{background:var(--hover)}tbody tr.selected{background:var(--sel)}
.badge{display:inline-block;padding:1px 7px;border-radius:3px;font-size:10px;font-weight:700;letter-spacing:.5px}

.panel-overlay{position:fixed;inset:0;background:rgba(0,5,20,.55);z-index:50;opacity:0;pointer-events:none;transition:opacity .2s}
.panel-overlay.open{opacity:1;pointer-events:auto}
.detail-panel{position:fixed;right:0;top:0;bottom:0;width:380px;background:var(--panel);border-left:1px solid var(--bdr2);
  z-index:51;display:flex;flex-direction:column;transform:translateX(100%);transition:transform .24s cubic-bezier(.4,0,.2,1);
  box-shadow:-8px 0 40px rgba(0,5,20,.7)}.detail-panel.open{transform:translateX(0)}
.panel-header{display:flex;align-items:center;justify-content:space-between;padding:10px 14px;border-bottom:1px solid var(--bdr);flex-shrink:0;background:var(--surf)}
.panel-header .title{display:flex;align-items:center;gap:8px}
.panel-header .title .bar{width:2px;height:12px;background:var(--blue);border-radius:2px}
.panel-header .title span{font-size:9px;color:var(--blue);font-weight:700;text-transform:uppercase;letter-spacing:1.4px}
.panel-close{background:var(--card);border:1px solid var(--bdr);border-radius:4px;width:26px;height:26px;display:flex;
  align-items:center;justify-content:center;color:var(--t1);font-size:13px;cursor:pointer}
.panel-close:hover{background:var(--hover);color:var(--t0)}
.panel-body{flex:1;overflow:auto;padding:14px 16px}
.panel-row{display:grid;grid-template-columns:90px 1fr;gap:8px;margin-bottom:10px;align-items:start}
.panel-row .label{font-size:10px;color:var(--t2);text-transform:uppercase;letter-spacing:.7px;padding-top:1px}
.panel-row .value{font-size:11px;word-break:break-all;line-height:1.5}
.panel-sep{margin:14px 0 8px;padding-bottom:5px;border-bottom:1px solid var(--bdr)}
.panel-sep span{font-size:9px;color:var(--blue);text-transform:uppercase;letter-spacing:1.4px;font-weight:700}
.panel-footer{padding:6px 14px;border-top:1px solid var(--bdr);font-size:9px;color:var(--t3);flex-shrink:0}

.tree-toggle{width:22px;height:22px;display:inline-flex;align-items:center;justify-content:center;flex-shrink:0;
  border-radius:3px;border:1px solid transparent;background:transparent;color:var(--t1);padding:0;font-size:14px}
.tree-toggle.has-kids{background:rgba(29,163,221,.08);border-color:rgba(29,163,221,.18);cursor:pointer}
.tree-toggle.has-kids:hover{background:rgba(29,163,221,.16)}.tree-toggle.open{color:var(--blue)}
.tree-url-wrap{position:relative;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;flex:1;min-width:0}
.tree-url-text{white-space:nowrap}
.tree-url-tip{display:none;position:absolute;left:0;top:calc(100% + 2px);z-index:20;background:var(--card);
  border:1px solid var(--blue);padding:6px 10px;border-radius:4px;white-space:normal;word-break:break-all;
  min-width:300px;max-width:700px;font-size:11px;line-height:1.5;box-shadow:0 8px 24px rgba(0,5,20,.7);pointer-events:none}
.tree-url-wrap:hover .tree-url-tip{display:block}

.legend{display:flex;align-items:center;gap:10px;margin-left:10px;border-left:1px solid var(--bdr);padding-left:10px}
.legend-item{display:flex;align-items:center;gap:4px;font-size:9px}
.legend-dot{width:5px;height:5px;border-radius:1px;display:inline-block;flex-shrink:0}
.page-nav{display:flex;gap:4px}
.page-nav button{padding:3px 9px;background:var(--card);border:1px solid var(--bdr2);color:var(--t0);font-size:10px;border-radius:3px}
.page-nav button:disabled{color:var(--t3);cursor:not-allowed}.page-nav button:not(:disabled):hover{border-color:var(--blue)}
.logo-icon{width:28px;height:28px;border-radius:6px;background:linear-gradient(135deg,var(--blue),var(--teal));
  display:flex;align-items:center;justify-content:center;font-weight:900;font-size:12px;color:#fff;flex-shrink:0}
</style>
</head>
<body>
<div id="landing">
  <div class="grid-bg"></div><div class="glow"></div>
  <div style="display:flex;align-items:center;gap:10px;margin-bottom:32px;position:relative;z-index:1">
    <div><div style="font-size:13px;font-weight:700">SecOps Browser History Analyzer</div>
         </div>
  </div>
  <div class="upload-card" id="uploadCard">
    <div id="scanBar" class="scan-bar" style="display:none"></div>
    <div class="upload-zone" id="uploadZone">
      <div class="upload-icon"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#5a7da8" stroke-width="1.5">
        <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg></div>
      <div class="upload-title" id="uploadTitle">Drop file or click to browse</div>
      <div class="upload-sub">Raw Chromium <code>History</code> SQLite file</div>
    </div>
    <div class="time-section" id="timeSection">
      <div class="time-label"><div></div><span>Time Range</span><div></div></div>
      <div class="preset-grid" id="presetGrid"></div>
    </div>
    <div class="upload-progress" id="uploadProgress">Uploading…</div>
  </div>
  <div id="errorBar" class="error-bar" style="display:none"></div>
  <input type="file" id="fileInput" style="display:none">
</div>

<div id="dashboard">
  <div class="topnav">
        <div class="logo"><span>SecOps Browser History Analyzer</span></div>
    <div class="nav-tabs" id="navTabs"></div>
    <div class="nav-right">
      <div class="search-box">
        <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="#5a7da8" stroke-width="2"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
        <input id="searchInput" placeholder="Filter URL / title…">
        <button class="clear-btn" id="clearSearch" style="display:none">&times;</button>
      </div>
      <div class="nav-divider"></div>
      <button class="btn-sm btn-export" onclick="exportData()">&#8615; Export .xlsx</button>
      <button class="btn-sm btn-new" onclick="resetApp()">&#8635; New File</button>
    </div>
  </div>
  <div id="pageTree" class="page-wrap" style="display:none"></div>
  <div id="pageTimeline" class="page-wrap" style="display:none"></div>
  <div id="pageDownloads" class="page-wrap" style="display:none"></div>
</div>

<div class="panel-overlay" id="panelOverlay" onclick="closePanel()"></div>
<div class="detail-panel" id="detailPanel">
  <div class="panel-header"><div class="title"><div class="bar"></div><span id="panelTitle">Detail</span></div>
    <div style="display:flex;align-items:center;gap:6px"><span style="font-size:9px;color:var(--t3)">ESC</span>
      <button class="panel-close" onclick="closePanel()">&times;</button></div></div>
  <div class="panel-body" id="panelBody"></div>
  <div class="panel-footer">Click backdrop or ESC to close</div>
</div>

<script>
let DATA=null,byId={},childrenMap={},rootIds=[],currentPage='tree',filter='',treeOpen=new Set();
const TC={TYPED:'#2ecc8a',LINK:'#1da3dd',FORM_SUBMIT:'#d94642',RELOAD:'#e8a020',AUTO_BOOKMARK:'#1ab8a8',GENERATED:'#9b7ae8',KEYWORD:'#9b7ae8',KEYWORD_GENERATED:'#9b7ae8',AUTO_TOPLEVEL:'#1ab8a8',AUTO_SUBFRAME:'#2a4870',MANUAL_SUBFRAME:'#2a4870'};
const PRESETS=[{l:'6h',h:6},{l:'24h',h:24},{l:'48h',h:48},{l:'7d',h:168},{l:'30d',h:720},{l:'All',h:null}];
let selectedHours=48;

(function(){const g=document.getElementById('presetGrid');PRESETS.forEach(p=>{const b=document.createElement('button');b.className='preset-btn'+(p.h===selectedHours?' on':'');b.textContent=p.l;b.onclick=e=>{e.stopPropagation();selectedHours=p.h;document.querySelectorAll('.preset-btn').forEach((x,i)=>{x.className='preset-btn'+(PRESETS[i].h===selectedHours?' on':'')})};g.appendChild(b)})})();

const uploadZone=document.getElementById('uploadZone'),fileInput=document.getElementById('fileInput'),uploadCard=document.getElementById('uploadCard');
uploadZone.onclick=()=>fileInput.click();fileInput.onchange=e=>{if(e.target.files[0])uploadFile(e.target.files[0])};
uploadCard.ondragover=e=>{e.preventDefault();uploadCard.style.borderColor='var(--blue)'};
uploadCard.ondragleave=e=>{if(!e.currentTarget.contains(e.relatedTarget))uploadCard.style.borderColor='var(--bdr)'};
uploadCard.ondrop=e=>{e.preventDefault();uploadCard.style.borderColor='var(--bdr)';if(e.dataTransfer.files[0])uploadFile(e.dataTransfer.files[0])};

async function uploadFile(file){
  document.getElementById('scanBar').style.display='';document.getElementById('uploadTitle').textContent='Parsing…';
  document.getElementById('errorBar').style.display='none';document.getElementById('timeSection').style.opacity='0.3';
  document.getElementById('timeSection').style.pointerEvents='none';
  const p=document.getElementById('uploadProgress');p.style.display='';p.textContent=`Uploading ${(file.size/1048576).toFixed(1)} MB…`;
  const form=new FormData();form.append('file',file);form.append('hours',selectedHours===null?'null':String(selectedHours));
  try{
    const res=await fetch('/upload',{method:'POST',body:form});
    if(!res.ok){const err=await res.json().catch(()=>({error:`HTTP ${res.status}`}));throw new Error(err.error||`Error ${res.status}`)}
    p.textContent='Parsing response…';const text=await res.text();DATA=JSON.parse(text);
    if(DATA.error)throw new Error(DATA.error);buildIndex();showDashboard();
  }catch(err){
    document.getElementById('errorBar').textContent=err.message;document.getElementById('errorBar').style.display='';
    document.getElementById('scanBar').style.display='none';document.getElementById('uploadTitle').textContent='Drop file or click to browse';
    document.getElementById('timeSection').style.opacity='1';document.getElementById('timeSection').style.pointerEvents='auto';p.style.display='none';
  }
}
function buildIndex(){byId={};(DATA.visits||[]).forEach(v=>byId[v.visit_id]=v);childrenMap={};Object.entries(DATA.children_map||{}).forEach(([k,v])=>childrenMap[Number(k)]=v);rootIds=DATA.root_visit_ids||[]}

const PAGES=[{key:'tree',label:'Browse Tree',icon:'&#9776;'},{key:'timeline',label:'Timeline',icon:'&#9202;'},{key:'downloads',label:'Downloads',icon:'&#8615;'}];
(function(){const t=document.getElementById('navTabs');PAGES.forEach(p=>{const b=document.createElement('button');b.className='nav-tab'+(p.key===currentPage?' active':'');b.innerHTML=p.icon+' '+p.label;b.dataset.page=p.key;b.onclick=()=>switchPage(p.key);t.appendChild(b)})})();

function switchPage(key){currentPage=key;document.querySelectorAll('.nav-tab').forEach(b=>b.className='nav-tab'+(b.dataset.page===key?' active':''));
  ['tree','timeline','downloads'].forEach(k=>{document.getElementById('page'+k.charAt(0).toUpperCase()+k.slice(1)).style.display=k===key?'flex':'none'});renderPage()}
function showDashboard(){document.getElementById('landing').style.display='none';document.getElementById('dashboard').style.display='flex';switchPage('tree')}
function resetApp(){DATA=null;byId={};childrenMap={};rootIds=[];filter='';document.getElementById('searchInput').value='';treeOpen=new Set();
  document.getElementById('dashboard').style.display='none';document.getElementById('landing').style.display='';
  document.getElementById('scanBar').style.display='none';document.getElementById('uploadTitle').textContent='Drop file or click to browse';
  document.getElementById('timeSection').style.opacity='1';document.getElementById('timeSection').style.pointerEvents='auto';
  document.getElementById('uploadProgress').style.display='none';fileInput.value=''}

let searchTimer;
document.getElementById('searchInput').oninput=e=>{filter=e.target.value;document.getElementById('clearSearch').style.display=filter?'':'none';clearTimeout(searchTimer);searchTimer=setTimeout(renderPage,200)};
document.getElementById('clearSearch').onclick=()=>{filter='';document.getElementById('searchInput').value='';document.getElementById('clearSearch').style.display='none';renderPage()};

function tIST(ts){return ts?.ist||'\u2014'}function tUTC(ts){return ts?.utc||'\u2014'}
function fmtDur(us){if(!us)return'\u2014';const s=us/1e6;if(s<1)return(us/1000|0)+'ms';if(s<60)return s.toFixed(1)+'s';return(s/60|0)+'m '+(s%60|0)+'s'}
function fmtBytes(b){b=b||0;if(b<1024)return b+'B';if(b<1<<20)return(b/1024).toFixed(1)+'KB';if(b<1<<30)return(b/(1<<20)).toFixed(1)+'MB';return(b/(1<<30)).toFixed(2)+'GB'}
function dom(url){try{return new URL(url).hostname.replace(/^www\./,'')}catch{return(url||'').slice(0,40)}}
function esc(s){const d=document.createElement('div');d.textContent=s;return d.innerHTML}
function badgeHtml(t,c){return`<span class="badge" style="color:${c};background:${c}22;border:1px solid ${c}40">${esc(t)}</span>`}

function openPanel(item,type){
  if(!item)return;document.getElementById('panelTitle').textContent=type==='visit'?'Visit Detail':'Download Detail';
  const body=document.getElementById('panelBody');body.innerHTML='';
  const row=(l,v,c='var(--t0)')=>`<div class="panel-row"><span class="label">${esc(l)}</span><span class="value" style="color:${c}">${esc(String(v||'\u2014'))}</span></div>`;
  const sep=t=>`<div class="panel-sep"><span>${esc(t)}</span></div>`;
  let h='';
  if(type==='visit'){
    const v=item,tr=v.transition||{},ctx=v.context||{},cnt=v.content||{};
    const http=String(ctx.http_response_code||'');const hc=http[0]==='4'||http[0]==='5'?'var(--red)':http==='200'?'var(--green)':'var(--t0)';
    h+=row('URL',v.url,'var(--blue)')+row('Title',v.title)+row('IST',tIST(v.visit_time))+row('UTC',tUTC(v.visit_time))+row('Visit ID',v.visit_id,'var(--t2)');
    h+=sep('Navigation')+row('Transition',tr.core_type,TC[tr.core_type]||'var(--t0)')+row('Qualifiers',(tr.qualifiers||[]).join(', ')||'\u2014','var(--t1)');
    h+=row('From Visit',v.from_visit||'\u2014 root')+row('Opener',v.opener_visit||'\u2014','var(--t1)')+row('Referrer',v.external_referrer_url,'var(--blue)');
    h+=row('Duration',fmtDur(v.visit_duration_us))+row('Source',v.visit_source);
    h+=sep('Sync')+row('Synced',v.is_known_to_sync?'YES':'no',v.is_known_to_sync?'var(--green)':'var(--t2)')+row('Orig GUID',v.originator_cache_guid,'var(--t2)');
    if(Object.keys(ctx).length){h+=sep('Context')+row('HTTP',http||'\u2014',hc)+row('Win/Tab',`${ctx.window_id} / ${ctx.tab_id}`)+row('FG Dur',fmtDur(ctx.total_foreground_duration_us))+row('Page End',ctx.page_end_reason||'\u2014')}
    if(cnt.search_terms){h+=sep('Content')+row('Search',cnt.search_terms,'var(--amber)')+row('S.URL',cnt.search_normalized_url,'var(--blue)')+row('Lang',cnt.page_language)}
  }else{
    const dl=item;const sc=dl.state==='COMPLETE'?'var(--green)':dl.state==='INTERRUPTED'?'var(--red)':'var(--amber)';
    h+=row('File',(dl.target_path||'').split(/[\\\/]/).pop())+row('Path',dl.target_path,'var(--t1)')+row('State',dl.state,sc);
    h+=sep('File Info')+row('MIME',dl.mime_type)+row('Hash',dl.file_hash_hex?.slice(0,40),'var(--t2)');
    h+=sep('Timing')+row('Start IST',tIST(dl.start_time))+row('Start UTC',tUTC(dl.start_time))+row('End IST',tIST(dl.end_time))+row('End UTC',tUTC(dl.end_time));
    h+=row('Size',`${fmtBytes(dl.received_bytes)} / ${fmtBytes(dl.total_bytes)}`);
    h+=sep('Attribution')+row('Site URL',dl.site_url,'var(--blue)')+row('Tab URL',dl.tab_url,'var(--blue)')+row('Referrer',dl.referrer,'var(--blue)');
    h+=row('Method',dl.http_method)+row('By Ext',`${dl.by_extension_name||'\u2014'} (${dl.by_extension_id||'\u2014'})`);
    if(dl.url_chain?.length){h+=sep('URL Chain');dl.url_chain.forEach(c=>{h+=row(`[${c.index}]`,c.url,'var(--blue)')})}
  }
  body.innerHTML=h;document.getElementById('panelOverlay').classList.add('open');document.getElementById('detailPanel').classList.add('open');
}
function closePanel(){document.getElementById('panelOverlay').classList.remove('open');document.getElementById('detailPanel').classList.remove('open')}
document.addEventListener('keydown',e=>{if(e.key==='Escape')closePanel()});
function exportData(){window.open('/export','_blank')}
function renderPage(){if(!DATA)return;if(currentPage==='tree')renderTree();else if(currentPage==='timeline')renderTimeline();else renderDownloads()}

/* ═══ COLUMN RESIZE ENGINE ═══════════════════════════════════
   Each table uses <colgroup> with <col> elements. Drag handles
   on <th> update <col> widths directly — zero re-renders.
   State persists in colW objects across renders.
═══════════════════════════════════════════════════════════════ */
const colW={
  tree:{url:380,ist:152,utc:152,trans:100,dur:62,src:62,tab:40,title:180},
  tl:{ist:152,utc:152,domain:140,title:180,trans:100,dur:62,http:42,tab:42,ref:160},
  dl:{ist:150,utc:150,file:200,size:72,state:90,mime:140,ref:160}
};

function colgroup(tableKey){
  const w=colW[tableKey];
  return '<colgroup>'+Object.values(w).map(v=>`<col style="width:${v}px">`).join('')+'</colgroup>';
}

function thR(label,tableKey,colIndex,sortable,sortHtml){
  // sortable: onclick string or falsy; sortHtml: sort arrow HTML or ''
  const cls='class="'+(sortable?'sortable':'')+'"';
  const oc=sortable?` ${sortable}`:'';
  return `<th ${cls}${oc} data-tbl="${tableKey}" data-ci="${colIndex}">`+
    `<div style="display:flex;align-items:center;gap:4px;padding-right:8px;overflow:hidden">`+
    `<span style="flex:1;overflow:hidden;text-overflow:ellipsis">${label}</span>${sortHtml||''}</div>`+
    `<div class="col-resize" data-tbl="${tableKey}" data-ci="${colIndex}"></div></th>`;
}

function initResize(container){
  container.querySelectorAll('.col-resize').forEach(handle=>{
    handle.onmousedown=e=>{
      e.preventDefault();e.stopPropagation();
      const tbl=handle.dataset.tbl,ci=parseInt(handle.dataset.ci);
      const keys=Object.keys(colW[tbl]);const key=keys[ci];if(!key)return;
      const startX=e.clientX,startW=colW[tbl][key];
      handle.classList.add('active');
      const table=handle.closest('table');
      const col=table.querySelector(`colgroup`).children[ci];
      const onMove=mv=>{
        const newW=Math.max(36,startW+mv.clientX-startX);
        colW[tbl][key]=newW;
        col.style.width=newW+'px';
      };
      const onUp=()=>{
        handle.classList.remove('active');
        document.removeEventListener('mousemove',onMove);
        document.removeEventListener('mouseup',onUp);
        document.body.style.cursor='';document.body.style.userSelect='';
      };
      document.addEventListener('mousemove',onMove);
      document.addEventListener('mouseup',onUp);
      document.body.style.cursor='col-resize';document.body.style.userSelect='none';
    };
  });
}

/* ═══ BROWSE TREE — fixed layout, hover tooltip on truncated URLs ═══ */
function flattenTree(limit=8000){
  const ft=filter.toLowerCase(),out=[];
  if(!ft){const stack=[...rootIds].reverse().map(id=>({id,depth:0}));
    while(stack.length&&out.length<limit){const{id,depth}=stack.pop();const v=byId[id];if(!v)continue;const kids=childrenMap[id]||[];const isOpen=treeOpen.has(id);
      out.push({id,depth,hasKids:kids.length>0,open:isOpen,dimmed:false});if(isOpen)for(let i=kids.length-1;i>=0;i--)stack.push({id:kids[i],depth:depth+1})}
    return{rows:out,truncated:out.length>=limit}}
  const selfMatch=new Set();for(const idStr of Object.keys(byId)){const v=byId[idStr];if(!v)continue;if((v.url||'').toLowerCase().includes(ft)||(v.title||'').toLowerCase().includes(ft))selfMatch.add(Number(idStr))}
  const parentOf={};for(const[pid,kids]of Object.entries(childrenMap))for(const kid of kids)parentOf[kid]=Number(pid);
  const ancestorMatch=new Set();for(const id of selfMatch){let cur=parentOf[id];while(cur!==undefined){if(ancestorMatch.has(cur))break;ancestorMatch.add(cur);cur=parentOf[cur]}}
  const stack=[...rootIds].reverse().map(id=>({id,depth:0}));
  while(stack.length&&out.length<limit){const{id,depth}=stack.pop();const v=byId[id];if(!v)continue;const kids=childrenMap[id]||[];const isOpen=treeOpen.has(id);
    const isSelf=selfMatch.has(id),isCtx=!isSelf&&ancestorMatch.has(id);
    if(isSelf)out.push({id,depth,hasKids:kids.length>0,open:isOpen,dimmed:false});
    else if(isCtx)out.push({id,depth,hasKids:kids.length>0,open:true,dimmed:true});
    if((isSelf&&isOpen)||isCtx)for(let i=kids.length-1;i>=0;i--)stack.push({id:kids[i],depth:depth+1})}
  return{rows:out,truncated:out.length>=limit}}

function renderTree(){
  const{rows,truncated}=flattenTree();const c=document.getElementById('pageTree');
  let h='<div class="page-main"><div class="page-toolbar">';
  h+='<button class="tb-btn" onclick="treeExpandAll()">Expand All</button>';
  h+='<button class="tb-btn" onclick="treeOpen.clear();renderTree()">Collapse</button>';
  h+='<button class="tb-btn" onclick="treeExpandDepth(1)">Depth 1</button>';
  h+='<button class="tb-btn" onclick="treeExpandDepth(2)">Depth 2</button>';
  h+='<button class="tb-btn" onclick="treeExpandDepth(3)">Depth 3</button>';
  h+='<div class="legend">';
  [['TYPED',TC.TYPED],['LINK',TC.LINK],['FORM',TC.FORM_SUBMIT],['RELOAD',TC.RELOAD],['KW',TC.KEYWORD]].forEach(([k,cl])=>{h+=`<span class="legend-item"><span class="legend-dot" style="background:${cl}"></span>${k}</span>`});
  h+='</div><div style="margin-left:auto;display:flex;align-items:center;gap:8px">';
  if(truncated)h+='<span style="font-size:9px;color:var(--amber)">&#9888; limit reached</span>';
  h+=`<span class="info">${rows.length.toLocaleString()} nodes</span></div></div>`;
  h+='<div class="table-scroll"><table style="table-layout:fixed">'+colgroup('tree')+'<thead><tr>';
  h+=thR('URL / Navigation Chain','tree',0);
  h+=thR('Time (IST)','tree',1);
  h+=thR('Time (UTC)','tree',2);
  h+=thR('Transition','tree',3);
  h+=thR('Duration','tree',4);
  h+=thR('Source','tree',5);
  h+=thR('Tab','tree',6);
  h+=thR('Title','tree',7);
  h+='</tr></thead><tbody>';
  rows.forEach(({id,depth,hasKids,open,dimmed})=>{
    const v=byId[id];if(!v)return;const tr=v.transition||{};const ctx=v.context||{};const tc=TC[tr.core_type]||'#c8d8f0';
    h+=`<tr onclick="openPanel(byId[${id}],'visit')" style="${dimmed?'opacity:.28;':''}">`;
    h+=`<td style="padding:5px 8px;overflow:hidden"><div style="display:flex;align-items:center;padding-left:${depth*16}px;gap:4px">`;
    if(hasKids)h+=`<button class="tree-toggle has-kids${open?' open':''}" onclick="event.stopPropagation();toggleTree(${id})">${open?'&#9662;':'&#9656;'}</button>`;
    else h+='<span class="tree-toggle"></span>';
    h+=`<div class="tree-url-wrap"><span class="tree-url-text" style="color:${tc}">${esc(v.url)}</span><div class="tree-url-tip" style="color:${tc}">${esc(v.url)}</div></div>`;
    h+='</div></td>';
    h+=`<td style="color:var(--t0);white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${esc(tIST(v.visit_time))}</td>`;
    h+=`<td style="color:var(--t2);white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${esc(tUTC(v.visit_time))}</td>`;
    h+=`<td>${tr.core_type?badgeHtml(tr.core_type,tc):''}</td>`;
    h+=`<td style="color:var(--t1)">${fmtDur(v.visit_duration_us)}</td>`;
    h+=`<td style="color:var(--t2)">${esc(v.visit_source||'')}</td>`;
    h+=`<td style="color:var(--t2)">${ctx.tab_id??''}</td>`;
    h+=`<td style="color:var(--t1);overflow:hidden;text-overflow:ellipsis">${esc(v.title||'')}</td></tr>`;
  });
  h+='</tbody></table></div></div>';c.innerHTML=h;initResize(c);
}
function toggleTree(id){treeOpen.has(id)?treeOpen.delete(id):treeOpen.add(id);renderTree()}
function treeExpandAll(){Object.keys(childrenMap).forEach(k=>treeOpen.add(Number(k)));renderTree()}
function treeExpandDepth(max){const add=new Set(),queue=rootIds.map(id=>({id,d:0}));let qi=0;
  while(qi<queue.length){const{id,d}=queue[qi++];if(d>=max)continue;const kids=childrenMap[id]||[];if(kids.length){add.add(id);kids.forEach(k=>queue.push({id:k,d:d+1}))}}
  treeOpen=add;renderTree()}

/* ═══ TIMELINE — dual IST + UTC columns ═══ */
let tlPage=0,tlSortCol='visit_time',tlSortAsc=false;const TL_PER=200;
function renderTimeline(){
  const ft=filter.toLowerCase();let visits=(DATA.visits||[]).filter(v=>!ft||(v.url||'').toLowerCase().includes(ft)||(v.title||'').toLowerCase().includes(ft));
  visits.sort((a,b)=>{let av=a[tlSortCol],bv=b[tlSortCol];if(av&&typeof av==='object'&&'unix_ms'in av)av=av.unix_ms||0;if(bv&&typeof bv==='object'&&'unix_ms'in bv)bv=bv.unix_ms||0;
    const na=Number(av),nb=Number(bv);if(!isNaN(na)&&!isNaN(nb))return tlSortAsc?na-nb:nb-na;return tlSortAsc?String(av||'').localeCompare(String(bv||'')):String(bv||'').localeCompare(String(av||''))});
  const pages=Math.ceil(visits.length/TL_PER)||1;if(tlPage>=pages)tlPage=pages-1;const pageData=visits.slice(tlPage*TL_PER,(tlPage+1)*TL_PER);
  const c=document.getElementById('pageTimeline');
  let h='<div class="page-main"><div class="page-toolbar">';
  h+=`<span class="info">${visits.length.toLocaleString()} visits</span><span class="info" style="color:var(--t3)">&middot;</span><span class="info">Page ${tlPage+1} / ${pages}</span>`;
  h+=`<div style="margin-left:auto" class="page-nav"><button ${tlPage===0?'disabled':''} onclick="tlPage--;renderTimeline()">&#8592;</button><button ${tlPage>=pages-1?'disabled':''} onclick="tlPage++;renderTimeline()">&#8594;</button></div></div>`;
  const si=col=>col===tlSortCol?(tlSortAsc?' &#9650;':' &#9660;'):'';
  h+='<div class="table-scroll"><table style="table-layout:fixed">'+colgroup('tl')+'<thead><tr>';
  h+=thR('Time (IST)'+si('visit_time'),'tl',0,'onclick="tlSort(\'visit_time\')"');
  h+=thR('Time (UTC)','tl',1);
  h+=thR('Domain'+si('url'),'tl',2,'onclick="tlSort(\'url\')"');
  h+=thR('Title'+si('title'),'tl',3,'onclick="tlSort(\'title\')"');
  h+=thR('Transition','tl',4);
  h+=thR('Duration','tl',5);
  h+=thR('HTTP','tl',6);
  h+=thR('Tab','tl',7);
  h+=thR('Referrer','tl',8);
  h+='</tr></thead><tbody>';
  pageData.forEach((v,i)=>{
    const tr=v.transition||{},ctx=v.context||{},tc=TC[tr.core_type]||'#c8d8f0';
    const http=String(ctx.http_response_code||'');const hc=http[0]==='4'||http[0]==='5'?'var(--red)':http==='200'?'var(--green)':'var(--t1)';
    const stripe=i%2?'background:rgba(0,29,74,.44);':'';
    h+=`<tr onclick="openPanel(byId[${v.visit_id}],'visit')" style="${stripe}">`;
    h+=`<td style="color:var(--t0);white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${esc(tIST(v.visit_time))}</td>`;
    h+=`<td style="color:var(--t2);white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${esc(tUTC(v.visit_time))}</td>`;
    h+=`<td style="color:${tc};overflow:hidden;text-overflow:ellipsis">${esc(dom(v.url))}</td>`;
    h+=`<td style="color:var(--t1);overflow:hidden;text-overflow:ellipsis">${esc(v.title||'')}</td>`;
    h+=`<td>${tr.core_type?badgeHtml(tr.core_type,tc):''}</td>`;
    h+=`<td style="color:var(--t1)">${fmtDur(v.visit_duration_us)}</td>`;
    h+=`<td style="color:${hc}">${http||'\u2014'}</td>`;
    h+=`<td style="color:var(--t2)">${ctx.tab_id??''}</td>`;
    h+=`<td style="color:var(--t2);overflow:hidden;text-overflow:ellipsis">${esc(v.external_referrer_url||'')}</td></tr>`;
  });
  h+='</tbody></table></div></div>';c.innerHTML=h;initResize(c);
}
function tlSort(col){if(tlSortCol===col)tlSortAsc=!tlSortAsc;else{tlSortCol=col;tlSortAsc=true}tlPage=0;renderTimeline()}

/* ═══ DOWNLOADS — dual IST + UTC ═══ */
function renderDownloads(){
  const ft=filter.toLowerCase();
  const dls=(DATA.downloads||[]).filter(d=>{const nm=(d.target_path||'').split(/[\\\/]/).pop()||'';return!ft||nm.toLowerCase().includes(ft)||(d.site_url||'').toLowerCase().includes(ft)})
    .sort((a,b)=>(b.start_time?.unix_ms||0)-(a.start_time?.unix_ms||0));
  const c=document.getElementById('pageDownloads');
  let h='<div class="page-main"><div class="page-toolbar">';
  h+=`<span class="info">${dls.length.toLocaleString()} downloads</span></div>`;
  h+='<div class="table-scroll"><table style="table-layout:fixed">'+colgroup('dl')+'<thead><tr>';
  h+=thR('Start (IST)','dl',0);
  h+=thR('Start (UTC)','dl',1);
  h+=thR('Filename','dl',2);
  h+=thR('Size','dl',3);
  h+=thR('State','dl',4);
  h+=thR('MIME','dl',5);
  h+=thR('Referrer','dl',6);
  h+='</tr></thead><tbody>';
  dls.forEach((dl,i)=>{
    const sc2=dl.state==='COMPLETE'?'var(--green)':dl.state==='INTERRUPTED'?'var(--red)':'var(--amber)';
    const fname=(dl.target_path||'').split(/[\\\/]/).pop()||'\u2014';const stripe=i%2?'background:rgba(0,29,74,.44);':'';
    h+=`<tr onclick="openDlPanel(${dl.download_id})" style="${stripe}">`;
    h+=`<td style="color:var(--t0);white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${esc(tIST(dl.start_time))}</td>`;
    h+=`<td style="color:var(--t2);white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${esc(tUTC(dl.start_time))}</td>`;
    h+=`<td style="overflow:hidden;text-overflow:ellipsis">${esc(fname)}</td><td style="color:var(--t1)">${fmtBytes(dl.total_bytes||dl.received_bytes)}</td>`;
    h+=`<td style="color:${sc2}">${esc(dl.state)}</td><td style="color:var(--t1);overflow:hidden;text-overflow:ellipsis">${esc(dl.mime_type||'')}</td>`;
    h+=`<td style="color:var(--t2);overflow:hidden;text-overflow:ellipsis">${esc(dl.referrer||'')}</td></tr>`;
  });
  h+='</tbody></table></div></div>';c.innerHTML=h;initResize(c);
}
function openDlPanel(dlId){const dl=(DATA.downloads||[]).find(d=>d.download_id===dlId);if(dl)openPanel(dl,'download')}

// ═══ HEARTBEAT — keeps server alive while tab is open ═══
setInterval(()=>{fetch('/heartbeat',{method:'POST'}).catch(()=>{})},5000);
</script>
</body></html>"""

def open_browser():
    webbrowser.open("http://127.0.0.1:8847")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8847))
    print(f"""
    +==================================================+
    |  SecOps Browser History Analyzer v2 — Python      |
    |  http://127.0.0.1:{port:<5}                        |
    |  Server auto-closes when all tabs are closed      |
    +==================================================+
    """)
    # Start heartbeat watchdog — kills server if no browser tab pings for 15s
    Thread(target=shutdown_monitor, daemon=True).start()
    Timer(1.2, open_browser).start()
    app.run(host="127.0.0.1", port=port, debug=False, threaded=True)