# =============================================================
# Orientation_Dashboard.py — RAN Physical Parameter Audit
# =============================================================

import streamlit as st
import base64
import json
import pickle
import hashlib
import shutil
import importlib.util
import streamlit.components.v1 as components
import pandas as pd
import numpy as np
from datetime import datetime
from pathlib import Path
import re
import io
import time
import html as html_lib
import subprocess
import os
import string

from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.comments import Comment
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE


st._config.set_option("theme.base", "light")
st.set_page_config(
    page_title="RAN Physical Parameter Audit",
    page_icon="📡",
    layout="wide"
)

# =========================================================
# Styling
# =========================================================
st.markdown("""
<style>
html, body, [class*="css"] { font-family: 'Inter', 'Segoe UI', Arial, sans-serif; }
.stApp {
    background:
        radial-gradient(circle at 12% 8%, rgba(227, 6, 19, 0.10), transparent 32%),
        radial-gradient(circle at 88% 90%, rgba(146, 39, 143, 0.10), transparent 34%),
        linear-gradient(135deg, #FFF9F7 0%, #FFF3EC 55%, #F8F2FF 100%);
    background-attachment: fixed;
}
#root, [data-testid="stAppViewContainer"], .stApp {
    position: relative;
    z-index: 1;
    isolation: isolate;
}
section[data-testid="stSidebar"] { position: relative; z-index: 2; }
#fx-canvas { z-index: 0 !important; }
h1, h2, h3 { color: #3D0A12; }
h1 { border-bottom: 3px solid #E30613; padding-bottom: 8px; }

div[data-testid="stMetric"] {
    background: rgba(255,255,255,0.88);
    border: 1px solid rgba(227,6,19,0.25);
    border-radius: 16px; padding: 16px;
    box-shadow: 0 8px 24px rgba(61,10,18,0.08);
    backdrop-filter: blur(10px);
}
div[data-testid="stMetricValue"] { color: #E30613; font-weight: 700; }
div[data-testid="stMetricLabel"] { color: #5A0F24 !important; font-weight: 600; }

.stButton > button, .stDownloadButton > button {
    border-radius: 10px; font-weight: 600;
    transition: transform .15s ease, box-shadow .15s ease;
}
.stButton > button:hover, .stDownloadButton > button:hover {
    transform: translateY(-1px);
    box-shadow: 0 6px 16px rgba(227,6,19,0.18);
}
.stButton > button[kind="primary"] {
    background: linear-gradient(135deg,#E30613,#F7941E);
    border: none; box-shadow: 0 6px 18px rgba(227,6,19,0.25);
}

/* Sidebar */
section[data-testid="stSidebar"] {
    background: linear-gradient(180deg,#2B0A1A 0%,#5A0F24 60%,#3B0764 100%);
    border-right: 1px solid rgba(255,255,255,0.12);
    color: #F5E6EC;
}
section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3 { color: #FFFFFF !important; letter-spacing:.02em; }
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span,
section[data-testid="stSidebar"] label { color: #F5E6EC; }
section[data-testid="stSidebar"] [data-testid="stCaption"] { color: #E8C7D0; }

section[data-testid="stSidebar"] .stButton > button {
    background: rgba(255,255,255,0.12); color:#FFFFFF;
    border: 1px solid rgba(255,255,255,0.18);
}
section[data-testid="stSidebar"] .stButton > button[kind="primary"] {
    background: linear-gradient(135deg,#E30613,#F7941E); border: none;
}
section[data-testid="stSidebar"] div[data-baseweb="radio"] label,
section[data-testid="stSidebar"] div[data-baseweb="checkbox"] label { color:#FFFFFF !important; }
section[data-testid="stSidebar"] div[data-baseweb="select"] > div,
section[data-testid="stSidebar"] div[data-baseweb="input"] > div,
section[data-testid="stSidebar"] input[type="number"],
section[data-testid="stSidebar"] input[type="text"],
section[data-testid="stSidebar"] textarea {
    background: #FFFFFF !important; color: #1A1A1A !important;
    border: 1px solid rgba(255,255,255,0.28) !important;
    border-radius: 8px !important;
}
section[data-testid="stSidebar"] input::placeholder,
section[data-testid="stSidebar"] textarea::placeholder { color:#888 !important; }
section[data-testid="stSidebar"] div[data-baseweb="select"] span[data-baseweb="tag"] {
    background: linear-gradient(135deg,#E30613,#F7941E) !important;
    color: #FFFFFF !important; border: none !important;
}
section[data-testid="stSidebar"] details summary {
    color:#FFFFFF !important; background: rgba(255,255,255,0.06) !important;
    border-radius: 8px; padding: 6px 10px;
}
section[data-testid="stSidebar"] div[data-testid="stAlert"] {
    background: rgba(255,255,255,0.12) !important;
    border: 1px solid rgba(255,255,255,0.25) !important;
    color: #FFFFFF !important;
}
section[data-testid="stSidebar"] div[data-testid="stAlert"] * { color:#FFFFFF !important; }

/* File uploader: white box + black text */
section[data-testid="stSidebar"] div[data-testid="stFileUploader"],
section[data-testid="stSidebar"] div[data-testid*="FileUpload"] {
    background: #FFFFFF !important;
    border: 1px solid rgba(227,6,19,0.35) !important;
    border-radius: 10px !important;
    padding: 4px 6px !important; margin-bottom: 4px !important;
}
section[data-testid="stSidebar"] div[data-testid*="FileUpload"] *,
section[data-testid="stSidebar"] div[data-testid*="FileUpload"] p,
section[data-testid="stSidebar"] div[data-testid*="FileUpload"] span,
section[data-testid="stSidebar"] div[data-testid*="FileUpload"] small,
section[data-testid="stSidebar"] div[data-testid*="FileUpload"] label {
    color: #1A1A1A !important; opacity: 1 !important; font-size: 11px !important;
}
section[data-testid="stSidebar"] div[data-testid*="FileUpload"] button {
    background: linear-gradient(135deg,#E30613,#F7941E) !important;
    color:#FFFFFF !important; border:none !important;
    border-radius: 6px !important; font-weight:600 !important;
    font-size: 10px !important; padding: 3px 6px !important;
}
section[data-testid="stSidebar"] div[data-testid*="FileUpload"] button * { color:#FFFFFF !important; }

section[data-testid="stSidebar"] .stDownloadButton > button {
    background: #FFFFFF !important; color: #1A1A1A !important;
    border: 1px solid rgba(227,6,19,0.35) !important;
    font-size: 12px !important; padding: 6px 10px !important; text-align: left !important;
}
section[data-testid="stSidebar"] .stDownloadButton > button * { color:#1A1A1A !important; }
section[data-testid="stSidebar"] .stDownloadButton > button:hover {
    background: #FFF3EC !important; border-color:#E30613 !important;
}

/* Sidebar collapse button — always fixed */
button[data-testid="stSidebarCollapseButton"],
div[data-testid="collapsedControl"],
button[data-testid="stExpandSidebarButton"],
[data-testid="stSidebarCollapsedControl"] {
    position: fixed !important;
    top: 10px !important; left: 10px !important;
    z-index: 2147483647 !important;
    background: linear-gradient(135deg,#E30613,#F7941E) !important;
    color:#FFFFFF !important; border-radius: 8px !important;
    padding: 6px 10px !important;
    box-shadow: 0 4px 14px rgba(0,0,0,.3) !important;
}
button[data-testid="stSidebarCollapseButton"] *,
div[data-testid="collapsedControl"] *,
button[data-testid="stExpandSidebarButton"] *,
[data-testid="stSidebarCollapsedControl"] * { color:#FFFFFF !important; }

section[data-testid="stSidebar"] div[data-testid="stFileUploader"] section {
    padding: 3px !important; min-height: 34px !important;
}
h1 { font-size: 1.9rem !important; }
h2 { font-size: 1.35rem !important; }
h3 { font-size: 1.15rem !important; border-left: 4px solid #E30613; padding-left: 10px !important; }
h4 { font-size: 1rem !important; }
section[data-testid="stSidebar"] h2 { font-size: 1rem !important; }
[data-testid="stSidebarHeader"] { position: sticky; top: 0; z-index: 101; background: #2B0A1A; }
[data-testid="stSidebarCollapseButton"] { visibility: visible !important; }
section[data-testid="stSidebar"] .st-key-run_btn { position: sticky; top: 3.75rem; z-index: 100; }
[data-testid="stMain"] h1, [data-testid="stMain"] h2, [data-testid="stMain"] h3, [data-testid="stMain"] h4,
[data-testid="stMain"] h1 span, [data-testid="stMain"] h2 span, [data-testid="stMain"] h3 span { color: #3D0A12 !important; }
[data-testid="stMain"] [data-testid="stCaptionContainer"], [data-testid="stMain"] [data-testid="stMarkdownContainer"] li,
[data-testid="stMain"] button[data-baseweb="tab"] p, [data-testid="stMain"] details summary p { color: #4A1C25 !important; }
[data-testid="stMain"] button[data-baseweb="tab"][aria-selected="true"] p { color: #B0000C !important; font-weight: 700; }
section[data-testid="stSidebar"] [data-testid*="File"] div,
section[data-testid="stSidebar"] [data-testid*="File"] section { background-color: #FFFFFF !important; }
section[data-testid="stSidebar"] [data-testid*="File"] * { color: #1A1A1A !important; }
section[data-testid="stSidebar"] [data-testid*="File"] button, section[data-testid="stSidebar"] [data-testid*="File"] button * { color: #FFFFFF !important; }
[data-testid="stMain"] details, [data-testid="stMain"] details summary { background: #FFFFFF !important; color: #3D0A12 !important; }
[data-baseweb="popover"] ul, [data-baseweb="popover"] li { background: #FFFFFF !important; color: #1A1A1A !important; }
</style>
""", unsafe_allow_html=True)


def get_logo_image():
    logo_path = Path(globals().get("__file__", "Orientation_Dashboard.py")).resolve().parent / "assets" / "robi_logo.png"
    return str(logo_path) if logo_path.exists() else None


def tower_img():
    waves = "".join(
        f'<g fill="none" stroke="#E30613" stroke-width="3" stroke-linecap="round" opacity="0">'
        f'<path d="M{60-r} {28-r*.7} Q{60-r*1.5} 28 {60-r} {28+r*.7}"/>'
        f'<path d="M{60+r} {28-r*.7} Q{60+r*1.5} 28 {60+r} {28+r*.7}"/>'
        f'<animate attributeName="opacity" values="0;1;0" dur="1.8s" begin="{i*.4}s" repeatCount="indefinite"/></g>'
        for i, r in enumerate((12, 22, 32)))
    svg = ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120">'
           '<path d="M36 116L60 30L84 116M44 88H76M50 66H70M44 88L70 66M76 88L50 66" '
           'fill="none" stroke="#3D0A12" stroke-width="3"/><circle cx="60" cy="28" r="5" fill="#E30613"/>'
           + waves + '</svg>')
    return "data:image/svg+xml;base64," + base64.b64encode(svg.encode()).decode()



# =========================================================
# Particle background + Sidebar pin JS
# =========================================================
_particle_icons = [tower_img()]
_logo_path = get_logo_image()
if _logo_path:
    try:
        _particle_icons.insert(0, "data:image/png;base64," + base64.b64encode(Path(_logo_path).read_bytes()).decode())
    except OSError:
        pass
_sat_svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64"><path d="M10 34a26 26 0 0 1 26-26v14a12 12 0 0 0-12 12z" fill="#E30613"/><path d="M36 22L54 4M34 38l18 18" stroke="#3D0A12" stroke-width="4" stroke-linecap="round"/></svg>'''
_particle_icons.append("data:image/svg+xml;base64," + base64.b64encode(_sat_svg.encode()).decode())

_particle_script = """<script>
const doc = window.parent.document;
doc.defaultView.particleIcons = __PARTICLE_ICONS__;
if (!doc.getElementById('fx-js')) {
  const s = doc.createElement('script'); s.id = 'fx-js';
  s.textContent = `try{(()=>{
    const c=document.createElement('canvas'), x=c.getContext('2d');
    c.id='fx-canvas';
    c.style.cssText='position:fixed;inset:0;pointer-events:none;z-index:0';
    document.body.appendChild(c);
    c.style.display='none';
    const size=()=>{c.width=innerWidth;c.height=innerHeight}; size(); addEventListener('resize',size);
    const iconImages = particleIcons.map(src => { const img = new Image(); img.src = src; return img; });
    const R=Math.random, T=Math.PI*2, col=['#E30613','#7B1FA2','#0057B8','#F57C00','#00897B'];
    let off=localStorage.getItem('fxOff')==='1';
    const b=document.createElement('button');
    const label=()=>b.textContent='✨ Particles: '+(off?'OFF':'ON');
    b.style.cssText='position:fixed;right:16px;bottom:16px;z-index:1000;padding:8px 14px;border:0;border-radius:20px;background:#E30613;color:#fff;font-weight:600;cursor:pointer';
    b.onclick=()=>{off=!off; localStorage.setItem('fxOff',off?'1':'0'); label()};
    label(); document.body.appendChild(b);
    let m=null, shape=0, forms=[];
    addEventListener('mousemove',e=>{m={x:e.clientX,y:e.clientY}});
    const scatter=()=>{ if(!m)return; m=null; forms=[];
      for(const q of p){const a=R()*T,v=1.5+R()*2.5; q.vx=Math.cos(a)*v; q.vy=Math.sin(a)*v;} };
    document.addEventListener('mouseout',e=>{if(!e.relatedTarget)scatter()});
    addEventListener('blur',scatter);
    const p=Array.from({length:900},(_,i)=>({x:R()*innerWidth,y:R()*innerHeight,vx:R()-.5,vy:R()-.5,c:col[i%5],icon:i%37===0?i%iconImages.length:-1}));
    // each shape = a set of strokes (lists of points); dots travel to points along them
    const curve=(n,f)=>Array.from({length:n},(_,i)=>f(i/(n-1)));
    function strokes(k,t){
      const w=Math.sin(t/300);
      if(k===0){ const f=.75+.25*w, out=[curve(10,u=>[0,-45+90*u])];
        for(const s of [-1,1]){
          out.push(curve(24,u=>[s*f*(6+125*Math.sin(u*Math.PI)), -35-60*Math.sin(u*T*.5)*Math.sin(u*Math.PI)+38*u]));
          out.push(curve(18,u=>[s*f*(6+85*Math.sin(u*Math.PI)), 5+75*Math.sin(u*Math.PI*.8)-5*u]));
          out.push(curve(7,u=>[s*30*u, -45-40*u+12*u*u])); }
        return out; }
      if(k===1){ const out=[curve(18,u=>[22*Math.cos(u*T), 18+28*Math.sin(u*T)]),
          curve(12,u=>[13*Math.cos(u*T), -22+13*Math.sin(u*T)])];
        for(const s of [-1,1]) for(let n=0;n<4;n++){ const g=Math.sin(t/220+n*1.7)*8, y=-20+n*13;
          out.push([...curve(5,u=>[s*(14+56*u), y+(n*22-48)*u+g*u]),
                    ...curve(5,u=>[s*(70+32*u), y+(n*22-48)+g+(n*14-8)*u+18*u])]); }
        return out; }
      const body=u=>[150-300*u, 34*Math.sin(u*9-t/220)];
      return [-1,1].map(s=>curve(60,u=>{const q=body(u); return [q[0], q[1]+s*14*(1-u*.7)]}));
    }
    (function draw(t=0){
      if(!off){ c.style.display='block'; }
      x.clearRect(0,0,c.width,c.height);
      const fx=window.__fx||{results:false};
      if(off){ c.style.display='none'; forms=[]; requestAnimationFrame(draw); return; }
      let goal=[], links=[];
      if(m){
        // a new shape starts wherever the pointer is away from the existing ones
        const near=forms.find(f=>Math.hypot(f.x-m.x,f.y-m.y)<260);
        if(near) near.born=Math.max(near.born,t-9000);
        else { forms.push({x:m.x,y:m.y,k:shape,born:t}); shape=(shape+1)%3; if(forms.length>4)forms.shift(); }
      }
      forms=forms.filter(f=>t-f.born<14000);
      for(const f of forms) for(const st of strokes(f.k,t)) st.forEach((pt,i)=>{
        if(i)links.push([goal.length-1,goal.length]); goal.push([f.x+pt[0],f.y+pt[1]]); });
      // dots keep their target; unfilled targets take the nearest free dot
      for(const q of p){ if(q.at>=0&&q.at<goal.length&&!goal[q.at].dot) goal[q.at].dot=q; else q.at=-1; }
      const free=p.filter(q=>q.at<0);
      goal.forEach((g,i)=>{ if(g.dot)return; let b=-1,bd=1e12;
        for(let j=0;j<free.length;j++){const d=(free[j].x-g[0])**2+(free[j].y-g[1])**2; if(d<bd){bd=d;b=j;}}
        if(b>=0){const q=free[b]; q.at=i; g.dot=q; free[b]=free[free.length-1]; free.pop();} });
      for(const q of p){
        const g=q.at>=0&&goal[q.at];
        if(g){ q.vx=(q.vx+(g[0]-q.x)*.004)*.9; q.vy=(q.vy+(g[1]-q.y)*.004)*.9; }
        else { q.vx+=(R()-.5)*.05; q.vy+=(R()-.5)*.05;
          const E=140;
          if(q.x<E)q.vx+=.03; if(q.x>c.width-E)q.vx-=.03; if(q.y<E)q.vy+=.03; if(q.y>c.height-E)q.vy-=.03;
          const v=Math.hypot(q.vx,q.vy); if(v>.8){q.vx*=.97;q.vy*=.97;}
          if(q.x<0||q.x>c.width){q.vx*=-1;q.x=Math.max(0,Math.min(c.width,q.x));}
          if(q.y<0||q.y>c.height){q.vy*=-1;q.y=Math.max(0,Math.min(c.height,q.y));} }
        q.x+=q.vx; q.y+=q.vy;
        const icon=q.icon>=0?iconImages[q.icon]:null;
        if(icon&&icon.complete&&icon.naturalWidth){
          const s=20;
          x.globalAlpha=.9;
          x.drawImage(icon,q.x-s/2,q.y-s/2,s,s);
        }else{
          x.globalAlpha=.75; x.fillStyle=q.c; x.beginPath(); x.arc(q.x,q.y,2.4,0,T); x.fill();
        }
      }
      const network=p.filter((_,i)=>i%4===0);
      for(let i=0;i<network.length;i++){
        for(let j=i+1;j<network.length;j++){
          const a=network[i],b=network[j],dx=a.x-b.x,dy=a.y-b.y,d=Math.hypot(dx,dy);
          if(d<90){
            x.globalAlpha=.16*(1-d/90);
            x.strokeStyle=a.c;
            x.beginPath();x.moveTo(a.x,a.y);x.lineTo(b.x,b.y);x.stroke();
          }
        }
      }
      x.lineWidth=1;
      for(const [a,b] of links){const u=goal[a].dot,v=goal[b].dot; if(!u||!v)continue;
        const d=Math.hypot(u.x-v.x,u.y-v.y); if(d>70)continue;
        x.globalAlpha=.6*(1-d/70); x.strokeStyle=u.c; x.beginPath(); x.moveTo(u.x,u.y); x.lineTo(v.x,v.y); x.stroke();}
      const box=fx.results&&document.querySelector('[data-testid="stMainBlockContainer"]');
      if(box){const r=box.getBoundingClientRect(); x.clearRect(r.left,r.top,r.width,r.height);}
      requestAnimationFrame(draw);
    })();
  })();}catch(e){const c=document.getElementById('fx-canvas');if(c)c.style.display='none';}`;
  doc.body.appendChild(s);
}
</script>"""
_particle_script = _particle_script.replace("__PARTICLE_ICONS__", json.dumps(_particle_icons))
st.iframe(_particle_script, height=1)


# =========================================================
# Logo
# =========================================================


logo_col, title_col, tower_col = st.columns([1, 5, 1], vertical_alignment="center")
with logo_col:
    if get_logo_image():
        st.image(get_logo_image(), width=130)
with title_col:
    st.title("RAN Physical Parameter Audit")
    st.caption("2G / 4G / 5G • Orientation • Antenna Inventory • Live-Cell Cross-Check")
with tower_col:
    st.markdown(f'<img src="{tower_img()}" width="90" alt="tower">', unsafe_allow_html=True)


# =========================================================
# Constants
# =========================================================
_2G_LETTER_BAND_FALLBACK = {
    "A": "900", "B": "900", "C": "900", "G": "900", "H": "900",
    "D": "1800", "E": "1800", "F": "1800", "I": "1800", "J": "1800",
}
_2G_LETTER_TO_PARENT = {"D": "A", "E": "B", "F": "C", "I": "G", "J": "H"}
METRIC_COL = {"Azimuth": "Antenna Azimuth", "Tilt": "Total Tilt", "Height": "AntennaMidHight_m"}
RESULT_SCHEMA_VERSION = "v19.0"

_DISK_CACHE = Path.home() / ".orientation_cache"
_RESULT_CACHE = _DISK_CACHE / f"last_result_{RESULT_SCHEMA_VERSION}_{Path(globals().get('__file__', 'dashboard.py')).stem}.pkl"


def _load_result_from_disk():
    try:
        with _RESULT_CACHE.open("rb") as f:
            result = pickle.load(f)
        required = {"matrix", "combined", "downloads"}
        if isinstance(result, dict) and result.get("_schema_version") == RESULT_SCHEMA_VERSION and required.issubset(result):
            return result
    except Exception:
        pass
    return None


def _save_result_to_disk(result):
    tmp = _RESULT_CACHE.with_suffix(".tmp")
    try:
        _DISK_CACHE.mkdir(parents=True, exist_ok=True)
        with tmp.open("wb") as f:
            pickle.dump(result, f, pickle.HIGHEST_PROTOCOL)
        os.replace(tmp, _RESULT_CACHE)
    except Exception:
        try:
            tmp.unlink(missing_ok=True)
        except Exception:
            pass

_CSV_ENCODINGS = ["utf-8-sig", "utf-8", "cp1252", "latin-1", "utf-16"]
_CSV_DELIMS = ["\t", ",", ";"]


# =========================================================
# Core helpers
# =========================================================
def get_current_result():
    result = st.session_state.get("result")
    if result is None:
        result = _load_result_from_disk()
        if result is not None:
            st.session_state["result"] = result
    if result is not None and result.get("_schema_version") != RESULT_SCHEMA_VERSION:
        st.session_state["result"] = None
        return None
    return result


def circular_diff(a, b):
    if pd.isna(a) or pd.isna(b):
        return np.nan
    diff = abs(float(a) - float(b)) % 360
    return min(diff, 360 - diff)


def band_prefix_allowed(tech, prefix):
    if prefix == "N26":
        return tech == "5G"
    if prefix == "L26":
        return tech == "4G"
    return True


def has_scalar_value(value):
    return pd.notna(value) and (not isinstance(value, str) or bool(value.strip()))


class _NamedBytesIO(io.BytesIO):
    def __init__(self, name, data):
        super().__init__(data)
        self.name = name


def _read_csv_flexible(f, **kwargs):
    requested_encoding = kwargs.pop("encoding", None)
    encodings = [requested_encoding] if requested_encoding else _CSV_ENCODINGS
    last_error = None
    for encoding in encodings:
        for delim in _CSV_DELIMS:
            f.seek(0)
            try:
                df = pd.read_csv(f, sep=delim, encoding=encoding, low_memory=False, **kwargs)
                if delim != "," and df.shape[1] == 1:
                    continue
                return df
            except Exception as exc:
                last_error = exc
    f.seek(0)
    if last_error is not None:
        raise last_error
    return pd.read_csv(f, sep=",", low_memory=False, **kwargs)


def _read_excel(f, **kwargs):
    """calamine (pip install python-calamine) reads much faster than openpyxl; fall back if missing."""
    try:
        return pd.read_excel(f, engine="calamine", **kwargs)
    except Exception:
        f.seek(0)
        return pd.read_excel(f, **kwargs)


def _read_table(f):
    f.seek(0)
    name = f.name.lower()
    if name.endswith(".csv") or name.endswith(".txt"):
        df = _read_csv_flexible(f)
    else:
        df = _read_excel(f)
    f.seek(0)
    return df


def _session_cache(name):
    if name not in st.session_state:
        st.session_state[name] = {}
    return st.session_state[name]


def _file_key(file_obj):
    size = getattr(file_obj, "size", None)
    if size is None:
        size = len(file_obj.getvalue())
    return file_obj.name, size




def _disk_cached(file_obj, tag, build):
    """Parsed tables are kept on disk (keyed by file content), so a refresh or restart stays fast."""
    path = _DISK_CACHE / f"{hashlib.md5(file_obj.getvalue()).hexdigest()}_{tag}_v1.pkl"
    try:
        return pd.read_pickle(path)
    except Exception:
        pass
    df = build()
    try:
        _DISK_CACHE.mkdir(exist_ok=True)
        df.to_pickle(path)
    except Exception:
        pass
    return df


def get_cached_raw_dump(file_obj):
    cache = _session_cache("orientation_raw_dump_cache")
    key = _file_key(file_obj)
    if key not in cache:
        df = _disk_cached(file_obj, "raw", lambda: _read_table(_NamedBytesIO(file_obj.name, file_obj.getvalue())))
        df.columns = [str(c).strip() for c in df.columns]
        cache[key] = df
    return cache[key]


def normalize_dump(raw_df, tech):
    df = raw_df.copy()
    if "Last Updated Date" in df.columns:
        df["Last Updated Date"] = pd.to_datetime(df["Last Updated Date"], errors="coerce")
    else:
        df["Last Updated Date"] = pd.NaT
    df["Technology"] = tech
    if "Site Code" in df.columns:
        df["Site Code"] = df["Site Code"].astype(str).str.strip().str.upper()
    return df


def get_cached_normalized_dump(file_obj, tech):
    cache = _session_cache("orientation_normalized_dump_cache")
    key = (*_file_key(file_obj), tech)
    if key not in cache:
        cache[key] = normalize_dump(get_cached_raw_dump(file_obj), tech)
    return cache[key]


# =========================================================
# Unified site code extraction
# =========================================================
SITE_COLUMN_CANDIDATES = [
    "Site Code", "Site", "BTS Name", "BTS", "eNodeB Name", "eNodeB",
    "gNodeB Name", "gNodeB", "BTS Code", "Site Code / BTS",
    "ENODEBNAME", "GNODEBNAME", "SITECODE", "BTSNAME",
]

def _extract_site_series(df):
    for cand in SITE_COLUMN_CANDIDATES:
        if cand in df.columns:
            return df[cand].fillna("").astype(str).str.strip().str.upper()
    cols_lower = {str(c).strip().lower(): c for c in df.columns}
    for cand in SITE_COLUMN_CANDIDATES:
        if cand.lower() in cols_lower:
            real = cols_lower[cand.lower()]
            return df[real].fillna("").astype(str).str.strip().str.upper()
    return None


def get_available_sites(*files):
    """Returns (sorted_sites, sources). FULL list, NO cap."""
    cache = _session_cache("orientation_sites_cache")
    cache_key = tuple(_file_key(f) if f is not None else None for f in files)
    if cache_key in cache:
        return cache[cache_key]

    sites = set()
    sources = {}
    labels = ["2G Dump", "4G Dump", "5G Dump", "Site Tracker"]
    for label, file_obj in zip(labels, files):
        if file_obj is None:
            continue
        try:
            df = get_cached_raw_dump(file_obj)
        except Exception as exc:
            sources[label] = f"⚠ read error: {exc}"
            continue
        series = _extract_site_series(df)
        if series is None:
            sources[label] = 0
            continue
        found = set(series[series != ""].unique().tolist()) - {"NAN"}
        sources[label] = len(found)
        sites.update(found)

    result = (sorted(sites), sources)
    cache[cache_key] = result
    return result


def load_and_normalize(file_obj, tech):
    return get_cached_normalized_dump(file_obj, tech)


def validate_required_columns(file_obj, tech, include_az, include_tilt, include_height):
    problems = []
    if file_obj is None:
        return problems
    try:
        df = get_cached_raw_dump(file_obj)
    except Exception as exc:
        return [f"{tech}: could not read file — {exc}"]
    if "Cell Name" not in df.columns:
        problems.append(f"{tech}: 'Cell Name' column missing")
    if "Site Code" not in df.columns:
        problems.append(f"{tech}: 'Site Code' column missing")
    if include_az and "Antenna Azimuth" not in df.columns:
        problems.append(f"{tech}: Azimuth check needs the 'Antenna Azimuth' column")
    if include_height and "AntennaMidHight_m" not in df.columns:
        problems.append(f"{tech}: Height check needs the 'AntennaMidHight_m' column")
    if include_tilt:
        has_total = "Total Tilt" in df.columns
        has_em = ("E tilt" in df.columns and "M tilt" in df.columns)
        if not (has_total or has_em):
            problems.append(f"{tech}: Tilt check needs 'Total Tilt' or 'E tilt' + 'M tilt'")
    return problems


# =========================================================
# Parsing
# =========================================================
def parse_dump(df, tech):
    if df.empty or "Cell Name" not in df.columns:
        return pd.DataFrame({c: pd.Series(dtype=object) for c in ["Sector", "Band_Clean", "Carrier"]})

    cell = df["Cell Name"].fillna("").astype(str).str.strip().str.upper()
    sector = pd.Series(np.nan, index=df.index, dtype=object)
    band = pd.Series(np.nan, index=df.index, dtype=object)
    carrier = pd.Series(np.nan, index=df.index, dtype=object)
    band_text = (
        df["Band"].fillna("").astype(str).str.upper()
        if "Band" in df.columns
        else pd.Series("", index=df.index, dtype=object)
    )

    m = cell.str.extract(r"([LN])26([A-C])([1-4])$")
    mask = m[0].notna() & m[0].map(lambda p: band_prefix_allowed(tech, p))
    sector.loc[mask] = m.loc[mask, 1]
    band.loc[mask] = "2600"
    carrier.loc[mask] = pd.to_numeric(m.loc[mask, 2], errors="coerce")

    m = cell.str.extract(r"(L09|L21|L26|L18|G09|G18|N26)([A-Z])$")
    mask = m[0].notna() & sector.isna() & m[0].map(lambda p: band_prefix_allowed(tech, p))
    sector.loc[mask] = m.loc[mask, 1]
    band.loc[mask] = m.loc[mask, 0].map({
        "L09": "900", "L21": "2100", "L26": "2600", "L18": "1800",
        "G09": "900", "G18": "1800", "N26": "2600",
    })

    m = cell.str.extract(r"(L[A-C])$")
    mask = m[0].notna() & sector.isna()
    sector.loc[mask] = cell.loc[mask].str[-1]
    band.loc[mask] = "1800"

    if tech == "2G":
        last = cell.str.extract(r"([A-Z])$")[0]
        mask = last.notna() & sector.isna()
        sector.loc[mask] = last.loc[mask].map(_2G_LETTER_TO_PARENT).fillna(last.loc[mask])
        b900 = band_text.str.contains("900", regex=False)
        b1800 = band_text.str.contains("1800", regex=False)
        m900 = mask & band.isna() & b900
        band.loc[m900] = "900"
        m1800 = mask & band.isna() & b1800
        band.loc[m1800] = "1800"
        fb = last.map(_2G_LETTER_BAND_FALLBACK)
        mfb = mask & band.isna()
        band.loc[mfb] = fb.loc[mfb]

    last = cell.str.extract(r"([A-Z])$")[0]
    mask = last.notna() & sector.isna()
    sector.loc[mask] = last.loc[mask]
    for pattern, value in [
        (r"900|L09", "900"),
        (r"2100|L21", "2100"),
        (r"2600", "2600"),
        (r"L26", "2600"),
        (r"N26", "2600"),
        (r"1800|L18", "1800"),
    ]:
        if pattern == "L26" and tech != "4G":
            continue
        if pattern == "N26" and tech != "5G":
            continue
        bm = mask & band.isna() & band_text.str.contains(pattern, regex=True, na=False)
        band.loc[bm] = value

    if tech in {"4G", "5G"}:
        cm = (band == "2600") & carrier.notna()
        band.loc[cm] = [f"{b}_C{int(n)}" for b, n in zip(band.loc[cm], carrier.loc[cm])]

    return pd.DataFrame({"Sector": sector, "Band_Clean": band, "Carrier": carrier}, index=df.index)


def clean_dump(raw_df, tech):
    df = raw_df.copy()
    if "Last Updated Date" not in df.columns:
        df["Last Updated Date"] = pd.NaT
    if "Technology" not in df.columns:
        df["Technology"] = tech
    if "Cell Name" not in df.columns or "Site Code" not in df.columns:
        for col in ["Site Code", "Sector", "Band_Clean", "Carrier"]:
            if col not in df.columns:
                df[col] = pd.Series(dtype=object)
        return df.iloc[0:0].copy()

    if "Cell Dismantle Status" in df.columns:
        dis = df["Cell Dismantle Status"].fillna("").astype(str).str.upper().str.contains("DISMANTLE")
        df = df[~dis]

    parsed = parse_dump(df, tech)
    df["Sector"] = parsed["Sector"]
    df["Band_Clean"] = parsed["Band_Clean"]
    df["Carrier"] = parsed["Carrier"]
    df = df[df["Sector"].notna()].copy()

    if tech == "4G" and not df.empty:
        c26 = df[df["Carrier"].notna() & df["Band_Clean"].astype(str).str.startswith("2600")]
        if not c26.empty:
            sets = c26.groupby("Site Code")["Carrier"].apply(lambda v: set(v.astype(int)))
            discard = {s for s, c in sets.items() if {1, 2, 3, 4}.issubset(c)}
            plain = df["Site Code"].isin(discard) & (df["Band_Clean"].astype(str) == "2600")
            df = df[~plain]

    dedup_subset = ["Cell Name", "Band"] if "Band" in df.columns else ["Cell Name"]
    df = df.sort_values("Last Updated Date", ascending=False).drop_duplicates(subset=dedup_subset, keep="first")

    for col in ["Antenna Azimuth", "AntennaMidHight_m", "Total Tilt", "E tilt", "M tilt"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    if "Total Tilt" not in df.columns or df["Total Tilt"].isna().all():
        if "E tilt" in df.columns and "M tilt" in df.columns:
            df["Total Tilt"] = df["E tilt"].fillna(0) + df["M tilt"].fillna(0)

    return df


# =========================================================
# OPTIMIZATION: clean once (__ALL__), then fast site filter
# =========================================================
def get_cleaned_dump_cached(file_obj, raw_df, tech, site_filter):
    if site_filter and "Site Code" in raw_df.columns:
        sf = {str(s).strip().upper() for s in site_filter}
        return clean_dump(raw_df[raw_df["Site Code"].isin(sf)], tech)
    cache = _session_cache("orientation_clean_dump_cache")
    key_all = (*_file_key(file_obj), tech, "__ALL__")
    if key_all not in cache:
        cache[key_all] = clean_dump(raw_df, tech)
    return cache[key_all]


# =========================================================
# Matrix (A->Z)
# =========================================================
def build_matrix(combined):
    if combined.empty:
        return pd.DataFrame(columns=["Site Code", "Sec Name"])
    keys = ["Site Code", "Sector"]
    d = combined.copy()
    if "Antenna Model" not in d.columns:
        d["Antenna Model"] = None
    names = {"Antenna Azimuth": "Azimuth", "Total Tilt": "Tilt", "AntennaMidHight_m": "Height",
             "Antenna Model": "AntennaModel", "Last Updated Date": "LastUpdate"}
    matrix = d[keys].dropna().drop_duplicates().set_index(keys).sort_index()
    band_rows = d[d["Band_Clean"].notna()]
    if not band_rows.empty:
        g = band_rows.groupby(keys + ["Technology", "Band_Clean"])
        agg = g[list(names)[:4]].first()
        agg["Last Updated Date"] = g["Last Updated Date"].max()
        wide = agg.rename(columns=names).unstack(["Technology", "Band_Clean"])
        wide.columns = [f"{t}_{b}_{m}" for m, t, b in wide.columns]
        matrix = matrix.join(wide)
    matrix = matrix.reset_index()
    matrix.insert(1, "Sec Name", matrix["Site Code"].astype(str).str.strip().str.upper()
                  + matrix.pop("Sector").astype(str).str.strip().str.upper())
    matrix = matrix.sort_values(["Site Code", "Sec Name"]).reset_index(drop=True)

    preferred = ["Site Code", "Sec Name"]
    metric_order = {n: i for i, n in enumerate(["Azimuth", "Tilt", "Height", "AntennaModel", "LastUpdate"])}
    for tech in ["2G", "4G", "5G"]:
        for band in ["900", "1800", "2100", "2600"]:
            cols = [c for c in matrix.columns if c.startswith(f"{tech}_{band}_")]
            cols.sort(key=lambda c: (metric_order.get(c.rsplit("_", 1)[-1], 99), c))
            preferred.extend(cols)
    other = [c for c in matrix.columns if c not in preferred]
    return matrix[preferred + other]


def filter_matrix_metrics(matrix, include_az, include_tilt, include_height):
    excluded = []
    if not include_az: excluded.append("Azimuth")
    if not include_tilt: excluded.append("Tilt")
    if not include_height: excluded.append("Height")
    if not excluded:
        return matrix
    return matrix[[c for c in matrix.columns if not any(c.endswith(f"_{m}") for m in excluded)]]


def extract_metric_matrix(matrix, metric):
    cols = [c for c in matrix.columns if c.endswith(f"_{metric}")]
    if not cols:
        return matrix.iloc[0:0]
    id_cols = [c for c in ["Site Code", "Sec Name"] if c in matrix.columns]
    return matrix[id_cols + cols]


# =========================================================
# Discrepancies
# =========================================================
def _by_site_sector(combined, label):
    """Same groups as groupby(Site, Sector), reporting how many sites are done on the way."""
    progress, started = _Progress.current, time.perf_counter()
    total, done, last = combined["Site Code"].nunique(), 0, None
    for key, group in combined.groupby(["Site Code", "Sector"]):
        if key[0] != last:
            if progress and last is not None:
                done += 1
                if done % 100 == 0:
                    progress.sites_done(label, done, total, started)
            last = key[0]
        yield key, group
    if progress and total:
        progress.sites_done(label, total, total, started)


def find_discrepancies(combined, az_th=0.0, tilt_th=0.0, height_th=0.0,
                       include_azimuth=True, include_tilt=True, include_height=True):
    az_rows, tilt_rows, height_rows = [], [], []
    if combined.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    cols = ["Antenna Azimuth", "Total Tilt", "AntennaMidHight_m"]
    agg = combined.groupby(["Site Code", "Sector", "Technology", "Band_Clean"])[cols].first()
    sectors = {}
    for site, sector, tech, band, az, tilt, height in agg.reset_index().itertuples(index=False, name=None):
        sectors.setdefault((site, sector), []).append((tech, band, az, tilt, height))

    progress, started = _Progress.current, time.perf_counter()
    total, done, last = combined["Site Code"].nunique(), 0, None
    for (site, sector), items in sectors.items():
        if progress and site != last:
            last, done = site, done + 1
            if done % 500 == 0:
                progress.sites_done("Discrepancy check", done, total, started)
        sec_name = f"{str(site).strip().upper()}{str(sector).strip().upper()}"
        for i in range(len(items)):
            for j in range(i + 1, len(items)):
                t1, b1, az1, tl1, ht1 = items[i]
                t2, b2, az2, tl2, ht2 = items[j]
                label1, label2 = f"{t1}-{b1}", f"{t2}-{b2}"

                if include_azimuth:
                    if pd.notna(az1) and pd.notna(az2):
                        d = circular_diff(az1, az2)
                        if d > az_th:
                            az_rows.append({
                                "Site Code": site, "Sec Name": sec_name, "Sector": sector,
                                "Band1": label1, "Azimuth1": az1,
                                "Band2": label2, "Azimuth2": az2,
                                "Difference_deg": round(d, 1),
                                "Severity": "High" if d >= 15 else "Medium",
                            })
                if include_tilt:
                    if pd.notna(tl1) and pd.notna(tl2):
                        d = abs(tl1 - tl2)
                        if d > tilt_th:
                            tilt_rows.append({
                                "Site Code": site, "Sec Name": sec_name, "Sector": sector,
                                "Band1": label1, "Tilt1": tl1,
                                "Band2": label2, "Tilt2": tl2,
                                "Difference_deg": round(d, 1), "Severity": "Medium",
                            })
                if include_height:
                    if pd.notna(ht1) and pd.notna(ht2):
                        d = abs(ht1 - ht2)
                        if d > height_th:
                            height_rows.append({
                                "Site Code": site, "Sec Name": sec_name, "Sector": sector,
                                "Band1": label1, "Height1_m": ht1,
                                "Band2": label2, "Height2_m": ht2,
                                "Difference_m": round(d, 1), "Severity": "Low",
                            })

    def _sorted(df):
        if df.empty:
            return df
        return df.sort_values(["Site Code", "Sec Name"]).reset_index(drop=True)

    return _sorted(pd.DataFrame(az_rows)), _sorted(pd.DataFrame(tilt_rows)), _sorted(pd.DataFrame(height_rows))


def summary_band_key(tech, band):
    b = str(band)
    if tech == "2G":
        if b.startswith("900"): return "G900"
        if b.startswith("1800"): return "G1800"
    elif tech == "4G":
        if b.startswith("900"): return "L900"
        if b.startswith("1800"): return "L1800"
        if b.startswith("2100"): return "L2100"
        if b.startswith("2600"): return "L2600"
    elif tech == "5G" and b.startswith("2600"):
        return "N2600"
    return None


def summary_pair_counts(diff_df):
    cols = ["G900", "G1800", "L900", "L1800", "L2100", "L2600", "N2600"]
    counts = {c: 0 for c in cols}
    if diff_df.empty:
        return counts
    for _, row in diff_df.iterrows():
        involved = set()
        for c in ["Band1", "Band2"]:
            tech, band = str(row[c]).split("-", 1)
            k = summary_band_key(tech, band)
            if k: involved.add(k)
        for k in involved:
            counts[k] += 1
    return counts


def combined_band_mask(combined, band_column):
    tech = {"G": "2G", "L": "4G", "N": "5G"}[band_column[0]]
    band = band_column[1:]
    return (
        (combined["Technology"] == tech)
        & combined["Band_Clean"].astype(str).str.match(rf"^{re.escape(band)}(?:_|$)")
    )


# =========================================================
# Active Cells — Physical vs Live comparison (side by side)
# =========================================================
def _uniq_cells_in(df):
    if df is None or df.empty:
        return 0
    if "Cell Name" in df.columns:
        return int(df["Cell Name"].astype(str).str.strip().str.upper().nunique())
    return int(len(df))


def build_active_cell_breakdown(combined, live_files=None, site_filter=None):
    """
    Three rows: Physical Dump, Live Cells, Difference.
    Columns: 2G, 4G, 4G L18, 4G L21, 4G L26, 4G L09, 5G.
    """
    cols = ["2G", "4G", "4G L18", "4G L21", "4G L26", "4G L09", "5G"]

    # Physical (cleaned, non-dismantled) counts
    t2 = combined[combined["Technology"] == "2G"]
    t4 = combined[combined["Technology"] == "4G"]
    t5 = combined[combined["Technology"] == "5G"]

    phys_row = {
        "2G": _uniq_cells_in(t2),
        "4G": _uniq_cells_in(t4),
        "4G L18": _uniq_cells_in(t4[combined_band_mask(t4, "L1800")]),
        "4G L21": _uniq_cells_in(t4[combined_band_mask(t4, "L2100")]),
        "4G L26": _uniq_cells_in(t4[combined_band_mask(t4, "L2600")]),
        "4G L09": _uniq_cells_in(t4[combined_band_mask(t4, "L900")]),
        "5G": _uniq_cells_in(t5),
    }

    # Live counts (from live_files)
    live_row = {c: 0 for c in cols}
    if live_files:
        for tech, lf in live_files.items():
            if lf is None:
                continue
            ldf = get_cached_live_df(lf)
            cc = _find_col(ldf, "Cell Name")
            sc = _find_col(ldf, "Live Cell Status") or _find_col(ldf, "activ") or _find_col(ldf, "status")
            if cc is None or sc is None:
                continue
            if site_filter:
                sf = {str(x).strip().upper() for x in site_filter}
                mine = combined.loc[combined["Technology"] == tech, "Cell Name"].astype(str).str.strip().str.upper()
                keep = ldf[cc].astype(str).str.strip().str.upper().isin(set(mine))
                if "__site_code" in ldf.columns:
                    keep |= ldf["__site_code"].isin(sf)
                ldf = ldf[keep]
            mask = ldf[sc].apply(_is_active_live_status)
            active = ldf.loc[mask, cc].dropna().astype(str).str.strip().str.upper()
            if tech == "2G":
                live_row["2G"] = int(active.nunique())
            elif tech == "4G":
                live_row["4G"] = int(active.nunique())
                # Per-band via cell-name parsing
                parsed = parse_dump(pd.DataFrame({"Cell Name": active}), "4G")
                tmp = pd.DataFrame({"Cell": active.values, "Band_Clean": parsed["Band_Clean"].values})
                for label, band in [
                    ("4G L18", "1800"), ("4G L21", "2100"),
                    ("4G L26", "2600"), ("4G L09", "900"),
                ]:
                    m = tmp["Band_Clean"].astype(str).str.startswith(band)
                    live_row[label] = int(tmp.loc[m, "Cell"].nunique())
            elif tech == "5G":
                live_row["5G"] = int(active.nunique())

    diff_row = {c: phys_row[c] - live_row[c] for c in cols}

    df = pd.DataFrame([
        {"Metric": "Physical Dump", **phys_row},
        {"Metric": "Live Cells", **live_row},
        {"Metric": "Difference (Physical - Live)", **diff_row},
    ], columns=["Metric"] + cols)
    return df


def build_band_summary(combined, matrix, az_df, tilt_df, height_df,
                       include_az, include_tilt, include_height):
    cols = ["G900", "G1800", "L900", "L1800", "L2100", "L2600", "N2600"]
    rows = []

    def add_row(metric, count, band_counts):
        r = {"Metric": metric, "Count": int(count)}
        r.update({c: int(band_counts.get(c, 0)) for c in cols})
        rows.append(r)

    site_c, sector_c, cell_c = {}, {}, {}
    for c in cols:
        m = combined_band_mask(combined, c)
        site_c[c] = combined.loc[m, "Site Code"].nunique()
        sector_c[c] = combined.loc[m, ["Site Code", "Sector"]].drop_duplicates().shape[0]
        cell_c[c] = _uniq_cells_in(combined[m])

    add_row("Total Sites", matrix["Site Code"].nunique(), site_c)
    add_row("Total Sectors", len(matrix), sector_c)
    add_row("Active Cells", _uniq_cells_in(combined), cell_c)
    if include_az: add_row("Azimuth Discrepancies", len(az_df), summary_pair_counts(az_df))
    if include_tilt: add_row("Tilt Discrepancies", len(tilt_df), summary_pair_counts(tilt_df))
    if include_height: add_row("Height Discrepancies", len(height_df), summary_pair_counts(height_df))

    return pd.DataFrame(rows, columns=["Metric", "Count"] + cols)


def filter_matrix_to_mismatched(metric_matrix, diff_df):
    if diff_df.empty or "Sec Name" not in metric_matrix.columns:
        return metric_matrix.iloc[0:0]
    keys = set(diff_df["Sec Name"].astype(str))
    return metric_matrix[metric_matrix["Sec Name"].astype(str).isin(keys)]


# =========================================================
# Top-10 sectors
# =========================================================
def build_top_sectors_columnwise(az_df, tilt_df, height_df, top_n=10):
    frames = []
    for name, df in [("Azimuth", az_df), ("Tilt", tilt_df), ("Height", height_df)]:
        if df is not None and not df.empty and "Sec Name" in df.columns:
            frames.append(df.groupby("Sec Name").size().reset_index(name=name))
    if not frames:
        return pd.DataFrame()
    merged = frames[0]
    for f in frames[1:]:
        merged = merged.merge(f, on="Sec Name", how="outer").fillna(0)
    for c in ["Azimuth", "Tilt", "Height"]:
        if c not in merged.columns:
            merged[c] = 0
    merged["Total"] = merged[["Azimuth", "Tilt", "Height"]].sum(axis=1)
    top = merged.sort_values(["Total", "Sec Name"], ascending=[False, True]).head(top_n).reset_index(drop=True)
    return top[["Sec Name", "Azimuth", "Tilt", "Height", "Total"]]


# =========================================================
# Antenna Inventory
# =========================================================
def build_antenna_summary(combined, active_live_cells=None):
    diag = []
    if "Antenna Model" not in combined.columns:
        diag.append(f"No 'Antenna Model' column in combined dump (total columns: {len(combined.columns)})")
        return pd.DataFrame(), pd.DataFrame(), diag

    valid = combined.copy()
    total_before = len(valid)

    if active_live_cells:
        def is_live(row):
            tech = row.get("Technology")
            if tech not in active_live_cells:
                return True
            return str(row.get("Cell Name", "")).strip().upper() in active_live_cells[tech]
        valid = valid[[is_live(r) for r in valid[["Technology", "Cell Name"]].to_dict("records")]]
        diag.append(f"After live-active filter: {len(valid)}/{total_before} rows")

    if "Cell Dismantle Status" in valid.columns:
        dis = valid["Cell Dismantle Status"].fillna("").astype(str).str.upper().str.contains("DISMANTLE")
        valid = valid[~dis]
        diag.append(f"After removing dismantled: {len(valid)} rows")

    valid["Antenna Model"] = valid["Antenna Model"].fillna("").astype(str).str.strip()
    diag.append(f"Non-empty Antenna Model: {(valid['Antenna Model'] != '').sum()} rows")
    valid = valid[valid["Antenna Model"] != ""]

    if valid.empty:
        return pd.DataFrame(), pd.DataFrame(), diag

    units = valid.drop_duplicates(subset=["Site Code", "Sector", "Antenna Model"])
    diag.append(f"Unique (Site, Sector, Model) units: {len(units)}")

    sector_summary = (
        units.groupby(["Site Code", "Sector"])
        .agg(Unique_Antenna_Count=("Antenna Model", "nunique"),
             Antenna_Models=("Antenna Model", lambda x: ", ".join(sorted(set(x)))))
        .reset_index()
        .sort_values(["Site Code", "Sector"]).reset_index(drop=True)
    )
    antenna_list = (
        units.groupby("Antenna Model").size()
        .reset_index(name="Total_Count")
        .sort_values(["Total_Count", "Antenna Model"], ascending=[False, True]).reset_index(drop=True)
    )
    return sector_summary, antenna_list, diag


# =========================================================
# Live-cell reading
# =========================================================
def read_live_cell_file(f):
    f.seek(0)
    if f.name.lower().endswith(".csv"):
        raw = _read_csv_flexible(f, header=None, dtype=str)
    else:
        raw = _read_excel(f, header=None, dtype=str)
    f.seek(0)

    best_idx, best_score = 0, -1
    for i in range(min(10, len(raw))):
        row_vals = raw.iloc[i].fillna("").astype(str)
        non_empty = int((row_vals.str.strip() != "").sum())
        normalized = row_vals.str.upper().str.replace(r"[^A-Z0-9]", "", regex=True)
        has_cell = (
            normalized.isin(["CELLNAME", "CELL", "CELLID"]).any()
            or row_vals.str.contains("Cell Name", case=False, na=False).any()
        )
        score = (1000 if has_cell else 0) + non_empty
        if score > best_score:
            best_score = score
            best_idx = i

    header = raw.iloc[best_idx].fillna("").astype(str).str.strip().str.lstrip("*").str.strip()
    header_list, seen = [], {}
    for h in header.tolist():
        h = h or "Unnamed"
        if h in seen:
            seen[h] += 1
            header_list.append(f"{h}_{seen[h]}")
        else:
            seen[h] = 0
            header_list.append(h)

    data = raw.iloc[best_idx + 1:].copy()
    data.columns = header_list
    data = data.reset_index(drop=True).dropna(how="all")
    data.columns = [str(c).strip() for c in data.columns]

    rename = {}
    for col in data.columns:
        key = re.sub(r"[^A-Z0-9]", "", col.upper())
        if key in {"BSCNAME", "BSC"}:
            rename[col] = "BSC Name"
        elif key in {"CELLNAME", "CELL", "CELLID"}:
            rename[col] = "Cell Name"
        elif key in {"BTSNAME", "BTS", "SITECODE", "SITE", "ENODEBNAME", "ENODEB", "GNODEBNAME", "GNODEB"}:
            rename[col] = "BTS Name"
        elif key.startswith("ACTIV") or key in {
            "ACTSTATUS", "STATUS", "LIVESTATUS", "CELLACTIVESTATE",
            "CELLACTIVATIONSTATE", "ACTIVESTATE"
        }:
            rename[col] = "Live Cell Status"
    data = data.rename(columns=rename)

    if data.columns.duplicated().any():
        consolidated = {}
        for col in dict.fromkeys(data.columns):
            matches = data.loc[:, data.columns == col]
            matches = matches.replace(r"^\s*$", np.nan, regex=True)
            consolidated[col] = matches.bfill(axis=1).iloc[:, 0]
        data = pd.DataFrame(consolidated, index=data.index)

    if "Cell Name" in data.columns:
        rep = data["Cell Name"].fillna("").astype(str).str.strip().str.upper().isin(
            ["CELLNAME", "CELL NAME", "CELL"]
        )
        data = data[~rep]
        data = data[data["Cell Name"].notna()]

    site_series = _extract_site_series(data)
    if site_series is not None:
        data["__site_code"] = site_series
    else:
        data["__site_code"] = ""

    keep = ["Cell Name", "BTS Name", "BSC Name", "Live Cell Status", "__site_code"]
    keep_present = [c for c in keep if c in data.columns]
    return data[keep_present].reset_index(drop=True)


def get_cached_live_df(file_obj):
    cache = _session_cache("orientation_live_dump_cache")
    key = _file_key(file_obj)
    if key not in cache:
        cache[key] = _disk_cached(file_obj, "live", lambda: read_live_cell_file(file_obj))
    return cache[key]


def _normalize_live_status(v):
    return re.sub(r"[\s\-]+", "_", str(v).strip().upper())


def _is_active_live_status(v):
    return _normalize_live_status(v) in {
        "CELL_ACTIVE", "CELL_ACTIVATED", "ACTIVATED", "ACTIVE",
        "ACT_STATUS", "ACTIVE_STATUS", "ACTIVESTATUS",
        "A", "1", "TRUE", "YES", "ON",
    }


def _display_status(v):
    return "ACTIVE" if _is_active_live_status(v) else str(v).strip().upper()


def _find_col(df, keyword):
    kw = str(keyword).strip().lower()
    for c in df.columns:
        if str(c).strip().lower() == kw:
            return c
    for c in df.columns:
        if kw in str(c).lower():
            return c
    return None


def get_active_live_cells(live_files):
    out = {}
    for tech, lf in live_files.items():
        if lf is None:
            continue
        ldf = get_cached_live_df(lf)
        cc = _find_col(ldf, "Cell Name")
        sc = _find_col(ldf, "Live Cell Status") or _find_col(ldf, "activ") or _find_col(ldf, "status")
        if cc is None or sc is None:
            out[tech] = set()
            continue
        mask = ldf[sc].apply(_is_active_live_status)
        out[tech] = set(ldf.loc[mask, cc].dropna().astype(str).str.strip().str.upper())
    return out


def build_live_mismatch(raw_dumps_full, live_files, site_filter=None):
    rows = []
    diag = []
    cols = [
        "Technology", "Site Code", "Sector", "BTS Name", "BSC Name", "Cell Name",
        "Live Cell Status", "Physical Database Status", "Comment"
    ]
    sf = {str(s).strip().upper() for s in site_filter} if site_filter else None

    for tech, live_f in live_files.items():
        if live_f is None:
            diag.append(f"{tech}: no live file given")
            continue

        ldf = get_cached_live_df(live_f)
        diag.append(f"{tech}: live file has {len(ldf)} rows, columns={list(ldf.columns)[:12]}")

        cc = _find_col(ldf, "Cell Name")
        sc = _find_col(ldf, "Live Cell Status") or _find_col(ldf, "activ") or _find_col(ldf, "status")
        if cc is None:
            diag.append(f"{tech}: 'Cell Name' column not found in live file → skip")
            continue
        if sc is None:
            diag.append(f"{tech}: status column not found in live file → skip")
            continue

        lw = ldf.copy()
        lw["_cell_up"] = lw[cc].fillna("").astype(str).str.strip().str.upper()

        if sf and "__site_code" in lw.columns:
            lw = lw[lw["__site_code"].isin(sf)].copy()
        elif sf:
            lw["_site_guess"] = lw["_cell_up"].str[:7]
            lw = lw[lw["_site_guess"].isin(sf)].copy()

        diag.append(f"{tech}: {len(lw)} rows after site filter")

        active_mask = lw[sc].apply(_is_active_live_status)
        active_count = int(active_mask.sum())
        diag.append(f"{tech}: live active cells = {active_count} / {len(lw)}")

        live_work = lw[active_mask].copy()
        live_parsed = parse_dump(pd.DataFrame({"Cell Name": live_work["_cell_up"]}), tech)
        live_work["_sector"] = live_parsed["Sector"].values
        live_work["_sector"] = (
            live_work["_sector"].fillna(live_work["_cell_up"].str[-1])
            .astype(str).str.strip().str.upper()
        )
        if "__site_code" in live_work.columns:
            live_work["_site_code"] = live_work["__site_code"]
        else:
            live_work["_site_code"] = live_work["_cell_up"].str[:7]

        bts_col = _find_col(live_work, "BTS Name") or _find_col(live_work, "BTS") or _find_col(live_work, "Site")
        bsc_col = _find_col(live_work, "BSC Name") or _find_col(live_work, "BSC")

        dump = raw_dumps_full[tech].copy() if tech in raw_dumps_full else pd.DataFrame(
            columns=["Cell Name", "Last Updated Date", "Cell Dismantle Status"]
        )
        if "Cell Name" not in dump.columns:
            diag.append(f"{tech}: no 'Cell Name' in physical dump → skip")
            continue
        if "Last Updated Date" not in dump.columns:
            dump["Last Updated Date"] = pd.NaT
        dump["Cell Name"] = dump["Cell Name"].fillna("").astype(str).str.strip().str.upper()
        if "Site Code" not in dump.columns:
            dump["Site Code"] = dump["Cell Name"].str[:7]
        else:
            dump["Site Code"] = dump["Site Code"].fillna(dump["Cell Name"].str[:7])
        dump["Site Code"] = dump["Site Code"].astype(str).str.strip().str.upper()

        dparsed = parse_dump(dump, tech)
        dump["Sector"] = dparsed["Sector"]
        dump["Sector"] = (
            dump["Sector"].fillna(dump["Cell Name"].str[-1]).fillna("")
            .astype(str).str.strip().str.upper()
        )
        if "Cell Dismantle Status" not in dump.columns:
            dump["Cell Dismantle Status"] = ""
        dump["Physical Database Status"] = (
            dump["Cell Dismantle Status"].fillna("").astype(str).str.strip().str.upper()
            .replace("", "NOT SPECIFIED")
        )
        dump = dump.sort_values("Last Updated Date", ascending=False, na_position="last")

        dump_status = {}
        sector_status = {}
        for cell, site, sector, status in dump[
            ["Cell Name", "Site Code", "Sector", "Physical Database Status"]
        ].itertuples(index=False, name=None):
            dump_status.setdefault(cell, status)
            sector_status.setdefault((site, sector), status)

        phys = live_work["_cell_up"].map(dump_status).fillna("NOT FOUND IN PHYSICAL DUMP")

        live_work["_phys"] = phys
        live_work["_live"] = live_work[sc].apply(_display_status)

        is_mm = (
            live_work["_phys"].astype(str).str.contains("DISMANTLE")
            | (live_work["_phys"] == "NOT FOUND IN PHYSICAL DUMP")
        )
        mm = live_work[is_mm]
        diag.append(f"{tech}: total mismatch = {len(mm)}")
        for d in mm.to_dict("records"):
            ps = d["_phys"]
            comment = (
                "Live cell is active but physical dump marks it dismantled."
                if "DISMANTLE" in str(ps)
                else "Live cell is active but is missing from physical dump."
            )
            rows.append({
                "Technology": tech,
                "Site Code": d["_site_code"],
                "Sector": d["_sector"],
                "BTS Name": str(d.get(bts_col, "")).strip() if bts_col else "",
                "BSC Name": str(d.get(bsc_col, "")).strip() if bsc_col else "",
                "Cell Name": d["_cell_up"],
                "Live Cell Status": d["_live"],
                "Physical Database Status": ps,
                "Comment": comment,
            })

    # Physical dump (not dismantled) -> live: missing or not active
    for tech, live_f in live_files.items():
        if live_f is None or tech not in raw_dumps_full:
            continue
        ldf = get_cached_live_df(live_f)
        cc = _find_col(ldf, "Cell Name")
        sc = _find_col(ldf, "Live Cell Status") or _find_col(ldf, "activ") or _find_col(ldf, "status")
        dump = raw_dumps_full[tech]
        if cc is None or sc is None or "Cell Name" not in dump.columns:
            continue
        names = ldf[cc].fillna("").astype(str).str.strip().str.upper()
        active = set(names[ldf[sc].apply(_is_active_live_status)])
        status = dict(zip(names, ldf[sc].apply(_display_status)))
        if sf and "Site Code" in dump.columns:
            dump = dump[dump["Site Code"].isin(sf)]
        # compare only sites that the live file covers at all
        live_sites = set()
        if "__site_code" in ldf.columns:
            live_sites = set(ldf["__site_code"].dropna().astype(str).str.strip().str.upper())
        if "Site Code" in dump.columns:
            cells = dump["Cell Name"].fillna("").astype(str).str.strip().str.upper()
            live_sites |= set(dump.loc[cells.isin(set(names)), "Site Code"])
            dump = dump[dump["Site Code"].isin(live_sites)]
        if "Cell Dismantle Status" in dump.columns:
            dump = dump[~dump["Cell Dismantle Status"].fillna("").astype(str).str.upper().str.contains("DISMANTLE")]
        d = dump.assign(_c=dump["Cell Name"].fillna("").astype(str).str.strip().str.upper())
        d = d[(d["_c"] != "") & ~d["_c"].isin(active)].drop_duplicates("_c")
        if d.empty:
            continue
        sectors = parse_dump(pd.DataFrame({"Cell Name": d["_c"]}), tech)["Sector"].values
        for cell, site, sector in zip(d["_c"], d.get("Site Code", d["_c"].str[:7]), sectors):
            found = cell in status
            rows.append({
                "Technology": tech, "Site Code": site, "Sector": sector, "BTS Name": "", "BSC Name": "",
                "Cell Name": cell, "Live Cell Status": status.get(cell, "NOT FOUND IN LIVE FILE"),
                "Physical Database Status": "IN DUMP (NOT DISMANTLED)",
                "Comment": "In physical dump but not active on live network." if found
                           else "In physical dump but missing from live file.",
            })
        diag.append(f"{tech}: in dump but not active in live = {len(d)}")

    df = pd.DataFrame(rows, columns=cols)
    if not df.empty:
        df = df.sort_values(["Technology", "Site Code", "Sector", "Cell Name"]).reset_index(drop=True)
    return df, diag


# =========================================================
# Correction output — ONLY differing metrics get recommended/comment
# =========================================================
def select_sector_reference(grp):
    candidates = grp.copy()
    if "Cell Dismantle Status" in candidates.columns:
        dis = candidates["Cell Dismantle Status"].fillna("").astype(str).str.upper().str.contains("DISMANTLE")
        candidates = candidates[~dis]
    if "Last Updated Date" not in candidates.columns:
        return None
    candidates = candidates[candidates["Last Updated Date"].notna()]
    if candidates.empty:
        return None
    dedup_subset = ["Cell Name", "Band"] if "Band" in candidates.columns else ["Cell Name"]
    candidates = candidates.sort_values("Last Updated Date", ascending=False).drop_duplicates(
        subset=dedup_subset, keep="first"
    )
    candidates["_ref_pri"] = (
        (candidates["Technology"] == "2G")
        & (candidates["Band_Clean"].astype(str) == "1800")
    ).astype(int)
    candidates = candidates.sort_values(
        ["Last Updated Date", "_ref_pri"], ascending=[False, True]
    )
    return candidates.iloc[0]


def sector_references(combined):
    """select_sector_reference() for every sector at once: {(site, sector): row dict}."""
    if combined.empty or "Last Updated Date" not in combined.columns:
        return {}
    c = combined[combined["Last Updated Date"].notna()]
    if "Cell Dismantle Status" in c.columns:
        c = c[~c["Cell Dismantle Status"].fillna("").astype(str).str.upper().str.contains("DISMANTLE")]
    pri = ((c["Technology"] == "2G") & (c["Band_Clean"].astype(str) == "1800")).astype(int)
    c = c.assign(_ref_pri=pri).sort_values(["Last Updated Date", "_ref_pri"], ascending=[False, True], kind="stable")
    c = c.drop_duplicates(["Site Code", "Sector"])
    return {(r["Site Code"], r["Sector"]): r for r in c.to_dict("records")}


def build_correction_output(combined, include_az, include_tilt, include_height,
                            az_th, tilt_th, height_th):
    metric_settings = []
    if include_az: metric_settings.append(("Azimuth", az_th, "°"))
    if include_tilt: metric_settings.append(("Tilt", tilt_th, "°"))
    if include_height: metric_settings.append(("Height", height_th, "m"))

    reference_rows = sector_references(combined)

    ref_value_map = {metric: {} for metric, _, _ in metric_settings}
    ref_label_map = {}
    for key, ref in reference_rows.items():
        updated = ref.get("Last Updated Date")
        updated_text = updated.strftime("%Y-%m-%d") if pd.notna(updated) else ""
        ref_label_map[key] = (
            f"{ref['Technology']}-{ref['Band_Clean']} / {ref['Cell Name']} / {updated_text}"
        )
        for metric, _, _ in metric_settings:
            ref_value_map[metric][key] = ref.get(METRIC_COL[metric], np.nan)

    outputs = {}
    for tech in combined["Technology"].unique() if not combined.empty else []:
        out = combined[combined["Technology"] == tech].copy()
        if "Cell Dismantle Status" in out.columns:
            dis = out["Cell Dismantle Status"].fillna("").astype(str).str.upper().str.contains("DISMANTLE")
            out = out[~dis]
        if out.empty:
            outputs[tech] = out
            continue

        keys = list(zip(out["Site Code"], out["Sector"]))
        change_mask = pd.Series(False, index=out.index)

        for metric, threshold, _ in metric_settings:
            col = METRIC_COL[metric]
            if col not in out.columns:
                out[f"Recommended {metric}"] = np.nan
                continue
            cur = pd.to_numeric(out[col], errors="coerce")
            rec_values = [ref_value_map[metric].get(k, np.nan) for k in keys]
            rec = pd.to_numeric(pd.Series(rec_values, index=out.index), errors="coerce")
            d = (cur - rec).abs()
            if metric == "Azimuth":
                d = d % 360
                d = np.minimum(d, 360 - d)

            metric_change = rec.notna() & (cur.isna() | (d > max(threshold, 1e-9)))
            out[f"Recommended {metric}"] = rec.where(metric_change, np.nan)
            change_mask = change_mask | metric_change

        out = out[change_mask].copy()
        if out.empty:
            outputs[tech] = out
            continue

        out["Recommendation Reference"] = [
            ref_label_map.get(k, "") for k in zip(out["Site Code"], out["Sector"])
        ]

        def _comment(row):
            parts = []
            for m, _, u in metric_settings:
                r = row[f"Recommended {m}"]
                if pd.notna(r):
                    cur = row.get(METRIC_COL[m], np.nan)
                    cur_txt = f"{float(cur):g}{u}" if pd.notna(cur) else "missing"
                    parts.append(f"{m} {float(r):g}{u} (current {cur_txt})")
            if not parts:
                return ""
            ref = row["Recommendation Reference"] or "latest updated cell"
            return f"Reference: {ref}. " + "; ".join(parts)

        out["Recommendation Comment"] = out.apply(_comment, axis=1)

        pair_cols = []
        for metric, _, _ in metric_settings:
            cc = METRIC_COL[metric]
            rc = f"Recommended {metric}"
            if cc in out.columns and rc in out.columns:
                pair_cols.extend([cc, rc])
        base_cols = [
            c for c in out.columns
            if c not in pair_cols and c not in {"Recommendation Reference", "Recommendation Comment"}
        ]
        out = out[base_cols + pair_cols + ["Recommendation Reference", "Recommendation Comment"]]
        out = out.drop(columns=["Band_Clean"], errors="ignore")
        out = out.sort_values(["Site Code", "Sector", "Cell Name"]).reset_index(drop=True)
        outputs[tech] = out
    return outputs, reference_rows


# =========================================================
# TA/RET helpers
# =========================================================
def sector_from_sec(sec):
    v = str(sec).strip().upper()
    return v[-1] if v and v != "NAN" else ""


def sector_azimuth_value(grp):
    if grp is None or grp.empty:
        return np.nan
    ref = select_sector_reference(grp)
    if ref is not None and "Antenna Azimuth" in ref.index and has_scalar_value(ref["Antenna Azimuth"]):
        return ref["Antenna Azimuth"]
    if "Antenna Azimuth" not in grp.columns:
        return np.nan
    c = grp[grp["Antenna Azimuth"].notna()]
    if c.empty:
        return np.nan
    if "Last Updated Date" in c.columns:
        c = c.sort_values("Last Updated Date", ascending=False, na_position="last")
    return c.iloc[0]["Antenna Azimuth"]


def build_sector_azimuth_lookup(combined):
    lookup = {}
    if combined.empty or "Site Code" not in combined.columns or "Sector" not in combined.columns:
        return lookup
    refs = sector_references(combined)
    latest = combined.sort_values("Last Updated Date", ascending=False, na_position="last", kind="stable")
    fallback = latest.groupby(["Site Code", "Sector"])["Antenna Azimuth"].first().to_dict()
    for key, value in fallback.items():
        ref = refs.get(key)
        if ref is not None and has_scalar_value(ref.get("Antenna Azimuth")):
            value = ref["Antenna Azimuth"]
        lookup[(str(key[0]).strip().upper(), str(key[1]).strip().upper())] = value
    return lookup


def site_tracker_coordinates(site_tracker_df):
    if site_tracker_df is None or site_tracker_df.empty:
        return {}
    sc = _find_col(site_tracker_df, "Site Code") or _find_col(site_tracker_df, "Site")
    code = _find_col(site_tracker_df, "Code")
    lat = _find_col(site_tracker_df, "Latitude")
    lon = _find_col(site_tracker_df, "Longitude")
    if not sc or not lat or not lon:
        return {}
    coords = {}
    for _, row in site_tracker_df.iterrows():
        for col in [sc] + ([code] if code else []):
            site = str(row[col]).strip().upper()
            if site and site != "NAN":
                coords.setdefault(site, (row[lat], row[lon]))
    return coords


def ret_value(row, column):
    if column not in row.keys() or not has_scalar_value(row[column]):
        return np.nan
    v = row[column]
    n = pd.to_numeric(v, errors="coerce")
    return n if pd.notna(n) else v


def tilt_value(row):
    if row is None:
        return np.nan
    for col in ["Total Tilt", "ET", "ET Value", "Electrical Tilt"]:
        if col in row.index and has_scalar_value(row[col]):
            return row[col]
    if "E tilt" in row.index and "M tilt" in row.index:
        e = pd.to_numeric(row["E tilt"], errors="coerce")
        m = pd.to_numeric(row["M tilt"], errors="coerce")
        if pd.notna(e) or pd.notna(m):
            return (0 if pd.isna(e) else e) + (0 if pd.isna(m) else m)
    return np.nan


def band_physical_row(group, tech, band, prefix):
    if group is None or group.empty:
        return None
    tm = group["Technology"].astype(str).str.upper() == tech
    bm = pd.Series(False, index=group.index)
    if "Band_Clean" in group.columns:
        bm = group["Band_Clean"].astype(str).str.match(rf"^{re.escape(band)}(?:_|$)")
    mask = tm & bm
    if not mask.any() and "Cell Name" in group.columns:
        mask = tm & group["Cell Name"].astype(str).str.upper().str.contains(prefix, regex=False)
    c = group[mask]
    if c.empty:
        return None
    if "Last Updated Date" in c.columns:
        c = c.sort_values("Last Updated Date", ascending=False, na_position="last")
    return c.iloc[0]


def build_sector_azimuth_ret(combined, mapping_df, azimuth_lookup=None):
    if mapping_df is None or mapping_df.empty:
        return pd.DataFrame()
    sc = _find_col(mapping_df, "Site")
    secc = _find_col(mapping_df, "Sec")
    if not sc or not secc:
        return pd.DataFrame()
    if azimuth_lookup is None:
        azimuth_lookup = build_sector_azimuth_lookup(combined)
    specs = [
        ("L18", "4G", "1800", "L18", "L18/G18_RET"),
        ("G18", "2G", "1800", "G18", "L18/G18_RET"),
        ("L21", "4G", "2100", "L21", "L21_RET"),
        ("L26", "4G", "2600", "L26", "L26_RET"),
        ("N26", "5G", "2600", "N26", "N26_RET"),
        ("L09", "4G", "900", "L09", "L09/G9_RET"),
        ("G09", "2G", "900", "G09", "L09/G9_RET"),
    ]
    rows = []
    mapping = mapping_df.drop_duplicates(subset=[sc, secc])
    groups = {}
    if not combined.empty:
        keys = [combined[c].astype(str).str.strip().str.upper() for c in ("Site Code", "Sector")]
        groups = {k: g for k, g in combined.groupby(keys)}
    empty = combined.iloc[0:0]
    progress, started = _Progress.current, time.perf_counter()
    for n, mr in enumerate(mapping.to_dict("records"), 1):
        if progress and (n % 500 == 0 or n == len(mapping)):
            progress.sites_done("TA/RET mapping", n, len(mapping), started, "sectors")
        if not has_scalar_value(mr[sc]) or not has_scalar_value(mr[secc]):
            continue
        site = str(mr[sc]).strip().upper()
        sec = str(mr[secc]).strip().upper()
        sector = sector_from_sec(sec)
        grp = groups.get((site, sector), empty)
        ro = {"Site": site, "Sec": sec, "Azimuth": azimuth_lookup.get((site, sector), np.nan)}
        for label, tech, band, prefix, rc in specs:
            ph = band_physical_row(grp, tech, band, prefix)
            ro[f"{label} Tilt"] = tilt_value(ph)
            ro[f"{label} RET"] = ret_value(mr, rc)
        rows.append(ro)
    df = pd.DataFrame(rows)
    if not df.empty:
        df = df.sort_values(["Site", "Sec"]).reset_index(drop=True)
    return df


def enrich_ta_ret_mapping(mapping_df, site_tracker_df, azimuth_lookup=None):
    if mapping_df is None or mapping_df.empty:
        return pd.DataFrame()
    en = mapping_df.copy()
    sc = _find_col(en, "Site")
    secc = _find_col(en, "Sec")
    if not sc or not secc:
        return en
    if azimuth_lookup is None:
        azimuth_lookup = {}
    coords = site_tracker_coordinates(site_tracker_df)
    for col in ["Latitude", "Longitude", "Azimuth"]:
        if col in en.columns:
            en = en.drop(columns=[col])
    si = en.columns.get_loc(sc)
    lats, lons, azs = [], [], []
    for _, row in en.iterrows():
        site = str(row[sc]).strip().upper()
        sec = str(row[secc]).strip().upper()
        lat, lon = coords.get(site, (np.nan, np.nan))
        lats.append(lat); lons.append(lon)
        azs.append(azimuth_lookup.get((site, sector_from_sec(sec)), np.nan))
    en.insert(si + 1, "Latitude", lats)
    en.insert(si + 2, "Longitude", lons)
    si2 = en.columns.get_loc(secc)
    en.insert(si2 + 1, "Azimuth", azs)
    if sc in en.columns and secc in en.columns:
        en = en.sort_values([sc, secc]).reset_index(drop=True)
    return en


# =========================================================
# Excel helpers — OPTIMIZED apply_highlights (no iterrows)
# =========================================================
def build_highlight_map(diff_df, metric_name):
    hl = {}
    if diff_df.empty:
        return hl
    unit = "m" if metric_name == "Height" else "°"
    dc = "Difference_m" if metric_name == "Height" else "Difference_deg"
    for _, r in diff_df.iterrows():
        sec = r.get("Sec Name", "")
        t1, b1 = str(r["Band1"]).split("-", 1)
        t2, b2 = str(r["Band2"]).split("-", 1)
        c1, c2 = f"{t1}_{b1}_{metric_name}", f"{t2}_{b2}_{metric_name}"
        dv = r[dc]
        hl.setdefault((str(sec), c1), []).append(f"vs {t2}-{b2}: diff {dv}{unit}")
        hl.setdefault((str(sec), c2), []).append(f"vs {t1}-{b1}: diff {dv}{unit}")
    return hl


def style_header(ws, n_cols):
    fill = PatternFill(start_color="0B3D91", end_color="0B3D91", fill_type="solid")
    font = Font(color="FFFFFF", bold=True)
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center")


def apply_highlights(ws, df, highlight_map, fill_color="FFF59D"):
    """Fast: direct array indexing instead of iterrows."""
    if df.empty or not highlight_map or "Sec Name" not in df.columns:
        return
    fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
    sec_values = df["Sec Name"].astype(str).values
    col_names = list(df.columns)
    for row_i, sec in enumerate(sec_values, start=2):
        for col_idx, col_name in enumerate(col_names, start=1):
            k = (sec, col_name)
            if k in highlight_map:
                cell = ws.cell(row=row_i, column=col_idx)
                cell.fill = fill
                cell.comment = Comment("\n".join(highlight_map[k]), "RAN Audit")


def apply_recommendation_styles(ws, df):
    if df.empty:
        return
    fills = {"Recommended Azimuth": "C6EFCE", "Recommended Tilt": "FFEB9C", "Recommended Height": "BDD7EE"}
    orig = {"Recommended Azimuth": "Antenna Azimuth", "Recommended Tilt": "Total Tilt", "Recommended Height": "AntennaMidHight_m"}
    units = {"Recommended Azimuth": "°", "Recommended Tilt": "°", "Recommended Height": "m"}
    ci = {c: i + 1 for i, c in enumerate(df.columns)}
    for row_i, (_, row) in enumerate(df.iterrows(), start=2):
        for rc, color in fills.items():
            if rc not in ci:
                continue
            rec = row[rc]
            if pd.isna(rec):
                continue
            cell = ws.cell(row=row_i, column=ci[rc])
            cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
            ov = row.get(orig[rc], np.nan)
            ot = f"{float(ov):g}{units[rc]}" if pd.notna(ov) else "missing"
            cell.comment = Comment(
                f"Reference: {row.get('Recommendation Reference', 'latest updated band')}\n"
                f"Current: {ot}\nRecommended: {float(rec):g}{units[rc]}", "RAN Audit"
            )


def _excel_safe_df(df):
    safe = df.copy()
    for col in safe.columns:
        if pd.api.types.is_object_dtype(safe[col].dtype) or pd.api.types.is_string_dtype(safe[col].dtype):
            safe[col] = safe[col].map(
                lambda value: ILLEGAL_CHARACTERS_RE.sub("", value) if isinstance(value, str) else value
            )
    return safe


def _excel_sheet_name(base, index, total):
    if total == 1:
        return str(base)[:31]
    suffix = f"_{index + 1}"
    return f"{str(base)[:31 - len(suffix)]}{suffix}"


def excel_safe_write(df, writer, sheet_name, highlight_map=None, recommendations=False, max_rows=900000):
    safe = _excel_safe_df(df)
    chunks = [safe.iloc[start:start + max_rows] for start in range(0, len(safe), max_rows)] or [safe]
    names = []
    for index, chunk in enumerate(chunks):
        name = _excel_sheet_name(sheet_name, index, len(chunks))
        chunk.to_excel(writer, sheet_name=name, index=False)
        style_header(writer.sheets[name], len(chunk.columns))
        if highlight_map is not None:
            apply_highlights(writer.sheets[name], chunk, highlight_map)
        if recommendations:
            apply_recommendation_styles(writer.sheets[name], chunk)
        names.append(name)
    return names


def get_save_folder(base_path):
    today = datetime.now().strftime("%Y-%m-%d")
    base_name = f"Orientation_Audit_{today}"
    folder = Path(base_path) / base_name
    ver = 0
    while folder.exists():
        ver += 1
        folder = Path(base_path) / f"{base_name}_V{ver}"
    folder.mkdir(parents=True, exist_ok=True)
    return folder, today, (f"_V{ver}" if ver > 0 else "")


# =========================================================
# Main pipeline
# =========================================================
class _Progress(dict):
    current = None
    config = ""

    """The timings dict, which also updates a progress bar each time a step finishes."""
    STEPS = ["1. Load dumps (2G+4G+5G)", "2. Live-cell cross-check", "3. Clean dumps", "4. Build matrix",
             "5. Discrepancy analysis", "6. Summary + antenna + correction", "7. TA/RET mapping", "8. Excel write"]
    FILE = Path.home() / ".orientation_last_timings.json"

    def __init__(self, sites):
        super().__init__()
        self.sites, self.start = sites, time.perf_counter()
        try:
            self.last = json.loads(self.FILE.read_text(encoding="utf-8"))
        except Exception:
            self.last = {}
        self.info = st.empty()
        self.detail = st.empty()
        type(self).current = self
        self.bar = st.progress(0.0)
        self._show(0)

    DEFAULT_WEIGHTS = [4, 19, 10, 0.5, 0.5, 0.5, 4, 1.5]

    def _show(self, done):
        old = self.last.get("steps", {})
        # a previous run only predicts this one if the site count was similar
        similar = bool(old) and 0.5 <= (self.last.get("sites", 0) or 1) / max(self.sites, 1) <= 2
        w = [old.get(n, 0) for n in self.STEPS] if similar else self.DEFAULT_WEIGHTS
        total = sum(w) or 1
        overall = 100 * (sum(w[:done]) / total if similar else done / len(self.STEPS))
        if done >= len(self.STEPS):
            overall = 100
        spent = sum(self.get(n, 0) for n in self.STEPS) or 1
        cell = 'style="padding:4px 10px;border-bottom:1px solid #eee;color:#3D0A12"'
        rows = ""
        for k, name in enumerate(self.STEPS):
            status = "✅ Done" if k < done else ("⏳ Running" if k == done else "Pending")
            took = f"{self[name]:.1f}s" if name in self else "-"
            share = f"{100 * self[name] / spent:.0f}%" if name in self else "-"
            rows += (f"<tr><td {cell}>{name}</td><td {cell}>{share}</td>"
                     f"<td {cell}>{status}</td><td {cell}>{took}</td></tr>")
        head = (f"Sites: {self.sites:,} • Overall: {overall:.0f}% • "
                f"Elapsed: {time.perf_counter() - self.start:.0f}s")
        if similar and done < len(self.STEPS):
            head += f" • Est. remaining: {sum(w[done:]):.0f}s"
        self.info.markdown(
            '<div style="background:#fff;border:2px solid #E30613;border-radius:8px;padding:12px">'
            f'<div style="color:#3D0A12;font-weight:700;margin-bottom:6px">⏱️ Processing Summary — {head}</div>'
            f'<div style="color:#5A0F24;margin-bottom:6px">{type(self).config}</div>'
            '<table style="width:100%;border-collapse:collapse">'
            f'<tr>{"".join(f"<th {cell}>{h}</th>" for h in ("Step", "% of time so far", "Status", "Time"))}</tr>'
            f'{rows}</table></div>', unsafe_allow_html=True)
        self.bar.progress(min(overall / 100, 1.0))

    def sites_done(self, label, done, total, started, unit="sites"):
        spent = time.perf_counter() - started
        left = spent / done * (total - done) if done else 0
        self.detail.markdown(
            f'<div style="background:#fff;color:#3D0A12;padding:6px 12px;border-radius:8px">{label}: '
            f'<b>{done:,} / {total:,} {unit}</b> • {spent / max(done, 1):.3f} s each • ~{left:.0f}s left in this step</div>',
            unsafe_allow_html=True)

    def __setitem__(self, key, value):
        super().__setitem__(key, value)
        if key in self.STEPS:
            self._show(self.STEPS.index(key) + 1)
        elif key == "TOTAL":
            self._show(len(self.STEPS))
            try:
                self.FILE.write_text(json.dumps({"sites": self.sites, "steps": dict(self)}), encoding="utf-8")
            except Exception:
                pass


def run_pipeline(file_2g, file_4g, file_5g, live_2g, live_4g, live_5g,
                 site_filter, az_th, tilt_th, height_th,
                 include_az, include_tilt, include_height, output_dir,
                 ta_ret_file=None, site_tracker_file=None):

    n_sites = len(site_filter) if site_filter else len(get_available_sites(file_2g, file_4g, file_5g)[0])
    timings = _Progress(n_sites)
    t_start = time.perf_counter()

    t = time.perf_counter()
    raw_2g = load_and_normalize(file_2g, "2G")
    raw_4g = load_and_normalize(file_4g, "4G")
    raw_5g = load_and_normalize(file_5g, "5G") if file_5g is not None else None
    timings["1. Load dumps (2G+4G+5G)"] = time.perf_counter() - t

    raw_dumps_full = {"2G": raw_2g, "4G": raw_4g}
    if raw_5g is not None:
        raw_dumps_full["5G"] = raw_5g

    downloads, errors, excel_seconds, excel_timings = [], [], [0.0], []
    save_folder, date_tag, tag = None, "", ""
    try:
        save_folder, today_str, tag = get_save_folder(output_dir)
        date_tag = today_str.replace("-", "")
    except Exception as e:
        errors.append(f"Output folder: {e}")
    saved_box = st.empty()

    def save(writer_function, label):
        if save_folder is None:
            return
        before_files = {p: p.stat().st_mtime_ns for p in save_folder.glob("*.xlsx")}
        before_downloads = len(downloads)
        t0 = time.perf_counter()
        try:
            writer_function()
            new_downloads = downloads[before_downloads:]
            file_name = new_downloads[0][1] if new_downloads else label
            excel_timings.append({"File": file_name, "Seconds": round(time.perf_counter() - t0, 2), "Status": "OK"})
            saved_box.success("Saved to " + str(save_folder) + ": " + ", ".join(d[1] for d in new_downloads))
        except Exception as e:
            excel_timings.append({"File": label, "Seconds": round(time.perf_counter() - t0, 2), "Status": "Failed"})
            for path in save_folder.glob("*.xlsx"):
                if path not in before_files or path.stat().st_mtime_ns != before_files[path]:
                    try:
                        path.unlink(missing_ok=True)
                    except Exception:
                        pass
            errors.append(str(e))
        finally:
            excel_seconds[0] += time.perf_counter() - t0

    def save_live():
        if has_live_files:
            live_path = save_folder / f"Cell_Status_Mismatch_{date_tag}{tag}.xlsx"
            with pd.ExcelWriter(live_path, engine="openpyxl") as writer:
                for tech in ["2G", "4G", "5G"]:
                    if live_files.get(tech) is None:
                        continue
                    tdf = live_mismatch_df[live_mismatch_df["Technology"] == tech] \
                        if not live_mismatch_df.empty else pd.DataFrame(columns=live_mismatch_df.columns)
                    if tech != "2G":
                        tdf = tdf.drop(columns=["BTS Name", "BSC Name"], errors="ignore")
                    excel_safe_write(tdf, writer, tech)
            with open(live_path, "rb") as f:
                downloads.append(("📥 Cell Status Mismatch", live_path.name, str(live_path.resolve())))
    def save_matrix():
        matrix_path = save_folder / f"Physical_Parameter_Matrix_{date_tag}{tag}.xlsx"
        with pd.ExcelWriter(matrix_path, engine="openpyxl") as writer:
            excel_safe_write(matrix, writer, "Full Matrix")
            if include_az:
                excel_safe_write(az_matrix, writer, "Azimuth", highlight_map=az_hl)
            if include_tilt:
                excel_safe_write(tilt_matrix, writer, "Tilt", highlight_map=tilt_hl)
            if include_height:
                excel_safe_write(height_matrix, writer, "Height", highlight_map=height_hl)
            if not antenna_sector_summary.empty:
                excel_safe_write(antenna_sector_summary, writer, "Antenna Summary")
            if not antenna_list.empty:
                excel_safe_write(antenna_list, writer, "Antenna List")
        with open(matrix_path, "rb") as f:
            downloads.append(("📥 Physical Parameter Matrix", matrix_path.name, str(matrix_path.resolve())))
    def save_disc():
        disc_path = save_folder / f"Discrepancy_Report_{date_tag}{tag}.xlsx"
        az_mis = filter_matrix_to_mismatched(az_matrix, az_df) if include_az else az_matrix.iloc[0:0]
        tilt_mis = filter_matrix_to_mismatched(tilt_matrix, tilt_df) if include_tilt else tilt_matrix.iloc[0:0]
        height_mis = filter_matrix_to_mismatched(height_matrix, height_df) if include_height else height_matrix.iloc[0:0]
        with pd.ExcelWriter(disc_path, engine="openpyxl") as writer:
            if include_az:
                excel_safe_write(az_mis, writer, "Azimuth", highlight_map=az_hl)
            if include_tilt:
                excel_safe_write(tilt_mis, writer, "Tilt", highlight_map=tilt_hl)
            if include_height:
                excel_safe_write(height_mis, writer, "Height", highlight_map=height_hl)
            excel_safe_write(band_summary_df, writer, "Summary")
        with open(disc_path, "rb") as f:
            downloads.append(("📥 Discrepancy Report", disc_path.name, str(disc_path.resolve())))
    def save_corr():
        correction_path = save_folder / f"Discrepancy_Correction_{date_tag}{tag}.xlsx"
        with pd.ExcelWriter(correction_path, engine="openpyxl") as writer:
            wrote = False
            for tech, out_df in correction_outputs.items():
                if out_df.empty:
                    continue
                sheet = tech[:31]
                excel_safe_write(out_df, writer, sheet, recommendations=True)
                wrote = True
            if not wrote:
                pd.DataFrame({"Message": ["No cells require correction."]}).to_excel(
                    writer, sheet_name="No Changes", index=False
                )
                style_header(writer.sheets["No Changes"], 1)
        with open(correction_path, "rb") as f:
            downloads.append(("📥 Discrepancy Correction Suggestion", correction_path.name, str(correction_path.resolve())))
    def save_ta():
        if ta_ret_file is not None:
            ta_path = save_folder / f"TA_RET_Azimuth_Output_{date_tag}{tag}.xlsx"
            with pd.ExcelWriter(ta_path, engine="openpyxl") as writer:
                wrote = False
                if not ta_ret_mapping_df.empty:
                    excel_safe_write(ta_ret_mapping_df, writer, "TA_and_RET_Mapping")
                    wrote = True
                if not sector_azimuth_ret_df.empty:
                    excel_safe_write(sector_azimuth_ret_df, writer, "Sector_Azimuth_RET")
                    wrote = True
                if not wrote:
                    pd.DataFrame({"Message": ["No TA/RET data."]}).to_excel(
                        writer, sheet_name="No Data", index=False
                    )
                    style_header(writer.sheets["No Data"], 1)
            with open(ta_path, "rb") as f:
                downloads.append(("📥 TA & RET / Sector Azimuth Output", ta_path.name, str(ta_path.resolve())))

    t = time.perf_counter()
    live_files = {"2G": live_2g, "4G": live_4g, "5G": live_5g}
    live_mismatch_df, live_diag = build_live_mismatch(raw_dumps_full, live_files, site_filter)
    active_live_cells = get_active_live_cells(live_files)
    has_live_files = any(f is not None for f in live_files.values())
    timings["2. Live-cell cross-check"] = time.perf_counter() - t
    save(save_live, "Cell Status Mismatch")

    t = time.perf_counter()
    dfs = [
        get_cleaned_dump_cached(file_2g, raw_2g, "2G", site_filter),
        get_cleaned_dump_cached(file_4g, raw_4g, "4G", site_filter),
    ]
    if raw_5g is not None:
        dfs.append(get_cleaned_dump_cached(file_5g, raw_5g, "5G", site_filter))
    combined = pd.concat(dfs, ignore_index=True)
    timings["3. Clean dumps"] = time.perf_counter() - t

    t = time.perf_counter()
    matrix = build_matrix(combined)
    matrix = filter_matrix_metrics(matrix, include_az, include_tilt, include_height)
    timings["4. Build matrix"] = time.perf_counter() - t

    t = time.perf_counter()
    az_df, tilt_df, height_df = find_discrepancies(
        combined, az_th=az_th, tilt_th=tilt_th, height_th=height_th,
        include_azimuth=include_az, include_tilt=include_tilt, include_height=include_height
    )
    az_matrix = extract_metric_matrix(matrix, "Azimuth")
    tilt_matrix = extract_metric_matrix(matrix, "Tilt")
    height_matrix = extract_metric_matrix(matrix, "Height")
    az_hl = build_highlight_map(az_df, "Azimuth")
    tilt_hl = build_highlight_map(tilt_df, "Tilt")
    height_hl = build_highlight_map(height_df, "Height")
    timings["5. Discrepancy analysis"] = time.perf_counter() - t

    t = time.perf_counter()
    antenna_sector_summary, antenna_list, antenna_diag = build_antenna_summary(combined, active_live_cells)
    save(save_matrix, "Physical Parameter Matrix")
    t = time.perf_counter()
    band_summary_df = build_band_summary(
        combined, matrix, az_df, tilt_df, height_df,
        include_az, include_tilt, include_height
    )
    save(save_disc, "Discrepancy Report")
    t = time.perf_counter()
    correction_outputs, correction_ref = build_correction_output(
        combined, include_az, include_tilt, include_height, az_th, tilt_th, height_th
    )
    top_sectors_df = build_top_sectors_columnwise(az_df, tilt_df, height_df, top_n=10)
    timings["6. Summary + antenna + correction"] = time.perf_counter() - t
    save(save_corr, "Discrepancy Correction Suggestion")

    t = time.perf_counter()
    ta_ret_mapping_df = pd.DataFrame()
    sector_azimuth_ret_df = pd.DataFrame()
    if ta_ret_file is not None:
        mapping_raw = get_cached_raw_dump(ta_ret_file)
        tracker_raw = get_cached_raw_dump(site_tracker_file) if site_tracker_file is not None else pd.DataFrame()
        if site_filter:
            sf = {str(s).strip().upper() for s in site_filter}
            sc = _find_col(mapping_raw, "Site")
            cc = _find_col(mapping_raw, "Code")
            if sc:
                mapping_raw = mapping_raw[mapping_raw[sc].astype(str).str.strip().str.upper().isin(sf)].copy()
            elif cc:
                mapping_raw = mapping_raw[mapping_raw[cc].astype(str).str.strip().str.upper().isin(sf)].copy()
        az_lookup = build_sector_azimuth_lookup(combined)
        ta_ret_mapping_df = enrich_ta_ret_mapping(mapping_raw, tracker_raw, az_lookup)
        sector_azimuth_ret_df = build_sector_azimuth_ret(combined, mapping_raw, az_lookup)
    timings["7. TA/RET mapping"] = time.perf_counter() - t
    if ta_ret_file is not None:
        save(save_ta, "TA & RET / Sector Azimuth Output")

    result = {
        "_schema_version": RESULT_SCHEMA_VERSION,
        "combined": combined, "matrix": matrix,
        "az_matrix": az_matrix, "tilt_matrix": tilt_matrix, "height_matrix": height_matrix,
        "az_df": az_df, "tilt_df": tilt_df, "height_df": height_df,
        "band_summary_df": band_summary_df, "top_sectors_df": top_sectors_df,
        "include_az": include_az, "include_tilt": include_tilt, "include_height": include_height,
        "antenna_sector_summary": antenna_sector_summary, "antenna_list": antenna_list,
        "antenna_diagnostics": antenna_diag,
        "site_filter": site_filter, "live_mismatch_df": live_mismatch_df, "has_live_files": has_live_files,
        "live_diagnostics": live_diag,
        "ta_ret_mapping_df": ta_ret_mapping_df, "sector_azimuth_ret_df": sector_azimuth_ret_df,
        "timings": timings,
        "excel_timings": excel_timings,
        "downloads": downloads, "save_error": "; ".join(errors) or None, "save_folder": save_folder,
    }

    timings["8. Excel write"] = excel_seconds[0]
    timings["SITES"] = n_sites
    timings["TOTAL"] = time.perf_counter() - t_start
    return result


# =========================================================
# Rendering
# =========================================================
def render_styled_table(df, max_rows=10):
    max_rows = min(max_rows, 10)
    if df is None or df.empty:
        st.info("No data to display.")
        return
    view = df.head(max_rows).copy()
    parts = [
        "<div style='overflow-x:auto;border:1px solid #F0D5D5;border-radius:14px;box-shadow:0 6px 18px rgba(61,10,18,.06);'>",
        "<table style='width:100%;border-collapse:collapse;font-family:Inter,Segoe UI,Arial,sans-serif;font-size:13px;'>",
        "<thead><tr style='background:linear-gradient(135deg,#E30613,#F7941E);color:#FFFFFF;'>",
    ]
    for c in view.columns:
        parts.append(f"<th style='padding:10px 12px;text-align:left;white-space:nowrap;'>{html_lib.escape(str(c))}</th>")
    parts.append("</tr></thead><tbody>")
    for i, row in enumerate(view.itertuples(index=False, name=None)):
        bg = "#FFF8F6" if i % 2 else "#FFFFFF"
        parts.append(f"<tr style='background:{bg};'>")
        for v in row:
            if pd.isna(v):
                txt = "—"
            elif isinstance(v, (pd.Timestamp, datetime)):
                txt = v.strftime("%Y-%m-%d")
            elif isinstance(v, float) and v.is_integer():
                txt = str(int(v))
            else:
                txt = str(v)
            parts.append(f"<td style='padding:8px 12px;border-bottom:1px solid #F3E8E8;white-space:nowrap;color:#3D0A12;'>{html_lib.escape(txt)}</td>")
        parts.append("</tr>")
    parts.append("</tbody></table></div>")
    st.markdown("".join(parts), unsafe_allow_html=True)
    if len(df) > max_rows:
        st.caption(f"Showing first {max_rows} of {len(df):,} rows. Download Excel for full data.")


def _fmt_seconds(s):
    if s is None:
        return "—"
    if s < 60:
        return f"{s:.1f}s"
    return f"{int(s // 60)}m {s % 60:.0f}s"


def render_result(result, site_sources=None, live_files=None):
    matrix = result.get("matrix")
    combined = result.get("combined")
    if matrix is None or combined is None:
        st.warning("Old or incomplete result. Click Run Processing again.")
        st.session_state["result"] = None
        return
    az_df = result.get("az_df", pd.DataFrame())
    tilt_df = result.get("tilt_df", pd.DataFrame())
    height_df = result.get("height_df", pd.DataFrame())
    include_az = result.get("include_az", False)
    include_tilt = result.get("include_tilt", False)
    include_height = result.get("include_height", False)

    st.subheader("📊 Summary Insights")
    total_time = result.get("timings", {}).get("TOTAL")
    metrics = [("Sites", matrix["Site Code"].nunique()), ("Sectors", len(matrix))]
    if include_az: metrics.append(("Azimuth Issues", len(az_df)))
    if include_tilt: metrics.append(("Tilt Issues", len(tilt_df)))
    if include_height: metrics.append(("Height Issues", len(height_df)))
    metrics.append(("Total Time", _fmt_seconds(total_time)))
    for col, (label, value) in zip(st.columns(len(metrics)), metrics):
        col.metric(label, value)

    st.markdown("#### Active Cells by Technology — Physical vs Live")
    if "breakdown" not in result:
        result["breakdown"] = build_active_cell_breakdown(combined, live_files, result.get("site_filter"))
    render_styled_table(result["breakdown"], max_rows=10)

    top_sectors_df = result.get("top_sectors_df", pd.DataFrame())
    if not top_sectors_df.empty:
        st.markdown("#### Top 10 Sectors by Discrepancy Count")
        render_styled_table(top_sectors_df, max_rows=10)

    st.subheader("Physical Parameter Matrix")
    active_m = []
    if include_az: active_m.append("Azimuth")
    if include_tilt: active_m.append("Tilt")
    if include_height: active_m.append("Height")
    tabs_list = [f"All Metrics ({' + '.join(active_m) or 'none'})"]
    data_list = [matrix]
    if include_az:
        tabs_list.append("Azimuth Only"); data_list.append(result.get("az_matrix", pd.DataFrame()))
    if include_tilt:
        tabs_list.append("Tilt Only"); data_list.append(result.get("tilt_matrix", pd.DataFrame()))
    if include_height:
        tabs_list.append("Height Only"); data_list.append(result.get("height_matrix", pd.DataFrame()))
    for tab, data in zip(st.tabs(tabs_list), data_list):
        with tab:
            top = result.get("top_sectors_df", pd.DataFrame())
            if not top.empty and "Sec Name" in data.columns:
                order = {name: i for i, name in enumerate(top["Sec Name"])}
                data = data[data["Sec Name"].isin(order)].sort_values("Sec Name", key=lambda c: c.map(order))
            st.caption("Top 10 sectors. The full list is in the Excel file.")
            render_styled_table(data, max_rows=10)
    st.caption("Highlighted cells in the downloaded Excel file show band mismatches with comments.")

    band_summary_df = result.get("band_summary_df", pd.DataFrame())
    if not band_summary_df.empty:
        st.subheader("Band-wise Summary")
        render_styled_table(band_summary_df, max_rows=20)

    with st.expander("🔍 Diagnostics — Sites, Antenna, Live-Cell", expanded=False):
        if site_sources:
            st.markdown("**Site filter sources:**")
            for label, count in site_sources.items():
                st.markdown(f"- `{label}`: {count} unique sites")
        st.markdown("**Antenna inventory, step by step:**")
        ad = result.get("antenna_diagnostics", [])
        for line in ad or ["No diagnostics"]:
            st.markdown(f"- {line}")
        st.markdown("**Live-cell mismatch, step by step:**")
        ld = result.get("live_diagnostics", [])
        for line in ld or ["No diagnostics"]:
            st.markdown(f"- {line}")

    antenna_sector_summary = result.get("antenna_sector_summary", pd.DataFrame())
    antenna_list = result.get("antenna_list", pd.DataFrame())
    st.subheader("📶 Antenna Inventory")
    a1, a2 = st.tabs(["Sector-wise Unique Count", "Antenna Model List"])
    with a1:
        if antenna_sector_summary.empty:
            st.warning("No antenna data found. See Diagnostics above.")
        else:
            render_styled_table(antenna_sector_summary)
    with a2:
        if antenna_list.empty:
            st.warning("No antenna model list found.")
        else:
            render_styled_table(antenna_list)

    live_mismatch_df = result.get("live_mismatch_df", pd.DataFrame())
    show_live = result.get("has_live_files", False) or st.session_state.get("any_live_file_uploaded", False)
    if show_live:
        st.subheader("🚨 Live-Cell vs Physical Dump — Cell Status Mismatch")
        tabs = st.tabs(["2G", "4G", "5G"])
        for tab, tech in zip(tabs, ["2G", "4G", "5G"]):
            with tab:
                tdf = live_mismatch_df[live_mismatch_df["Technology"] == tech] \
                    if not live_mismatch_df.empty else pd.DataFrame()
                if tech != "2G":
                    tdf = tdf.drop(columns=["BTS Name", "BSC Name"], errors="ignore")
                if tdf.empty:
                    st.info(f"{tech}: no mismatch found. See Diagnostics above.")
                else:
                    render_styled_table(tdf.drop(columns=["Technology"]))

    timings = result.get("timings", {})
    if timings:
        n, total = timings.get("SITES", 0), timings.get("TOTAL", 0)
        box = st.expander(f"⏱️ Processing Time Summary — {n:,} sites in {total:.0f}s "
                          f"(avg {total / max(n, 1):.3f} s/site)", expanded=False)
        rows = [{"Step": s, "Time": _fmt_seconds(v), "Seconds": round(v, 2)}
                for s, v in timings.items() if s not in ("TOTAL", "SITES")]
        for r in rows:
            r["% of total"] = f"{100 * r['Seconds'] / max(timings.get('TOTAL', 0), 0.01):.0f}%"
        rows.append({"Step": "TOTAL", "Time": _fmt_seconds(timings.get("TOTAL")),
                     "Seconds": round(timings.get("TOTAL", 0), 2), "% of total": "100%"})
        with box:
            render_styled_table(pd.DataFrame(rows), max_rows=20)

    excel_rows = result.get("excel_timings", [])
    if excel_rows:
        st.subheader("📄 Excel Write Timings")
        render_styled_table(pd.DataFrame(excel_rows), max_rows=20)

    if result.get("save_error"):
        st.error(f"Could not save: {result['save_error']}")
    else:
        st.success("✅ Files saved successfully")
        st.text_input(
            "📁 Output Folder Path (you can copy it)",
            value=str(result.get("save_folder", "")),
            key="save_folder_display",
            disabled=False,
        )
        for _, name, _ in result.get("downloads", []):
            st.markdown(f"- `{name}`")


# =========================================================
# Folder picker (tkinter -> PowerShell)
# =========================================================
def pick_folder_dialog(initial_dir):
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        chosen = filedialog.askdirectory(initialdir=initial_dir, title="Select Output Folder")
        root.destroy()
        if chosen:
            return chosen, "tkinter"
    except Exception:
        pass

    if os.name == "nt":
        try:
            ps_script = (
                "Add-Type -AssemblyName System.Windows.Forms;"
                "$f = New-Object System.Windows.Forms.FolderBrowserDialog;"
                f"$f.SelectedPath = '{initial_dir.replace(chr(39), chr(39)*2)}';"
                "$f.ShowNewFolderButton = $true;"
                "if ($f.ShowDialog() -eq 'OK') { Write-Output $f.SelectedPath }"
            )
            res = subprocess.run(
                ["powershell", "-NoProfile", "-STA", "-Command", ps_script],
                capture_output=True, text=True, timeout=120,
            )
            path = (res.stdout or "").strip()
            if path:
                return path, "powershell"
        except Exception:
            pass

    return "", "none"


# =========================================================
# Browse server folders — DRIVES + subfolders
# =========================================================
# =========================================================
# Sidebar
# =========================================================
with st.sidebar:
    run_btn = st.button("▶ Run Processing", type="primary", use_container_width=True, key="run_btn")
    with st.expander("ℹ️ How the filters work"):
        st.markdown("""
**Site Filter** — All Sites / Select Specific Site(s)।
**What to Compare** — only the ticked items get columns and discrepancy checks.
**Thresholds** — 0 means any difference is a discrepancy.
        """)

    with st.expander("1a. Upload Physical Dumps", expanded=True):
        c2g, c4g, c5g = st.columns(3)
        with c2g: file_2g = st.file_uploader("2G", type=["xlsx", "xls", "csv"], key="f2g")
        with c4g: file_4g = st.file_uploader("4G", type=["xlsx", "xls", "csv"], key="f4g")
        with c5g: file_5g = st.file_uploader("5G", type=["xlsx", "xls", "csv"], key="f5g")

    with st.expander("1b. Live Cell Status Dumps (Optional)"):
        st.caption("🔹 Upload these to see the Live-Cell vs Physical Dump mismatch.")
        c2l, c4l, c5l = st.columns(3)
        with c2l: live_2g = st.file_uploader("2G Live", type=["xlsx", "xls", "csv"], key="l2g")
        with c4l: live_4g = st.file_uploader("4G Live", type=["xlsx", "xls", "csv"], key="l4g")
        with c5l: live_5g = st.file_uploader("5G Live", type=["xlsx", "xls", "csv"], key="l5g")

    with st.expander("1c. TA & RET Mapping / Site Tracker (Optional)"):
        st.caption("🔹 Upload TA_and_RET_Mapping + Site Tracker to get TA/RET output in Excel.")
        cta, cst = st.columns(2)
        with cta: ta_ret_file = st.file_uploader("TA_and_RET_Mapping", type=["xlsx", "xls", "csv"], key="ta_ret")
        with cst: site_tracker_file = st.file_uploader("Site Tracker", type=["xlsx", "xls", "csv"], key="site_tracker")

    st.session_state["any_live_file_uploaded"] = any([live_2g, live_4g, live_5g])

    for label, fobj in [
        ("2G Dump", file_2g), ("4G Dump", file_4g), ("5G Dump", file_5g),
        ("2G Live", live_2g), ("4G Live", live_4g), ("5G Live", live_5g),
        ("TA_RET", ta_ret_file), ("Site Tracker", site_tracker_file),
    ]:
        if fobj is None:
            continue
        try:
            cache = _session_cache("orientation_file_info")
            key = _file_key(fobj)
            if key not in cache:
                t0 = time.perf_counter()
                with st.spinner(f"Reading {label}..."):
                    df = get_cached_raw_dump(fobj)
                    series = _extract_site_series(df)
                sites = f"{series[series != ''].nunique():,} sites, " if series is not None else ""
                cache[key] = f"{sites}{len(df):,} rows • {time.perf_counter() - t0:.1f}s"
            st.caption(f"✅ {label}: {cache[key]}")
        except Exception as exc:
            st.warning(f"⚠ Could not read {label}: {exc}")

    if importlib.util.find_spec("python_calamine") is None:
        st.warning("Excel reading will be slow. Run in terminal: pip install python-calamine")

    # =========================================================
    # Site Filter — FULL available_sites, multi-token search
    # =========================================================
    st.header("2. Site Filter")
    site_mode = st.radio("Site Selection", ["All Sites", "Select Specific Site(s)"], horizontal=True)
    site_filter = None
    _site_sources = None

    if site_mode == "Select Specific Site(s)":
        available_sites, _site_sources = get_available_sites(
            file_2g, file_4g, file_5g, site_tracker_file
        )
        if _site_sources:
            src_text = ", ".join(
                f"{k}={v}" for k, v in _site_sources.items()
                if isinstance(v, int) and v > 0
            )
            st.caption(f"🔹 Site sources: {src_text or 'no file uploaded'}")

        if "site_picker_selected" not in st.session_state:
            st.session_state["site_picker_selected"] = []

        search = st.text_area(
            "🔍 Site Code search (separate several with comma, space or new line)",
            key="site_search",
            placeholder="e.g.\nDHAPT09, DHKHL66\nDHADB01",
            height=80,
        )

        raw_tokens = re.split(r"[\s,;]+", (search or "").strip())
        tokens = [t.strip().upper() for t in raw_tokens if t.strip()]

        exact = [s for s in available_sites if s in tokens]
        missed = [t for t in tokens if t not in exact]
        matched = exact + [s for s in available_sites if s not in exact and any(t in s for t in missed)]
        st.session_state["site_picker_selected"] = [
            s for s in st.session_state["site_picker_selected"] if s in available_sites]

        def _add_sites(found):
            st.session_state["site_picker_selected"] = list(dict.fromkeys(
                st.session_state["site_picker_selected"] + found))

        if tokens:
            st.button(f"➕ Add {len(matched):,} matching site(s)", on_click=_add_sites,
                      args=(matched,), disabled=not matched, use_container_width=True)

        chosen = st.multiselect(f"Choose Site Code(s) — total {len(available_sites):,}",
                                options=available_sites, key="site_picker_selected")
        site_filter = set(chosen) if chosen else None

        if site_filter:
            missing_report = []
            for label, fobj in [("2G", file_2g), ("4G", file_4g), ("5G", file_5g)]:
                if fobj is None:
                    continue
                try:
                    df = get_cached_raw_dump(fobj)
                    site_series = _extract_site_series(df)
                    if site_series is not None:
                        present = set(site_series[site_series != ""].unique())
                        missing = site_filter - present
                        if missing:
                            missing_report.append(f"{label}: {sorted(missing)}")
                except Exception:
                    pass
            if missing_report:
                st.warning("⚠ Some selected sites are not in any file:\n- " + "\n- ".join(missing_report))

    st.header("3. What to Compare")
    include_az = st.checkbox("Azimuth Discrepancies", value=True)
    st.caption("🔹 Needs: `Antenna Azimuth`")
    include_tilt = st.checkbox("Tilt Discrepancies", value=False)
    st.caption("🔹 Needs: `Total Tilt` or `E tilt` + `M tilt`")
    include_height = st.checkbox("Height Discrepancies", value=False)
    st.caption("🔹 Needs: `AntennaMidHight_m`")

    st.header("4. Thresholds (0 = any difference)")
    th_az, th_tilt, th_height = st.columns(3)
    with th_az: az_th = st.number_input("Az (°)", 0.0, 30.0, 0.0, 0.5)
    with th_tilt: tilt_th = st.number_input("Tilt (°)", 0.0, 10.0, 0.0, 0.5)
    with th_height: height_th = st.number_input("Height (m)", 0.0, 10.0, 0.0, 0.5)

    # =========================================================
    # Output Folder — separate widget key & state key
    # =========================================================
    st.header("5. Output Folder")
    st.session_state.setdefault("output_dir_text", str(Path.home() / "OrientationAuditOutput"))

    def _choose_folder():
        picked, _ = pick_folder_dialog(st.session_state["output_dir_text"])
        if picked:
            st.session_state["output_dir_text"] = picked

    output_dir_text = st.text_input("Folder Path", key="output_dir_text")

    c1, c2 = st.columns(2)
    with c1:
        st.button("📂 Choose Folder", use_container_width=True, key="choose_folder_btn", on_click=_choose_folder)
    with c2:
        if st.button("📋 Copy path", use_container_width=True, key="copy_path_btn"):
            try:
                st.iframe(f"<script>navigator.clipboard.writeText({output_dir_text!r});</script>", height=1)
                st.success("Copied")
            except Exception:
                st.info(output_dir_text)

    if st.button("🧹 Clear dump cache", key="clear_dump_cache", use_container_width=True):
        for cn in [
            "orientation_raw_dump_cache", "orientation_normalized_dump_cache",
            "orientation_clean_dump_cache", "orientation_live_dump_cache",
            "orientation_sites_cache", "orientation_file_info",
        ]:
            st.session_state[cn] = {}
        shutil.rmtree(_DISK_CACHE, ignore_errors=True)
        st.session_state["result"] = None
        st.rerun()
    st.caption("Re-uploading the same file loads quickly from the disk cache.")

    _current_result = get_current_result()
    if _current_result is not None:
        if st.button("🔄 Clear result / New run", use_container_width=True):
            st.session_state["result"] = None
            _RESULT_CACHE.unlink(missing_ok=True)
            st.rerun()

    st.header("6. Downloads")
    if _current_result is not None and not _current_result.get("save_error"):
        for i, (label, fname, data) in enumerate(_current_result.get("downloads", [])):
            if isinstance(data, (str, Path)):
                path = Path(data)
                if not path.exists():
                    st.warning(f"File missing: {fname}")
                    continue
                with path.open("rb") as f:
                    st.download_button(label, f.read(), file_name=fname, key=f"dl_{i}", use_container_width=True)
            else:
                st.download_button(label, data, file_name=fname, key=f"dl_{i}", use_container_width=True)
    else:
        st.caption("Download buttons appear here after Run Processing finishes.")


def show_live_timer():
    st.iframe(
        """
        <style>body { margin: 0; background: transparent; }</style>
        <div style="display:flex;align-items:center;gap:12px;padding:12px 16px;border-radius:16px;background:linear-gradient(135deg,#E30613,#F7941E);color:#FFFFFF;box-shadow:0 8px 24px rgba(15,23,42,.18);font-family:Inter,'Segoe UI',Arial,sans-serif;">
            <span style="font-size:26px;">⏱️</span>
            <div>
                <div style="font-size:11px;letter-spacing:.08em;opacity:.78;">PROCESSING AUDIT</div>
                <div id="audit-elapsed" style="font-size:23px;font-weight:700;line-height:1.1;">00:00</div>
            </div>
            <div style="margin-left:auto;font-size:12px;opacity:.72;">Live timer</div>
        </div>
        <script>
            const startedAt = Date.now();
            const elapsedNode = document.getElementById('audit-elapsed');
            function updateElapsed() {
                const totalSeconds = Math.floor((Date.now() - startedAt) / 1000);
                const minutes = String(Math.floor(totalSeconds / 60)).padStart(2, '0');
                const seconds = String(totalSeconds % 60).padStart(2, '0');
                elapsedNode.textContent = minutes + ':' + seconds;
            }
            updateElapsed();
            setInterval(updateElapsed, 1000);
        </script>
        """, height=82,
    )


# =========================================================
# Main Processing
# =========================================================
if run_btn:
    if not file_2g or not file_4g:
        st.error("Upload at least the 2G and 4G dumps.")
        st.stop()
    if not (include_az or include_tilt or include_height):
        st.warning("Select at least one comparison.")
        st.stop()
    if site_mode == "Select Specific Site(s)" and site_filter is None:
        st.warning("Select at least one site.")
        st.stop()

    problems = []
    problems.extend(validate_required_columns(file_2g, "2G", include_az, include_tilt, include_height))
    problems.extend(validate_required_columns(file_4g, "4G", include_az, include_tilt, include_height))
    if file_5g is not None:
        problems.extend(validate_required_columns(file_5g, "5G", include_az, include_tilt, include_height))
    if problems:
        st.error("Fix these problems:\n- " + "\n- ".join(problems))
        st.stop()

    checks = ", ".join(x for x, on in [("Azimuth", include_az), ("Tilt", include_tilt), ("Height", include_height)] if on)
    _Progress.config = (f"Comparisons: {checks} • Thresholds: {az_th}° / {tilt_th}° / {height_th} m • "
                        f"Live files: {'Yes' if any([live_2g, live_4g, live_5g]) else 'No'} • "
                        f"TA/RET: {'Yes' if ta_ret_file else 'No'} • Site tracker: {'Yes' if site_tracker_file else 'No'}")

    started = time.perf_counter()
    st.button("⏹ Stop processing", key="stop_btn",
              help="Stops at the next progress update; a long step finishes first.")
    show_live_timer()
    try:
        with st.spinner("Processing dumps..."):
            result = run_pipeline(
                file_2g, file_4g, file_5g, live_2g, live_4g, live_5g,
                site_filter, az_th, tilt_th, height_th,
                include_az, include_tilt, include_height,
                st.session_state["output_dir_text"],
                ta_ret_file, site_tracker_file
            )
            st.session_state["result"] = result
            _save_result_to_disk(result)
    finally:
        st.session_state["last_run_seconds"] = time.perf_counter() - started
    st.rerun()

_current_result = get_current_result()
_live_files_now = {"2G": live_2g, "4G": live_4g, "5G": live_5g}
if _current_result is not None:
    render_result(_current_result, site_sources=_site_sources, live_files=_live_files_now)
else:
    st.info(
        "← In the sidebar, open **1a. Upload Physical Dumps** and upload the 2G + 4G dumps, "
        "set the Site Filter, choose the discrepancies, then click **Run Processing**."
    )


# particle settings, sent last so they reflect this run's result
st.iframe(
    "<script>window.parent.__fx={results:%s}</script>" % str(get_current_result() is not None).lower(),
    height=1)