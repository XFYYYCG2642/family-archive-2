
# app.py — 拾光 · 熊氏家庭档案馆（产品级升级版）
# 运行：streamlit run app.py

import streamlit as st
import pandas as pd
import json
from pathlib import Path
from datetime import datetime, date, timedelta
import re
import hashlib
import secrets
import base64
import io
import zipfile
import random

# 可选：docx 导入
try:
    from docx import Document  # python-docx
    DOCX_AVAILABLE = True
except Exception:
    DOCX_AVAILABLE = False

# 可选：PDF 导出
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas
    REPORTLAB_AVAILABLE = True
except Exception:
    REPORTLAB_AVAILABLE = False


# =========================
# 0) Paths / Persistence
# =========================
APP_DIR = Path(__file__).parent
DATA_DIR = APP_DIR / "data"
PHOTOS_DIR = DATA_DIR / "photos"
VIDEOS_DIR = DATA_DIR / "videos"
ARCHIVE_DIR = DATA_DIR / "archives"

DATA_DIR.mkdir(exist_ok=True)
PHOTOS_DIR.mkdir(exist_ok=True)
VIDEOS_DIR.mkdir(exist_ok=True)
ARCHIVE_DIR.mkdir(exist_ok=True)

EVENTS_JSON = DATA_DIR / "events.json"
MILESTONES_JSON = DATA_DIR / "milestones.json"
SETTINGS_JSON = DATA_DIR / "settings.json"
GROWTH_JSON = DATA_DIR / "growth.json"
PHOTOS_META_JSON = DATA_DIR / "photos_meta.json"
ANNIVERSARIES_JSON = DATA_DIR / "anniversaries.json"
FAMILY_JSON = DATA_DIR / "family.json"
PEOPLE_JSON = DATA_DIR / "people.json"
ARCHIVE_JSON = DATA_DIR / "archive_docx.json"
ARCHIVE_DOCX = ARCHIVE_DIR / "family_archive.docx"

MAINTENANCE_FLAG = DATA_DIR / "maintenance_disable_auth.flag"

YEAR_OPTIONS = [f"{y}年" for y in range(2000, 2027)]  # 2000-2026


# =========================
# 1) Defaults
# =========================
DEFAULT_SETTINGS = {
    "theme": "雾金高级",
    "privacy_mode": True,
    "readonly_mode": False,
    "site_title": "拾光 · 熊氏家庭档案馆",
    "site_subtitle": "把家谱、影像、里程碑，统一保存与检索。",
    "auth_salt": "",
    "auth_hash": "",
    "auth_enabled": True,
    "recovery_salt": "",
    "recovery_hash": "",
    "recovery_shown": False,
    "my_name_hint": "",  # “我”映射到哪个成员姓名（可选）
}

DEFAULT_EVENTS = [
    {"日期": "2026-01-01", "人物": "全家", "类别": "项目/档案", "事件": "家庭数字档案馆上线：把家谱、影像与大事记结构化保存。"},
    {"日期": "2025-12-15", "人物": "我", "类别": "学习/备考", "事件": "科研与备考进入关键阶段：建立复盘体系，稳定作息与输出节奏。"},
    {"日期": "2023-11-20", "人物": "家族", "类别": "纪念/长辈", "事件": "把长辈口述史整理成文：姓名、世系、迁徙、家训与重要节点。"},
    {"日期": "2000-02-10", "人物": "我", "类别": "出生", "事件": "龙年辰时来到这个家，成为长子。"},
]

DEFAULT_MILESTONES = [
    {"年份": y, "里程碑": ""} for y in range(2000, 2027)
]
DEFAULT_MILESTONES[-1]["里程碑"] = "家庭档案馆上线：让回忆可查询、可备份、可传承。"

DEFAULT_GROWTH = {
    "me_exam": 72, "me_research": 60, "me_family": 85,
    "sis_conf": 78, "sis_explore": 66, "sis_happy": 90,
    "happy_index": {str(y): (60 + (y - 2000) * 1.5) if y < 2026 else 100 for y in range(2000, 2027)}
}

DEFAULT_PHOTOS_META = {}

DEFAULT_ANNIVERSARIES = [
    {"名称": "熊发银 农历生日", "类型": "农历(展示)", "日期": "二月二十六", "说明": "2000年（庚辰年）农历二月二十六日辰时"},
    {"名称": "熊欣 农历生日", "类型": "农历(展示)", "日期": "冬月十六", "说明": "2001年（辛巳年）农历冬月十六日寅时"},
]

DEFAULT_PEOPLE = [
    {"id": "p_xiong_fayin", "name": "熊发银", "aliases": ["我", "哥哥"], "generation": 8, "gender": "男", "zodiac": "龙",
     "education": "硕士研究生", "occupation": "在读学生", "status": "在世",
     "birth": {"calendar": "农历", "year": 2000, "date_text": "二月二十六", "time_text": "辰时（7-8）", "place": "贵州省赫章县朱明镇海田村塘坎组安家坪"},
     "death": None, "spouse": [], "children": [], "notes": "", "source": "manual"},
    {"id": "p_xiong_xin", "name": "熊欣", "aliases": ["妹妹"], "generation": 8, "gender": "女", "zodiac": "蛇",
     "education": "大专", "occupation": "刚毕业备考", "status": "在世",
     "birth": {"calendar": "农历", "year": 2001, "date_text": "冬月十六", "time_text": "寅时（3-4）", "place": "贵州省赫章县朱明镇海田村塘坎组安家坪"},
     "death": None, "spouse": [], "children": [], "notes": "", "source": "manual"},
]

DEFAULT_ARCHIVE_DOCX = {"filename": "", "uploaded_at": "", "text": "", "tables": []}


# =========================
# 2) Utils
# =========================
def load_json(path: Path, default):
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            return default
    return default

def save_json(path: Path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

def sha256_hex(s: str) -> str:
    return hashlib.sha256(s.encode("utf-8")).hexdigest()

def compute_hash(salt_hex: str, secret: str) -> str:
    return sha256_hex(salt_hex + secret)

def make_recovery_key() -> str:
    raw = secrets.token_bytes(12)
    return base64.b32encode(raw).decode("utf-8").replace("=", "")

def ensure_recovery_key_exists(settings: dict):
    if not settings.get("recovery_hash"):
        key = make_recovery_key()
        salt = secrets.token_hex(16)
        settings["recovery_salt"] = salt
        settings["recovery_hash"] = compute_hash(salt, key)
        settings["recovery_shown"] = False
        save_json(SETTINGS_JSON, settings)
        return key
    return None

def safe_filename(name: str) -> str:
    name = name.strip().replace(" ", "_")
    name = re.sub(r"[\\/:*?\"<>|]+", "_", name)
    return name[:140] if len(name) > 140 else name

def ensure_year_dir(year: str) -> Path:
    yd = PHOTOS_DIR / year
    yd.mkdir(parents=True, exist_ok=True)
    return yd

def load_images_in_year(year: str):
    yd = ensure_year_dir(year)
    imgs = []
    for p in sorted(yd.glob("*")):
        if p.suffix.lower() in [".png", ".jpg", ".jpeg", ".webp"]:
            imgs.append(p)
    return imgs

def save_uploaded_images(year: str, files):
    yd = ensure_year_dir(year)
    saved_names = []
    for f in files:
        out = yd / safe_filename(f.name)
        out.write_bytes(f.getbuffer())
        saved_names.append(out.name)
    return saved_names

def delete_image(year: str, filename: str):
    p = PHOTOS_DIR / year / filename
    if p.exists():
        p.unlink()

def save_uploaded_video(file):
    fname = safe_filename(file.name)
    out = VIDEOS_DIR / f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{fname}"
    out.write_bytes(file.getbuffer())
    return out

def parse_date_from_filename(fn: str):
    m = re.match(r"^(\d{4})(\d{2})(\d{2})", fn)
    if m:
        y, mo, d = map(int, m.groups())
        try: return date(y, mo, d)
        except Exception: return None
    m2 = re.match(r"^(\d{4})-(\d{2})-(\d{2})", fn)
    if m2:
        y, mo, d = map(int, m2.groups())
        try: return date(y, mo, d)
        except Exception: return None
    return None

def photo_date(year: str, m: dict):
    d = parse_date_from_filename(m.get("file", ""))
    if d:
        return d
    try:
        ts = datetime.strptime(m.get("ts", ""), "%Y-%m-%d %H:%M:%S").date()
        return ts
    except Exception:
        yy = int(re.sub(r"\D", "", year)[:4] or "2000")
        return date(yy, 1, 1)

def today_local() -> date:
    return date.today()

def next_occurrence_mmdd(mmdd: str) -> date:
    m, d = map(int, mmdd.split("-"))
    y = today_local().year
    cand = date(y, m, d)
    if cand < today_local():
        cand = date(y + 1, m, d)
    return cand

def days_until(dt: date) -> int:
    return (dt - today_local()).days

def mask_location(text: str) -> str:
    if not text:
        return ""
    cut_words = ["组", "院子", "老屋基", "住宅", "窗子", "河边", "塘坎", "安家坪"]
    for w in cut_words:
        idx = text.find(w)
        if idx != -1:
            return text[:idx].rstrip("，。;； ") + "（已打码）"
    return text

def build_family_graph_from_people(people: list):
    name_to_id = {p["name"]: p["id"] for p in people if p.get("name") and p.get("id")}
    nodes, edges = [], []
    for p in people:
        label = f'{p["name"]}\\n第{p.get("generation","?")}世 · {p.get("gender","")}'
        if p.get("status") == "已故":
            label += "\\n🕯️ 已故"
        nodes.append({"id": p["id"], "label": label})

    seen_pair = set()
    for p in people:
        for sp in (p.get("spouse") or []):
            if sp in name_to_id:
                a, b = p["id"], name_to_id[sp]
                key = tuple(sorted([a, b]))
                if key not in seen_pair:
                    edges.append({"from": a, "to": b, "type": "spouse"})
                    seen_pair.add(key)

    for parent in people:
        for child_name in (parent.get("children") or []):
            if child_name in name_to_id:
                edges.append({"from": parent["id"], "to": name_to_id[child_name], "type": "parent"})
    return {"nodes": nodes, "edges": edges}

def build_backup_zip(include_media: bool = False) -> bytes:
    mem = io.BytesIO()
    with zipfile.ZipFile(mem, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for p in [EVENTS_JSON, MILESTONES_JSON, SETTINGS_JSON, GROWTH_JSON, PHOTOS_META_JSON,
                  ANNIVERSARIES_JSON, FAMILY_JSON, PEOPLE_JSON, ARCHIVE_JSON]:
            if p.exists():
                z.write(p, arcname=str(p.relative_to(APP_DIR)))
        if ARCHIVE_DOCX.exists():
            z.write(ARCHIVE_DOCX, arcname=str(ARCHIVE_DOCX.relative_to(APP_DIR)))

        if include_media:
            for root in [PHOTOS_DIR, VIDEOS_DIR]:
                if root.exists():
                    for fp in root.rglob("*"):
                        if fp.is_file():
                            z.write(fp, arcname=str(fp.relative_to(APP_DIR)))
    return mem.getvalue()

def docx_extract_all(docx_path: Path):
    if not DOCX_AVAILABLE:
        return {"text": "（缺少 python-docx，无法解析 DOCX）", "tables": []}
    try:
        doc = Document(str(docx_path))
        paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        tables = []
        for t in doc.tables:
            rows = []
            for r in t.rows:
                rows.append([c.text.strip() for c in r.cells])
            rows = [r for r in rows if any(x.strip() for x in r)]
            if rows:
                tables.append(rows)
        return {"text": "\n".join(paras), "tables": tables}
    except Exception as e:
        return {"text": f"（解析失败：{e}）", "tables": []}

def normalize_people_id(name: str) -> str:
    s = re.sub(r"\s+", "", name)
    s = re.sub(r"[^\w\u4e00-\u9fff]+", "", s)
    return "p_" + sha256_hex(s)[:10]

def ensure_photo_meta_schema():
    changed = False
    for y in YEAR_OPTIONS:
        lst = st.session_state.photos_meta.get(y, [])
        new_lst = []
        for m in lst:
            if not isinstance(m, dict) or "file" not in m:
                continue
            if "title" not in m: m["title"] = ""; changed = True
            if "desc" not in m: m["desc"] = ""; changed = True
            if "tags" not in m or m["tags"] is None: m["tags"] = []; changed = True
            if "people" not in m or m["people"] is None: m["people"] = []; changed = True
            if "fav" not in m: m["fav"] = False; changed = True
            if "ts" not in m: m["ts"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S"); changed = True
            new_lst.append(m)
        st.session_state.photos_meta[y] = new_lst
    if changed:
        save_json(PHOTOS_META_JSON, st.session_state.photos_meta)

def ensure_people_schema():
    changed = False
    for i, p in enumerate(st.session_state.people):
        if "aliases" not in p or p["aliases"] is None:
            st.session_state.people[i]["aliases"] = []
            changed = True
        if "spouse" not in p or p["spouse"] is None:
            st.session_state.people[i]["spouse"] = []
            changed = True
        if "children" not in p or p["children"] is None:
            st.session_state.people[i]["children"] = []
            changed = True
        if "birth" not in p:
            st.session_state.people[i]["birth"] = None
            changed = True
    if changed:
        save_json(PEOPLE_JSON, st.session_state.people)

def ensure_year_meta_sync(year: str):
    ensure_year_dir(year)
    meta = st.session_state.photos_meta.get(year, [])
    files = [p.name for p in load_images_in_year(year)]
    exist = set(m.get("file") for m in meta)
    changed = False
    for fn in files:
        if fn not in exist:
            meta.append({
                "file": fn, "title": "", "desc": "",
                "tags": [], "people": [], "fav": False,
                "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            })
            changed = True
    if changed:
        st.session_state.photos_meta[year] = meta
        save_json(PHOTOS_META_JSON, st.session_state.photos_meta)
    return meta

def event_date_mmdd(evt_date: str):
    try:
        d = datetime.strptime(str(evt_date), "%Y-%m-%d").date()
        return d.strftime("%m-%d"), d.month
    except Exception:
        return None, None

def render_kpi(items):
    cols = st.columns(len(items))
    for i, (label, value) in enumerate(items):
        with cols[i]:
            st.metric(label, value)

def person_aliases(person: dict):
    aliases = set()
    n = (person.get("name","") or "").strip()
    if n:
        aliases.add(n)
    for a in (person.get("aliases") or []):
        if a and str(a).strip():
            aliases.add(str(a).strip())
    hint = (st.session_state.settings.get("my_name_hint","") or "").strip()
    if hint and n == hint:
        aliases.add("我")
    return sorted(aliases)

def match_person_in_text(person: dict, text: str) -> bool:
    if not text:
        return False
    t = str(text).lower()
    for a in person_aliases(person):
        if a and a.lower() in t:
            return True
    return False

def related_events_for_person(person: dict) -> pd.DataFrame:
    df = pd.DataFrame(st.session_state.events)
    if df.empty:
        return df
    mask = df.apply(lambda r: match_person_in_text(person, r.get("人物","")) or match_person_in_text(person, r.get("事件","")), axis=1)
    out = df[mask].copy()
    out["_d"] = pd.to_datetime(out["日期"], errors="coerce")
    out = out.sort_values("_d", ascending=False).drop(columns=["_d"])
    return out

def related_photos_for_person(person: dict, limit=80):
    hits = []
    aliases = set(person_aliases(person))
    for y in YEAR_OPTIONS:
        meta = st.session_state.photos_meta.get(y, [])
        for m in meta:
            ppl = set(m.get("people") or [])
            if ppl.intersection(aliases):
                p = PHOTOS_DIR / y / m["file"]
                if p.exists():
                    hits.append((y, m, p))
                    continue
            blob = f"{m.get('title','')} {m.get('desc','')} {' '.join(m.get('tags') or [])} {m.get('file','')}"
            if match_person_in_text(person, blob):
                p = PHOTOS_DIR / y / m["file"]
                if p.exists():
                    hits.append((y, m, p))
    hits = sorted(hits, key=lambda x: photo_date(x[0], x[1]), reverse=True)
    return hits[:limit]

def memory_events(mmdd: str = None, month: int = None, mmdd_list=None):
    df = pd.DataFrame(st.session_state.events)
    if df.empty:
        return df
    mmdds, months = [], []
    for d in df["日期"].astype(str).tolist():
        md, mo = event_date_mmdd(d)
        mmdds.append(md)
        months.append(mo)
    df["_mmdd"] = mmdds
    df["_mo"] = months
    if mmdd:
        df = df[df["_mmdd"] == mmdd]
    if month:
        df = df[df["_mo"] == month]
    if mmdd_list:
        df = df[df["_mmdd"].isin(mmdd_list)]
    df["_d"] = pd.to_datetime(df["日期"], errors="coerce")
    df = df.sort_values("_d", ascending=False).drop(columns=["_d"])
    return df.drop(columns=["_mmdd","_mo"], errors="ignore")

def memory_photos(mmdd: str = None, month: int = None, mmdd_list=None, limit=48):
    hits = []
    for y in YEAR_OPTIONS:
        meta = st.session_state.photos_meta.get(y, [])
        for m in meta:
            d = photo_date(y, m)
            if mmdd and d.strftime("%m-%d") != mmdd:
                continue
            if month and d.month != month:
                continue
            if mmdd_list and d.strftime("%m-%d") not in set(mmdd_list):
                continue
            p = PHOTOS_DIR / y / m["file"]
            if p.exists():
                hits.append((y, m, p, d))
    hits = sorted(hits, key=lambda x: x[3], reverse=True)
    return hits[:limit]

def week_mmdd_list(today=None):
    today = today or today_local()
    start = today - timedelta(days=today.weekday())  # Monday
    mmdds = [(start + timedelta(days=i)).strftime("%m-%d") for i in range(7)]
    return mmdds

def sample_recommend_photos(k=9):
    # 收藏优先 + 最近优先（简单权重）
    pool = []
    for y in YEAR_OPTIONS:
        meta = st.session_state.photos_meta.get(y, [])
        for m in meta:
            p = PHOTOS_DIR / y / m["file"]
            if not p.exists():
                continue
            d = photo_date(y, m)
            w = 1.0
            if m.get("fav"):
                w *= 4.0
            # 越近权重越高（按年衰减）
            w *= max(1.0, 1.0 + (d.year - 2000) / 10.0)
            pool.append((w, y, m, p, d))
    if not pool:
        return []
    # 轮盘抽样去重
    chosen = []
    used = set()
    for _ in range(min(k, len(pool))):
        total = sum(x[0] for x in pool if x[3].name not in used)
        if total <= 0:
            break
        r = random.random() * total
        acc = 0.0
        pick = None
        for w, y, m, p, d in pool:
            if p.name in used:
                continue
            acc += w
            if acc >= r:
                pick = (y, m, p, d)
                break
        if pick:
            used.add(pick[2].name)
            chosen.append(pick)
    return chosen

def timeline(df: pd.DataFrame):
    st.markdown("<div class='timeline'>", unsafe_allow_html=True)
    for _, r in df.iterrows():
        st.markdown(
            f"""
            <div class="t-item">
              <div class="t-dot"></div>
              <p class="t-title">{r["日期"]} · {r["事件"]}</p>
              <div class="t-sub">人物：{r["人物"]} ｜ 类别：{r["类别"]}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    st.markdown("</div>", unsafe_allow_html=True)

def badge_row(*tags):
    return " ".join([f"<span class='badge'>{t}</span>" for t in tags if t and str(t).strip()])

def parse_year_folder(name: str):
    # "2000", "2000年", "2000-xxx" 等
    m = re.search(r"(19\d{2}|20\d{2})", name)
    if not m:
        return None
    y = int(m.group(1))
    if 2000 <= y <= 2026:
        return f"{y}年"
    return None

def import_zip_to_photos(zip_bytes: bytes):
    """
    支持 ZIP 结构：
      - 2000/xxx.jpg
      - 2000年/xxx.jpg
      - photos/2001/xxx.png
    如果无法识别年份，则默认放入 2026年
    """
    added = 0
    warnings = []
    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as z:
        for info in z.infolist():
            if info.is_dir():
                continue
            fn = info.filename.replace("\\", "/")
            ext = Path(fn).suffix.lower()
            if ext not in [".png", ".jpg", ".jpeg", ".webp"]:
                continue

            parts = [p for p in fn.split("/") if p.strip()]
            year = None
            # 从路径任何一段尝试提取年份
            for seg in parts[:-1]:
                y = parse_year_folder(seg)
                if y:
                    year = y
                    break
            if not year:
                year = "2026年"

            target_dir = ensure_year_dir(year)
            raw_name = parts[-1]
            out_name = safe_filename(raw_name)
            out_path = target_dir / out_name

            # 同名冲突：自动加后缀
            if out_path.exists():
                stem = out_path.stem
                suf = out_path.suffix
                out_name = f"{stem}_{secrets.token_hex(2)}{suf}"
                out_path = target_dir / out_name

            try:
                out_path.write_bytes(z.read(info))
                added += 1
                # 同步 meta
                meta2 = st.session_state.photos_meta.get(year, [])
                meta2.append({
                    "file": out_name, "title": "", "desc": "",
                    "tags": [], "people": [], "fav": False,
                    "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                })
                st.session_state.photos_meta[year] = meta2
            except Exception as e:
                warnings.append(f"{fn} 导入失败：{e}")

    save_json(PHOTOS_META_JSON, st.session_state.photos_meta)
    return added, warnings

def export_member_pdf(person: dict, ev_df: pd.DataFrame, photos: list):
    """
    导出成员 PDF（不嵌图片，避免体积爆炸；给出照片清单+摘要）
    """
    if not REPORTLAB_AVAILABLE:
        return None, "缺少 reportlab，无法导出 PDF。"

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    width, height = A4

    # 尝试注册中文字体（如果系统无该字体，也能跑，只是中文可能显示为方块）
    # 你可以把字体文件放到 data/fonts 目录，然后改路径
    try:
        font_path = str((DATA_DIR / "fonts" / "NotoSansSC-Regular.ttf").resolve())
        if Path(font_path).exists():
            pdfmetrics.registerFont(TTFont("NotoSansSC", font_path))
            c.setFont("NotoSansSC", 14)
        else:
            c.setFont("Helvetica", 14)
    except Exception:
        c.setFont("Helvetica", 14)

    y = height - 48
    c.drawString(42, y, f"成员档案：{person.get('name','')}")
    y -= 22
    c.setFont(c._fontname, 10)
    c.drawString(42, y, f"导出时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    y -= 18

    def line(text, step=14):
        nonlocal y
        if y < 70:
            c.showPage()
            y = height - 50
            c.setFont(c._fontname, 10)
        c.drawString(42, y, text[:120])
        y -= step

    line("— 基本信息 —", 16)
    line(f"世代：第{person.get('generation','?')}世    性别：{person.get('gender','')}    属相：{person.get('zodiac','')}")
    line(f"学历：{person.get('education','')}    职业：{person.get('occupation','')}    状态：{person.get('status','')}")
    aliases = "、".join(person.get("aliases") or [])
    if aliases:
        line(f"别名：{aliases}")

    b = person.get("birth") or {}
    if b:
        line(f"出生：{b.get('year','?')} · {b.get('calendar','')} {b.get('date_text','')} {b.get('time_text','')}")
        line(f"地点：{b.get('place','')}")
    if person.get("spouse"):
        line("配偶：" + "、".join(person.get("spouse") or []))
    if person.get("children"):
        line("子女：" + "、".join(person.get("children") or []))
    if person.get("notes"):
        line("备注：" + (person.get("notes","")[:110]))

    line("", 10)
    line("— 关联大事记（最多 25 条）—", 16)
    if ev_df is None or ev_df.empty:
        line("（无）")
    else:
        for _, r in ev_df.head(25).iterrows():
            line(f"{r['日期']}  [{r['类别']}]  {r['事件']}", 12)

    line("", 10)
    line("— 关联照片清单（最多 60 张）—", 16)
    if not photos:
        line("（无）")
    else:
        for y0, m, p, d in photos[:60]:
            title = m.get("title") or "（未命名）"
            line(f"{d.strftime('%Y-%m-%d')}  {y0}  {p.name}  {title}", 12)

    c.save()
    buf.seek(0)
    return buf.getvalue(), None


# =========================
# 3) Streamlit Config
# =========================
st.set_page_config(page_title="拾光 · 家庭档案馆", page_icon="🏠", layout="wide")


# =========================
# 4) State Init
# =========================
if "settings" not in st.session_state:
    st.session_state.settings = load_json(SETTINGS_JSON, DEFAULT_SETTINGS)
if "events" not in st.session_state:
    st.session_state.events = load_json(EVENTS_JSON, DEFAULT_EVENTS)
if "milestones" not in st.session_state:
    st.session_state.milestones = load_json(MILESTONES_JSON, DEFAULT_MILESTONES)
if "growth" not in st.session_state:
    st.session_state.growth = load_json(GROWTH_JSON, DEFAULT_GROWTH)
if "photos_meta" not in st.session_state:
    st.session_state.photos_meta = load_json(PHOTOS_META_JSON, DEFAULT_PHOTOS_META)
if "anniversaries" not in st.session_state:
    st.session_state.anniversaries = load_json(ANNIVERSARIES_JSON, DEFAULT_ANNIVERSARIES)
if "people" not in st.session_state:
    st.session_state.people = load_json(PEOPLE_JSON, DEFAULT_PEOPLE)
if "archive_docx" not in st.session_state:
    st.session_state.archive_docx = load_json(ARCHIVE_JSON, DEFAULT_ARCHIVE_DOCX)

ensure_people_schema()
ensure_photo_meta_schema()

if "family" not in st.session_state:
    fam = load_json(FAMILY_JSON, None)
    st.session_state.family = fam if isinstance(fam, dict) else build_family_graph_from_people(st.session_state.people)

# 持久化
save_json(SETTINGS_JSON, st.session_state.settings)
save_json(EVENTS_JSON, st.session_state.events)
save_json(MILESTONES_JSON, st.session_state.milestones)
save_json(GROWTH_JSON, st.session_state.growth)
save_json(PHOTOS_META_JSON, st.session_state.photos_meta)
save_json(ANNIVERSARIES_JSON, st.session_state.anniversaries)
save_json(PEOPLE_JSON, st.session_state.people)
save_json(FAMILY_JSON, st.session_state.family)
save_json(ARCHIVE_JSON, st.session_state.archive_docx)


# =========================
# 5) Theme + Premium CSS
# =========================
THEMES = {
    "奶油日间": {
        "--bg": "#FBFAF7", "--panel": "#FFFFFF", "--card": "#FFFFFF",
        "--text": "#201A16", "--muted": "#6F645E", "--muted2": "#9A8F88",
        "--border": "#EFE7DA", "--accent": "#B97852", "--accent2": "#8E6A5D",
        "--shadow": "0 18px 40px rgba(0,0,0,0.06)", "--shadow2": "0 10px 24px rgba(0,0,0,0.05)",
        "--glass": "rgba(255,255,255,0.70)", "--glass2": "rgba(255,255,255,0.52)",
    },
    "暗黑夜景": {
        "--bg": "#0B0F14", "--panel": "#0E141B", "--card": "#0F1720",
        "--text": "#E9EEF5", "--muted": "#A7B0BE", "--muted2": "#8592A3",
        "--border": "#1C2633", "--accent": "#E39A6B", "--accent2": "#B9C2D0",
        "--shadow": "0 20px 55px rgba(0,0,0,0.55)", "--shadow2": "0 12px 30px rgba(0,0,0,0.45)",
        "--glass": "rgba(14,20,27,0.72)", "--glass2": "rgba(14,20,27,0.50)",
    },
    "雾金高级": {
        "--bg": "#F6F7FB", "--panel": "#FFFFFF", "--card": "#FFFFFF",
        "--text": "#12141A", "--muted": "#556070", "--muted2": "#8A94A3",
        "--border": "#E7EAF2", "--accent": "#9C7A3C", "--accent2": "#2E333B",
        "--shadow": "0 20px 55px rgba(26, 32, 44, 0.08)", "--shadow2": "0 12px 30px rgba(26, 32, 44, 0.06)",
        "--glass": "rgba(255,255,255,0.74)", "--glass2": "rgba(255,255,255,0.54)",
    },
}

theme = st.session_state.settings.get("theme", "雾金高级")
if theme not in THEMES:
    theme = "雾金高级"
VARS = THEMES[theme]

if theme == "暗黑夜景":
    bg_grad = """
      radial-gradient(1100px 620px at 12% 8%, rgba(227,154,107,0.16), transparent 60%),
      radial-gradient(900px 520px at 86% 18%, rgba(185,120,82,0.10), transparent 60%),
    """
elif theme == "奶油日间":
    bg_grad = """
      radial-gradient(1100px 620px at 12% 8%, rgba(185,120,82,0.18), transparent 60%),
      radial-gradient(900px 520px at 86% 18%, rgba(227,154,107,0.14), transparent 60%),
    """
else:
    bg_grad = """
      radial-gradient(1100px 620px at 10% 10%, rgba(156,122,60,0.16), transparent 60%),
      radial-gradient(900px 520px at 88% 18%, rgba(46,51,59,0.09), transparent 60%),
    """

st.markdown(
    f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Noto+Sans+SC:wght@300;400;600;700&family=Playfair+Display:wght@500;700&display=swap');
:root {{
  {''.join([f"{k}:{v};" for k,v in VARS.items()])}
}}
.stApp {{
  background: {bg_grad} var(--bg);
  color: var(--text);
  font-family: "Noto Sans SC", system-ui, -apple-system, Segoe UI, Roboto, "Helvetica Neue", Arial;
}}
.block-container {{ padding-top: 1.05rem; padding-bottom: 2.8rem; max-width: 1220px; }}
header, footer, #MainMenu {{visibility: hidden;}}
[data-testid="stSidebar"] {{ background: var(--panel); border-right: 1px solid var(--border); }}

.h-title {{ font-family: "Playfair Display", serif; letter-spacing: 0.18px; }}
.hr-soft {{ margin: 14px 0 26px 0; border: none; border-top: 1px solid var(--border); }}
.small-note {{ color: var(--muted2); font-size: 0.92rem; }}
.kpi-note {{ color: var(--muted); font-size: 0.92rem; }}

.hero {{
  border-radius: 22px;
  border: 1px solid var(--border);
  background: linear-gradient(135deg, rgba(156,122,60,0.16), rgba(255,255,255,0.0));
  box-shadow: var(--shadow);
  padding: 26px 22px;
}}
.hero h1 {{ margin: 0; font-size: 2.28rem; }}
.hero p {{ margin: 10px 0 0 0; color: var(--muted); line-height: 1.75; font-size: 1.03rem; }}

.card {{
  background-color: var(--card);
  border: 1px solid var(--border);
  border-radius: 18px;
  padding: 18px 18px 14px 18px;
  box-shadow: var(--shadow2);
}}
.card:hover {{ transform: translateY(-2px); transition: 0.18s ease; }}

.pill {{
  display:inline-block; padding: 6px 12px; border-radius: 999px;
  border: 1px solid var(--border); color: var(--muted);
  background: rgba(255,255,255,0.02); margin-right: 8px; font-size: 0.88rem;
}}

.sticky-nav {{
  position: sticky; top: 0; z-index: 50; padding-top: 10px; padding-bottom: 10px;
  background: transparent;
}}
div[role="radiogroup"] {{
  background: var(--glass);
  border: 1px solid var(--border);
  border-radius: 18px;
  padding: 10px 12px;
  box-shadow: var(--shadow2);
  backdrop-filter: blur(14px);
}}
div[role="radiogroup"] label {{
  padding: 6px 14px; border-radius: 999px; margin-right: 8px;
}}
div[role="radiogroup"] label:hover {{
  background: rgba(156,122,60,0.10);
}}

.timeline {{ border-left: 2px solid var(--border); padding-left: 18px; }}
.t-item {{ position: relative; margin-bottom: 14px; }}
.t-dot {{
  position:absolute; left: -10px; top: 8px; width: 12px; height: 12px;
  border-radius: 999px; background: var(--accent);
  box-shadow: 0 0 0 5px rgba(156,122,60,0.15);
}}
.t-title {{ font-weight: 900; margin: 0; }}
.t-sub {{ color: var(--muted2); font-size: 0.88rem; margin-top: 3px; }}

.badge {{
  display:inline-block; padding: 4px 10px; border-radius: 999px;
  border: 1px solid var(--border); background: rgba(156,122,60,0.08);
  color: var(--accent2); font-size: 0.84rem; margin-right: 6px;
}}

div.stButton > button {{
  border-radius: 14px !important;
  border: 1px solid var(--border) !important;
  background: var(--glass2) !important;
  color: var(--text) !important;
  padding: 10px 12px !important;
  box-shadow: var(--shadow2) !important;
}}
div.stButton > button:hover {{
  transform: translateY(-1px);
  background: rgba(156,122,60,0.10) !important;
}}
</style>
""",
    unsafe_allow_html=True,
)


# =========================
# 6) Sidebar
# =========================
with st.sidebar:
    st.markdown(f"<h2 class='h-title' style='text-align:center;margin-bottom:2px;'>{st.session_state.settings.get('site_title')}</h2>", unsafe_allow_html=True)
    st.markdown(f"<div class='small-note' style='text-align:center;margin-bottom:10px;'>{st.session_state.settings.get('site_subtitle')}</div>", unsafe_allow_html=True)
    st.divider()

    theme_choice = st.radio("主题风格", list(THEMES.keys()),
                            index=list(THEMES.keys()).index(st.session_state.settings.get("theme","雾金高级")),
                            key="theme_radio")
    if theme_choice != st.session_state.settings.get("theme"):
        st.session_state.settings["theme"] = theme_choice
        save_json(SETTINGS_JSON, st.session_state.settings)
        st.rerun()

    privacy = st.toggle("隐私模式（隐藏详细地址）", value=bool(st.session_state.settings.get("privacy_mode", True)))
    if privacy != st.session_state.settings.get("privacy_mode", True):
        st.session_state.settings["privacy_mode"] = privacy
        save_json(SETTINGS_JSON, st.session_state.settings)
        st.rerun()

    readonly = st.toggle("只读展示模式（分享给亲戚）", value=bool(st.session_state.settings.get("readonly_mode", False)))
    if readonly != st.session_state.settings.get("readonly_mode", False):
        st.session_state.settings["readonly_mode"] = readonly
        save_json(SETTINGS_JSON, st.session_state.settings)
        st.rerun()

    st.divider()

    total_people = len(st.session_state.people)
    total_events = len(st.session_state.events)
    total_photos = sum(len(load_images_in_year(y)) for y in YEAR_OPTIONS)
    total_videos = len(list(VIDEOS_DIR.glob("*"))) if VIDEOS_DIR.exists() else 0

    st.markdown("#### 快速概览")
    st.write(f"- 成员档案：**{total_people}** 人")
    st.write(f"- 大事记：**{total_events}** 条")
    st.write(f"- 相册：**{total_photos}** 张")
    st.write(f"- 影像：**{total_videos}** 个")

    if readonly:
        st.info("当前为只读展示模式：上传/编辑/删除已隐藏。")


# =========================
# 7) Auth Gate
# =========================
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

def auth_gate() -> bool:
    s = st.session_state.settings

    if MAINTENANCE_FLAG.exists():
        st.session_state.authenticated = True
        return True

    if not s.get("auth_enabled", True):
        st.session_state.authenticated = True
        return True

    if not s.get("auth_hash"):
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown("### 🔐 首次使用：设置访问密码")
        with st.form("set_pwd", clear_on_submit=True):
            p1 = st.text_input("设置新密码", type="password")
            p2 = st.text_input("确认新密码", type="password")
            ok = st.form_submit_button("保存并进入")

        if ok:
            if not p1 or len(p1) < 4:
                st.error("密码至少 4 位。")
            elif p1 != p2:
                st.error("两次密码不一致。")
            else:
                salt = secrets.token_hex(16)
                s["auth_salt"] = salt
                s["auth_hash"] = compute_hash(salt, p1)
                rec = ensure_recovery_key_exists(s)
                save_json(SETTINGS_JSON, s)
                st.session_state.settings = s
                st.session_state.authenticated = True
                st.success("密码已设置 ✅")
                if rec:
                    st.warning("⚠️ 请保存恢复密钥（只显示一次）")
                    st.code(rec)
                st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)
        return False

    if st.session_state.authenticated:
        return True

    st.markdown("<div class='card'>", unsafe_allow_html=True)
    st.markdown("### 🔐 请输入访问密码")
    tab_login, tab_reset = st.tabs(["登录", "忘记密码（恢复密钥重置）"])

    with tab_login:
        with st.form("login", clear_on_submit=True):
            p = st.text_input("密码", type="password")
            ok = st.form_submit_button("进入")
        if ok:
            if compute_hash(s.get("auth_salt", ""), p) == s.get("auth_hash", ""):
                st.session_state.authenticated = True
                st.success("验证通过 ✅")
                st.rerun()
            else:
                st.error("密码错误。")

    with tab_reset:
        st.caption("输入恢复密钥即可重置密码（无需破解）。")
        with st.form("reset_by_recovery", clear_on_submit=True):
            rk = st.text_input("恢复密钥（Recovery Key）", type="password")
            np1 = st.text_input("新密码", type="password")
            np2 = st.text_input("确认新密码", type="password")
            ok2 = st.form_submit_button("重置密码")
        if ok2:
            if not rk or not np1 or len(np1) < 4:
                st.error("恢复密钥不能为空，新密码至少 4 位。")
            elif np1 != np2:
                st.error("两次新密码不一致。")
            else:
                if compute_hash(s.get("recovery_salt", ""), rk) == s.get("recovery_hash", ""):
                    salt = secrets.token_hex(16)
                    s["auth_salt"] = salt
                    s["auth_hash"] = compute_hash(salt, np1)
                    new_rk = make_recovery_key()
                    rs = secrets.token_hex(16)
                    s["recovery_salt"] = rs
                    s["recovery_hash"] = compute_hash(rs, new_rk)
                    s["recovery_shown"] = False
                    save_json(SETTINGS_JSON, s)
                    st.session_state.settings = s
                    st.session_state.authenticated = True
                    st.success("密码已重置 ✅（恢复密钥已轮换）")
                    st.warning("⚠️ 请保存新的恢复密钥（只显示一次）")
                    st.code(new_rk)
                    st.rerun()
                else:
                    st.error("恢复密钥不正确。")

    st.caption("没有恢复密钥：创建 data/maintenance_disable_auth.flag（空文件）进入维护模式。")
    st.markdown("</div>", unsafe_allow_html=True)
    return False

if not auth_gate():
    st.stop()

READONLY = bool(st.session_state.settings.get("readonly_mode", False))


# =========================
# 8) Navigation
# =========================
NAV = {
    "home": "🏡 首页",
    "mem": "🪄 回忆",
    "member": "🧑‍💼 成员主页",
    "people": "👪 成员档案",
    "years": "🗓️ 往年相册",
    "events": "📜 大事记",
    "growth": "🌱 生长线",
    "media": "🎬 影像",
    "tree": "🌳 家族树",
    "anniv": "⏳ 纪念日",
    "archive": "📄 家庭档案(DOCX)",
    "settings": "⚙️ 设置",
}

if "nav_key" not in st.session_state:
    st.session_state.nav_key = "home"

st.markdown("<div class='sticky-nav'>", unsafe_allow_html=True)
nav_key = st.radio(
    "导航",
    options=list(NAV.keys()),
    format_func=lambda k: NAV[k],
    horizontal=True,
    key="nav_key",
    label_visibility="collapsed",
)
st.markdown("</div>", unsafe_allow_html=True)
st.markdown("<hr class='hr-soft'>", unsafe_allow_html=True)


# =========================
# 9) Pages
# =========================
def page_home():
    st.markdown(
        f"""
        <div class="hero">
          <h1 class="h-title">{st.session_state.settings.get("site_title")}</h1>
          <p>{st.session_state.settings.get("site_subtitle")}</p>
          <div style="margin-top:12px;">
            <span class="pill">本周回忆</span>
            <span class="pill">智能推荐（收藏优先）</span>
            <span class="pill">成员传记 PDF</span>
            <span class="pill">ZIP 批量导入相册</span>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    total_people = len(st.session_state.people)
    total_events = len(st.session_state.events)
    total_photos = sum(len(load_images_in_year(y)) for y in YEAR_OPTIONS)
    total_videos = len(list(VIDEOS_DIR.glob("*"))) if VIDEOS_DIR.exists() else 0

    render_kpi([
        ("成员档案", f"{total_people} 人"),
        ("大事记", f"{total_events} 条"),
        ("相册", f"{total_photos} 张"),
        ("影像", f"{total_videos} 个"),
    ])

    t = today_local()
    mmdd = t.strftime("%m-%d")
    week_list = week_mmdd_list(t)

    c1, c2 = st.columns([1.25, 1])

    with c1:
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.subheader("🪄 本周回忆（同周）")
        ev = memory_events(mmdd_list=week_list).head(10)
        if ev.empty:
            st.caption("本周没有历史大事记。")
        else:
            for _, r in ev.iterrows():
                st.markdown(f"- **{r['日期']}** · {r['事件']}  `({r['人物']}/{r['类别']})`")

        pics = memory_photos(mmdd_list=week_list, limit=12)
        if pics:
            cols = st.columns(3)
            for i, (_, m, p, d) in enumerate(pics[:12]):
                with cols[i % 3]:
                    st.image(str(p), use_container_width=True)
                    st.caption(f"{d.strftime('%Y-%m-%d')} · {(m.get('title') or '（未命名）')}")
        st.markdown("</div>", unsafe_allow_html=True)

    with c2:
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.subheader(f"✨ 今日回忆（{mmdd}）")
        ev2 = memory_events(mmdd=mmdd).head(6)
        if ev2.empty:
            st.caption("今日暂无同日大事记。")
        else:
            for _, r in ev2.iterrows():
                st.markdown(f"- **{r['日期']}** · {r['事件']}  `({r['人物']}/{r['类别']})`")

        st.subheader("🎯 智能推荐（收藏优先）")
        rec = sample_recommend_photos(k=9)
        if not rec:
            st.caption("暂无可推荐照片（先去相册上传或收藏 ⭐）。")
        else:
            cols = st.columns(3)
            for i, (y, m, p, d) in enumerate(rec):
                with cols[i % 3]:
                    st.image(str(p), use_container_width=True)
                    star = " ⭐" if m.get("fav") else ""
                    st.caption(f"{d.strftime('%Y-%m-%d')} · {(m.get('title') or '（未命名）')}{star}")
        st.markdown("</div>", unsafe_allow_html=True)

    st.markdown("### 🔎 全局搜索（成员 + 大事记）")
    q = st.text_input("输入关键词", placeholder="例如：熊发银 / 备考 / 2023 ...", key="global_search")
    if q.strip():
        qq = q.strip().lower()
        ev_all = pd.DataFrame(st.session_state.events)
        ev_hit = ev_all[ev_all["事件"].str.lower().str.contains(qq, na=False)].head(8)

        rows = []
        for p in st.session_state.people:
            blob = json.dumps(p, ensure_ascii=False).lower()
            if qq in blob:
                rows.append(p)
        rows = rows[:10]

        a, b = st.columns([1, 1])
        with a:
            st.markdown("**匹配的大事记**")
            if ev_hit.empty:
                st.caption("暂无匹配。")
            else:
                for _, r in ev_hit.iterrows():
                    st.markdown(f"- **{r['日期']}** · {r['事件']}  `({r['类别']})`")
        with b:
            st.markdown("**匹配的成员**")
            if not rows:
                st.caption("暂无匹配。")
            else:
                for p in rows:
                    st.markdown(f"- **{p['name']}**（第{p.get('generation','?')}世 · {p.get('gender','')}）")


def page_memory():
    st.title("🪄 回忆（同日 / 同月 / 同周）")
    st.caption("像相册 App 的“回忆”一样：自动把历史同一天/同一周/同一月的照片与记录召回。")
    st.divider()

    t = today_local()
    mmdd = t.strftime("%m-%d")
    month = t.month
    week_list = week_mmdd_list(t)

    tab1, tab2, tab3 = st.tabs([f"📅 同日（{mmdd}）", f"🧭 同周（本周）", f"🗓️ 同月（{month}月）"])

    with tab1:
        st.subheader("同日 · 大事记")
        df = memory_events(mmdd=mmdd)
        if df.empty:
            st.info("没有同日大事记。")
        else:
            timeline(df.head(60))

        st.subheader("同日 · 照片")
        pics = memory_photos(mmdd=mmdd, limit=60)
        if not pics:
            st.info("没有同日照片（建议用 YYYYMMDD_描述.jpg 命名）。")
        else:
            cols = st.columns(4)
            for i, (_, m, p, d) in enumerate(pics[:40]):
                with cols[i % 4]:
                    st.image(str(p), use_container_width=True)
                    st.caption(f"{d.strftime('%Y-%m-%d')} · {(m.get('title') or '（未命名）')}")

    with tab2:
        st.subheader("同周 · 大事记")
        dfw = memory_events(mmdd_list=week_list)
        if dfw.empty:
            st.info("没有同周大事记。")
        else:
            timeline(dfw.head(80))

        st.subheader("同周 · 照片")
        picsw = memory_photos(mmdd_list=week_list, limit=90)
        if not picsw:
            st.info("没有同周照片。")
        else:
            cols = st.columns(4)
            for i, (_, m, p, d) in enumerate(picsw[:48]):
                with cols[i % 4]:
                    st.image(str(p), use_container_width=True)
                    st.caption(f"{d.strftime('%Y-%m-%d')} · {(m.get('title') or '（未命名）')}")

    with tab3:
        st.subheader("同月 · 大事记")
        dfm = memory_events(month=month)
        if dfm.empty:
            st.info("没有同月大事记。")
        else:
            timeline(dfm.head(90))

        st.subheader("同月 · 照片")
        picsm = memory_photos(month=month, limit=120)
        if not picsm:
            st.info("没有同月照片。")
        else:
            cols = st.columns(4)
            for i, (_, m, p, d) in enumerate(picsm[:60]):
                with cols[i % 4]:
                    st.image(str(p), use_container_width=True)
                    st.caption(f"{d.strftime('%Y-%m-%d')} · {(m.get('title') or '（未命名）')}")


def page_member_home():
    st.title("🧑‍💼 成员主页（自动聚合 + PDF 导出）")
    st.caption("每个成员一页：自动聚合【关联大事记 + 关联照片 + 快速统计】，并支持导出 PDF。")
    st.divider()

    if not st.session_state.people:
        st.info("暂无成员。请先在【成员档案】新增成员。")
        return

    names = [p["name"] for p in st.session_state.people]
    pick_name = st.selectbox("选择成员", names, index=0)
    person = next(p for p in st.session_state.people if p["name"] == pick_name)

    privacy_mode = bool(st.session_state.settings.get("privacy_mode", True))

    # 资料卡
    st.markdown("<div class='card'>", unsafe_allow_html=True)
    st.markdown(f"### {person.get('name','')}")
    st.markdown(
        badge_row(
            f"第{person.get('generation','?')}世",
            person.get("gender",""),
            person.get("zodiac",""),
            person.get("education",""),
            person.get("occupation",""),
            person.get("status",""),
        ),
        unsafe_allow_html=True,
    )

    aliases = person.get("aliases") or []
    if aliases:
        st.caption("别名/称呼：" + "、".join(aliases))

    b = person.get("birth") or None
    if b:
        place = b.get("place","")
        if privacy_mode:
            place = mask_location(place)
        st.write(f"**出生**：{b.get('year','?')} · {b.get('calendar','')} {b.get('date_text','')} {b.get('time_text','')}")
        st.caption(f"地点：{place}")
    if person.get("spouse"):
        st.write("**配偶**：" + "、".join(person.get("spouse") or []))
    if person.get("children"):
        st.write("**子女**：" + "、".join(person.get("children") or []))
    if person.get("notes"):
        st.write("**备注**")
        st.write(person.get("notes"))
    st.markdown("</div>", unsafe_allow_html=True)

    ev = related_events_for_person(person)
    photos = related_photos_for_person(person, limit=120)

    render_kpi([
        ("关联大事记", f"{len(ev)} 条"),
        ("关联照片", f"{len(photos)} 张"),
        ("收藏照片", f"{sum(1 for _, m, _p in [(x[0], x[1], x[2]) for x in photos] if m.get('fav'))} 张"),
        ("别名数量", f"{len(person.get('aliases') or [])}"),
    ])

    # PDF 导出（即点即得）
    st.markdown("#### 📄 导出成员 PDF（适合发家族群/打印）")
    pdf_bytes, pdf_err = export_member_pdf(
        person,
        ev_df=ev,
        photos=[(y, m, p, photo_date(y, m)) for (y, m, p) in photos]
    )
    if pdf_err:
        st.caption(pdf_err)
    else:
        st.download_button(
            "下载成员 PDF",
            data=pdf_bytes,
            file_name=f"{person.get('name','成员')}_档案.pdf",
            mime="application/pdf",
            use_container_width=True
        )

    tab1, tab2, tab3 = st.tabs(["📜 关联大事记", "🖼️ 关联照片", "⚙️ 别名/映射（提升命中）"])

    with tab1:
        if ev.empty:
            st.info("未找到关联大事记。你可以把大事记的“人物”写成该成员姓名或别名。")
        else:
            timeline(ev.head(120))
            st.markdown("#### 表格视图（便于检查命中规则）")
            st.dataframe(ev, use_container_width=True, hide_index=True)

    with tab2:
        if not photos:
            st.info("未找到关联照片。建议在相册里给照片添加“人物标签”。")
        else:
            cols = st.columns(4)
            for i, (y, m, p) in enumerate(photos[:40]):
                with cols[i % 4]:
                    st.image(str(p), use_container_width=True)
                    d = photo_date(y, m)
                    st.caption(f"{d.strftime('%Y-%m-%d')} · {(m.get('title') or '（未命名）')}{(' ⭐' if m.get('fav') else '')}")
            if len(photos) > 40:
                st.caption(f"还有 {len(photos)-40} 张未展示（避免页面太重）。")

    with tab3:
        st.caption("用于提升“自动关联”准确度：例如把“我/哥哥/妹妹/爸爸/妈妈”加入对应成员别名。")
        if READONLY:
            st.info("只读展示模式已开启：编辑不可用。")
            return

        with st.form("alias_edit"):
            alias_text = st.text_input("别名（逗号分隔）", value=",".join(person.get("aliases") or []))
            my_hint = st.text_input("设置：哪个成员代表“我”（可选）", value=st.session_state.settings.get("my_name_hint",""))
            ok = st.form_submit_button("保存")
        if ok:
            aliases_new = [x.strip() for x in alias_text.split(",") if x.strip()]
            for i, pp in enumerate(st.session_state.people):
                if pp["id"] == person["id"]:
                    st.session_state.people[i]["aliases"] = aliases_new
                    break
            save_json(PEOPLE_JSON, st.session_state.people)

            st.session_state.settings["my_name_hint"] = my_hint.strip()
            save_json(SETTINGS_JSON, st.session_state.settings)

            st.session_state.family = build_family_graph_from_people(st.session_state.people)
            save_json(FAMILY_JSON, st.session_state.family)

            st.success("已保存 ✅")
            st.rerun()


def page_people():
    st.title("👪 成员档案（更完善：出生/配偶/子女可编辑）")
    st.divider()

    people = st.session_state.people
    privacy_mode = bool(st.session_state.settings.get("privacy_mode", True))

    c1, c2, c3 = st.columns([1.35, 1, 1])
    with c1:
        q = st.text_input("关键词", placeholder="姓名/属相/学历/职业/备注/别名…", key="people_q")
    with c2:
        gens = sorted({p.get("generation") for p in people if p.get("generation")})
        gen_pick = st.multiselect("世代", gens, default=gens)
    with c3:
        genders = sorted({p.get("gender","") for p in people if p.get("gender")})
        gender_pick = st.multiselect("性别", genders, default=genders)

    def hit(p: dict) -> bool:
        if gen_pick and p.get("generation") not in gen_pick:
            return False
        if gender_pick and p.get("gender","") not in gender_pick:
            return False
        if q.strip():
            blob = json.dumps(p, ensure_ascii=False).lower()
            return q.strip().lower() in blob
        return True

    view = [p for p in people if hit(p)]
    view = sorted(view, key=lambda x: (x.get("generation", 99), x.get("name","")))

    left, right = st.columns([1.55, 1])

    with left:
        st.subheader(f"成员列表（{len(view)} 人）")
        if not view:
            st.info("暂无匹配成员。")
            return
        pick_name = st.selectbox("选择成员查看详情", [p["name"] for p in view], index=0)
        pick = next(p for p in view if p["name"] == pick_name)

        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown(f"### {pick.get('name','')}")
        st.markdown(
            badge_row(
                f"第{pick.get('generation','?')}世",
                pick.get("gender",""),
                pick.get("zodiac",""),
                pick.get("education",""),
                pick.get("occupation",""),
                pick.get("status",""),
            ),
            unsafe_allow_html=True,
        )
        if pick.get("aliases"):
            st.caption("别名：" + "、".join(pick.get("aliases") or []))

        b = pick.get("birth") or {}
        if b:
            place = b.get("place","")
            if privacy_mode:
                place = mask_location(place)
            st.write(f"**出生**：{b.get('year','?')} · {b.get('calendar','')} {b.get('date_text','')} {b.get('time_text','')}")
            st.caption(f"地点：{place}")
        if pick.get("spouse"):
            st.write("**配偶**：" + "、".join(pick.get("spouse") or []))
        if pick.get("children"):
            st.write("**子女**：" + "、".join(pick.get("children") or []))
        if pick.get("notes"):
            st.write("**备注**")
            st.write(pick.get("notes"))
        st.markdown("</div>", unsafe_allow_html=True)

        st.info("想看该成员的自动聚合内容 → 去【成员主页】。")

    with right:
        st.subheader("管理")
        if READONLY:
            st.info("只读展示模式已开启：新增/编辑/删除不可用。")
            return

        mode = st.radio("操作", ["新增成员", "编辑当前成员", "删除当前成员"], horizontal=True)

        def sync_and_save():
            save_json(PEOPLE_JSON, st.session_state.people)
            st.session_state.family = build_family_graph_from_people(st.session_state.people)
            save_json(FAMILY_JSON, st.session_state.family)

        def birth_form(default_birth):
            b = default_birth or {"calendar":"", "year":"", "date_text":"", "time_text":"", "place":""}
            cal = st.selectbox("出生历法", ["", "公历", "农历"], index=["", "公历", "农历"].index(b.get("calendar","") if b.get("calendar","") in ["","公历","农历"] else ""))
            yy = st.text_input("出生年份（可填数字）", value=str(b.get("year","") or ""))
            dt = st.text_input("日期文本（如：二月二十六 / 10月1日）", value=b.get("date_text",""))
            tm = st.text_input("时辰/时间（如：辰时 / 07:30）", value=b.get("time_text",""))
            pl = st.text_input("地点（可选）", value=b.get("place",""))
            out = {"calendar": cal, "year": (int(yy) if yy.isdigit() else yy), "date_text": dt, "time_text": tm, "place": pl}
            return out

        if mode == "新增成员":
            with st.form("add_person", clear_on_submit=True):
                name = st.text_input("姓名")
                aliases = st.text_input("别名（逗号分隔，可选）", placeholder="我,哥哥,妹妹,爸爸...")
                generation = st.number_input("世代", min_value=1, max_value=30, value=8)
                gender = st.selectbox("性别", ["男", "女", "不详"], index=0)
                zodiac = st.text_input("属相（可选）")
                education = st.text_input("学历（可选）")
                occupation = st.text_input("职业（可选）")
                status = st.selectbox("状态", ["在世", "已故", "不详"], index=0)
                st.markdown("**出生信息（可选）**")
                birth = birth_form(None)
                spouse = st.text_input("配偶（逗号分隔，可选）")
                children = st.text_input("子女（逗号分隔，可选）")
                notes = st.text_area("备注（可选）", height=90)
                ok = st.form_submit_button("保存新增")
            if ok:
                if not name.strip():
                    st.error("姓名不能为空。")
                else:
                    pid = normalize_people_id(name.strip())
                    alias_list = [x.strip() for x in aliases.split(",") if x.strip()]
                    spouse_list = [x.strip() for x in spouse.split(",") if x.strip()]
                    children_list = [x.strip() for x in children.split(",") if x.strip()]
                    st.session_state.people.append({
                        "id": pid,
                        "name": name.strip(),
                        "aliases": alias_list,
                        "generation": int(generation),
                        "gender": gender,
                        "zodiac": zodiac.strip(),
                        "education": education.strip(),
                        "occupation": occupation.strip(),
                        "status": status,
                        "birth": birth if any(str(v).strip() for v in birth.values()) else None,
                        "death": None,
                        "spouse": spouse_list,
                        "children": children_list,
                        "notes": notes.strip(),
                        "source": "manual",
                    })
                    sync_and_save()
                    st.success("新增成功 ✅")
                    st.rerun()

        elif mode == "编辑当前成员":
            p = pick
            with st.form("edit_person"):
                name = st.text_input("姓名", value=p.get("name",""))
                aliases = st.text_input("别名（逗号分隔）", value=",".join(p.get("aliases") or []))
                generation = st.number_input("世代", min_value=1, max_value=30, value=int(p.get("generation", 8)))
                gender = st.selectbox("性别", ["男", "女", "不详"], index=["男","女","不详"].index(p.get("gender","男")) if p.get("gender","男") in ["男","女","不详"] else 0)
                zodiac = st.text_input("属相", value=p.get("zodiac",""))
                education = st.text_input("学历", value=p.get("education",""))
                occupation = st.text_input("职业", value=p.get("occupation",""))
                status = st.selectbox("状态", ["在世", "已故", "不详"], index=["在世","已故","不详"].index(p.get("status","在世")) if p.get("status","在世") in ["在世","已故","不详"] else 0)

                st.markdown("**出生信息（可选）**")
                birth = birth_form(p.get("birth"))

                spouse = st.text_input("配偶（逗号分隔）", value=",".join(p.get("spouse") or []))
                children = st.text_input("子女（逗号分隔）", value=",".join(p.get("children") or []))
                notes = st.text_area("备注", value=p.get("notes",""), height=90)
                ok = st.form_submit_button("保存修改")
            if ok:
                if not name.strip():
                    st.error("姓名不能为空。")
                else:
                    alias_list = [x.strip() for x in aliases.split(",") if x.strip()]
                    spouse_list = [x.strip() for x in spouse.split(",") if x.strip()]
                    children_list = [x.strip() for x in children.split(",") if x.strip()]
                    for i, pp in enumerate(st.session_state.people):
                        if pp["id"] == p["id"]:
                            st.session_state.people[i]["name"] = name.strip()
                            st.session_state.people[i]["aliases"] = alias_list
                            st.session_state.people[i]["generation"] = int(generation)
                            st.session_state.people[i]["gender"] = gender
                            st.session_state.people[i]["zodiac"] = zodiac.strip()
                            st.session_state.people[i]["education"] = education.strip()
                            st.session_state.people[i]["occupation"] = occupation.strip()
                            st.session_state.people[i]["status"] = status
                            st.session_state.people[i]["birth"] = birth if any(str(v).strip() for v in birth.values()) else None
                            st.session_state.people[i]["spouse"] = spouse_list
                            st.session_state.people[i]["children"] = children_list
                            st.session_state.people[i]["notes"] = notes.strip()
                            break
                    sync_and_save()
                    st.success("已保存 ✅")
                    st.rerun()

        else:
            st.warning("删除不可恢复（建议先导出备份）。")
            if st.button(f"确认删除：{pick['name']}", use_container_width=True):
                st.session_state.people = [p for p in st.session_state.people if p["id"] != pick["id"]]
                sync_and_save()
                st.success("已删除 ✅")
                st.rerun()


def page_years():
    st.title("🗓️ 往年相册（2000-2026）")
    st.caption("年份总览采用原生网格，手机端更稳；支持 ZIP 批量导入自动归档。")
    st.divider()

    counts = {y: len(load_images_in_year(y)) for y in YEAR_OPTIONS}

    st.subheader("年份总览")
    cols_per_row = 6
    for i in range(0, len(YEAR_OPTIONS), cols_per_row):
        cols = st.columns(cols_per_row)
        for j in range(cols_per_row):
            idx = i + j
            if idx >= len(YEAR_OPTIONS):
                continue
            y = YEAR_OPTIONS[idx]
            with cols[j]:
                if st.button(y, key=f"yearbtn_{y}", use_container_width=True):
                    st.session_state["_selected_year"] = y
                st.caption(f"{counts.get(y,0)} 张")

    st.markdown("---")

    default_year = st.session_state.get("_selected_year", "2026年")
    if default_year not in YEAR_OPTIONS:
        default_year = "2026年"

    year = st.selectbox("选择年份", YEAR_OPTIONS, index=YEAR_OPTIONS.index(default_year))
    ensure_year_dir(year)
    meta = ensure_year_meta_sync(year)

    all_people_names = sorted({p.get("name","") for p in st.session_state.people if p.get("name")})
    left, right = st.columns([1.55, 1])

    with right:
        st.subheader("🔎 筛选")
        q = st.text_input("关键词", placeholder="标题/描述/文件名…", key="photo_q")
        all_tags = sorted({t for m in meta for t in (m.get("tags") or [])})
        pick_tags = st.multiselect("标签", all_tags, default=[], key="photo_tags")
        only_fav = st.checkbox("只看收藏 ⭐", value=False)
        pick_people = st.multiselect("人物标签", all_people_names, default=[])

        if not READONLY:
            st.subheader("📦 ZIP 批量导入（自动按年份归档）")
            z = st.file_uploader("上传 ZIP（内部可含 2000/xxx.jpg 这种结构）", type=["zip"])
            if z and st.button("开始导入 ZIP", use_container_width=True):
                added, warns = import_zip_to_photos(z.getbuffer())
                st.success(f"导入完成 ✅ 新增 {added} 张")
                if warns:
                    st.warning("部分文件导入失败：")
                    for w in warns[:8]:
                        st.caption(w)
                st.rerun()

            st.subheader("⬆️ 上传照片（当前年份）")
            with st.form("upload_photos"):
                title = st.text_input("标题（可选）")
                desc = st.text_area("描述（可选）", height=90)
                tags_raw = st.text_input("标签（逗号分隔）", placeholder="团圆,奶奶,外婆,春节")
                people_tag = st.multiselect("照片人物（可选）", all_people_names, default=[])
                fav = st.checkbox("设为收藏 ⭐", value=False)
                files_up = st.file_uploader("选择图片（可多选）", type=["png","jpg","jpeg","webp"], accept_multiple_files=True)
                ok = st.form_submit_button("保存到相册")
            if ok:
                if not files_up:
                    st.error("请先选择图片。")
                else:
                    saved_names = save_uploaded_images(year, files_up)
                    tags = [t.strip() for t in tags_raw.split(",") if t.strip()]
                    meta2 = st.session_state.photos_meta.get(year, [])
                    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    for fn in saved_names:
                        meta2.append({"file": fn, "title": title.strip(), "desc": desc.strip(),
                                      "tags": tags, "people": people_tag, "fav": fav, "ts": now})
                    st.session_state.photos_meta[year] = meta2
                    save_json(PHOTOS_META_JSON, st.session_state.photos_meta)
                    st.success(f"已保存 {len(saved_names)} 张 ✅")
                    st.rerun()

    files = [p.name for p in load_images_in_year(year)]
    meta_map = {m["file"]: m for m in meta}
    rows = []
    for fn in files:
        p = PHOTOS_DIR / year / fn
        if p.exists():
            rows.append((meta_map.get(fn, {"file": fn}), p))

    def match(m):
        text = f"{m.get('title','')} {m.get('desc','')} {m.get('file','')}".lower()
        if q.strip() and q.strip().lower() not in text:
            return False
        if pick_tags:
            tags = set(m.get("tags") or [])
            if not set(pick_tags).issubset(tags):
                return False
        if pick_people:
            ppl = set(m.get("people") or [])
            if not set(pick_people).issubset(ppl):
                return False
        if only_fav and not m.get("fav", False):
            return False
        return True

    show = [(m, p) for m, p in rows if match(m)]
    show = sorted(show, key=lambda x: photo_date(year, x[0]), reverse=True)

    with left:
        if not files:
            st.markdown("<div class='card'>", unsafe_allow_html=True)
            st.markdown("### 该年份暂无照片")
            st.caption("你可以先上传一张照片，为这一年“开档”。")
            st.markdown("</div>", unsafe_allow_html=True)
            return

        if not show:
            st.info("有照片但没有匹配筛选条件。清空筛选试试。")
            return

        view_mode = st.radio("浏览模式", ["网格", "时间线"], horizontal=True)

        if view_mode == "时间线":
            buckets = {}
            for m, p in show:
                d = photo_date(year, m)
                key = f"{d.year}-{d.month:02d}"
                buckets.setdefault(key, []).append((m, p))
            for ym in sorted(buckets.keys(), reverse=True):
                with st.expander(f"📅 {ym} · {len(buckets[ym])} 张", expanded=False):
                    cols = st.columns(3)
                    for i, (m, p) in enumerate(buckets[ym]):
                        with cols[i % 3]:
                            st.image(str(p), use_container_width=True)
                            st.caption((m.get("title") or "（未命名）") + (" ⭐" if m.get("fav") else ""))
        else:
            cols = st.columns(3)
            for i, (m, p) in enumerate(show[:60]):
                with cols[i % 3]:
                    st.image(str(p), use_container_width=True)
                    st.markdown(f"**{m.get('title') or '（未命名）'}{' ⭐' if m.get('fav') else ''}**")
                    if m.get("desc"):
                        st.caption(m.get("desc"))
            if len(show) > 60:
                st.caption(f"还有 {len(show)-60} 张未展示（避免页面太重）。")

        st.markdown("---")
        st.subheader("🛠️ 照片信息管理")
        if READONLY:
            st.info("只读展示模式已开启：编辑/删除不可用。")
            return

        pick_file = st.selectbox("选择要编辑的照片文件", [m["file"] for m, _ in show], index=0)
        m = meta_map.get(pick_file, {"file": pick_file, "title": "", "desc": "", "tags": [], "people": [], "fav": False, "ts": ""})

        with st.form("edit_photo"):
            title = st.text_input("标题", value=m.get("title",""))
            desc = st.text_area("描述", value=m.get("desc",""), height=90)
            tags = st.text_input("标签（逗号分隔）", value=",".join(m.get("tags") or []))
            people_tag = st.multiselect("人物标签", all_people_names, default=m.get("people") or [])
            fav = st.checkbox("收藏 ⭐", value=bool(m.get("fav", False)))
            ok = st.form_submit_button("保存照片信息")
        if ok:
            tags_list = [t.strip() for t in tags.split(",") if t.strip()]
            meta2 = st.session_state.photos_meta.get(year, [])
            found = False
            for mm in meta2:
                if mm.get("file") == pick_file:
                    mm["title"] = title.strip()
                    mm["desc"] = desc.strip()
                    mm["tags"] = tags_list
                    mm["people"] = people_tag
                    mm["fav"] = bool(fav)
                    mm["ts"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    found = True
                    break
            if not found:
                meta2.append({"file": pick_file, "title": title.strip(), "desc": desc.strip(),
                              "tags": tags_list, "people": people_tag, "fav": bool(fav),
                              "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
            st.session_state.photos_meta[year] = meta2
            save_json(PHOTOS_META_JSON, st.session_state.photos_meta)
            st.success("已保存 ✅")
            st.rerun()

        st.warning("删除照片会同时删除文件和元数据（不可恢复，建议先备份）。")
        if st.button("🗑️ 删除这张照片", use_container_width=True):
            delete_image(year, pick_file)
            meta2 = [mm for mm in st.session_state.photos_meta.get(year, []) if mm.get("file") != pick_file]
            st.session_state.photos_meta[year] = meta2
            save_json(PHOTOS_META_JSON, st.session_state.photos_meta)
            st.success("已删除 ✅")
            st.rerun()


def page_events():
    st.title("📜 大事记（增强：2000-2026 年度总览 + 跳年）")
    st.divider()

    df = pd.DataFrame(st.session_state.events).copy()
    if df.empty:
        st.info("暂无记录。")
        return
    df["_d"] = pd.to_datetime(df["日期"], errors="coerce")
    df = df.sort_values("_d", ascending=False).drop(columns=["_d"])

    # 年度总览（2000-2026 每年都有）
    st.subheader("🗓️ 年度总览（2000-2026）")
    year_counts = {}
    for y in range(2000, 2027):
        year_counts[y] = int((df["日期"].astype(str).str.startswith(str(y))).sum())

    cols = st.columns(9)
    for i, y in enumerate(range(2000, 2027)):
        with cols[i % 9]:
            if st.button(f"{y}", key=f"jump_{y}", use_container_width=True):
                st.session_state["_event_year_pick"] = str(y)
            st.caption(f"{year_counts[y]} 条")

    st.markdown("---")

    f1, f2, f3, f4 = st.columns([1, 1, 1, 1.2])
    with f1:
        who = st.multiselect("人物", sorted(df["人物"].unique().tolist()), default=[])
    with f2:
        cat = st.multiselect("类别", sorted(df["类别"].unique().tolist()), default=[])
    with f3:
        years = [str(y) for y in range(2000, 2027)]
        default_year = st.session_state.get("_event_year_pick", "全部")
        year = st.selectbox("年份", ["全部"] + years, index=(0 if default_year == "全部" else (years.index(default_year) + 1)))
    with f4:
        keyword = st.text_input("关键词", value="", placeholder="档案馆 / 升学 / 旅行 / 健康…")

    show = df.copy()
    if who: show = show[show["人物"].isin(who)]
    if cat: show = show[show["类别"].isin(cat)]
    if year != "全部": show = show[show["日期"].astype(str).str.startswith(year)]
    if keyword.strip():
        show = show[show["事件"].str.contains(keyword.strip(), case=False, na=False)]

    left, right = st.columns([1.55, 1])
    with left:
        st.subheader("时间线")
        if show.empty:
            st.warning("没有匹配记录。")
        else:
            timeline(show.head(120))
        st.subheader("表格视图")
        st.dataframe(show, use_container_width=True, hide_index=True)

    with right:
        st.subheader("新增")
        if READONLY:
            st.info("只读展示模式：新增/编辑/删除已隐藏。")
        else:
            CATEGORY_OPTIONS = [
                "出生", "纪念/长辈", "家庭/团圆", "学习/备考", "工作/事业", "科研/项目", "旅行/出行",
                "健康/就医", "喜事/庆祝", "搬家/置业", "财务/大额", "宠物/治愈", "日常/瞬间",
                "项目/档案", "其他", "自定义..."
            ]
            with st.form("add_event", clear_on_submit=True):
                d = st.date_input("日期", value=date.today())
                person = st.text_input("人物", placeholder="全家/熊发银/熊欣…（也可写：我/妹妹）")
                category = st.selectbox("类别", CATEGORY_OPTIONS, index=CATEGORY_OPTIONS.index("日常/瞬间"))
                custom_cat = ""
                if category == "自定义...":
                    custom_cat = st.text_input("自定义类别", placeholder="例如：升学/考试/婚礼/修房…")
                text = st.text_area("事件描述", height=110)
                ok = st.form_submit_button("保存")
            if ok:
                final_cat = (custom_cat.strip() if category == "自定义..." else category).strip()
                if not person.strip() or not text.strip() or not final_cat:
                    st.error("人物、类别、事件描述不能为空。")
                else:
                    st.session_state.events.append(
                        {"日期": d.strftime("%Y-%m-%d"), "人物": person.strip(), "类别": final_cat, "事件": text.strip()}
                    )
                    save_json(EVENTS_JSON, st.session_state.events)
                    st.success("已保存 ✅")
                    st.rerun()

            st.divider()
            st.subheader("编辑 / 删除")
            base = pd.DataFrame(st.session_state.events).copy()
            base["_idx"] = range(len(base))
            base["_d"] = pd.to_datetime(base["日期"], errors="coerce")
            base = base.sort_values("_d", ascending=False).drop(columns=["_d"])

            pick = st.selectbox("选择一条记录", base["_idx"].tolist(),
                                format_func=lambda i: f"{base[base['_idx']==i].iloc[0]['日期']} · {base[base['_idx']==i].iloc[0]['事件'][:18]}…")
            row = base[base["_idx"] == pick].iloc[0].to_dict()

            with st.form("edit_event"):
                d2 = st.text_input("日期（YYYY-MM-DD）", value=row["日期"])
                person2 = st.text_input("人物", value=row["人物"])
                cat2 = st.text_input("类别", value=row["类别"])
                text2 = st.text_area("事件", value=row["事件"], height=110)
                ok2 = st.form_submit_button("保存修改")
            if ok2:
                st.session_state.events[pick] = {"日期": d2.strip(), "人物": person2.strip(), "类别": cat2.strip(), "事件": text2.strip()}
                save_json(EVENTS_JSON, st.session_state.events)
                st.success("已修改 ✅")
                st.rerun()

            st.warning("删除不可恢复（建议先导出备份）。")
            if st.button("🗑️ 删除这条记录", use_container_width=True):
                st.session_state.events.pop(pick)
                save_json(EVENTS_JSON, st.session_state.events)
                st.success("已删除 ✅")
                st.rerun()

        st.divider()
        st.subheader("导出")
        csv = pd.DataFrame(st.session_state.events).to_csv(index=False).encode("utf-8-sig")
        st.download_button("下载 CSV", data=csv, file_name="family_events.csv", mime="text/csv", use_container_width=True)


def page_growth():
    st.title("🌱 生长线")
    st.divider()

    g = st.session_state.growth
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown("### 👦 我")
        g["me_exam"] = st.slider("备考/学习进度", 0, 100, int(g.get("me_exam", 72)))
        g["me_research"] = st.slider("科研推进", 0, 100, int(g.get("me_research", 60)))
        g["me_family"] = st.slider("家庭陪伴", 0, 100, int(g.get("me_family", 85)))
        st.markdown("</div>", unsafe_allow_html=True)
    with c2:
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown("### 👧 妹妹")
        g["sis_conf"] = st.slider("成长自信", 0, 100, int(g.get("sis_conf", 78)))
        g["sis_explore"] = st.slider("兴趣探索", 0, 100, int(g.get("sis_explore", 66)))
        g["sis_happy"] = st.slider("快乐指数", 0, 100, int(g.get("sis_happy", 90)))
        st.markdown("</div>", unsafe_allow_html=True)

    if not READONLY and st.button("保存进度到本地", use_container_width=True):
        st.session_state.growth = g
        save_json(GROWTH_JSON, g)
        st.success("已保存 ✅")

    st.subheader("📈 2000-2026 大家庭幸福指数（趋势）")
    happy = g.get("happy_index", {})
    for y in range(2000, 2027):
        happy.setdefault(str(y), 60)
    df = pd.DataFrame({"幸福感": [happy[str(y)] for y in range(2000, 2027)]}, index=[str(y) for y in range(2000, 2027)])
    st.line_chart(df)


def page_media():
    st.title("🎬 影像")
    st.divider()

    tab1, tab2 = st.tabs(["📽️ 家庭录像", "⭐ 收藏照片精选"])
    with tab1:
        if READONLY:
            st.info("只读展示模式：上传已隐藏。")
        else:
            v = st.file_uploader("选择 mp4/mov/m4v", type=["mp4", "mov", "m4v"])
            if v:
                out = save_uploaded_video(v)
                st.success(f"已保存：{out.name}")
                st.video(str(out))

        st.markdown("#### 本地录像库（最近 12 个）")
        vids = sorted(VIDEOS_DIR.glob("*"))
        if not vids:
            st.info("还没有本地录像。")
        else:
            for p in vids[-12:][::-1]:
                st.markdown(f"- `{p.name}`")

    with tab2:
        favs = []
        for y in YEAR_OPTIONS:
            lst = (st.session_state.photos_meta or {}).get(y, [])
            for m in lst:
                if m.get("fav"):
                    p = PHOTOS_DIR / y / m["file"]
                    if p.exists():
                        favs.append((y, m, p))
        favs = sorted(favs, key=lambda x: photo_date(x[0], x[1]), reverse=True)[:36]
        if not favs:
            st.info("还没有收藏照片。去【往年相册】给照片点 ⭐。")
        else:
            cols = st.columns(4)
            for i, (_, m, p) in enumerate(favs):
                with cols[i % 4]:
                    st.image(str(p), use_container_width=True)
                    st.caption(m.get("title") or "（未命名）")


def page_tree():
    st.title("🌳 家族树")
    st.divider()

    fam = st.session_state.family
    dot = [
        'digraph G {',
        'rankdir=TB;',
        'graph [bgcolor="transparent"];',
    ]
    if theme == "暗黑夜景":
        dot += [
            'node [shape=box, style="rounded,filled", fillcolor="#0F1720", color="#2A3442", fontcolor="#E9EEF5", fontname="Noto Sans SC"];',
            'edge [color="#2A3442"];'
        ]
    else:
        dot += [
            'node [shape=box, style="rounded,filled", fillcolor="white", color="#D9DDE7", fontname="Noto Sans SC"];',
            'edge [color="#D9DDE7"];'
        ]

    for n in fam.get("nodes", []):
        label = (n.get("label", n.get("id", ""))).replace('"', '\\"')
        dot.append(f'"{n["id"]}" [label="{label}"];')

    for e in fam.get("edges", []):
        if e.get("type") == "spouse":
            dot.append(f'"{e["from"]}" -> "{e["to"]}" [style=dashed, arrowhead=none];')
        else:
            dot.append(f'"{e["from"]}" -> "{e["to"]}";')
    dot.append("}")
    st.graphviz_chart("\n".join(dot), use_container_width=True)


def page_anniv():
    st.title("⏳ 纪念日")
    st.caption("公历（MM-DD）支持倒计时；农历以展示形式保留。")
    st.divider()

    rows = []
    for a in st.session_state.anniversaries:
        tp = a.get("类型", "公历")
        d = a.get("日期", "")
        name = a.get("名称", "")
        note = a.get("说明", "")
        if tp == "公历":
            try:
                nxt = next_occurrence_mmdd(d)
                du = days_until(nxt)
                rows.append({"名称": name, "类型": tp, "日期": d, "倒计时(天)": du, "说明": note})
            except Exception:
                rows.append({"名称": name, "类型": tp, "日期": d, "倒计时(天)": "?", "说明": note})
        else:
            rows.append({"名称": name, "类型": tp, "日期": d, "倒计时(天)": "-", "说明": note})

    df = pd.DataFrame(rows)
    if not df.empty and "倒计时(天)" in df.columns:
        def key(x):
            try: return int(x)
            except Exception: return 10**9
        df["_k"] = df["倒计时(天)"].apply(key)
        df = df.sort_values("_k").drop(columns=["_k"])

    st.dataframe(df, use_container_width=True, hide_index=True)

    if READONLY:
        return

    st.markdown("---")
    st.subheader("新增纪念日")
    with st.form("add_anniv", clear_on_submit=True):
        name = st.text_input("名称", placeholder="奶奶生日 / 团圆日 / 忌日…")
        tp = st.selectbox("类型", ["公历", "农历(展示)"])
        d = st.text_input("日期（公历用 MM-DD；农历用文本）", placeholder="公历：10-01；农历：三月二十三")
        note = st.text_area("说明（可选）", height=90)
        ok = st.form_submit_button("保存")
    if ok:
        if not name.strip() or not d.strip():
            st.error("名称和日期不能为空。")
        else:
            st.session_state.anniversaries.append({"名称": name.strip(), "类型": tp, "日期": d.strip(), "说明": note.strip()})
            save_json(ANNIVERSARIES_JSON, st.session_state.anniversaries)
            st.success("已保存 ✅")
            st.rerun()


def page_archive():
    st.title("📄 家庭档案（DOCX）")
    st.divider()

    left, right = st.columns([1.25, 1])
    with right:
        st.subheader("导入")
        if not DOCX_AVAILABLE:
            st.error("缺少 python-docx：请在 requirements.txt 添加 python-docx 并重新部署。")
            return

        if READONLY:
            st.info("只读展示模式：上传已隐藏。")
        else:
            docx = st.file_uploader("上传 .docx", type=["docx"])
            if docx:
                ARCHIVE_DOCX.write_bytes(docx.getbuffer())
                extracted = docx_extract_all(ARCHIVE_DOCX)
                st.session_state.archive_docx = {
                    "filename": docx.name,
                    "uploaded_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "text": extracted.get("text", ""),
                    "tables": extracted.get("tables", []),
                }
                save_json(ARCHIVE_JSON, st.session_state.archive_docx)
                st.success("已导入并解析 ✅")
                st.rerun()

        st.subheader("导出解析结果")
        js = json.dumps(st.session_state.archive_docx, ensure_ascii=False, indent=2).encode("utf-8")
        st.download_button("下载 JSON", data=js, file_name="archive_docx.json", mime="application/json", use_container_width=True)

    with left:
        meta = st.session_state.archive_docx
        if not meta.get("text") and not meta.get("tables"):
            st.info("暂无导入档案。")
            return

        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown("### 档案信息")
        st.caption(f"文件名：{meta.get('filename','')}｜导入时间：{meta.get('uploaded_at','')}")
        st.markdown("</div>", unsafe_allow_html=True)

        st.subheader("段落原文")
        st.text_area("DOCX 文本", value=meta.get("text",""), height=260)

        st.subheader("表格")
        tables = meta.get("tables", []) or []
        if not tables:
            st.caption("未检测到表格。")
        else:
            for i, t in enumerate(tables[:10], start=1):
                st.markdown(f"**表格 {i}**")
                try:
                    if len(t) >= 2:
                        df = pd.DataFrame(t[1:], columns=t[0])
                    else:
                        df = pd.DataFrame(t)
                    st.dataframe(df, use_container_width=True, hide_index=True)
                except Exception:
                    st.write(t)


def page_settings():
    st.title("⚙️ 设置中心")
    st.divider()

    s = st.session_state.settings
    c1, c2 = st.columns(2)

    with c1:
        st.subheader("站点文案")
        with st.form("site_text"):
            title = st.text_input("站点标题", value=s.get("site_title",""))
            subtitle = st.text_area("副标题", value=s.get("site_subtitle",""), height=80)
            my_hint = st.text_input("“我”映射到哪个成员（可选）", value=s.get("my_name_hint",""),
                                    help="例如填：熊发银。这样大事记里写“我”也能自动关联到该成员主页。")
            ok = st.form_submit_button("保存")
        if ok:
            s["site_title"] = title.strip()
            s["site_subtitle"] = subtitle.strip()
            s["my_name_hint"] = my_hint.strip()
            save_json(SETTINGS_JSON, s)
            st.session_state.settings = s
            st.success("已保存 ✅")
            st.rerun()

        st.subheader("访问保护")
        auth_on = st.toggle("启用密码保护", value=bool(s.get("auth_enabled", True)))
        if auth_on != s.get("auth_enabled", True):
            s["auth_enabled"] = auth_on
            save_json(SETTINGS_JSON, s)
            st.session_state.settings = s
            st.success("已更新 ✅")

        st.subheader("恢复密钥")
        _ = ensure_recovery_key_exists(s)
        if st.button("生成并显示新的恢复密钥（作废旧的）", use_container_width=True):
            new_rk = make_recovery_key()
            rs = secrets.token_hex(16)
            s["recovery_salt"] = rs
            s["recovery_hash"] = compute_hash(rs, new_rk)
            s["recovery_shown"] = True
            save_json(SETTINGS_JSON, s)
            st.session_state.settings = s
            st.success("新的恢复密钥已生成（请立即保存）")
            st.code(new_rk)

    with c2:
        st.subheader("备份导出")
        include_media = st.checkbox("包含照片/视频（可能较大）", value=False)
        if st.button("生成 ZIP 备份", use_container_width=True):
            zbytes = build_backup_zip(include_media=include_media)
            st.session_state["_zip_bytes"] = zbytes
        z = st.session_state.get("_zip_bytes")
        if z:
            st.download_button("下载 ZIP（archive.zip）", data=z, file_name="archive.zip",
                               mime="application/zip", use_container_width=True)


# =========================
# 10) Router
# =========================
if nav_key == "home":
    page_home()
elif nav_key == "mem":
    page_memory()
elif nav_key == "member":
    page_member_home()
elif nav_key == "people":
    page_people()
elif nav_key == "years":
    page_years()
elif nav_key == "events":
    page_events()
elif nav_key == "growth":
    page_growth()
elif nav_key == "media":
    page_media()
elif nav_key == "tree":
    page_tree()
elif nav_key == "anniv":
    page_anniv()
elif nav_key == "archive":
    page_archive()
elif nav_key == "settings":
    page_settings()

st.markdown("<hr class='hr-soft'>", unsafe_allow_html=True)
st.markdown("<div class='small-note' style='text-align:center;'>© 2026 拾光家园 · 家庭档案馆</div>", unsafe_allow_html=True)
