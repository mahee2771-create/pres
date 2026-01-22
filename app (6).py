from flask import Flask, request, send_file, jsonify
import requests
from PIL import Image, ImageOps
import io
import os
import tempfile
import zipfile
import shutil
import xml.etree.ElementTree as ET
import traceback
import re
import time
from urllib.parse import urlparse
from typing import Optional, List, Dict, Any

app = Flask(__name__)

# =========================
# CONFIG
# =========================
UNSPLASH_KEY = os.getenv("UNSPLASH_KEY", "GN_9NJgkpanljVILNrHdqd6nV3D-yU3Wsr-vOM7vv-U")
SPORTSDB_KEY = os.getenv("SPORTSDB_KEY", "123")
SERPAPI_KEY = os.getenv("SERPAPI_KEY", "d6e756e266d554346e8eb8fabf35b823e244d841063887259e1e638b94d78365")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Try multiple possible template locations
POSSIBLE_TEMPLATES = [
    os.getenv("TEMPLATE_PPTX"),
    os.path.join(BASE_DIR, "template.pptx"),
    os.path.join(BASE_DIR, "Team_Presentation_-_BULK_TEMPLATE__2_.pptx"),
    "/opt/render/project/src/template.pptx",
    "/opt/render/project/src/Team_Presentation_-_BULK_TEMPLATE__2_.pptx",
]

TEMPLATE_PPTX = None
for path in POSSIBLE_TEMPLATES:
    if path and os.path.exists(path):
        TEMPLATE_PPTX = path
        break

if not TEMPLATE_PPTX:
    print(f"WARNING: No template file found. Checked:")
    for p in POSSIBLE_TEMPLATES:
        if p:
            print(f"  - {p}")
    print(f"Current directory: {os.getcwd()}")
    print(f"BASE_DIR: {BASE_DIR}")

# Hard runtime budget (prevents Render gateway drop)
GEN_BUDGET_SECONDS = int(os.getenv("GEN_BUDGET_SECONDS", "25"))

# Keep requests snappy
SEARCH_TIMEOUT = int(os.getenv("SEARCH_TIMEOUT", "8"))
DOWNLOAD_TIMEOUT = int(os.getenv("DOWNLOAD_TIMEOUT", "10"))

# Cap image size (avoid huge downloads)
MAX_IMAGE_BYTES = int(os.getenv("MAX_IMAGE_BYTES", str(8 * 1024 * 1024)))  # 8MB

# Template targets
PLAYER_SLIDE_NUM = 9
PLAYER_SHAPE_NAME = "PLAYER_IMG"
STADIUM_SLIDE_NUM = 1
STADIUM_RID = "rId2"
LOGO_SLIDE_NUM = 1
LOGO_SHAPE_NAME = "LOGO_IMG"

# XML namespaces
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

UA_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
    "Accept-Language": "en-GB,en;q=0.9",
}

BAD_WORDS = [
    "logo", "badge", "crest", "vector", "clipart", "illustration", "drawing",
    "map", "flag", "ball", "close up", "close-up", "grass", "boots", "kit",
    "training", "fifa", "pes", "render", "png", "transparent", "mockup"
]

FALLBACK_STADIUM = os.getenv(
    "FALLBACK_STADIUM",
    "https://images.unsplash.com/photo-1522778119026-d647f0596c20?w=2400"
)
FALLBACK_FANS = os.getenv(
    "FALLBACK_FANS",
    "https://images.unsplash.com/photo-1521412644187-c49fa049e84d?w=2000"
)

BUILD_ID = os.getenv("BUILD_ID", "v-final-jpeg-extension-fix")

LAST_ERR = {"where": None, "err": None, "trace": None}


def set_last_err(where: str, e: Exception):
    LAST_ERR["where"] = where
    LAST_ERR["err"] = str(e)
    LAST_ERR["trace"] = traceback.format_exc()


@app.errorhandler(Exception)
def handle_any_error(e):
    # Catch anything Flask sees
    set_last_err("global", e)
    return jsonify({"error": str(e)}), 500


# =========================
# Helpers
# =========================
def now() -> float:
    return time.time()


def _contains_bad_words(text: str) -> bool:
    t = (text or "").lower()
    return any(w in t for w in BAD_WORDS)


def _url_ok(url: str) -> bool:
    if not url or not isinstance(url, str):
        return False
    p = urlparse(url)
    return p.scheme in ("http", "https")


def norm_team_name(name: str) -> str:
    s = (name or "").strip()
    low = s.lower()
    alias = {
        "man utd": "Manchester United",
        "man united": "Manchester United",
        "manchester utd": "Manchester United",
        "spurs": "Tottenham Hotspur",
        "wolves": "Wolverhampton Wanderers",
        "psg": "Paris Saint-Germain",
        "inter": "Inter Milan",
        "ac milan": "AC Milan",
    }
    return alias.get(low, s)


def download_bytes(url: str) -> bytes:
    """Streaming download with size cap + image validation."""
    if not _url_ok(url):
        raise ValueError("Invalid image URL")

    with requests.get(url, headers=UA_HEADERS, stream=True, timeout=DOWNLOAD_TIMEOUT) as r:
        r.raise_for_status()
        buf = io.BytesIO()
        total = 0
        for chunk in r.iter_content(chunk_size=64 * 1024):
            if not chunk:
                continue
            total += len(chunk)
            if total > MAX_IMAGE_BYTES:
                raise ValueError("Image too large")
            buf.write(chunk)

    data = buf.getvalue()

    # Validate as image (reject HTML/blocked)
    img = Image.open(io.BytesIO(data))
    img.verify()
    return data


def crop_to_ratio_and_resize(img_bytes: bytes, target_ratio: float, out_w: int) -> bytes:
    img = Image.open(io.BytesIO(img_bytes))
    img = ImageOps.exif_transpose(img)

    if img.mode not in ("RGB", "L"):
        img = img.convert("RGBA")
        bg = Image.new("RGB", img.size, (0, 0, 0))
        bg.paste(img, mask=img.split()[-1])
        img = bg
    else:
        img = img.convert("RGB")

    src_ratio = img.width / img.height
    if src_ratio > target_ratio:
        new_w = int(img.height * target_ratio)
        left = (img.width - new_w) // 2
        img = img.crop((left, 0, left + new_w, img.height))
    else:
        new_h = int(img.width / target_ratio)
        top = (img.height - new_h) // 2
        img = img.crop((0, top, img.width, top + new_h))

    out_h = int(out_w / target_ratio) or 1
    img = img.resize((out_w, out_h), Image.Resampling.LANCZOS)

    bio = io.BytesIO()
    # Use PNG with maximum compression for smaller files while keeping quality
    img.save(bio, "PNG", optimize=True, compress_level=9)
    bio.seek(0)
    return bio.read()


def crop_to_ratio_and_resize_jpeg(img_bytes: bytes, target_ratio: float, out_w: int, quality: int = 92) -> bytes:
    """JPEG version for photographic content - much smaller files, excellent quality."""
    img = Image.open(io.BytesIO(img_bytes))
    img = ImageOps.exif_transpose(img)

    # Convert to RGB (JPEG doesn't support transparency)
    if img.mode != "RGB":
        if img.mode in ("RGBA", "LA", "P"):
            # Create white background for transparency
            bg = Image.new("RGB", img.size, (255, 255, 255))
            if img.mode == "P":
                img = img.convert("RGBA")
            bg.paste(img, mask=img.split()[-1] if img.mode == "RGBA" else None)
            img = bg
        else:
            img = img.convert("RGB")

    src_ratio = img.width / img.height
    if src_ratio > target_ratio:
        new_w = int(img.height * target_ratio)
        left = (img.width - new_w) // 2
        img = img.crop((left, 0, left + new_w, img.height))
    else:
        new_h = int(img.width / target_ratio)
        top = (img.height - new_h) // 2
        img = img.crop((0, top, img.width, top + new_h))

    out_h = int(out_w / target_ratio) or 1
    img = img.resize((out_w, out_h), Image.Resampling.LANCZOS)

    bio = io.BytesIO()
    # JPEG with high quality - much smaller than PNG, perfect for photos
    img.save(bio, "JPEG", quality=quality, optimize=True, progressive=True)
    bio.seek(0)
    return bio.read()


def convert_to_png_with_padding(img_bytes: bytes, target_size: int = 800) -> bytes:
    """Convert logo to PNG with transparent padding to maintain aspect ratio."""
    img = Image.open(io.BytesIO(img_bytes))
    
    # Handle transparency
    if img.mode in ("RGBA", "LA", "P"):
        # Already has transparency
        if img.mode == "P":
            img = img.convert("RGBA")
    else:
        # Convert to RGBA for transparency support
        img = img.convert("RGBA")
    
    # Calculate scaling to fit within target_size while maintaining aspect ratio
    max_dim = max(img.width, img.height)
    if max_dim > target_size:
        scale = target_size / max_dim
        new_w = int(img.width * scale)
        new_h = int(img.height * scale)
        img = img.resize((new_w, new_h), Image.Resampling.LANCZOS)
    
    # Create square canvas with transparency
    canvas = Image.new("RGBA", (target_size, target_size), (0, 0, 0, 0))
    
    # Center the image on canvas
    x = (target_size - img.width) // 2
    y = (target_size - img.height) // 2
    canvas.paste(img, (x, y), img if img.mode == "RGBA" else None)
    
    bio = io.BytesIO()
    canvas.save(bio, "PNG")
    bio.seek(0)
    return bio.read()


# =========================
# ESPN Team ID Mapping
# =========================
ESPN_TEAM_IDS = {
    # Premier League
    "Arsenal": "359",
    "Aston Villa": "362",
    "Bournemouth": "349",
    "Brentford": "337",
    "Brighton": "331",
    "Brighton & Hove Albion": "331",
    "Chelsea": "363",
    "Crystal Palace": "384",
    "Everton": "368",
    "Fulham": "370",
    "Ipswich Town": "373",
    "Leicester City": "375",
    "Liverpool": "364",
    "Manchester City": "382",
    "Manchester United": "360",
    "Newcastle United": "361",
    "Newcastle": "361",
    "Nottingham Forest": "393",
    "Southampton": "376",
    "Tottenham Hotspur": "367",
    "Tottenham": "367",
    "Spurs": "367",
    "West Ham United": "371",
    "West Ham": "371",
    "Wolverhampton Wanderers": "380",
    "Wolves": "380",
    
    # La Liga
    "Athletic Bilbao": "621",
    "Atlético Madrid": "1068",
    "Barcelona": "83",
    "Real Madrid": "86",
    "Sevilla": "243",
    "Valencia": "94",
    "Villarreal": "102",
    
    # Serie A
    "AC Milan": "103",
    "Inter Milan": "108",
    "Inter": "108",
    "Juventus": "111",
    "Napoli": "114",
    "AS Roma": "104",
    "Roma": "104",
    
    # Bundesliga
    "Bayern Munich": "132",
    "Borussia Dortmund": "124",
    "Dortmund": "124",
    "RB Leipzig": "5676",
    
    # Ligue 1
    "Paris Saint-Germain": "583",
    "PSG": "583",
    "Marseille": "176",
    "Lyon": "167",
}


def get_espn_team_id(team_name: str) -> Optional[str]:
    """Get ESPN team ID from team name."""
    normalized = norm_team_name(team_name)
    return ESPN_TEAM_IDS.get(normalized)


def fetch_espn_logo(team_name: str) -> Optional[bytes]:
    """Fetch team logo from ESPN CDN."""
    team_id = get_espn_team_id(team_name)
    if not team_id:
        return None
    
    # ESPN logo URL format
    logo_url = f"https://a.espncdn.com/i/teamlogos/soccer/500/{team_id}.png"
    
    try:
        return download_bytes(logo_url)
    except requests.exceptions.ProxyError:
        # Network proxy blocking ESPN CDN - expected in restricted environments
        return None
    except requests.exceptions.HTTPError as e:
        if e.response.status_code == 404:
            # Logo doesn't exist for this team
            return None
        # Other HTTP errors - log but continue
        return None
    except Exception:
        # Any other error - gracefully skip logo
        return None


# =========================
# APIs
# =========================
def fetch_team_data(team_name: str) -> Dict[str, Any]:
    team_name = norm_team_name(team_name)
    try:
        url = f"https://www.thesportsdb.com/api/v1/json/{SPORTSDB_KEY}/searchteams.php"
        r = requests.get(url, params={"t": team_name}, timeout=SEARCH_TIMEOUT)
        data = r.json()
        if data.get("teams"):
            team = next((t for t in data["teams"] if t.get("strSport") == "Soccer"), data["teams"][0])
            return {
                "name": team.get("strTeam", team_name),
                "stadium": team.get("strStadium", team_name),
                "stadium_thumb": team.get("strStadiumThumb") or team.get("strStadiumThumbWide"),
            }
    except Exception:
        pass
    return {"name": team_name, "stadium": team_name, "stadium_thumb": None}


def serp_results(query: str, limit: int = 12) -> List[Dict[str, Any]]:
    if not SERPAPI_KEY:
        return []
    params = {
        "engine": "google_images",
        "q": query,
        "api_key": SERPAPI_KEY,
        "ijn": "0",
        "hl": "en",
        "gl": "uk",
    }
    r = requests.get("https://serpapi.com/search.json", params=params, timeout=SEARCH_TIMEOUT)
    data = r.json()
    res = data.get("images_results") or []
    return res[:limit]


def pick_urls(results: List[Dict[str, Any]], must_terms: List[str], prefer_terms: List[str]) -> List[str]:
    must_terms = [t.lower() for t in must_terms if t]
    prefer_terms = [t.lower() for t in prefer_terms if t]

    scored = []
    for it in results:
        url = it.get("original") or it.get("link")
        if not _url_ok(url):
            continue

        title = (it.get("title") or "").lower()
        source = (it.get("source") or "").lower()
        snippet = (it.get("snippet") or "").lower()
        combined = " ".join([title, source, snippet, url.lower()])

        if _contains_bad_words(combined):
            continue
        if "pinterest" in combined:
            continue

        ok = True
        for term in must_terms:
            if term not in combined:
                ok = False
                break
        if not ok:
            continue

        score = 0
        for term in prefer_terms:
            if term in combined:
                score += 3
        scored.append((score, url))

    scored.sort(key=lambda x: x[0], reverse=True)
    return [u for _, u in scored]


def unsplash_url(query: str, orientation: str, w: int, h: int) -> Optional[str]:
    if not UNSPLASH_KEY:
        return None
    try:
        url = "https://api.unsplash.com/search/photos"
        params = {"query": query, "client_id": UNSPLASH_KEY, "per_page": 8, "orientation": orientation}
        r = requests.get(url, params=params, timeout=SEARCH_TIMEOUT)
        data = r.json()
        results = data.get("results") or []
        for item in results:
            text = ((item.get("alt_description") or "") + " " + (item.get("description") or "")).lower()
            if _contains_bad_words(text):
                continue
            raw = item["urls"]["raw"]
            return raw + f"&w={w}&h={h}&fit=crop"
    except Exception:
        return None
    return None


# =========================
# Image selection (FAST + bounded)
# =========================
def fetch_stadium_image_bytes(team: Dict[str, Any], deadline: float) -> bytes:
    team_name = team["name"]
    stadium = team["stadium"]

    # 1) SportsDB thumb
    thumb = team.get("stadium_thumb")
    if thumb and thumb.startswith("http") and now() < deadline:
        try:
            return download_bytes(thumb)
        except Exception:
            pass

    # 2) Serp (try max 2 downloads total)
    if now() < deadline:
        queries = [
            f"{team_name} {stadium} stadium",
            f"{team_name} stadium",
        ]
        for q in queries:
            if now() >= deadline:
                break
            try:
                results = serp_results(q, limit=10)
                urls = pick_urls(results, must_terms=[team_name], prefer_terms=[stadium, "stadium", "exterior"])
                attempts = 0
                for u in urls:
                    if now() >= deadline or attempts >= 2:
                        break
                    attempts += 1
                    try:
                        return download_bytes(u)
                    except Exception:
                        continue
            except Exception:
                continue

    # 3) Unsplash fallback (fast)
    u = (
        unsplash_url(f"{team_name} {stadium} stadium", "landscape", 3200, 1800)
        or unsplash_url(f"{team_name} stadium", "landscape", 3200, 1800)
        or FALLBACK_STADIUM
    )
    return download_bytes(u)


def fetch_fans_image_bytes(team: Dict[str, Any], deadline: float) -> bytes:
    team_name = team["name"]
    stadium = team["stadium"]

    # Serp (try max 2 downloads total)
    if now() < deadline:
        queries = [
            f"{team_name} fans in stadium",
            f"{team_name} supporters crowd",
            f"{team_name} fans {stadium}",
        ]
        for q in queries:
            if now() >= deadline:
                break
            try:
                results = serp_results(q, limit=12)
                urls = pick_urls(results, must_terms=[team_name], prefer_terms=["fans", "supporters", "crowd", stadium])
                attempts = 0
                for u in urls:
                    if now() >= deadline or attempts >= 2:
                        break
                    attempts += 1
                    try:
                        return download_bytes(u)
                    except Exception:
                        continue
            except Exception:
                continue

    # Unsplash fallback (fast)
    u = (
        unsplash_url(f"{team_name} fans crowd stadium", "portrait", 1800, 2600)
        or unsplash_url("football fans crowd stadium", "portrait", 1800, 2600)
        or FALLBACK_FANS
    )
    return download_bytes(u)


def fetch_logo_image_bytes(team: Dict[str, Any], deadline: float) -> Optional[bytes]:
    """Fetch team logo, preferring ESPN CDN."""
    team_name = team["name"]
    
    # 1) Try ESPN CDN first (fast and reliable)
    if now() < deadline:
        try:
            logo_bytes = fetch_espn_logo(team_name)
            if logo_bytes:
                return logo_bytes
        except Exception:
            pass
    
    # 2) If ESPN fails, return None to skip logo
    # (we don't want to use web search for logos as they're usually low quality)
    return None


# =========================
# PPTX XML helpers (your working logic)
# =========================
def _safe_parse(path: str) -> ET.ElementTree:
    return ET.parse(path)


def _write_xml(tree: ET.ElementTree, path: str):
    tree.write(path, encoding="utf-8", xml_declaration=True)


def _next_rid(rel_root) -> str:
    max_n = 0
    for rel in rel_root.findall("rel:Relationship", NS):
        rid = rel.get("Id") or ""
        if rid.startswith("rId"):
            try:
                max_n = max(max_n, int(rid[3:]))
            except Exception:
                pass
    return f"rId{max_n + 1}"


def get_shape_ratio_on_slide(slide_xml_path: str, shape_name: str) -> float:
    tree = _safe_parse(slide_xml_path)
    root = tree.getroot()

    # Direct shape
    for sp in root.findall(".//p:sp", NS):
        cNvPr = sp.find("p:nvSpPr/p:cNvPr", NS)
        if cNvPr is not None and cNvPr.get("name") == shape_name:
            ext = sp.find(".//a:xfrm/a:ext", NS)
            if ext is not None:
                cx = float(ext.get("cx") or 0)
                cy = float(ext.get("cy") or 0)
                if cy > 0:
                    return cx / cy

    # Group -> largest inner shape
    for grpSp in root.findall(".//p:grpSp", NS):
        cNvPr = grpSp.find("p:nvGrpSpPr/p:cNvPr", NS)
        if cNvPr is not None and cNvPr.get("name") == shape_name:
            best_area = -1
            best_ratio = None
            for sp in grpSp.findall(".//p:sp", NS):
                ext = sp.find(".//a:xfrm/a:ext", NS)
                if ext is None:
                    continue
                cx = float(ext.get("cx") or 0)
                cy = float(ext.get("cy") or 0)
                if cy <= 0:
                    continue
                area = cx * cy
                if area > best_area:
                    best_area = area
                    best_ratio = cx / cy
            if best_ratio:
                return best_ratio

    raise Exception(f'Shape/group "{shape_name}" not found on {os.path.basename(slide_xml_path)}')


def replace_slide1_background(extract_dir: str, stadium_png: bytes):
    rels_xml = os.path.join(extract_dir, "ppt", "slides", "_rels", f"slide{STADIUM_SLIDE_NUM}.xml.rels")
    media_dir = os.path.join(extract_dir, "ppt", "media")

    stadium_name = "stadium_new.png"
    stadium_target = f"../media/{stadium_name}"

    with open(os.path.join(media_dir, stadium_name), "wb") as f:
        f.write(stadium_png)

    rel_tree = _safe_parse(rels_xml)
    rel_root = rel_tree.getroot()

    changed = False
    for rel in rel_root.findall("rel:Relationship", NS):
        if rel.get("Id") == STADIUM_RID and (rel.get("Type") or "").endswith("/image"):
            rel.set("Target", stadium_target)
            changed = True

    if not changed:
        raise Exception(f"Slide {STADIUM_SLIDE_NUM}: could not update {STADIUM_RID} in rels (template differs).")

    _write_xml(rel_tree, rels_xml)


def set_panel_img_on_slide9(extract_dir: str, panel_img: bytes):
    slide_xml = os.path.join(extract_dir, "ppt", "slides", f"slide{PLAYER_SLIDE_NUM}.xml")
    rels_xml = os.path.join(extract_dir, "ppt", "slides", "_rels", f"slide{PLAYER_SLIDE_NUM}.xml.rels")
    media_dir = os.path.join(extract_dir, "ppt", "media")

    # CRITICAL: Use .jpeg extension (not .jpg) to match template's [Content_Types].xml
    panel_name = "panel_new.jpeg"
    panel_target = f"../media/{panel_name}"

    with open(os.path.join(media_dir, panel_name), "wb") as f:
        f.write(panel_img)

    rel_tree = _safe_parse(rels_xml)
    rel_root = rel_tree.getroot()

    new_rid = _next_rid(rel_root)
    rel_el = ET.Element(f"{{{NS['rel']}}}Relationship")
    rel_el.set("Id", new_rid)
    rel_el.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
    rel_el.set("Target", panel_target)
    rel_root.append(rel_el)
    _write_xml(rel_tree, rels_xml)

    slide_tree = _safe_parse(slide_xml)
    slide_root = slide_tree.getroot()

    target_sp = None

    # Direct shape
    for sp in slide_root.findall(".//p:sp", NS):
        cNvPr = sp.find("p:nvSpPr/p:cNvPr", NS)
        if cNvPr is not None and cNvPr.get("name") == PLAYER_SHAPE_NAME and sp.find("p:spPr", NS) is not None:
            target_sp = sp
            break

    # Group
    if target_sp is None:
        grp = None
        for grpSp in slide_root.findall(".//p:grpSp", NS):
            cNvPr = grpSp.find("p:nvGrpSpPr/p:cNvPr", NS)
            if cNvPr is not None and cNvPr.get("name") == PLAYER_SHAPE_NAME:
                grp = grpSp
                break
        if grp is None:
            raise Exception(f'Slide {PLAYER_SLIDE_NUM}: could not find shape/group named "{PLAYER_SHAPE_NAME}".')

        best = None
        best_area = -1
        for sp in grp.findall(".//p:sp", NS):
            ext = sp.find(".//a:xfrm/a:ext", NS)
            spPr = sp.find("p:spPr", NS)
            if ext is None or spPr is None:
                continue
            cx = int(ext.get("cx") or 0)
            cy = int(ext.get("cy") or 0)
            area = cx * cy
            if area > best_area:
                best_area = area
                best = sp
        if best is None:
            raise Exception(f'Slide {PLAYER_SLIDE_NUM}: group "{PLAYER_SHAPE_NAME}" found but no usable inner shape.')
        target_sp = best

    spPr = target_sp.find("p:spPr", NS)
    if spPr is None:
        raise Exception(f"Slide {PLAYER_SLIDE_NUM}: target shape has no spPr.")

    existing_bf = spPr.find("a:blipFill", NS)
    if existing_bf is not None:
        spPr.remove(existing_bf)

    bf = ET.Element(f"{{{NS['a']}}}blipFill")
    blip = ET.SubElement(bf, f"{{{NS['a']}}}blip")
    blip.set(f"{{{NS['r']}}}embed", new_rid)
    stretch = ET.SubElement(bf, f"{{{NS['a']}}}stretch")
    ET.SubElement(stretch, f"{{{NS['a']}}}fillRect")

    spPr.append(bf)
    _write_xml(slide_tree, slide_xml)


def set_logo_on_slide(extract_dir: str, logo_png: bytes, slide_num: int = LOGO_SLIDE_NUM, 
                      shape_name: str = LOGO_SHAPE_NAME):
    """Add logo to specified shape on specified slide."""
    slide_xml = os.path.join(extract_dir, "ppt", "slides", f"slide{slide_num}.xml")
    rels_xml = os.path.join(extract_dir, "ppt", "slides", "_rels", f"slide{slide_num}.xml.rels")
    media_dir = os.path.join(extract_dir, "ppt", "media")

    logo_name = "logo_new.png"
    logo_target = f"../media/{logo_name}"

    with open(os.path.join(media_dir, logo_name), "wb") as f:
        f.write(logo_png)

    # First, add the new relationship
    rel_tree = _safe_parse(rels_xml)
    rel_root = rel_tree.getroot()

    new_rid = _next_rid(rel_root)
    rel_el = ET.Element(f"{{{NS['rel']}}}Relationship")
    rel_el.set("Id", new_rid)
    rel_el.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
    rel_el.set("Target", logo_target)
    rel_root.append(rel_el)
    _write_xml(rel_tree, rels_xml)

    # Now update the slide XML
    slide_tree = _safe_parse(slide_xml)
    slide_root = slide_tree.getroot()

    target_element = None
    element_type = None

    # Search for picture element first (most common for logos)
    for pic in slide_root.findall(".//p:pic", NS):
        cNvPr = pic.find(".//p:cNvPr", NS)
        if cNvPr is not None and cNvPr.get("name") == shape_name:
            target_element = pic
            element_type = "pic"
            break
    
    # Then search for shape element
    if target_element is None:
        for sp in slide_root.findall(".//p:sp", NS):
            cNvPr = sp.find(".//p:cNvPr", NS)
            if cNvPr is not None and cNvPr.get("name") == shape_name:
                target_element = sp
                element_type = "sp"
                break

    # Search in groups (by group name)
    if target_element is None:
        for grpSp in slide_root.findall(".//p:grpSp", NS):
            cNvPr = grpSp.find(".//p:cNvPr", NS)
            if cNvPr is not None and cNvPr.get("name") == shape_name:
                # Find largest inner picture or shape
                best = None
                best_area = -1
                best_type = None
                
                for pic in grpSp.findall(".//p:pic", NS):
                    ext = pic.find(".//a:xfrm/a:ext", NS)
                    if ext is None:
                        continue
                    cx = int(ext.get("cx") or 0)
                    cy = int(ext.get("cy") or 0)
                    area = cx * cy
                    if area > best_area:
                        best_area = area
                        best = pic
                        best_type = "pic"
                
                for sp in grpSp.findall(".//p:sp", NS):
                    ext = sp.find(".//a:xfrm/a:ext", NS)
                    if ext is None:
                        continue
                    cx = int(ext.get("cx") or 0)
                    cy = int(ext.get("cy") or 0)
                    area = cx * cy
                    if area > best_area:
                        best_area = area
                        best = sp
                        best_type = "sp"
                
                if best is not None:
                    target_element = best
                    element_type = best_type
                break

    if target_element is None:
        raise Exception(f'Slide {slide_num}: could not find shape/picture/group named "{shape_name}".')

    # Update the image reference based on element type
    if element_type == "pic":
        # Picture element - update the blip embed
        blipFill = target_element.find(".//p:blipFill", NS)
        if blipFill is not None:
            blip = blipFill.find(".//a:blip", NS)
            if blip is not None:
                blip.set(f"{{{NS['r']}}}embed", new_rid)
            else:
                # Create blip if it doesn't exist
                blip = ET.Element(f"{{{NS['a']}}}blip")
                blip.set(f"{{{NS['r']}}}embed", new_rid)
                blipFill.insert(0, blip)
        else:
            raise Exception(f"Slide {slide_num}: picture element has no blipFill.")
    
    elif element_type == "sp":
        # Shape element - add/replace blipFill
        spPr = target_element.find(".//p:spPr", NS)
        if spPr is None:
            raise Exception(f"Slide {slide_num}: target shape has no spPr.")

        existing_bf = spPr.find("a:blipFill", NS)
        if existing_bf is not None:
            spPr.remove(existing_bf)

        bf = ET.Element(f"{{{NS['a']}}}blipFill")
        blip = ET.SubElement(bf, f"{{{NS['a']}}}blip")
        blip.set(f"{{{NS['r']}}}embed", new_rid)
        stretch = ET.SubElement(bf, f"{{{NS['a']}}}stretch")
        ET.SubElement(stretch, f"{{{NS['a']}}}fillRect")

        spPr.append(bf)

    _write_xml(slide_tree, slide_xml)


# =========================
# Generation (bounded)
# =========================
def generate_presentation(team_input: str):
    start = now()
    deadline = start + GEN_BUDGET_SECONDS

    team_input = norm_team_name(team_input)
    team = fetch_team_data(team_input)

    if not os.path.exists(TEMPLATE_PPTX):
        raise FileNotFoundError(
            f"Missing template. Expected at: {TEMPLATE_PPTX}\n"
            f"Current directory: {os.getcwd()}\n"
            f"BASE_DIR: {BASE_DIR}\n"
            f"Please set TEMPLATE_PPTX environment variable or upload template.pptx to the app directory."
        )

    temp_dir = tempfile.mkdtemp()
    extract_dir = os.path.join(temp_dir, "pptx")

    logo_added = False

    try:
        with zipfile.ZipFile(TEMPLATE_PPTX, "r") as z:
            z.extractall(extract_dir)

        os.makedirs(os.path.join(extract_dir, "ppt", "media"), exist_ok=True)

        # Stadium
        stadium_bytes = fetch_stadium_image_bytes(team, deadline=deadline)
        stadium_png = crop_to_ratio_and_resize(stadium_bytes, 16 / 9, out_w=2800)
        replace_slide1_background(extract_dir, stadium_png)

        # Logo (graceful skip if unavailable)
        try:
            logo_bytes = fetch_logo_image_bytes(team, deadline=deadline)
            if logo_bytes:
                logo_png = convert_to_png_with_padding(logo_bytes, target_size=800)
                set_logo_on_slide(extract_dir, logo_png)
                logo_added = True
        except Exception as e:
            # Logo failed but continue with presentation
            print(f"Logo skipped for {team['name']}: {e}")

        # Fans panel - use JPEG for smaller file size (photos compress better as JPEG)
        slide9_xml = os.path.join(extract_dir, "ppt", "slides", f"slide{PLAYER_SLIDE_NUM}.xml")
        ratio = get_shape_ratio_on_slide(slide9_xml, PLAYER_SHAPE_NAME)

        fans_bytes = fetch_fans_image_bytes(team, deadline=deadline)
        panel_jpg = crop_to_ratio_and_resize_jpeg(fans_bytes, ratio, out_w=1800, quality=92)
        set_panel_img_on_slide9(extract_dir, panel_jpg)

        safe = re.sub(r"[^A-Za-z0-9_]+", "_", team["name"].replace(" ", "_")).strip("_")
        output_path = f"/tmp/{safe}_Presentation.pptx"

        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zipf:
            for root, _, files in os.walk(extract_dir):
                for file in files:
                    fp = os.path.join(root, file)
                    arc = os.path.relpath(fp, extract_dir)
                    zipf.write(fp, arc)

        gen_time = round(now() - start, 2)
        return output_path, os.path.basename(output_path), gen_time, logo_added

    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


# =========================
# Routes
# =========================
@app.route("/version")
def version():
    return jsonify({"build": BUILD_ID})


@app.route("/health")
def health():
    return jsonify({
        "ok": True,
        "template_present": os.path.exists(TEMPLATE_PPTX),
        "template_path": TEMPLATE_PPTX,
        "serpapi_key_present": bool(SERPAPI_KEY),
        "sportsdb_key_present": bool(SPORTSDB_KEY),
        "unsplash_key_present": bool(UNSPLASH_KEY),
        "espn_teams_available": len(ESPN_TEAM_IDS),
        "last_error": LAST_ERR["err"],
    })


@app.route("/debug/last_error")
def debug_last_error():
    return jsonify(LAST_ERR)


@app.route("/api/teams")
def list_teams():
    """List all teams with ESPN logos available."""
    return jsonify({"teams": sorted(ESPN_TEAM_IDS.keys())})


@app.route("/")
def home():
    return """<!doctype html>
<html>
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>TPF Deck Generator</title>
<style>
  body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;
       font-family:system-ui,-apple-system,Segoe UI,Roboto,Arial;background:#0b0b0c;color:#f4f4f5}
  .box{width:min(720px,92vw);border:1px solid #222226;border-radius:16px;padding:22px;background:#111113}
  h1{margin:0 0 14px 0;font-size:18px;font-weight:700}
  .row{display:flex;gap:10px}
  input{flex:1;padding:14px 12px;border-radius:12px;border:1px solid #222226;background:#0b0b0c;color:#f4f4f5;font-size:15px;outline:none}
  button{padding:14px 14px;border-radius:12px;border:1px solid #222226;background:#f4f4f5;color:#0b0b0c;font-weight:700;cursor:pointer}
  button:disabled{opacity:.6;cursor:not-allowed}
  #s{margin-top:12px;font-size:13px;color:#a1a1aa;white-space:pre-wrap}
  a{color:#f4f4f5}
  .info{margin-top:12px;font-size:12px;color:#71717a;line-height:1.5}
</style>
</head>
<body>
  <div class="box">
    <h1>TPF Corporate Ventures Deck Generator</h1>
    <div class="row">
      <input id="t" placeholder="Team name (e.g., Chelsea, Arsenal, Barcelona)"/>
      <button id="b" onclick="gen()">Generate</button>
    </div>
    <div id="s"></div>
    <div class="info">
      ✨ Now with ESPN logos! Supports 50+ teams from Premier League, La Liga, Serie A, Bundesliga, and Ligue 1.
    </div>
  </div>

<script>
async function gen(){
  const t=document.getElementById('t').value.trim();
  if(!t) return;
  const b=document.getElementById('b');
  const s=document.getElementById('s');
  b.disabled=true;
  s.textContent='Generating presentation with logo…';

  try{
    const r=await fetch('/generate',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({team:t})});
    const ct=(r.headers.get('content-type')||'').toLowerCase();
    if(!r.ok){
      if(ct.includes('application/json')){
        const j=await r.json();
        throw new Error(j.error||('HTTP '+r.status));
      }
      const txt=await r.text();
      throw new Error('HTTP '+r.status+': '+txt.slice(0,200));
    }
    const blob=await r.blob();
    const url=URL.createObjectURL(blob);
    const fn=t.replace(/\\s+/g,'_')+'_Presentation.pptx';
    const genTime=r.headers.get('X-Gen-Seconds');
    s.innerHTML='<a href="'+url+'" download="'+fn+'">Download PPTX</a> '+(genTime?'('+genTime+'s)':'');
  }catch(e){
    s.textContent='Generation failed\\n'+(e.message||'Failed to fetch');
  }finally{
    b.disabled=false;
  }
}
</script>
</body>
</html>"""


@app.route("/generate", methods=["POST"])
def generate():
    try:
        data = request.get_json(silent=True) or {}
        team = (data.get("team", "") or "").strip()
        if not team:
            return jsonify({"error": "Team name required"}), 400

        filepath, filename, secs, logo_added = generate_presentation(team)

        resp = send_file(
            filepath,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )
        resp.headers["X-Gen-Seconds"] = str(secs)
        resp.headers["X-Logo-Added"] = "true" if logo_added else "false"
        return resp

    except Exception as e:
        set_last_err("/generate", e)
        return jsonify({"error": str(e)}), 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
