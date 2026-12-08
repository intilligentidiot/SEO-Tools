import os
import io
import re
import csv
import json
import time
import socket
import ipaddress
import urllib.parse
from datetime import datetime
from urllib.parse import urljoin, urlparse
from xml.sax.saxutils import escape as xml_escape

from flask import Flask, request, jsonify, send_file, Response, redirect
from flask_cors import CORS
import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

import xml.etree.ElementTree as ET

try:
    import yt_dlp
except ImportError:
    yt_dlp = None

try:
    import pypdf
except ImportError:
    pypdf = None

try:
    from spellchecker import SpellChecker
except ImportError:
    SpellChecker = None

_SPELL_CHECKER = None
def _get_spell_checker():
    global _SPELL_CHECKER
    if _SPELL_CHECKER is None and SpellChecker is not None:
        sc = SpellChecker()
        sc.word_frequency.load_words([
            "cad", "bim", "fea", "cfd", "hvac", "cnc", "oem", "webp", "svg", "api",
            "seo", "faq", "faqs", "pdf", "pdfs", "dwg", "dxf", "igs", "iges", "stp",
            "solidworks", "autocad", "revit", "navisworks", "ansys", "catia", "creo",
            "inventor", "tekla", "sheetmetal", "modelling", "modelled", "modeller",
            "colour", "colours", "customised", "optimise", "optimised", "optimisation",
            "centre", "centres", "aluminium", "millimetre", "millimetres", "ecommerce",
            "b2b", "saas", "roi", "ui", "ux", "html", "css", "json", "xml", "url", "urls",
            "viewport", "hreflang", "canonical", "noindex", "nofollow", "robots", "sitemap",
            "sitemaps", "backlink", "backlinks", "wireframe", "prototyping", "deliverables",
            "teslamechanicaldesigns", "teslacad", "teslacadservices"
        ])
        _SPELL_CHECKER = sc
    return _SPELL_CHECKER

app = Flask(__name__, static_folder="../public", static_url_path="")
CORS(app)

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.5",
}

# -------------------------------------------------------------
# Static Frontend Serving
# -------------------------------------------------------------
@app.route("/")
def index():
    return app.send_static_file("index.html")

@app.route("/api/health", methods=["GET"])
def health():
    return jsonify({
        "status": "healthy",
        "timestamp": datetime.utcnow().isoformat(),
        "tools": [
            "meta-scrape",
            "sitemap-crawler",
            "seo-audit",
            "backlink-finder",
            "schema-gen",
            "shorts-hunter"
        ]
    })


# -------------------------------------------------------------
# 1. TOOL: META TAG SCRAPER & EXPORTER
# -------------------------------------------------------------
def fetch_meta_for_url(url: str):
    if not url.startswith("http://") and not url.startswith("https://"):
        url = "https://" + url

    result = {
        "url": url,
        "status_code": 0,
        "meta_title": "",
        "title_length": 0,
        "title_status": "Missing",
        "meta_description": "",
        "description_length": 0,
        "description_status": "Missing",
        "canonical": "",
        "og_title": "",
        "og_description": "",
        "og_image": "",
        "error": ""
    }

    try:
        resp = requests.get(url, headers=HEADERS, timeout=8, allow_redirects=True)
        result["status_code"] = resp.status_code

        soup = BeautifulSoup(resp.text, "html.parser")

        # Title
        title_tag = soup.find("title")
        if title_tag and title_tag.string:
            title = title_tag.get_text(strip=True)
            result["meta_title"] = title
            result["title_length"] = len(title)
            if len(title) == 0:
                result["title_status"] = "Missing"
            elif len(title) < 30:
                result["title_status"] = "Too Short"
            elif len(title) > 60:
                result["title_status"] = "Too Long"
            else:
                result["title_status"] = "OK"

        # Description
        desc_tag = soup.find("meta", attrs={"name": re.compile(r"^description$", re.I)})
        if desc_tag and desc_tag.get("content"):
            desc = desc_tag["content"].strip()
            result["meta_description"] = desc
            result["description_length"] = len(desc)
            if len(desc) == 0:
                result["description_status"] = "Missing"
            elif len(desc) < 70:
                result["description_status"] = "Too Short"
            elif len(desc) > 160:
                result["description_status"] = "Too Long"
            else:
                result["description_status"] = "OK"

        # Canonical
        canon_tag = soup.find("link", attrs={"rel": re.compile(r"^canonical$", re.I)})
        if canon_tag and canon_tag.get("href"):
            result["canonical"] = canon_tag["href"].strip()

        # OpenGraph
        og_t = soup.find("meta", property="og:title")
        if og_t: result["og_title"] = og_t.get("content", "").strip()

        og_d = soup.find("meta", property="og:description")
        if og_d: result["og_description"] = og_d.get("content", "").strip()

        og_img = soup.find("meta", property="og:image")
        if og_img: result["og_image"] = og_img.get("content", "").strip()

    except Exception as e:
        result["error"] = str(e)
        result["title_status"] = "Error"
        result["description_status"] = "Error"

    return result


@app.route("/api/meta-scrape", methods=["POST"])
def api_meta_scrape():
    data = request.get_json(silent=True) or {}
    action = data.get("action", "scrape")

    if action == "scrape":
        urls = data.get("urls", [])
        if not urls:
            return jsonify({"error": "No URLs provided"}), 400
        
        results = [fetch_meta_for_url(u.strip()) for u in urls[:30] if u.strip()]
        return jsonify({"results": results, "count": len(results)})

    elif action == "export":
        results = data.get("results", [])
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Meta Data Audit"

        header_fill = PatternFill("solid", start_color="1F3864")
        header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
        border = Border(left=Side(style="thin", color="CCCCCC"),
                        right=Side(style="thin", color="CCCCCC"),
                        top=Side(style="thin", color="CCCCCC"),
                        bottom=Side(style="thin", color="CCCCCC"))
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)

        headers = [
            ("URL", 45),
            ("Status", 12),
            ("Meta Title", 45),
            ("Title Length", 14),
            ("Title Status", 14),
            ("Meta Description", 65),
            ("Desc Length", 14),
            ("Desc Status", 14),
            ("Canonical", 40),
            ("OG Title", 35),
            ("OG Image", 35),
            ("Error", 25)
        ]

        for col_idx, (h_name, width) in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=h_name)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center
            cell.border = border
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        for row_idx, r in enumerate(results, 2):
            vals = [
                r.get("url", ""),
                r.get("status_code", ""),
                r.get("meta_title", ""),
                r.get("title_length", 0),
                r.get("title_status", ""),
                r.get("meta_description", ""),
                r.get("description_length", 0),
                r.get("description_status", ""),
                r.get("canonical", ""),
                r.get("og_title", ""),
                r.get("og_image", ""),
                r.get("error", "")
            ]
            for col_idx, v in enumerate(vals, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=v)
                cell.border = border

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return send_file(
            buf,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name="meta_tags_report.xlsx"
        )

    return jsonify({"error": "Invalid action"}), 400


# -------------------------------------------------------------
# 2. TOOL: XML IMAGE SITEMAP GENERATOR & CRAWLER (ENHANCED)
# -------------------------------------------------------------
CSS_URL_RE = re.compile(r"""url\(\s*['"]?([^'")]+)['"]?\s*\)""", re.IGNORECASE)

def title_from_filename(url: str) -> str:
    path = urlparse(url).path
    filename = path.rsplit("/", 1)[-1] if "/" in path else path
    stem = filename.rsplit(".", 1)[0]
    return stem.replace("-", " ").replace("_", " ").title()

@app.route("/api/sitemap-crawler", methods=["POST"])
def api_sitemap_crawler():
    data = request.get_json(silent=True) or {}
    action = data.get("action", "crawl")
    base_url = data.get("url", "").strip()
    filter_webp_only = data.get("webp_only", False)
    exclude_common = data.get("exclude_common", True)

    if not base_url:
        return jsonify({"error": "URL is required"}), 400
    if not base_url.startswith("http://") and not base_url.startswith("https://"):
        base_url = "https://" + base_url

    parsed_base = urlparse(base_url)
    domain = parsed_base.netloc
    max_pages = min(int(data.get("max_pages", 10)), 25)

    if action == "crawl":
        crawl_mode = data.get("crawl_mode", "crawler")
        visited = set()
        to_visit = [base_url]
        page_images_map = {}  # url -> list of {image_url, alt, title}

        if crawl_mode == "sitemap_xml":
            def _get_sitemap_pages(sm_url, depth=0):
                if depth > 2:
                    return []
                found = []
                try:
                    r = requests.get(sm_url, headers=HEADERS, timeout=7)
                    if r.status_code == 200:
                        root = ET.fromstring(r.content)
                        ns = {"ns": "http://www.sitemaps.org/schemas/sitemap/0.9"}
                        sub_sitemaps = root.findall(".//ns:sitemap/ns:loc", ns)
                        if sub_sitemaps:
                            for sm in sub_sitemaps[:5]:
                                if sm.text:
                                    found.extend(_get_sitemap_pages(sm.text.strip(), depth + 1))
                        else:
                            for u in root.findall(".//ns:url/ns:loc", ns):
                                if u.text:
                                    found.append(u.text.strip())
                except Exception:
                    pass
                return found

            sm_pages = _get_sitemap_pages(base_url)
            if sm_pages:
                to_visit = sm_pages[:max_pages]

        while to_visit and len(visited) < max_pages:
            current_url = to_visit.pop(0)
            if current_url in visited:
                continue
            visited.add(current_url)

            try:
                resp = requests.get(current_url, headers=HEADERS, timeout=7)
                if resp.status_code != 200:
                    continue
                soup = BeautifulSoup(resp.text, "html.parser")
                page_imgs = []

                # 1. <img> tags
                for img in soup.find_all("img"):
                    candidates = []
                    if img.get("src"): candidates.append(img["src"])
                    if img.get("data-src"): candidates.append(img["data-src"])
                    if img.get("srcset"):
                        for part in img["srcset"].split(","):
                            p_url = part.strip().split(" ")[0]
                            if p_url: candidates.append(p_url)

                    alt = img.get("alt", "").strip()
                    title = img.get("title", "").strip()

                    for src in candidates:
                        if not src or src.startswith("data:"):
                            continue
                        abs_img = urljoin(current_url, src)
                        is_webp = abs_img.lower().endswith(".webp")
                        if filter_webp_only and not is_webp:
                            continue
                        
                        display_title = title if title else (alt if alt else title_from_filename(abs_img))
                        page_imgs.append({
                            "page_url": current_url,
                            "image_url": abs_img,
                            "alt_text": alt or "N/A",
                            "title": display_title,
                            "is_webp": is_webp
                        })

                # 2. CSS background images (inline styles & <style> tags)
                for tag in soup.find_all(style=True):
                    for match in CSS_URL_RE.finditer(tag["style"]):
                        raw_src = match.group(1).strip()
                        if raw_src and not raw_src.startswith("data:"):
                            abs_img = urljoin(current_url, raw_src)
                            is_webp = abs_img.lower().endswith(".webp")
                            if filter_webp_only and not is_webp:
                                continue
                            page_imgs.append({
                                "page_url": current_url,
                                "image_url": abs_img,
                                "alt_text": "CSS Background",
                                "title": title_from_filename(abs_img),
                                "is_webp": is_webp
                            })

                # Deduplicate per page
                seen = set()
                unique_page_imgs = []
                for item in page_imgs:
                    if item["image_url"] not in seen:
                        seen.add(item["image_url"])
                        unique_page_imgs.append(item)

                page_images_map[current_url] = unique_page_imgs

                # Discover internal links for queue
                if len(visited) < max_pages:
                    for a in soup.find_all("a", href=True):
                        link = urljoin(current_url, a["href"]).split("#")[0]
                        p_link = urlparse(link)
                        if p_link.netloc == domain and link not in visited and link not in to_visit:
                            if not p_link.path.lower().endswith((".png", ".jpg", ".jpeg", ".pdf", ".zip", ".rar", ".mp4")):
                                to_visit.append(link)

            except Exception:
                continue

        # Exclude common images (e.g. site-wide logos, icons appearing on >50% of crawled pages)
        if exclude_common and len(page_images_map) > 2:
            counts = {}
            for imgs in page_images_map.values():
                for im in imgs:
                    counts[im["image_url"]] = counts.get(im["image_url"], 0) + 1
            threshold = max(2, int(len(page_images_map) * 0.5))
            common_urls = {u for u, c in counts.items() if c >= threshold}

            filtered_map = {}
            for pu, imgs in page_images_map.items():
                filtered_map[pu] = [im for im in imgs if im["image_url"] not in common_urls]
            page_images_map = filtered_map

        # Flatten list for client
        all_discovered = []
        for imgs in page_images_map.values():
            all_discovered.extend(imgs)

        # Build Standard Google Image Sitemap XML
        xml_lines = [
            '<?xml version="1.0" encoding="UTF-8"?>',
            '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9"',
            '        xmlns:image="http://www.google.com/schemas/sitemap-image/1.1">'
        ]
        for pu, imgs in page_images_map.items():
            if not imgs:
                continue
            xml_lines.append("  <url>")
            xml_lines.append(f"    <loc>{xml_escape(pu)}</loc>")
            for im in imgs[:100]:
                xml_lines.append("    <image:image>")
                xml_lines.append(f"      <image:loc>{xml_escape(im['image_url'])}</image:loc>")
                if im["title"] and im["title"] != "N/A":
                    xml_lines.append(f"      <image:title>{xml_escape(im['title'])}</image:title>")
                xml_lines.append("    </image:image>")
            xml_lines.append("  </url>")
        xml_lines.append("</urlset>")
        sitemap_xml = "\n".join(xml_lines)

        return jsonify({
            "pages_crawled": len(visited),
            "total_images": len(all_discovered),
            "images": all_discovered[:300],
            "xml_sitemap": sitemap_xml
        })

    return jsonify({"error": "Invalid action"}), 400


# -------------------------------------------------------------
# 3. TOOL: DEEP SEO & IMAGE AUDITOR (WITH EXCEL DOWNLOAD)
# -------------------------------------------------------------
@app.route("/api/seo-audit", methods=["POST"])
def api_seo_audit():
    data = request.get_json(silent=True) or {}
    action = data.get("action", "audit")
    url = data.get("url", "").strip()
    html_content = data.get("html_content", "").strip()

    if not url and not html_content:
        return jsonify({"error": "URL or HTML content is required"}), 400
    if url and not url.startswith("http://") and not url.startswith("https://"):
        url = "https://" + url

    try:
        if html_content:
            raw_html = html_content
            if not url:
                url = "https://raw-html-input.local"
        else:
            resp = requests.get(url, headers=HEADERS, timeout=10)
            raw_html = resp.text
        soup = BeautifulSoup(raw_html, "html.parser")

        # Basic Head & Meta
        title_tag = soup.find("title")
        title = title_tag.get_text(strip=True) if title_tag else ""

        desc_tag = soup.find("meta", attrs={"name": re.compile(r"^description$", re.I)})
        desc = desc_tag.get("content", "").strip() if desc_tag else ""

        viewport_tag = soup.find("meta", attrs={"name": "viewport"})
        has_viewport = bool(viewport_tag)

        canonical_tag = soup.find("link", attrs={"rel": "canonical"})
        canonical = canonical_tag.get("href", "").strip() if canonical_tag else ""

        h1_tags = [h.get_text(strip=True) for h in soup.find_all("h1")]
        h2_tags = [h.get_text(strip=True) for h in soup.find_all("h2")]

        # Deep Image Audits
        images_data = []
        missing_alt_count = 0
        missing_title_count = 0
        missing_dimensions_count = 0
        improper_format_count = 0
        lazy_loaded_count = 0

        PERMISSIBLE_FORMATS = {"webp", "svg", "gif"}

        all_imgs = soup.find_all("img")
        for idx, img in enumerate(all_imgs, 1):
            src = img.get("src") or img.get("data-src") or ""
            full_src = urljoin(url, src) if src else ""
            alt = img.get("alt")
            title_attr = img.get("title")
            width = img.get("width")
            height = img.get("height")
            loading = (img.get("loading") or "eager").strip().lower()

            clean_path = urlparse(full_src).path.lower()
            ext = clean_path.split(".")[-1] if "." in clean_path else "unknown"

            is_alt_missing = (alt is None or alt.strip() == "")
            is_title_missing = (title_attr is None or title_attr.strip() == "")
            is_dim_missing = (not width or not height)
            is_format_warning = (ext not in PERMISSIBLE_FORMATS and ext in {"jpg", "jpeg", "png"})

            if is_alt_missing: missing_alt_count += 1
            if is_title_missing: missing_title_count += 1
            if is_dim_missing: missing_dimensions_count += 1
            if is_format_warning: improper_format_count += 1
            if loading == "lazy": lazy_loaded_count += 1

            status = "✅ OK"
            if is_alt_missing or is_dim_missing or is_format_warning:
                status = "⚠️ Needs Optimization"

            images_data.append({
                "index": idx,
                "src": full_src,
                "alt": alt.strip() if alt else "MISSING",
                "has_alt": not is_alt_missing,
                "title": title_attr.strip() if title_attr else "MISSING",
                "has_title": not is_title_missing,
                "dimensions": f"{width}x{height}" if not is_dim_missing else "MISSING",
                "has_dimensions": not is_dim_missing,
                "format": ext.upper(),
                "is_modern_format": ext in PERMISSIBLE_FORMATS,
                "loading": loading,
                "status": status
            })

        # Deep Anchor Link Audits (from New folder/SEO)
        links_data = []
        missing_anchor_titles = 0
        title_matches_text_count = 0

        for a in soup.find_all("a", href=True):
            href = a["href"].strip()
            anchor_title = a.get("title", "").strip()
            anchor_text = a.get_text(strip=True)

            is_title_missing = not bool(anchor_title)
            is_title_matches = (bool(anchor_title) and anchor_title.lower() == anchor_text.lower())

            if is_title_missing: missing_anchor_titles += 1
            if is_title_matches: title_matches_text_count += 1

            status = "✅ OK"
            issue_note = "Valid Title"
            if is_title_missing:
                status = "⚠️ Missing Title"
                issue_note = "Missing anchor title tag"
            elif is_title_matches:
                status = "⚠️ Duplicate"
                issue_note = "Title tag identical to anchor text (bad SEO)"

            links_data.append({
                "href": urljoin(url, href),
                "text": anchor_text[:60] or "[No Text / Icon]",
                "title": anchor_title or "MISSING",
                "status": status,
                "issue_note": issue_note
            })

        # Calculate Overall Health Score
        score = 100
        if not title: score -= 15
        elif len(title) < 30 or len(title) > 65: score -= 5

        if not desc: score -= 15
        elif len(desc) < 70 or len(desc) > 165: score -= 5

        if len(h1_tags) == 0: score -= 15
        elif len(h1_tags) > 1: score -= 5

        if not has_viewport: score -= 15

        total_imgs = len(all_imgs)
        if total_imgs > 0:
            alt_ratio = (total_imgs - missing_alt_count) / total_imgs
            dim_ratio = (total_imgs - missing_dimensions_count) / total_imgs
            score -= int((1 - alt_ratio) * 20)
            score -= int((1 - dim_ratio) * 10)

        score = max(5, min(100, score))

        # IF ACTION == EXPORT EXCEL (The requested feature from images checker)
        if action == "export_excel":
            wb = openpyxl.Workbook()
            header_fill = PatternFill(start_color="1F4788", end_color="1F4788", fill_type="solid")
            header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
            ok_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            issue_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            border = Border(left=Side(style='thin', color="CCCCCC"),
                            right=Side(style='thin', color="CCCCCC"),
                            top=Side(style='thin', color="CCCCCC"),
                            bottom=Side(style='thin', color="CCCCCC"))
            center_align = Alignment(horizontal='center', vertical='center')

            # --- Sheet 1: Summary Report ---
            ws_sum = wb.active
            ws_sum.title = "Summary Report"
            sum_headers = ['Audited URL', 'Total Images', 'Compliant Images', 'Issues Found', 'Compliance %', 'Total Links', 'Links Missing Titles', 'Timestamp']
            for col, text in enumerate(sum_headers, 1):
                c = ws_sum.cell(row=1, column=col, value=text)
                c.fill = header_fill
                c.font = header_font
                c.alignment = center_align
                c.border = border

            comp_imgs = total_imgs - missing_alt_count - missing_dimensions_count
            comp_pct = f"{(max(0, comp_imgs) / total_imgs * 100):.1f}%" if total_imgs > 0 else "100%"
            row_vals = [url, total_imgs, max(0, comp_imgs), missing_alt_count + missing_dimensions_count, comp_pct, len(links_data), missing_anchor_titles, datetime.now().strftime("%Y-%m-%d %H:%M:%S")]
            for col, val in enumerate(row_vals, 1):
                c = ws_sum.cell(row=2, column=col, value=val)
                c.border = border
                c.alignment = center_align

            # --- Sheet 2: Detailed Image Audit ---
            ws_img = wb.create_sheet("Image Audit")
            img_headers = ['Page URL', 'Image URL', 'Alt Text', 'Title Tag', 'Loading Attribute', 'Dimensions', 'Format', 'Status']
            for col, text in enumerate(img_headers, 1):
                c = ws_img.cell(row=1, column=col, value=text)
                c.fill = header_fill
                c.font = header_font
                c.alignment = center_align
                c.border = border

            for r_idx, im in enumerate(images_data, 2):
                r_data = [url, im['src'], im['alt'], im['title'], im['loading'], im['dimensions'], im['format'], im['status']]
                for c_idx, v in enumerate(r_data, 1):
                    cell = ws_img.cell(row=r_idx, column=c_idx, value=v)
                    cell.border = border
                    if v == "MISSING":
                        cell.fill = issue_fill
                    elif c_idx == 8:
                        cell.fill = ok_fill if "OK" in v else issue_fill

            # --- Sheet 3: Anchor Link Audit (from SEO folder) ---
            ws_links = wb.create_sheet("Anchor Links Audit")
            link_headers = ['Page URL', 'Destination URL', 'Anchor Text', 'Title Attribute', 'Status', 'SEO Issue Details']
            for col, text in enumerate(link_headers, 1):
                c = ws_links.cell(row=1, column=col, value=text)
                c.fill = header_fill
                c.font = header_font
                c.alignment = center_align
                c.border = border

            for r_idx, lnk in enumerate(links_data, 2):
                r_data = [url, lnk['href'], lnk['text'], lnk['title'], lnk['status'], lnk['issue_note']]
                for c_idx, v in enumerate(r_data, 1):
                    cell = ws_links.cell(row=r_idx, column=c_idx, value=v)
                    cell.border = border
                    if "Missing" in str(v) or "Duplicate" in str(v):
                        cell.fill = issue_fill
                    elif c_idx == 5 and "OK" in str(v):
                        cell.fill = ok_fill

            # Auto width
            for ws in [ws_sum, ws_img, ws_links]:
                for col in ws.columns:
                    max_len = max(len(str(cell.value or '')) for cell in col)
                    col_letter = get_column_letter(col[0].column)
                    ws.column_dimensions[col_letter].width = min(max_len + 3, 50)

            buf = io.BytesIO()
            wb.save(buf)
            buf.seek(0)
            return send_file(
                buf,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                as_attachment=True,
                download_name="detailed_seo_audit_report.xlsx"
            )

        # Standard JSON audit response
        return jsonify({
            "url": url,
            "score": score,
            "title": title,
            "title_length": len(title),
            "description": desc,
            "description_length": len(desc),
            "h1_tags": h1_tags,
            "h2_tags": h2_tags[:5],
            "canonical": canonical,
            "has_viewport": has_viewport,
            "image_stats": {
                "total": total_imgs,
                "missing_alt": missing_alt_count,
                "missing_title": missing_title_count,
                "missing_dimensions": missing_dimensions_count,
                "improper_format": improper_format_count,
                "lazy_loaded": lazy_loaded_count
            },
            "link_stats": {
                "total": len(links_data),
                "missing_title": missing_anchor_titles,
                "duplicate_title": title_matches_text_count
            },
            "images": images_data[:150],
            "links": links_data[:100]
        })

    except Exception as e:
        return jsonify({"error": f"Failed to audit: {str(e)}"}), 500


# -------------------------------------------------------------
# 4. TOOL: BACKLINK OPPORTUNITY FINDER
# -------------------------------------------------------------
CATEGORIES = {
    "guest_blogs": [
        '"{kw}" "write for us"',
        '"{kw}" "guest post by"',
        '"{kw}" "submit a guest post"',
        '"{kw}" inurl:write-for-us',
        '"{kw}" "contribute to our blog"'
    ],
    "business_listings": [
        '"{kw}" "add your business"',
        '"{kw}" "submit listing"',
        '"{kw}" "add url" directory',
        '"{kw}" "business directory"'
    ],
    "classifieds": [
        '"{kw}" "post free ad"',
        '"{kw}" classifieds',
        '"{kw}" "submit classified ad"'
    ],
    "pdf_sharing": [
        '"{kw}" "upload presentation"',
        '"{kw}" "share pdf"',
        '"{kw}" filetype:pdf'
    ],
    "communities": [
        '"{kw}" forum',
        '"{kw}" "powered by vbulletin"',
        '"{kw}" "community discussion"'
    ]
}

@app.route("/api/backlink-finder", methods=["POST"])
def api_backlink_finder():
    data = request.get_json(silent=True) or {}
    keyword = data.get("keyword", "").strip()
    category = data.get("category", "guest_blogs")
    country = data.get("country", "")

    if not keyword:
        return jsonify({"error": "Keyword is required"}), 400

    templates = CATEGORIES.get(category, CATEGORIES["guest_blogs"])
    queries = [tpl.replace("{kw}", keyword) for tpl in templates]

    country_suffix = f" {country}" if country else ""
    generated_search_urls = []

    for q in queries:
        full_query = q + country_suffix
        google_url = f"https://www.google.com/search?q={urllib.parse.quote(full_query)}"
        bing_url = f"https://www.bing.com/search?q={urllib.parse.quote(full_query)}"
        duck_url = f"https://duckduckgo.com/html/?q={urllib.parse.quote(full_query)}"
        generated_search_urls.append({
            "footprint": full_query,
            "google_url": google_url,
            "bing_url": bing_url,
            "duck_url": duck_url
        })

    live_opportunities = []
    try:
        sample_q = queries[0] + country_suffix
        resp = requests.post(
            "https://html.duckduckgo.com/html/",
            data={"q": sample_q},
            headers=HEADERS,
            timeout=8
        )
        if resp.status_code == 200:
            soup = BeautifulSoup(resp.text, "html.parser")
            for result in soup.find_all("div", class_="result__body")[:15]:
                url_elem = result.find("a", class_="result__url")
                raw_href = url_elem.get("href", "") if url_elem else ""

                actual_url = raw_href
                if "uddg=" in raw_href:
                    match = re.search(r"uddg=([^&]+)", raw_href)
                    if match:
                        actual_url = urllib.parse.unquote(match.group(1))

                snippet_elem = result.find("a", class_="result__snippet")
                snippet = snippet_elem.get_text(strip=True) if snippet_elem else ""

                if actual_url.startswith("http"):
                    live_opportunities.append({
                        "url": actual_url,
                        "title": snippet[:80] or actual_url,
                        "snippet": snippet,
                        "category": category.replace("_", " ").title()
                    })
    except Exception:
        pass

    return jsonify({
        "keyword": keyword,
        "category": category,
        "country": country,
        "footprints": generated_search_urls,
        "live_opportunities": live_opportunities
    })


# -------------------------------------------------------------
# 5. TOOL: SCHEMA.ORG & JSON-LD GENERATOR
# -------------------------------------------------------------
@app.route("/api/schema-gen", methods=["POST"])
def api_schema_gen():
    data = request.get_json(silent=True) or {}
    schema_type = (data.get("schema_type") or "Article").strip()
    headline = (data.get("headline") or "").strip()
    description = (data.get("description") or "").strip()
    author = (data.get("author") or "").strip()
    page_url = (data.get("url") or "").strip()
    image_url = (data.get("image") or "").strip()
    publisher = (data.get("publisher") or author or "").strip()
    date_published = (data.get("date_published") or "").strip() or datetime.utcnow().strftime("%Y-%m-%d")
    date_modified = (data.get("date_modified") or "").strip() or date_published
    entity_id = (data.get("entity_id") or "").strip()

    def _clean(obj):
        if isinstance(obj, dict):
            return {k: v for k, v in ((k, _clean(v)) for k, v in obj.items()) if v not in (None, "", [], {})}
        if isinstance(obj, list):
            return [x for x in (_clean(i) for i in obj) if x not in (None, "", [], {})]
        return obj

    def _build_address():
        return _clean({
            "@type": "PostalAddress",
            "streetAddress": (data.get("street") or "").strip(),
            "addressLocality": (data.get("city") or "").strip(),
            "addressRegion": (data.get("region") or "").strip(),
            "postalCode": (data.get("postal_code") or "").strip(),
            "addressCountry": (data.get("country") or "").strip(),
        })

    addr_obj = _build_address()
    has_addr = len(addr_obj) > 1  # more than just @type

    same_as_raw = data.get("same_as") or ""
    if isinstance(same_as_raw, str):
        same_as_list = [s.strip() for s in re.split(r"[\n,]+", same_as_raw) if s.strip()]
    elif isinstance(same_as_raw, list):
        same_as_list = [str(s).strip() for s in same_as_raw if str(s).strip()]
    else:
        same_as_list = []

    if schema_type in ("Article", "TechArticle", "CreativeWork", "DigitalDocument"):
        base = {
            "@context": "https://schema.org",
            "@type": schema_type,
            "@id": entity_id or (f"{page_url}#{schema_type.lower()}" if page_url else ""),
            "mainEntityOfPage": {"@type": "WebPage", "@id": page_url} if page_url else None,
            "headline": headline or "Untitled Document",
            "name": headline or "Untitled Document",
            "description": description,
            "url": page_url,
            "image": image_url,
            "author": {"@type": "Person", "name": author} if author else None,
            "publisher": _clean({
                "@type": "Organization",
                "name": publisher,
                "logo": {"@type": "ImageObject", "url": image_url} if image_url else None,
            }) if publisher else None,
            "datePublished": date_published,
            "dateModified": date_modified,
        }
        extra_meta = (data.get("extra_meta") or "").strip()
        if schema_type == "TechArticle" and extra_meta:
            base["proficiencyLevel"] = extra_meta
        if schema_type == "DigitalDocument":
            base["encodingFormat"] = extra_meta or "application/pdf"
        schema_obj = _clean(base)

    elif schema_type == "Blog":
        schema_obj = _clean({
            "@context": "https://schema.org",
            "@type": "Blog",
            "@id": entity_id or (f"{page_url}#blog" if page_url else ""),
            "name": headline or "Company Blog",
            "description": description,
            "url": page_url,
            "inLanguage": (data.get("in_language") or "en-US").strip(),
            "publisher": _clean({
                "@type": "Organization",
                "name": publisher or author,
                "logo": {"@type": "ImageObject", "url": image_url} if image_url else None,
            }) if (publisher or author) else None,
        })

    elif schema_type == "Service":
        areas = [a.strip() for a in str(data.get("area_served") or "").split(",") if a.strip()]
        outputs = [o.strip() for o in str(data.get("service_outputs") or "").split(",") if o.strip()]
        prov_name = (data.get("provider_name") or author or "").strip()
        prov_url = (data.get("provider_url") or "").strip()
        schema_obj = _clean({
            "@context": "https://schema.org",
            "@type": "Service",
            "@id": entity_id or (f"{page_url}#service" if page_url else ""),
            "name": headline or "Professional Service",
            "serviceType": (data.get("service_type") or headline or "").strip(),
            "description": description,
            "url": page_url,
            "image": image_url,
            "mainEntityOfPage": page_url,
            "provider": _clean({"@type": "Organization", "name": prov_name, "url": prov_url}) if prov_name else None,
            "serviceOutput": [{"@type": "Thing", "name": o} for o in outputs],
            "areaServed": [{"@type": "Country", "name": a} for a in areas],
        })

    elif schema_type in ("Corporation", "LocalBusiness"):
        org_obj = {
            "@context": "https://schema.org",
            "@type": schema_type,
            "@id": entity_id or (f"{page_url}#{schema_type.lower()}" if page_url else ""),
            "name": headline or "Organization Name",
            "legalName": (data.get("legal_name") or "").strip(),
            "description": description,
            "url": page_url,
            "logo": image_url,
            "image": image_url if schema_type == "LocalBusiness" else "",
            "telephone": (data.get("phone") or "").strip(),
            "email": (data.get("email") or "").strip(),
            "address": addr_obj if has_addr else None,
            "sameAs": same_as_list,
        }
        if schema_type == "LocalBusiness":
            org_obj["priceRange"] = (data.get("price_range") or "").strip()
            org_obj["openingHours"] = (data.get("opening_hours") or "").strip()
        schema_obj = _clean(org_obj)

    elif schema_type == "PostalAddress":
        schema_obj = {
            "@context": "https://schema.org",
            **(addr_obj if has_addr else {"@type": "PostalAddress", "streetAddress": "Street Address", "addressLocality": "City", "addressCountry": "Country"}),
        }
        if entity_id:
            schema_obj["@id"] = entity_id

    elif schema_type == "WebSite":
        search_target = (data.get("search_url") or "").strip()
        potential_action = None
        if search_target:
            potential_action = {
                "@type": "SearchAction",
                "target": {"@type": "EntryPoint", "urlTemplate": search_target},
                "query-input": "required name=search_term_string",
            }
        schema_obj = _clean({
            "@context": "https://schema.org",
            "@type": "WebSite",
            "@id": entity_id or (f"{page_url}#website" if page_url else ""),
            "name": headline or "Website Name",
            "description": description,
            "url": page_url,
            "inLanguage": (data.get("in_language") or "en-US").strip(),
            "publisher": {"@type": "Organization", "name": publisher or author} if (publisher or author) else None,
            "potentialAction": potential_action,
        })

    elif schema_type in ("WebPage", "CollectionPage"):
        is_part_of = (data.get("is_part_of") or "").strip()
        schema_obj = _clean({
            "@context": "https://schema.org",
            "@type": schema_type,
            "@id": entity_id or (f"{page_url}#{schema_type.lower()}" if page_url else ""),
            "name": headline or schema_type,
            "description": description,
            "url": page_url,
            "inLanguage": (data.get("in_language") or "en-US").strip(),
            "primaryImageOfPage": {"@type": "ImageObject", "url": image_url} if image_url else None,
            "isPartOf": {"@type": "WebSite", "@id": is_part_of} if is_part_of else None,
        })

    elif schema_type == "BreadcrumbList":
        raw_crumbs = str(data.get("breadcrumbs") or "").strip()
        crumb_items = []
        for pos, line in enumerate([l.strip() for l in raw_crumbs.splitlines() if l.strip()], 1):
            parts = [p.strip() for p in line.split("|", 1)]
            c_name = parts[0] if parts else f"Step {pos}"
            c_url = parts[1] if len(parts) > 1 else ""
            crumb_items.append(_clean({
                "@type": "ListItem",
                "position": pos,
                "name": c_name,
                "item": c_url,
            }))
        if not crumb_items:
            crumb_items = [{"@type": "ListItem", "position": 1, "name": headline or "Home", "item": page_url or "https://www.example.com/"}]
        schema_obj = _clean({
            "@context": "https://schema.org",
            "@type": "BreadcrumbList",
            "@id": entity_id or (f"{page_url}#breadcrumb" if page_url else ""),
            "itemListElement": crumb_items,
        })

    elif schema_type == "FAQPage":
        raw_faqs = data.get("faqs") or []
        faq_entities = []
        for q_item in raw_faqs:
            if isinstance(q_item, dict):
                q_txt = str(q_item.get("question") or "").strip()
                a_txt = str(q_item.get("answer") or "").strip()
                if q_txt and a_txt:
                    faq_entities.append({
                        "@type": "Question",
                        "name": q_txt,
                        "acceptedAnswer": {"@type": "Answer", "text": a_txt},
                    })
        schema_obj = _clean({
            "@context": "https://schema.org",
            "@type": "FAQPage",
            "@id": entity_id or (f"{page_url}#faq" if page_url else ""),
            "url": page_url,
            "mainEntity": faq_entities,
        })

    elif schema_type == "VideoObject":
        schema_obj = _clean({
            "@context": "https://schema.org",
            "@type": "VideoObject",
            "@id": entity_id or (f"{page_url}#video" if page_url else ""),
            "name": headline or "Video Title",
            "description": description or headline,
            "thumbnailUrl": image_url,
            "uploadDate": (data.get("upload_date") or date_published).strip(),
            "duration": (data.get("duration") or "").strip(),
            "contentUrl": (data.get("content_url") or "").strip(),
            "embedUrl": (data.get("embed_url") or "").strip(),
            "url": page_url,
        })

    elif schema_type == "JobPosting":
        job_org = (data.get("job_org") or publisher or author or "Company Name").strip()
        job_city = (data.get("job_city") or "").strip()
        job_country = (data.get("job_country") or "").strip()
        is_remote = bool(data.get("job_remote"))
        job_loc = None
        if job_city or job_country:
            job_loc = {
                "@type": "Place",
                "address": _clean({
                    "@type": "PostalAddress",
                    "addressLocality": job_city,
                    "addressCountry": job_country,
                }),
            }
        job_obj = {
            "@context": "https://schema.org",
            "@type": "JobPosting",
            "@id": entity_id or (f"{page_url}#job" if page_url else ""),
            "title": headline or "Job Opening",
            "description": description or headline,
            "datePosted": (data.get("date_posted") or date_published).strip(),
            "validThrough": (data.get("valid_through") or "").strip(),
            "employmentType": (data.get("employment_type") or "FULL_TIME").strip(),
            "hiringOrganization": _clean({"@type": "Organization", "name": job_org, "sameAs": page_url}),
            "jobLocation": job_loc,
            "url": page_url,
        }
        if is_remote:
            job_obj["jobLocationType"] = "TELECOMMUTE"
        schema_obj = _clean(job_obj)

    elif schema_type == "Thing":
        schema_obj = _clean({
            "@context": "https://schema.org",
            "@type": "Thing",
            "@id": entity_id,
            "name": headline or "Subject / Concept",
            "description": description,
            "url": page_url,
            "sameAs": same_as_list[0] if len(same_as_list) == 1 else (same_as_list or None),
        })

    else:
        schema_obj = _clean({
            "@context": "https://schema.org",
            "@type": schema_type,
            "@id": entity_id,
            "name": headline or schema_type,
            "description": description,
            "url": page_url,
            "image": image_url,
        })

    json_ld_string = json.dumps(schema_obj, indent=2)
    html_snippet = f'<script type="application/ld+json">\n{json_ld_string}\n</script>'

    return jsonify({
        "schema_json": schema_obj,
        "json_ld_code": html_snippet
    })


@app.route("/api/pdf-extract-schema", methods=["POST"])
def api_pdf_extract_schema():
    if pypdf is None:
        return jsonify({"error": "pypdf library is not installed on the server"}), 500
    if "file" not in request.files:
        return jsonify({"error": "No PDF file uploaded"}), 400

    pdf_file = request.files["file"]
    if not pdf_file.filename.lower().endswith(".pdf"):
        return jsonify({"error": "Please upload a valid .pdf file"}), 400

    try:
        reader = pypdf.PdfReader(pdf_file.stream)
        info = reader.metadata or {}

        stem = pdf_file.filename.rsplit(".", 1)[0]
        headline = str(info.get("/Title") or "").strip() or stem
        author = str(info.get("/Author") or "").strip() or "Unknown Author"

        raw_date = str(info.get("/CreationDate") or "")
        date_published = datetime.utcnow().strftime("%Y-%m-%d")
        if raw_date:
            try:
                clean_d = raw_date.replace("D:", "").split("+")[0].replace("'", "")
                dt = datetime.strptime(clean_d[:8], "%Y%m%d")
                date_published = dt.strftime("%Y-%m-%d")
            except Exception:
                pass

        description = ""
        if len(reader.pages) > 0:
            first_text = reader.pages[0].extract_text() or ""
            clean_text = " ".join(first_text.split())
            if clean_text:
                description = clean_text[:300] + ("..." if len(clean_text) > 300 else "")

        return jsonify({
            "headline": headline,
            "author": author,
            "date_published": date_published,
            "description": description or "No text description extracted from PDF.",
            "filename": pdf_file.filename
        })
    except Exception as e:
        return jsonify({"error": f"Failed to parse PDF: {str(e)}"}), 500


# -------------------------------------------------------------
# 6. TOOL: YOUTUBE SHORTS TREND HUNTER (ENHANCED YT-DLP)
# -------------------------------------------------------------
@app.route("/api/shorts-hunter", methods=["POST"])
def api_shorts_hunter():
    data = request.get_json(silent=True) or {}
    query = data.get("query", "").strip()
    max_results = min(int(data.get("max_results", 10)), 20)

    if not query:
        return jsonify({"error": "Search query is required"}), 400

    results = []

    # 1. Try yt-dlp first (matching youtube-shorts-hunter/main.py)
    if yt_dlp is not None:
        try:
            ydl_opts = {
                'quiet': True,
                'no_warnings': True,
                'extract_flat': 'in_playlist',
                'default_search': 'ytsearch',
            }
            with yt_dlp.YoutubeDL(ydl_opts) as ydl:
                search_query = f"ytsearch{max_results}:{query} shorts"
                search_results = ydl.extract_info(search_query, download=False)
                if search_results and 'entries' in search_results:
                    for entry in search_results['entries']:
                        if not entry: continue
                        vid_id = entry.get('id', '')
                        title = entry.get('title', 'N/A')
                        channel = entry.get('channel') or entry.get('uploader') or 'N/A'
                        views_raw = entry.get('view_count')
                        views = f"{views_raw:,}" if isinstance(views_raw, int) else (views_raw or "N/A")
                        duration_raw = entry.get('duration')
                        duration = f"{duration_raw}s" if duration_raw else "Short"

                        if vid_id:
                            results.append({
                                "video_id": vid_id,
                                "title": title,
                                "channel": channel,
                                "views": views,
                                "duration": duration,
                                "url": f"https://www.youtube.com/shorts/{vid_id}"
                            })
                            if len(results) >= max_results:
                                break
        except Exception:
            pass

    # 2. Resilient fallback scraper if yt-dlp was throttled
    if not results:
        try:
            search_url = f"https://www.youtube.com/results?search_query={urllib.parse.quote(query + ' shorts')}"
            resp = requests.get(search_url, headers=HEADERS, timeout=8)
            match = re.search(r"var ytInitialData = ({.*?});</script>", resp.text)
            if match:
                raw_data = json.loads(match.group(1))
                sections = (
                    raw_data.get("contents", {})
                    .get("twoColumnSearchResultsRenderer", {})
                    .get("primaryContents", {})
                    .get("sectionListRenderer", {})
                    .get("contents", [])
                )
                for section in sections:
                    item_section = section.get("itemSectionRenderer", {}).get("contents", [])
                    for item in item_section:
                        vr = item.get("videoRenderer")
                        if vr:
                            vid_id = vr.get("videoId")
                            title = vr.get("title", {}).get("runs", [{}])[0].get("text", "N/A")
                            channel = vr.get("ownerText", {}).get("runs", [{}])[0].get("text", "N/A")
                            views = vr.get("viewCountText", {}).get("simpleText", "N/A")
                            duration = vr.get("lengthText", {}).get("simpleText", "N/A")

                            if vid_id:
                                results.append({
                                    "video_id": vid_id,
                                    "title": title,
                                    "channel": channel,
                                    "views": views,
                                    "duration": duration,
                                    "url": f"https://www.youtube.com/shorts/{vid_id}"
                                })
                                if len(results) >= max_results:
                                    break
                    if len(results) >= max_results:
                        break
        except Exception as e:
            return jsonify({"error": f"Failed to search: {str(e)}"}), 500

    return jsonify({
        "query": query,
        "count": len(results),
        "results": results
    })


# -------------------------------------------------------------
# 7. TOOL: UNIVERSAL VIDEO DOWNLOADER (FROM UNIVERSAL_DOWNLOADER.PY)
# -------------------------------------------------------------
def _is_safe_public_url(target_url):
    try:
        p = urlparse(target_url)
        if p.scheme not in ("http", "https") or not p.hostname:
            return False
        infos = socket.getaddrinfo(p.hostname, p.port or (443 if p.scheme == "https" else 80), type=socket.SOCK_STREAM)
        for _, _, _, _, sockaddr in infos:
            ip_obj = ipaddress.ip_address(sockaddr[0])
            if not ip_obj.is_global:
                return False
        return True
    except Exception:
        return False


@app.route("/api/video-proxy-download", methods=["GET"])
def api_video_proxy_download():
    target_url = (request.args.get("url") or "").strip()
    filename = re.sub(r"[^A-Za-z0-9._-]+", "_", (request.args.get("filename") or "video.mp4").strip())[:80] or "video.mp4"
    if not _is_safe_public_url(target_url):
        return jsonify({"error": "Invalid or disallowed stream URL"}), 400
    try:
        upstream = requests.get(target_url, headers={"User-Agent": HEADERS["User-Agent"]}, stream=True, timeout=20, allow_redirects=True)
        if not _is_safe_public_url(upstream.url):
            upstream.close()
            return jsonify({"error": "Disallowed redirect target"}), 400
        ctype = (upstream.headers.get("Content-Type") or "video/mp4").split(";")[0].strip().lower()
        if ctype.startswith("text/") or "html" in ctype:
            upstream.close()
            return redirect(target_url, code=302)
        clen = int(upstream.headers.get("Content-Length") or 0)
        if os.environ.get("VERCEL") and clen > 4_000_000:
            upstream.close()
            return redirect(target_url, code=302)

        def _gen():
            try:
                for chunk in upstream.iter_content(chunk_size=65536):
                    if chunk:
                        yield chunk
            finally:
                upstream.close()

        resp_headers = {
            "Content-Disposition": f'attachment; filename="{filename}"',
            "Content-Type": ctype if (ctype.startswith("video/") or ctype.startswith("audio/") or "octet-stream" in ctype) else "video/mp4",
        }
        if clen:
            resp_headers["Content-Length"] = str(clen)
        return Response(_gen(), headers=resp_headers, direct_passthrough=True)
    except Exception as e:
        return jsonify({"error": f"Stream proxy failed: {str(e)}"}), 502


@app.route("/api/video-downloader", methods=["POST"])
def api_video_downloader():
    data = request.get_json(silent=True) or {}
    url = data.get("url", "").strip()
    if not url:
        return jsonify({"error": "Video URL is required"}), 400

    if yt_dlp is None:
        return jsonify({"error": "yt-dlp engine is not available"}), 500

    try:
        ydl_opts = {
            "quiet": True,
            "no_warnings": True,
            "skip_download": True,
            "noplaylist": True,
        }
        with yt_dlp.YoutubeDL(ydl_opts) as ydl:
            info = ydl.extract_info(url, download=False)
            title = info.get("title") or "Untitled Video"
            thumbnail = info.get("thumbnail") or ""
            duration = info.get("duration") or 0
            uploader = info.get("uploader") or info.get("channel") or "Unknown Channel"

            mins = int(duration // 60) if duration else 0
            secs = int(duration % 60) if duration else 0
            duration_str = f"{mins}:{secs:02d}" if duration else "N/A"
            safe_stem = re.sub(r"[^A-Za-z0-9._-]+", "_", title).strip("_")[:55] or "video"

            combined = []
            video_only = []
            audio_only = []
            seen_keys = set()

            raw_formats = list(info.get("formats") or [])
            if not raw_formats and info.get("url"):
                raw_formats = [{"url": info["url"], "ext": info.get("ext", "mp4"), "height": info.get("height"), "vcodec": "unknown", "acodec": "unknown", "protocol": "https"}]

            for f in raw_formats:
                f_url = f.get("url")
                if not f_url:
                    continue
                proto = (f.get("protocol") or "").lower()
                if "m3u8" in proto or "dash" in proto or f_url.lower().endswith(".m3u8"):
                    continue
                ext = (f.get("ext") or "mp4").lower()
                vcodec = (f.get("vcodec") or "").lower()
                acodec = (f.get("acodec") or "").lower()
                height = f.get("height") or 0
                fsize = int(f.get("filesize") or f.get("filesize_approx") or 0)
                has_v = vcodec != "none"
                has_a = acodec != "none"
                res_label = f"{height}p" if height else (f.get("format_note") or "Original")
                fname = f"{safe_stem}_{res_label}.{ext}"
                proxy_url = (
                    f"/api/video-proxy-download?url={urllib.parse.quote(f_url, safe='')}&filename={urllib.parse.quote(fname, safe='')}"
                    if (not os.environ.get("VERCEL") or (0 < fsize <= 4_000_000))
                    else ""
                )
                entry = {
                    "resolution": res_label,
                    "height": height,
                    "ext": ext,
                    "url": f_url,
                    "proxy_url": proxy_url,
                    "filename": fname,
                    "filesize_mb": round(fsize / (1024 * 1024), 1) if fsize else None,
                    "has_audio": has_a,
                    "has_video": has_v,
                }
                if has_v and has_a and ext in ("mp4", "webm", "mov", "mkv"):
                    key = ("comb", height, ext)
                    if key not in seen_keys:
                        seen_keys.add(key)
                        combined.append(entry)
                elif has_v and not has_a and ext in ("mp4", "webm"):
                    key = ("vonly", height, ext)
                    if key not in seen_keys:
                        seen_keys.add(key)
                        video_only.append(entry)
                elif has_a and not has_v and ext in ("m4a", "mp3", "webm", "opus"):
                    key = ("aonly", ext)
                    if key not in seen_keys:
                        seen_keys.add(key)
                        audio_only.append(entry)

            combined.sort(key=lambda x: (x["height"], 1 if x["ext"] == "mp4" else 0), reverse=True)
            video_only.sort(key=lambda x: (x["height"], 1 if x["ext"] == "mp4" else 0), reverse=True)

            max_comb_h = combined[0]["height"] if combined else 0
            extra_hd = [v for v in video_only if v["height"] > max_comb_h][:3]
            final_formats = combined[:4] + extra_hd + audio_only[:1]

            # Fallback if only direct url or requested_formats available
            direct_video_url = (
                (combined[0]["url"] if combined else "")
                or (final_formats[0]["url"] if final_formats else "")
                or info.get("url")
                or ""
            )
            best_proxy_url = (
                (combined[0]["proxy_url"] if combined else "")
                or (final_formats[0]["proxy_url"] if final_formats else "")
            )
            if not final_formats and direct_video_url:
                fn = f"{safe_stem}.mp4"
                final_formats = [{
                    "resolution": "Best",
                    "height": info.get("height") or 0,
                    "ext": info.get("ext", "mp4"),
                    "url": direct_video_url,
                    "proxy_url": best_proxy_url,
                    "filename": fn,
                    "filesize_mb": None,
                    "has_audio": True,
                    "has_video": True,
                }]

            return jsonify({
                "title": title,
                "thumbnail": thumbnail,
                "duration": duration_str,
                "uploader": uploader,
                "source_url": url,
                "download_url": direct_video_url,
                "proxy_download_url": best_proxy_url,
                "filename": f"{safe_stem}.mp4",
                "formats": final_formats,
            })
    except Exception as e:
        err_msg = str(e)
        if "confirm you" in err_msg.lower() or "bot" in err_msg.lower():
            err_msg += " — Note: YouTube often blocks cloud server IPs. Use run_local.bat on your PC for direct downloads."
        return jsonify({"error": f"Failed to extract video: {err_msg}"}), 500


# -------------------------------------------------------------
# 8. TOOL: FULL ON-PAGE & TECHNICAL CHECKLIST AUDITOR
# -------------------------------------------------------------
@app.route("/api/full-checklist-audit", methods=["POST"])
def api_full_checklist_audit():
    data = request.get_json(silent=True) or {}
    action = data.get("action", "audit")

    if action == "discover_urls":
        raw_src = (data.get("source_url") or data.get("url") or "").strip()
        if not raw_src:
            return jsonify({"error": "Please enter a website URL, /robots.txt URL, or sitemap URL."}), 400
        if not raw_src.startswith("http://") and not raw_src.startswith("https://"):
            raw_src = "https://" + raw_src
        max_urls = min(max(int(data.get("max_urls", 30)), 1), 100)

        p_src = urlparse(raw_src)
        origin = f"{p_src.scheme}://{p_src.netloc}"
        path_lower = p_src.path.lower()

        media_exts = (".jpg", ".jpeg", ".png", ".webp", ".gif", ".svg", ".pdf", ".css", ".js", ".ico", ".mp4", ".zip")
        discovered = []
        seen_urls = set()
        total_found = 0
        sitemaps_checked = []
        visited_sitemaps = set()
        robots_checked = None
        blocked_err = None

        def _crawl_sitemap(sm_url, depth=0):
            nonlocal total_found, blocked_err
            if depth > 2 or sm_url in visited_sitemaps or len(visited_sitemaps) >= 12:
                return
            visited_sitemaps.add(sm_url)
            try:
                r_x = requests.get(sm_url, headers=HEADERS, timeout=7, allow_redirects=True)
                if r_x.status_code in (401, 403, 429):
                    blocked_err = f"HTTP {r_x.status_code} while fetching {sm_url}"
                    return
                if r_x.status_code != 200:
                    return
                sitemaps_checked.append(sm_url)
                txt = r_x.text
                is_idx = "<sitemapindex" in txt[:2000].lower()
                if is_idx:
                    locs = [l.strip() for l in re.findall(r"<loc>(.*?)</loc>", txt) if l.strip()]
                    for child_sm in locs[:8]:
                        if len(discovered) >= max_urls:
                            break
                        _crawl_sitemap(child_sm, depth + 1)
                else:
                    locs = [l.strip() for l in re.findall(r"<loc>(.*?)</loc>", txt) if l.strip()]
                    for page_u in locs:
                        clean_path = urlparse(page_u).path.lower()
                        if clean_path.endswith(media_exts):
                            continue
                        total_found += 1
                        if page_u not in seen_urls and len(discovered) < max_urls:
                            seen_urls.add(page_u)
                            discovered.append(page_u)
            except Exception:
                pass

        sitemap_candidates = []
        if path_lower.endswith(".xml") or ("sitemap" in path_lower and not path_lower.endswith("/robots.txt")):
            sitemap_candidates.append(raw_src)
        else:
            rob_url = raw_src if path_lower.endswith("/robots.txt") else f"{origin}/robots.txt"
            robots_checked = rob_url
            try:
                r_r = requests.get(rob_url, headers=HEADERS, timeout=6, allow_redirects=True)
                if r_r.status_code in (401, 403, 429):
                    blocked_err = f"HTTP {r_r.status_code} while fetching {rob_url}"
                elif r_r.status_code == 200:
                    for ln in r_r.text.splitlines():
                        s_ln = ln.strip()
                        if s_ln.lower().startswith("sitemap:"):
                            sm_link = s_ln.split(":", 1)[1].strip()
                            if sm_link and sm_link not in sitemap_candidates:
                                sitemap_candidates.append(sm_link)
            except Exception:
                pass
            if not sitemap_candidates:
                sitemap_candidates = [f"{origin}/sitemap.xml", f"{origin}/sitemap_index.xml"]

        for cand in sitemap_candidates[:6]:
            if len(discovered) >= max_urls:
                break
            _crawl_sitemap(cand, depth=0)

        if not discovered:
            err_msg = blocked_err or "No page URLs found in robots.txt or sitemap.xml for this URL. Try entering a direct sitemap.xml URL or paste URLs manually below."
            return jsonify({"error": err_msg}), 400

        return jsonify({
            "source_used": raw_src,
            "robots_url": robots_checked,
            "sitemaps_checked": sitemaps_checked,
            "total_found": total_found,
            "urls": discovered,
        })

    if action == "export_batch_excel":
        batch_results = data.get("results", [])
        if not batch_results:
            return jsonify({"error": "No results to export"}), 400

        wb = openpyxl.Workbook()
        header_fill = PatternFill(start_color="223043", end_color="223043", fill_type="solid")
        header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
        pass_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        warn_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        fail_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        border = Border(left=Side(style='thin', color="CCCCCC"),
                        right=Side(style='thin', color="CCCCCC"),
                        top=Side(style='thin', color="CCCCCC"),
                        bottom=Side(style='thin', color="CCCCCC"))
        wrap_align = Alignment(vertical="top", wrap_text=True)

        # Sheet 1: All Pages Summary
        ws_sum = wb.active
        ws_sum.title = "All Pages Summary"
        sum_cols = ["Sr. #", "URL", "Score %", "Passed", "Warnings", "Failed", "Word Count", "Internal Links (Body)", "Missing Alt", "Missing WxH", "Missing Anchor Titles"]
        for c_idx, text in enumerate(sum_cols, 1):
            c = ws_sum.cell(row=1, column=col if False else c_idx, value=text)
            c.fill = header_fill
            c.font = header_font
            c.border = border

        # Sheet 2: Collected Site Data (All Pages)
        ws_data = wb.create_sheet("Collected Site Data")
        data_cols = ["URL", "Meta Title", "Title Len", "Meta Description", "Desc Len", "Keywords", "Canonical", "Hreflang", "Robots", "Schemas", "GTM IDs", "Theme Color", "H1 Tags", "H2 Tags"]
        for c_idx, text in enumerate(data_cols, 1):
            c = ws_data.cell(row=1, column=c_idx, value=text)
            c.fill = header_fill
            c.font = header_font
            c.border = border

        existing_titles = {ws_sum.title, ws_data.title}

        def _make_safe_sheet_name(raw_url, page_idx):
            p = urlparse(raw_url).path.strip("/")
            slug = "Home" if not p else p.rsplit("/", 1)[-1]
            slug = re.sub(r"[\\/*?:\[\].]", "-", slug).strip("-") or f"Page{page_idx}"
            prefix = f"{page_idx}_"
            candidate = (prefix + slug)[:31]
            while candidate in existing_titles:
                candidate = (prefix + slug)[:28] + f"_{page_idx}"
            existing_titles.add(candidate)
            return candidate

        page_sheets = []
        for idx, res in enumerate(batch_results, 1):
            u = res.get("url", "")
            sm = res.get("summary", {})
            cd = res.get("collected_data", {})
            sum_vals = [
                idx, u, f"{res.get('score', 0)}%",
                sm.get("passed", 0), sm.get("warned", 0), sm.get("failed", 0),
                cd.get("word_count", 0), cd.get("internal_links_count", 0),
                cd.get("missing_alt", 0), cd.get("missing_dim", 0), cd.get("missing_anchor_titles", 0)
            ]
            for c_idx, v in enumerate(sum_vals, 1):
                c = ws_sum.cell(row=idx + 1, column=c_idx, value=v)
                c.border = border
                c.alignment = wrap_align

            data_vals = [
                u, cd.get("title", ""), cd.get("title_length", 0),
                cd.get("description", ""), cd.get("description_length", 0),
                cd.get("keywords", ""), cd.get("canonical", ""), cd.get("hreflang", ""),
                cd.get("robots", ""), cd.get("schemas", ""), cd.get("gtm_ids", ""),
                cd.get("theme_color", ""), cd.get("h1s", ""), cd.get("h2s", "")
            ]
            for c_idx, v in enumerate(data_vals, 1):
                c = ws_data.cell(row=idx + 1, column=c_idx, value=str(v))
                c.border = border
                c.alignment = wrap_align

            # Individual sheet tab for this URL
            sheet_name = _make_safe_sheet_name(u, idx)
            ws_page = wb.create_sheet(sheet_name)
            page_sheets.append(ws_page)

            ws_page.cell(row=1, column=1, value="Audited URL:").font = Font(name="Arial", bold=True, size=11)
            ws_page.cell(row=1, column=2, value=u).font = Font(name="Arial", bold=True, color="155FA6", size=11)

            page_cols = ["Sr. #", "Category", "Particular", "Status", "Detected Value", "Remark"]
            for c_idx, text in enumerate(page_cols, 1):
                c = ws_page.cell(row=2, column=c_idx, value=text)
                c.fill = header_fill
                c.font = header_font
                c.border = border

            for r_offset, chk in enumerate(res.get("checks", []), 1):
                row_num = r_offset + 2
                p_vals = [r_offset, chk.get("category", ""), chk.get("particular", ""), chk.get("status", ""), chk.get("value", ""), chk.get("remark", "")]
                for c_idx, v in enumerate(p_vals, 1):
                    c = ws_page.cell(row=row_num, column=c_idx, value=v)
                    c.border = border
                    c.alignment = wrap_align
                    if c_idx == 4:
                        c.fill = pass_fill if v == "PASS" else (warn_fill if v == "WARN" else fail_fill)

        for ws in [ws_sum, ws_data] + page_sheets:
            for col in ws.columns:
                max_len = max(len(str(cell.value or "")) for cell in col)
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 55)

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return send_file(
            buf,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name="full_seo_checklist_batch_report.xlsx"
        )

    url = data.get("url", "").strip()
    cached_site_checks = data.get("cached_site_checks")

    # Load editable rules from checklist_rules.json
    rules_path = os.path.join(os.path.dirname(__file__), "..", "checklist_rules.json")
    cfg = {}
    if os.path.exists(rules_path):
        try:
            with open(rules_path, "r", encoding="utf-8") as rf:
                cfg = json.load(rf)
        except Exception:
            cfg = {}

    title_min = int(cfg.get("title_min_length", 60))
    title_max = int(cfg.get("title_max_length", 75))
    desc_min = int(cfg.get("description_min_length", 140))
    desc_max = int(cfg.get("description_max_length", 160))
    valid_langs_canon = cfg.get("allowed_html_langs", ["en", "en-US", "en-AU", "en-IN", "en-CA", "en-GB"])
    valid_langs = {x.lower() for x in valid_langs_canon}
    allowed_img_exts = {f".{x.lower().lstrip('.')}" for x in cfg.get("allowed_image_formats", ["webp", "svg", "gif"])}
    max_eager = int(cfg.get("max_eager_images", 2))
    req_hreflangs_canon = cfg.get("required_hreflangs", ["en", "en-AU", "en-CA", "en-GB", "en-IN", "en-US"])
    req_hreflangs = [x.lower() for x in req_hreflangs_canon]
    og_required = cfg.get("required_og_tags", [
        "og:type", "og:site_name", "og:logo", "og:title", "og:description",
        "og:locale", "og:url", "og:image", "og:image:secure_url",
        "og:image:width", "og:image:height", "og:image:type"
    ])
    tw_required = cfg.get("required_twitter_tags", [
        "twitter:card", "twitter:site", "twitter:url",
        "twitter:title", "twitter:description", "twitter:image"
    ])
    req_sizes = set(cfg.get("required_apple_touch_icon_sizes", ["57x57", "72x72", "76x76", "114x114", "120x120", "144x144", "152x152", "180x180"]))
    schema_rules = cfg.get("schema_rules_by_page_type", {})

    if not url:
        return jsonify({"error": "URL is required"}), 400
    if not url.startswith("http://") and not url.startswith("https://"):
        url = "https://" + url

    parsed = urlparse(url)
    root_domain = parsed.netloc.replace("www.", "")
    base_origin = f"{parsed.scheme}://{parsed.netloc}"

    checks = []
    def add_check(cat, particular, status, value, remark, extra=None):
        entry = {
            "category": cat,
            "particular": particular,
            "status": status,  # PASS, WARN, FAIL
            "value": str(value)[:2000],
            "remark": remark
        }
        if isinstance(extra, dict):
            entry.update(extra)
        checks.append(entry)

    try:
        resp = requests.get(url, headers=HEADERS, timeout=10, allow_redirects=True)
        raw_html = resp.text
        if resp.status_code in (401, 403, 429) or (
            resp.status_code >= 400 and ("just a moment" in raw_html[:1500].lower() or "attention required" in raw_html[:1500].lower())
        ):
            return jsonify({"error": f"Target site blocked automated request (HTTP {resp.status_code} Bot/Firewall protection). Try auditing locally via run_local.bat."}), 400
        soup = BeautifulSoup(raw_html, "html.parser")
    except Exception as e:
        return jsonify({"error": f"Could not fetch URL: {str(e)}"}), 500

    # --- 1. SITE-LEVEL CHECKS (reusable across batch pages on same domain) ---
    site_checks_cache = []
    if isinstance(cached_site_checks, list) and len(cached_site_checks) > 0:
        for sc_item in cached_site_checks:
            checks.append(sc_item)
            site_checks_cache.append(sc_item)
    else:
        # Domain Redirect Check: http://www.domain.com, https://domain.com, http://domain.com, and domain.com
        variants = [
            (f"http://www.{root_domain}", f"http://www.{root_domain}"),
            (f"https://{root_domain}", f"https://{root_domain}"),
            (f"http://{root_domain}", f"http://{root_domain}"),
            (f"{root_domain}", f"http://{root_domain}"),
        ]
        redirect_ok = True
        redirect_notes = []
        redirect_chain_errs = []
        cached_http_root = None
        for label, req_url in variants:
            try:
                if req_url == f"http://{root_domain}" and cached_http_root is not None:
                    r_v = cached_http_root
                else:
                    r_v = requests.get(req_url, headers=HEADERS, timeout=4, allow_redirects=True)
                    if req_url == f"http://{root_domain}":
                        cached_http_root = r_v
                hops = [h.status_code for h in r_v.history]
                chain_str = "->".join([str(c) for c in hops] + [str(r_v.status_code)])
                final_u = r_v.url.rstrip("/")
                has_chain = len(hops) > 1
                is_single_301 = (len(hops) == 1 and hops[0] == 301)
                is_final_ok = (r_v.status_code == 200 and final_u.startswith("https://www."))
                if has_chain:
                    redirect_ok = False
                    redirect_chain_errs.append(f"{label} ({chain_str})")
                    redirect_notes.append(f"{label} ({chain_str}) -> {final_u} [FAIL: Redirect chain]")
                elif not (is_single_301 and is_final_ok):
                    redirect_ok = False
                    redirect_notes.append(f"{label} ({chain_str}) -> {final_u} [FAIL]")
                else:
                    redirect_notes.append(f"{label} ({chain_str}) -> {final_u}")
            except Exception:
                redirect_ok = False
                redirect_notes.append(f"{label} -> Error [FAIL]")
        if redirect_chain_errs:
            redir_remark = f"Redirect chain detected ({', '.join(redirect_chain_errs)})! Consolidate to a single 301 hop (301->200) to https://www."
        elif not redirect_ok:
            redir_remark = "All variants (http://www., https://, http://, domain.com) must resolve via a single 301 hop (301->200) to https://www."
        else:
            redir_remark = "All variants resolve cleanly in a single 301 hop (301->200) to https://www."
        add_check(
            "Site-Level", "Domain Redirect Check",
            "PASS" if redirect_ok else "FAIL",
            "\n".join(redirect_notes),
            redir_remark
        )

        # robots.txt + HTTP status check of every declared Sitemap
        try:
            r_rob = requests.get(f"{base_origin}/robots.txt", headers=HEADERS, timeout=5)
            if r_rob.status_code == 200:
                lines_rob = [ln.strip() for ln in r_rob.text.splitlines() if ln.strip() and not ln.strip().startswith("#")]
                allows = sum(1 for ln in lines_rob if ln.lower().startswith("allow:"))
                disallows = sum(1 for ln in lines_rob if ln.lower().startswith("disallow:"))
                sitemap_urls_rob = [ln.split(":", 1)[1].strip() for ln in lines_rob if ln.lower().startswith("sitemap:")]
                sm_statuses = []
                all_sm_ok = len(sitemap_urls_rob) > 0
                for sm_u in sitemap_urls_rob[:8]:
                    try:
                        r_s = requests.head(sm_u, headers=HEADERS, timeout=4, allow_redirects=True)
                        if r_s.status_code == 405:
                            r_s = requests.get(sm_u, headers=HEADERS, timeout=4)
                        if r_s.status_code != 200:
                            all_sm_ok = False
                        sm_statuses.append(f"{sm_u} [HTTP {r_s.status_code}]")
                    except Exception:
                        all_sm_ok = False
                        sm_statuses.append(f"{sm_u} [Error]")
                rob_status = "PASS" if (sitemap_urls_rob and all_sm_ok) else ("WARN" if sitemap_urls_rob else "WARN")
                if sitemap_urls_rob and not all_sm_ok:
                    rob_status = "FAIL"
                add_check("Site-Level", "robots.txt", rob_status,
                          f"HTTP 200 OK | Allow: {allows} | Disallow: {disallows} | Sitemaps: {' | '.join(sm_statuses) or 'Missing'}",
                          "All declared sitemaps returned 200 OK" if all_sm_ok else "Check missing or non-200 sitemaps in robots.txt")
            else:
                add_check("Site-Level", "robots.txt", "FAIL", f"HTTP {r_rob.status_code}", "robots.txt did not return 200 OK")
        except Exception:
            add_check("Site-Level", "robots.txt", "FAIL", "Error", "Could not fetch robots.txt")

        # sitemap.xml + HTTP status check of all sub-sitemaps + strict YYYY-MM-DDTHH:MM:SSZ validation
        try:
            r_sm = requests.get(f"{base_origin}/sitemap.xml", headers=HEADERS, timeout=5)
            if r_sm.status_code == 200 and ("<urlset" in r_sm.text or "<sitemapindex" in r_sm.text):
                is_index = "<sitemapindex" in r_sm.text
                sub_locs = re.findall(r"<loc>(.*?)</loc>", r_sm.text)[:10] if is_index else []
                sub_statuses = []
                sub_all_ok = True
                for sl in sub_locs:
                    try:
                        r_sub = requests.head(sl.strip(), headers=HEADERS, timeout=4, allow_redirects=True)
                        if r_sub.status_code == 405:
                            r_sub = requests.get(sl.strip(), headers=HEADERS, timeout=4)
                        if r_sub.status_code != 200:
                            sub_all_ok = False
                        sub_statuses.append(f"{sl.strip()} [HTTP {r_sub.status_code}]")
                    except Exception:
                        sub_all_ok = False
                        sub_statuses.append(f"{sl.strip()} [Error]")

                lastmods = [lm.strip() for lm in re.findall(r"<lastmod>(.*?)</lastmod>", r_sm.text) if lm.strip()]
                if is_index and not lastmods and sub_locs:
                    try:
                        r_first_sub = requests.get(sub_locs[0].strip(), headers=HEADERS, timeout=4)
                        if r_first_sub.status_code == 200:
                            lastmods = [lm.strip() for lm in re.findall(r"<lastmod>(.*?)</lastmod>", r_first_sub.text) if lm.strip()]
                    except Exception:
                        pass

                invalid_ts = []
                valid_dts = []
                now_utc = datetime.utcnow()
                for lm in lastmods:
                    if re.fullmatch(r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z", lm):
                        try:
                            dt_parsed = datetime.strptime(lm, "%Y-%m-%dT%H:%M:%SZ")
                            if (dt_parsed - now_utc).total_seconds() > 86400:
                                invalid_ts.append(f"{lm} (future date)")
                            else:
                                valid_dts.append((lm, dt_parsed))
                        except ValueError:
                            invalid_ts.append(lm)
                    else:
                        invalid_ts.append(lm)

                stale_note = ""
                is_stale = False
                age_days = 0
                if valid_dts:
                    latest, dt_mod = max(valid_dts, key=lambda x: x[1])
                    age_days = (now_utc - dt_mod).days
                    if age_days > 45:
                        is_stale = True
                        stale_note = f" ({age_days}d old > 45d limit!)"
                elif lastmods:
                    latest = lastmods[0]
                else:
                    latest = "No <lastmod> tag"

                sm_val_lines = [f"HTTP 200 OK ({'SitemapIndex' if is_index else 'UrlSet'}) | Latest: {latest}{stale_note}"]
                if invalid_ts:
                    sm_val_lines.append(
                        f"Invalid timestamps ({len(invalid_ts)}/{len(lastmods)}): {', '.join(invalid_ts[:5])}"
                        + (f" (+{len(invalid_ts) - 5} more)" if len(invalid_ts) > 5 else "")
                    )
                if sub_statuses:
                    sm_val_lines.append(f"Sub-sitemaps: {' | '.join(sub_statuses)}")

                if not sub_all_ok or invalid_ts:
                    sm_status = "FAIL"
                elif not lastmods or is_stale:
                    sm_status = "WARN"
                else:
                    sm_status = "PASS"

                if not sub_all_ok:
                    sm_remark = "One or more sub-sitemaps failed to return HTTP 200 OK"
                elif invalid_ts:
                    sm_remark = f"Wrong timestamp format ({len(invalid_ts)} invalid, e.g. '{invalid_ts[0]}')! Required format: YYYY-MM-DDTHH:MM:SSZ"
                elif not lastmods:
                    sm_remark = "Missing <lastmod> tags; include timestamps in YYYY-MM-DDTHH:MM:SSZ format and update every 45 days"
                elif is_stale:
                    sm_remark = f"Sitemap timestamp is {age_days}d old (> 45 days limit); Segregate Main, Blogs, Infographics, Projects, Misc"
                else:
                    sm_remark = "Segregate Main, Blogs, Infographics, Projects, Misc; valid YYYY-MM-DDTHH:MM:SSZ timestamps & updated within 45 days"

                add_check("Site-Level", "sitemap.xml", sm_status,
                          "\n".join(sm_val_lines), sm_remark)
            else:
                add_check("Site-Level", "sitemap.xml", "FAIL", f"HTTP {r_sm.status_code}", "sitemap.xml missing or invalid")
        except Exception:
            add_check("Site-Level", "sitemap.xml", "FAIL", "Error", "Could not fetch sitemap.xml")

        # 404 Implementation
        try:
            r_404 = requests.get(f"{base_origin}/nonexistent-404-check-xyz", headers=HEADERS, timeout=5)
            add_check("Site-Level", "404 Implementation",
                      "PASS" if r_404.status_code == 404 else "FAIL",
                      f"HTTP {r_404.status_code}",
                      "Proper 404 status code returned" if r_404.status_code == 404 else "Soft-404 detected! Invalid URLs must return HTTP 404")
        except Exception:
            add_check("Site-Level", "404 Implementation", "WARN", "Error", "Could not test 404 page")

        # llms.txt / llm.txt check
        llm_found = None
        for llm_path in ["/llms.txt", "/llm.txt"]:
            try:
                r_llm = requests.get(f"{base_origin}{llm_path}", headers=HEADERS, timeout=4)
                if r_llm.status_code == 200 and len(r_llm.text.strip()) > 10:
                    llm_found = f"{llm_path} (200 OK, {len(r_llm.text)} chars)"
                    break
            except Exception:
                pass
        add_check("Accessibility & AI", "llms.txt / llm.txt",
                  "PASS" if llm_found else "WARN",
                  llm_found or "Not found (404)",
                  "llms.txt helps AI crawlers (ChatGPT, Perplexity, Gemini) understand your site" if not llm_found else "llms.txt is properly configured")

        site_checks_cache = list(checks)

    # --- 2. CRITICAL HTML & <HEAD> TAGS ---
    # Doctype
    has_doctype = "<!doctype html" in raw_html[:500].lower()
    add_check("Critical <head>", "HTML Doctype", "PASS" if has_doctype else "FAIL",
              "<!DOCTYPE html>" if has_doctype else "Missing", "<!DOCTYPE html> / <!doctype html> must be defined")

    def _validate_locale_code(code, allow_x_default=False):
        c = code.strip()
        if not c:
            return None
        if allow_x_default and c.lower() == "x-default":
            return None if c == "x-default" else "x-default"
        parts = c.split("-")
        if len(parts) == 1 and re.fullmatch(r"[A-Za-z]{2,3}", parts[0]):
            canon = parts[0].lower()
            return None if c == canon else canon
        if len(parts) == 2 and re.fullmatch(r"[A-Za-z]{2,3}", parts[0]):
            if re.fullmatch(r"[A-Za-z]{2}", parts[1]):
                canon = f"{parts[0].lower()}-{parts[1].upper()}"
                return None if c == canon else canon
            if re.fullmatch(r"[A-Za-z]{4}", parts[1]):
                canon = f"{parts[0].lower()}-{parts[1].title()}"
                return None if c == canon else canon
        if len(parts) == 3 and re.fullmatch(r"[A-Za-z]{2,3}", parts[0]) and re.fullmatch(r"[A-Za-z]{4}", parts[1]) and re.fullmatch(r"[A-Za-z]{2}", parts[2]):
            canon = f"{parts[0].lower()}-{parts[1].title()}-{parts[2].upper()}"
            return None if c == canon else canon
        return ""

    # HTML Lang
    html_tag = soup.find("html")
    lang_val = html_tag.get("lang", "").strip() if html_tag else ""
    lang_suggest = _validate_locale_code(lang_val, allow_x_default=False) if lang_val else None
    lang_ok = bool(lang_val) and (lang_val.lower() in valid_langs) and (lang_suggest is None)
    lang_remark = f"Permissible: {', '.join(valid_langs_canon)}"
    if lang_val and lang_suggest is not None:
        lang_remark = (f"Invalid lang locale code format: {lang_val} (suggest: {lang_suggest})" if lang_suggest else f"Invalid lang locale code format: {lang_val}") + f" | {lang_remark}"
    add_check("Critical <head>", "HTML Lang Tag",
              "PASS" if lang_ok else ("WARN" if lang_val else "FAIL"),
              lang_val or "Missing", lang_remark)

    # Charset
    charset_tag = soup.find("meta", charset=True) or soup.find("meta", attrs={"http-equiv": re.compile("content-type", re.I)})
    charset_val = charset_tag.get("charset", "") if charset_tag and charset_tag.get("charset") else ("utf-8" if charset_tag and "utf-8" in str(charset_tag).lower() else "")
    add_check("Critical <head>", "Charset (UTF-8)", "PASS" if charset_val.lower() == "utf-8" else "FAIL",
              charset_val or "Missing", "Only UTF-8 is permissible")

    # Preconnect & DNS-Prefetch
    preconnects = soup.find_all("link", rel=lambda r: r and ("preconnect" in r or "dns-prefetch" in r))
    add_check("Critical <head>", "DNS-Prefetch & Preconnect", "PASS" if preconnects else "WARN",
              f"{len(preconnects)} found | {', '.join(p.get('href', '') for p in preconnects[:5]) or 'None'}",
              "Recommended for faster external font/CDN loading")

    # Preload
    preloads = soup.find_all("link", rel=lambda r: r and "preload" in r)
    preload_lines = "\n".join(p.get("href", "") for p in preloads[:8] if p.get("href"))
    add_check("Critical <head>", "Preload", "PASS" if preloads else "WARN",
              f"{len(preloads)} found" + (f"\n{preload_lines}" if preload_lines else ""),
              "Preload largest viewport image / fonts for better LCP")

    # Viewport
    vp = soup.find("meta", attrs={"name": re.compile("^viewport$", re.I)})
    vp_content = vp.get("content", "") if vp else ""
    vp_ok = ("width=device-width" in vp_content and "initial-scale=1" in vp_content)
    add_check("Critical <head>", "Viewport Tag", "PASS" if vp_ok else ("WARN" if vp_content else "FAIL"),
              vp_content or "Missing", "Expected: width=device-width, initial-scale=1.0, user-scalable=yes")

    # Canonical & Hreflang
    canon = soup.find("link", attrs={"rel": re.compile("^canonical$", re.I)})
    canon_href = canon.get("href", "").strip() if canon else ""
    hreflangs = [
        h.get("hreflang", "").strip()
        for h in soup.find_all("link", attrs={
            "rel": lambda r: r and "alternate" in ([r.lower()] if isinstance(r, str) else [x.lower() for x in r]),
            "hreflang": True
        })
        if h.get("hreflang", "").strip()
    ]
    hreflangs_lower = {h.lower() for h in hreflangs}
    missing_hl = [h for h in req_hreflangs_canon if h.lower() not in hreflangs_lower]
    hl_fmt_errors = []
    for hl in hreflangs:
        sug = _validate_locale_code(hl, allow_x_default=True)
        if sug is not None:
            hl_fmt_errors.append(f"Invalid hreflang locale code format: {hl} (suggest: {sug})" if sug else f"Invalid hreflang locale code format: {hl}")
    add_check("Critical <head>", "Canonical Tag", "PASS" if canon_href else "FAIL",
              canon_href or "Missing", "Canonical URL must be defined")
    hl_val_lines = [f"Found ({len(hreflangs)}): {', '.join(hreflangs) or 'None'}"]
    if hl_fmt_errors:
        hl_val_lines.extend(hl_fmt_errors[:8])
    hl_remark_parts = []
    if hl_fmt_errors:
        hl_remark_parts.append("; ".join(hl_fmt_errors[:4]))
    if missing_hl:
        hl_remark_parts.append(f"Missing set: {', '.join(missing_hl)}")
    if not hl_remark_parts:
        hl_remark_parts.append("Full hreflang set present & valid ISO format (x-default + regions)")
    add_check("Critical <head>", "Hreflang Tags",
              "PASS" if (hreflangs and not missing_hl and not hl_fmt_errors) else "WARN",
              "\n".join(hl_val_lines),
              " | ".join(hl_remark_parts))

    # Meta Keywords
    kw_tag = soup.find("meta", attrs={"name": re.compile("^keywords$", re.I)})
    kw_val = kw_tag.get("content", "").strip() if kw_tag else ""
    add_check("Critical <head>", "Meta Keywords (Bing)", "PASS" if kw_val else "FAIL",
              kw_val[:200] if kw_val else "Missing", "Critical for Bing SEO; add relevant keywords")

    # Title & Description
    title_tag = soup.find("title")
    title_val = title_tag.get_text(strip=True) if title_tag else ""
    t_len = len(title_val)
    add_check("Critical <head>", "Meta Title",
              "PASS" if title_min <= t_len <= title_max else ("WARN" if t_len > 0 else "FAIL"),
              f"({t_len} chars) {title_val}", f"Target: {title_min}–{title_max} characters")

    desc_tag = soup.find("meta", attrs={"name": re.compile("^description$", re.I)})
    desc_val = desc_tag.get("content", "").strip() if desc_tag else ""
    d_len = len(desc_val)
    add_check("Critical <head>", "Meta Description",
              "PASS" if desc_min <= d_len <= desc_max else ("WARN" if d_len > 0 else "FAIL"),
              f"({d_len} chars) {desc_val}", f"Target: {desc_min}–{desc_max} characters")

    # Robots / Googlebot / Bingbot / Noindex
    rob_tag = soup.find("meta", attrs={"name": re.compile("^robots$", re.I)})
    gbot_tag = soup.find("meta", attrs={"name": re.compile("^googlebot$", re.I)})
    bbot_tag = soup.find("meta", attrs={"name": re.compile("^bingbot$", re.I)})
    rob_val = rob_tag.get("content", "").strip() if rob_tag else ""
    gbot_val = gbot_tag.get("content", "").strip() if gbot_tag else ""
    bbot_val = bbot_tag.get("content", "").strip() if bbot_tag else ""
    has_noindex = "noindex" in rob_val.lower()
    bots_ok = ("index" in rob_val.lower() and "max-snippet:-1" in gbot_val.lower() and "max-snippet:-1" in bbot_val.lower())
    rob_summary = f"robots: {rob_val or 'Missing'} | googlebot: {gbot_val or 'Missing'} | bingbot: {bbot_val or 'Missing'}"
    add_check("Critical <head>", "Robots, Googlebot & Bingbot Tags",
              "FAIL" if has_noindex else ("PASS" if bots_ok else "WARN"),
              rob_summary,
              "WARNING: noindex detected!" if has_noindex else "Ensure robots, googlebot, and bingbot include index, follow, max-snippet:-1, max-image-preview:large, max-video-preview:-1")

    # --- 3. SOCIAL, SCHEMA & TRACKING ---
    og_found = {}
    for prop in og_required:
        t = soup.find("meta", property=prop) or soup.find("meta", attrs={"name": prop})
        if t and t.get("content"):
            og_found[prop] = t["content"].strip()
    og_missing = [p for p in og_required if p not in og_found]
    og_data_str = " | ".join(f"{k}={v}" for k, v in og_found.items()) or "None found"
    add_check("Social & Schema", "OpenGraph (OG) Tags",
              "PASS" if not og_missing else ("WARN" if og_found else "FAIL"),
              f"{len(og_found)}/{len(og_required)} present | {og_data_str}",
              f"Missing ({len(og_missing)}): {', '.join(og_missing)}" if og_missing else f"All {len(og_required)} required OG tags present")

    tw_found = {}
    for name in tw_required:
        t = soup.find("meta", attrs={"name": name}) or soup.find("meta", property=name)
        if t and t.get("content"):
            tw_found[name] = t["content"].strip()
    tw_missing = [n for n in tw_required if n not in tw_found]
    tw_data_str = " | ".join(f"{k}={v}" for k, v in tw_found.items()) or "None found"
    add_check("Social & Schema", "Twitter Card Tags",
              "PASS" if not tw_missing else ("WARN" if tw_found else "FAIL"),
              f"{len(tw_found)}/{len(tw_required)} present | {tw_data_str}",
              f"Missing ({len(tw_missing)}): {', '.join(tw_missing)}" if tw_missing else f"All {len(tw_required)} required Twitter tags present")

    # Schemas (JSON-LD) + 17-Type Page Rule Validation
    schema_scripts = soup.find_all("script", type=re.compile(r"application/ld\+json", re.I))
    schema_types = []
    schema_details = []
    schema_parse_errors = 0

    _SKIP_DETAIL_TYPES = {
        "ListItem", "PostalAddress", "GeoCoordinates", "SearchAction",
        "ReadAction", "EntryPoint", "Answer", "Question",
        "PropertyValueSpecification", "OpeningHoursSpecification",
        "Country", "State", "City", "AdministrativeArea", "Place",
    }
    _PRIORITY_SCHEMA_FIELDS = (
        "@id", "name", "legalName", "alternateName", "headline", "title", "url",
        "description", "email", "telephone", "contactPoint", "address",
        "areaServed", "serviceType", "provider", "author", "publisher",
        "datePublished", "dateModified", "uploadDate", "duration",
        "price", "priceCurrency", "priceRange", "offers", "aggregateRating",
        "openingHours", "logo", "image", "thumbnailUrl", "contentUrl",
        "inLanguage", "isPartOf", "mainEntity", "itemListElement", "sameAs",
    )

    def _extract_schema_types(node):
        if isinstance(node, dict):
            t = node.get("@type")
            if isinstance(t, str) and t not in schema_types:
                schema_types.append(t)
            elif isinstance(t, list):
                for item in t:
                    if isinstance(item, str) and item not in schema_types:
                        schema_types.append(item)
            for v in node.values():
                _extract_schema_types(v)
        elif isinstance(node, list):
            for item in node:
                _extract_schema_types(item)

    def _compact_schema_val(key, val, max_len=85):
        if val is None or val == "":
            return ""
        if isinstance(val, (bool, int, float)):
            return str(val)
        if isinstance(val, str):
            clean = re.sub(r"\s+", " ", val).strip()
            return (clean[:max_len] + "...") if len(clean) > max_len else clean
        if isinstance(val, dict):
            if any(k in val for k in ("streetAddress", "addressLocality", "addressCountry")):
                parts = [str(val[k]).strip() for k in ("streetAddress", "addressLocality", "addressRegion", "postalCode", "addressCountry") if val.get(k)]
                joined = ", ".join(parts)
                return (joined[:max_len] + "...") if len(joined) > max_len else joined
            if "ratingValue" in val:
                cnt = val.get("reviewCount") or val.get("ratingCount")
                return f"{val['ratingValue']} ({cnt} reviews)" if cnt else str(val["ratingValue"])
            for subk in ("name", "title", "headline", "url", "telephone", "email", "text", "@id", "@value"):
                if subk in val and isinstance(val[subk], (str, int, float)) and str(val[subk]).strip():
                    return _compact_schema_val(subk, val[subk], max_len)
            subt = val.get("@type")
            return f"<{subt}>" if subt else ""
        if isinstance(val, list):
            if not val:
                return ""
            if key == "itemListElement":
                crumbs = []
                for it in val:
                    if isinstance(it, dict):
                        lbl = it.get("name")
                        if not lbl and isinstance(it.get("item"), dict):
                            lbl = it["item"].get("name") or it["item"].get("@id")
                        elif not lbl and isinstance(it.get("item"), str):
                            lbl = it["item"]
                        if lbl:
                            crumbs.append(str(lbl).strip())
                if crumbs:
                    trail = " > ".join(crumbs[:5]) + ("..." if len(crumbs) > 5 else "")
                    return f"{len(val)} items ({trail})"
                return f"{len(val)} items"
            if key == "mainEntity" and isinstance(val[0], dict) and val[0].get("@type") == "Question":
                first_q = _compact_schema_val("name", val[0].get("name", ""), 50)
                return f"{len(val)} Q&As ({first_q})" if first_q else f"{len(val)} Q&As"
            if key == "sameAs":
                hosts = []
                for u in val:
                    if isinstance(u, str) and u.strip():
                        h = urlparse(u.strip()).netloc.replace("www.", "") or u.strip()[:30]
                        hosts.append(h)
                preview = ", ".join(hosts[:3]) + ("..." if len(hosts) > 3 else "")
                return f"{len(val)} links ({preview})" if preview else f"{len(val)} links"
            items = [_compact_schema_val(key, x, 35) for x in val[:4]]
            items = [x for x in items if x]
            if items:
                res = ", ".join(items)
                return f"{res} (+{len(val) - 4})" if len(val) > 4 else res
            return f"{len(val)} items"
        return ""

    def _format_schema_node(node):
        t = node.get("@type")
        if isinstance(t, list):
            type_label = "/".join(str(x) for x in t if x)
        else:
            type_label = str(t or "")
        if not type_label:
            return ""
        fields = []
        seen_k = set()
        for k in _PRIORITY_SCHEMA_FIELDS:
            if k in node:
                seen_k.add(k)
                cv = _compact_schema_val(k, node[k])
                if cv:
                    fields.append(f"{k}={cv}")
        # Include up to 3 extra scalar fields not in priority list so nothing key is missed
        extra_cnt = 0
        for k, v in node.items():
            if k in seen_k or (k.startswith("@") and k != "@id") or extra_cnt >= 3:
                continue
            if isinstance(v, (str, int, float, bool)):
                cv = _compact_schema_val(k, v, 60)
                if cv:
                    fields.append(f"{k}={cv}")
                    extra_cnt += 1
        body = "; ".join(fields) if fields else "no additional properties"
        return f"[{type_label}] {body}"

    def _collect_schema_details(node, depth=0):
        if isinstance(node, list):
            for item in node:
                _collect_schema_details(item, depth)
            return
        if not isinstance(node, dict):
            return
        if isinstance(node.get("@graph"), list):
            for item in node["@graph"]:
                _collect_schema_details(item, depth)
            return
        t = node.get("@type")
        t_list = [str(x) for x in t] if isinstance(t, list) else ([str(t)] if t else [])
        # Show top-level nodes (except skip list) plus meaningful nested schema entities
        if t_list and not all(x in _SKIP_DETAIL_TYPES for x in t_list):
            if depth == 0 or any(x not in {"ImageObject", "Offer", "ContactPoint", "AggregateRating", "Brand"} for x in t_list):
                line = _format_schema_node(node)
                if line and line not in schema_details:
                    schema_details.append(line)
        for k, v in node.items():
            if k != "@graph" and isinstance(v, (dict, list)):
                _collect_schema_details(v, depth + 1)

    schema_groups_map = {}

    def _flatten_schema_rows(node, indent=0, rows=None):
        if rows is None:
            rows = []
        if not isinstance(node, dict) or indent > 6:
            return rows
        ordered_keys = []
        for pref in ("@type", "@id"):
            if pref in node:
                ordered_keys.append(pref)
        for k in node.keys():
            if k not in ("@context", "@type", "@id"):
                ordered_keys.append(k)

        for k in ordered_keys:
            v = node[k]
            if v is None or v == "":
                continue
            if isinstance(v, (bool, int, float)):
                rows.append({"k": k, "v": str(v), "i": indent, "g": 0})
            elif isinstance(v, str):
                clean_s = re.sub(r"\s+", " ", v).strip()
                if len(clean_s) > 1000:
                    clean_s = clean_s[:1000] + "..."
                rows.append({"k": k, "v": clean_s, "i": indent, "g": 0})
            elif isinstance(v, dict):
                rows.append({"k": k, "v": "", "i": indent, "g": 1})
                _flatten_schema_rows(v, indent + 1, rows)
            elif isinstance(v, list):
                for el in v[:60]:
                    if isinstance(el, dict):
                        rows.append({"k": k, "v": "", "i": indent, "g": 1})
                        _flatten_schema_rows(el, indent + 1, rows)
                    elif el is not None and str(el).strip():
                        clean_el = re.sub(r"\s+", " ", str(el)).strip()
                        if len(clean_el) > 1000:
                            clean_el = clean_el[:1000] + "..."
                        rows.append({"k": k, "v": clean_el, "i": indent, "g": 0})
                if len(v) > 60:
                    rows.append({"k": k, "v": f"... (+{len(v) - 60} more items)", "i": indent, "g": 0})
        return rows

    def _collect_schema_groups(obj):
        if isinstance(obj, list):
            for el in obj:
                _collect_schema_groups(el)
            return
        if not isinstance(obj, dict):
            return
        if isinstance(obj.get("@graph"), list):
            for el in obj["@graph"]:
                _collect_schema_groups(el)
            return
        t = obj.get("@type")
        if isinstance(t, list):
            type_name = " / ".join(re.sub(r"^https?://schema\.org/", "", str(x).strip()) for x in t if str(x).strip()) or "Unknown"
        elif isinstance(t, str) and t.strip():
            type_name = re.sub(r"^https?://schema\.org/", "", t.strip())
        else:
            other_keys = [k for k in obj.keys() if k != "@context"]
            if not other_keys:
                return
            type_name = "Unknown"
        item_errors = []
        if type_name == "Unknown":
            item_errors.append("Missing @type property")
        item_entry = {
            "id": str(obj.get("@id") or "").strip(),
            "errors": item_errors,
            "warnings": [],
            "rows": _flatten_schema_rows(obj, 0, []),
        }
        schema_groups_map.setdefault(type_name, []).append(item_entry)

    for sc in schema_scripts:
        raw_json = sc.get_text(strip=True)
        if not raw_json:
            continue
        try:
            obj = json.loads(raw_json)
            _extract_schema_types(obj)
            _collect_schema_details(obj)
            _collect_schema_groups(obj)
        except Exception:
            schema_parse_errors += 1

    path_l = parsed.path.lower().strip("/")
    if not path_l or path_l in {"index.php", "index.html"}:
        page_type = "Home"
    elif "about" in path_l or "contact" in path_l:
        page_type = "About Us / Contact Us"
    elif "pricing" in path_l or "process" in path_l or "delivery" in path_l or "team" in path_l:
        page_type = "Pricing / Process / Delivery / Team"
    elif "career" in path_l or "job" in path_l:
        page_type = "Careers"
    elif "privacy" in path_l:
        page_type = "Privacy Policy"
    elif "404" in path_l or "thank" in path_l:
        page_type = "404 / Thank You Page"
    elif "blog" in path_l:
        page_type = "Blog Landing" if path_l.rstrip("/") in {"blog", "blogs"} else "Blog Posts"
    elif "case-stud" in path_l or "portfolio" in path_l:
        page_type = "Case Study / Portfolio Landing" if path_l.count("/") == 0 else "Case Study / Portfolio Pages"
    elif "infographic" in path_l:
        page_type = "Infographics Landing" if path_l.count("/") == 0 else "Infographics Pages"
    elif "resource" in path_l:
        page_type = "Resources Landing" if path_l.count("/") == 0 else "Resource Pages"
    elif "service" in path_l:
        page_type = "Services Landing" if path_l.rstrip("/") in {"services", "service"} else "Service Pages"
    else:
        page_type = "Service Pages"

    expected_schemas = schema_rules.get(page_type, ["BreadcrumbList"])
    missing_schemas = [s for s in expected_schemas if s not in schema_types]
    schema_lines = [
        f"Detected ({len(schema_types)}): {', '.join(schema_types) or 'None'}",
        f"Expected: {', '.join(expected_schemas)}",
    ]
    if schema_parse_errors:
        schema_lines.append(f"Invalid JSON-LD blocks: {schema_parse_errors}")
    used_chars = sum(len(x) + 1 for x in schema_lines)
    for idx, dline in enumerate(schema_details):
        capped_line = (dline[:280] + "...") if len(dline) > 283 else dline
        if used_chars + len(capped_line) + 1 > 1920:
            rem = len(schema_details) - idx
            schema_lines.append(f"... (+{rem} more schema node{'s' if rem != 1 else ''})")
            break
        schema_lines.append(capped_line)
        used_chars += len(capped_line) + 1
    schema_remark = (
        f"Missing expected: {', '.join(missing_schemas)}. Note: Use VideoObject/FAQPage only if video/FAQ present."
        if missing_schemas
        else "All expected schemas present! (Use VideoObject/FAQPage only if video/FAQ present)"
    )
    schema_viewer_groups = []
    total_sv_errors = schema_parse_errors
    total_sv_warnings = 0
    total_sv_items = 0
    for g_type, g_items in schema_groups_map.items():
        g_errs = sum(len(it["errors"]) for it in g_items)
        g_warns = sum(len(it["warnings"]) for it in g_items)
        total_sv_errors += g_errs
        total_sv_warnings += g_warns
        total_sv_items += len(g_items)
        schema_viewer_groups.append({
            "type": g_type,
            "error_count": g_errs,
            "warning_count": g_warns,
            "item_count": len(g_items),
            "items": g_items,
        })
    schema_viewer = {
        "total_errors": total_sv_errors,
        "total_warnings": total_sv_warnings,
        "total_items": total_sv_items,
        "parse_errors": schema_parse_errors,
        "groups": schema_viewer_groups,
    }
    if schema_parse_errors:
        schema_remark += f" | Warning: {schema_parse_errors} malformed JSON-LD script block(s)."
    add_check(
        "Social & Schema",
        f"JSON-LD Schemas ({page_type})",
        "PASS" if (schema_types and not missing_schemas and not schema_parse_errors) else ("WARN" if schema_types else "FAIL"),
        "\n".join(schema_lines),
        schema_remark,
        extra={"schema_viewer": schema_viewer},
    )

    # Google Tag Manager
    gtm_match = re.findall(r"GTM-[A-Z0-9]+", raw_html)
    gtm_ids = list(set(gtm_match))
    add_check("Social & Schema", "Google Tag Manager (GTM)", "PASS" if gtm_ids else "WARN",
              ", ".join(gtm_ids) if gtm_ids else "Not detected", "Verify GTM container ID")

    # --- 4. ICONS, HEADINGS, IMAGES & ANCHORS ---
    favicon = soup.find("link", rel=lambda r: r and "icon" in r)
    fav_href = favicon.get("href", "") if favicon else ""
    add_check("Icons & UI", "Favicon (.ico)", "PASS" if ".ico" in fav_href.lower() else ("WARN" if fav_href else "FAIL"),
              fav_href or "Missing", "Preferred format is .ico")

    apple_title = soup.find("meta", attrs={"name": "apple-mobile-web-app-title"})
    add_check("Icons & UI", "Apple WebView Title", "PASS" if apple_title and apple_title.get("content") else "WARN",
              apple_title.get("content", "") if apple_title else "Missing", "Recommended for iOS home screen")

    apple_icons = soup.find_all("link", rel=lambda r: r and "apple-touch-icon" in r)
    found_sizes = {ic.get("sizes", "").lower() for ic in apple_icons if ic.get("sizes")}
    missing_sizes = sorted(req_sizes - found_sizes)
    add_check("Icons & UI", "Apple Touch Icons", "PASS" if not missing_sizes else ("WARN" if apple_icons else "FAIL"),
              f"Found ({len(apple_icons)}): {', '.join(sorted(found_sizes)) or 'None'}",
              f"Missing sizes: {', '.join(missing_sizes)}" if missing_sizes else "All 8 Apple touch icon sizes defined")

    theme_color = soup.find("meta", attrs={"name": "theme-color"})
    tc_val = theme_color.get("content", "") if theme_color else ""
    add_check("Icons & UI", "Theme Color", "PASS" if tc_val else "WARN",
              tc_val or "Missing", "Should match primary brand hex color")

    # Headings (H1–H6 document-order hierarchy + sequential check + no links inside headings)
    all_headings = soup.find_all(["h1", "h2", "h3", "h4", "h5", "h6"])
    heading_tree = []
    h1s, h2s, h3s, h4s = [], [], [], []
    links_in_headings = []
    heading_skip = False
    prev_lvl = 0
    for h in all_headings:
        tag = h.name.lower()
        lvl = int(tag[1])
        txt = re.sub(r"\s+", " ", h.get_text(" ", strip=True)).strip()
        has_link = bool(h.find("a"))
        heading_tree.append({
            "tag": tag,
            "level": lvl,
            "text": txt or "(Empty)",
            "has_link": has_link,
        })
        if tag == "h1":
            h1s.append(txt)
        elif tag == "h2":
            h2s.append(txt)
        elif tag == "h3":
            h3s.append(txt)
        elif tag == "h4":
            h4s.append(txt)
        if lvl <= 4:
            if has_link:
                links_in_headings.append(f"{tag.upper()}: {txt}")
            if prev_lvl > 0 and lvl > prev_lvl + 1:
                heading_skip = True
            prev_lvl = lvl

    if heading_tree and heading_tree[0]["level"] > 1:
        heading_skip = True
    heading_seq_ok = (len(h1s) == 1) and not heading_skip and not (len(h3s) > 0 and len(h2s) == 0) and not (len(h4s) > 0 and len(h3s) == 0)
    heading_lines = [
        f"{'  ' * (item['level'] - 1)}{item['tag']}  {item['text']}"
        for item in heading_tree[:40]
    ]
    if len(heading_tree) > 40:
        heading_lines.append(f"... (+{len(heading_tree) - 40} more headings)")
    if not heading_lines:
        heading_lines = ["No headings (H1–H6) found"]

    heading_remark = "Clean sequential heading structure (no links in headings)"
    if links_in_headings:
        heading_remark = "Links inside headings found:\n" + "\n".join(links_in_headings[:5])
    elif len(h1s) != 1:
        heading_remark = f"Must have exactly 1 H1 (found {len(h1s)})"
    elif not heading_seq_ok:
        heading_remark = "Heading hierarchy skips a level (e.g. H3 without H2)"

    add_check("Content & Media", "H1 & Heading Hierarchy",
              "PASS" if (heading_seq_ok and not links_in_headings) else "WARN",
              "\n".join(heading_lines),
              heading_remark,
              extra={"heading_tree": heading_tree})

    # Build body-only soup (excluding <header>, <nav>, <footer>, and "Our Blog" / "Latest Blog" widget sections)
    soup_body = BeautifulSoup(raw_html, "html.parser")
    for chrome_tag in soup_body(["header", "nav", "footer", "script", "style", "noscript"]):
        chrome_tag.decompose()

    is_blog_page = "/blog" in parsed.path.lower()
    if not is_blog_page:
        blog_widget_re = re.compile(r"(our[-_\s]?blog|latest[-_\s]?blog|recent[-_\s]?blog|latest[-_\s]?post|recent[-_\s]?post|from[-_\s]?the[-_\s]?blog|blog[-_\s]?section|blog[-_\s]?slider)", re.I)
        to_remove = []
        for el in soup_body.find_all(["section", "aside", "div"]):
            if not el.attrs:
                continue
            attr_str = " ".join(el.get("class", [])) + " " + str(el.get("id", ""))
            if blog_widget_re.search(attr_str):
                to_remove.append(el)
                continue
            heading = el.find(["h2", "h3", "h4"], recursive=True)
            if heading and el.name == "section" and blog_widget_re.search(heading.get_text(" ", strip=True)):
                to_remove.append(el)
        for el in to_remove:
            if el.parent is not None:
                el.decompose()

    def _img_src(tag):
        src = (tag.get("src") or tag.get("data-src") or "").strip()
        if not src and tag.get("srcset"):
            src = tag.get("srcset", "").split(",")[0].strip().split(" ")[0]
        return src or "[no-src]"

    # Images (4 separate checks on main body content, excl. header/nav/footer/blog widgets)
    imgs = soup_body.find_all("img")
    miss_alt_imgs = [_img_src(i) for i in imgs if not (i.get("alt") or "").strip()]
    miss_dim_imgs = [_img_src(i) for i in imgs if not i.get("width") or not i.get("height")]

    lazy_imgs = []
    body_explicit_eager = []
    default_eager_imgs = []
    for i in imgs:
        l_attr = (i.get("loading") or "").strip().lower()
        fp_attr = (i.get("fetchpriority") or "").strip().lower()
        s_url = _img_src(i)
        if l_attr == "lazy":
            lazy_imgs.append(s_url)
        elif l_attr == "eager" or fp_attr == "high":
            body_explicit_eager.append(s_url)
        else:
            # Per HTML standard, omitted/empty/'auto' loading defaults to eager in browsers
            default_eager_imgs.append(s_url)

    # Also detect hero images with explicit loading='eager' or fetchpriority='high' inside <header>
    header_explicit_eager = []
    for h_el in soup.find_all("header"):
        for hi in h_el.find_all("img"):
            l_attr = (hi.get("loading") or "").strip().lower()
            fp_attr = (hi.get("fetchpriority") or "").strip().lower()
            if l_attr == "eager" or (fp_attr == "high" and l_attr != "lazy"):
                hs = _img_src(hi)
                if hs not in body_explicit_eager and hs not in header_explicit_eager:
                    header_explicit_eager.append(hs)

    explicit_eager_imgs = header_explicit_eager + body_explicit_eager
    eager_imgs = explicit_eager_imgs + default_eager_imgs

    bad_fmt_imgs = [
        _img_src(i) for i in imgs
        if urlparse(_img_src(i)).path.lower().endswith((".png", ".jpg", ".jpeg", ".webp", ".svg", ".gif"))
        and not any(urlparse(_img_src(i)).path.lower().endswith(ext) for ext in allowed_img_exts)
    ]

    alt_val_lines = [f"{len(imgs) - len(miss_alt_imgs)}/{len(imgs)} have alt (excl. header/footer)"]
    if miss_alt_imgs:
        alt_val_lines.append("Missing Alt:")
        alt_val_lines.extend(miss_alt_imgs[:12])
    add_check("Content & Media", "Image Alts & Title (Body)",
              "PASS" if len(miss_alt_imgs) == 0 else "FAIL",
              "\n".join(alt_val_lines),
              "Every body image must have a descriptive alt attribute")

    # Image Loading: count explicit loading='eager', default-eager (no loading attr), and lazy
    if len(imgs) == 0 and not explicit_eager_imgs:
        load_status = "PASS"
        load_remark = "No body images found"
    elif len(eager_imgs) == 0:
        load_status = "WARN"
        load_remark = f"0 eager images found! Above-the-fold hero image must use loading='eager' (1–{max_eager} eager, rest lazy)"
    elif len(eager_imgs) > max_eager:
        load_status = "WARN"
        load_remark = f"Too many eager images ({len(eager_imgs)} > max {max_eager}: {len(explicit_eager_imgs)} explicit loading='eager', {len(default_eager_imgs)} without loading='lazy'); set loading='lazy' below the fold"
    else:
        load_status = "PASS"
        if explicit_eager_imgs:
            load_remark = f"Good: {len(eager_imgs)} eager image(s) ({len(explicit_eager_imgs)} explicit loading='eager') and {len(lazy_imgs)} lazy"
        else:
            load_remark = f"Good: {len(default_eager_imgs)} default-eager image(s) (recommend adding explicit loading='eager') and {len(lazy_imgs)} lazy"

    load_val_lines = [
        f"Total Eager: {len(eager_imgs)} (target 1–{max_eager}) | Explicit loading='eager': {len(explicit_eager_imgs)} | Default Eager (no loading attr): {len(default_eager_imgs)} | Lazy: {len(lazy_imgs)}"
    ]
    if explicit_eager_imgs:
        load_val_lines.append("Explicit Eager (loading='eager'):")
        load_val_lines.extend(explicit_eager_imgs[:8])
    if default_eager_imgs:
        load_val_lines.append("Default Eager (no loading attr):")
        load_val_lines.extend(default_eager_imgs[:8])
    add_check("Content & Media", "Image Loading (lazy/eager)",
              load_status,
              "\n".join(load_val_lines),
              load_remark)

    dim_val_lines = [f"{len(imgs) - len(miss_dim_imgs)}/{len(imgs)} have WxH (excl. header/footer)"]
    if miss_dim_imgs:
        dim_val_lines.append("Missing Width/Height:")
        dim_val_lines.extend(miss_dim_imgs[:12])
    add_check("Content & Media", "Explicit Image Size (width/height)",
              "PASS" if len(miss_dim_imgs) == 0 else "FAIL",
              "\n".join(dim_val_lines),
              "Every image must have explicit width and height for page speed (CLS)")

    fmt_val_lines = [f"Disallowed formats found: {len(bad_fmt_imgs)}"]
    if bad_fmt_imgs:
        fmt_val_lines.append("Files to convert:")
        fmt_val_lines.extend(bad_fmt_imgs[:12])
    else:
        fmt_val_lines.append("All body images use allowed formats")
    add_check("Content & Media", "Image Format (WEBP/SVG/GIF only)",
              "PASS" if len(bad_fmt_imgs) == 0 else "FAIL",
              "\n".join(fmt_val_lines),
              f"Only {', '.join(sorted(allowed_img_exts))} are permissible")

    # Anchors (on body content, excl. header/nav/footer/blog widgets) — separate lines
    anchors = soup_body.find_all("a", href=True)
    miss_a_list = []
    dup_a_list = []
    hash_a_list = []
    for a in anchors:
        a_href = a.get("href", "").strip()
        a_text = a.get_text(strip=True)
        a_title = (a.get("title") or "").strip()
        if a_href == "#" or a_href == "/#" or a_href.startswith("#"):
            hash_a_list.append(f"[# Link] {a_href} ('{a_text[:25] or 'no-text'}')")
        if not a_title:
            miss_a_list.append(f"[Missing Title] {a_href[:60]} ('{a_text[:25] or 'no-text'}')")
        elif a_title.lower() == a_text.lower():
            dup_a_list.append(f"[Duplicate Title] {a_href[:60]} (title=='{a_text[:25]}')")

    anchor_val_lines = [f"Body Links Audited: {len(anchors)} | Missing Title: {len(miss_a_list)} | Duplicate Title: {len(dup_a_list)} | # Links: {len(hash_a_list)}"]
    anchor_val_lines.extend(miss_a_list[:10])
    anchor_val_lines.extend(dup_a_list[:8])
    anchor_val_lines.extend(hash_a_list[:6])

    add_check("Content & Media", "Anchor Texts & Title Attribute (Body)",
              "PASS" if (not miss_a_list and not dup_a_list and not hash_a_list) else "WARN",
              "\n".join(anchor_val_lines),
              "Every anchor (excl. header/footer/blog widget) must have a descriptive title != anchor text, and avoid empty # or /# links")

    miss_alt = len(miss_alt_imgs)
    miss_dim = len(miss_dim_imgs)
    miss_a_title = len(miss_a_list)

    # --- 5. ACCESSIBILITY, INTERNAL LINKING & CONTENT (EXCL. HEADER/FOOTER/BLOG WIDGETS) ---
    buttons = soup_body.find_all("button")
    btns_missing_aria = [b.get_text(strip=True) or "[icon-button]" for b in buttons if not (b.get("aria-label") or b.get("aria-labelledby") or b.get_text(strip=True))]
    icon_links_missing_aria = [a.get("href", "") for a in anchors if not a.get_text(strip=True) and not (a.get("aria-label") or a.get("aria-labelledby") or a.get("title"))]
    aria_issues = len(btns_missing_aria) + len(icon_links_missing_aria)
    add_check("Accessibility & AI", "aria-label Attributes (Body)",
              "PASS" if aria_issues == 0 else "WARN",
              f"Body buttons: {len(buttons)} | Missing aria-label on icon/empty elements: {aria_issues}",
              "Add aria-label to icon-only buttons and links for accessibility" if aria_issues else "All body interactive elements have accessible labels")

    # Internal Linking check (Body only, excl. header/nav/footer/blog widgets)
    internal_links = []
    external_links = []
    for a in anchors:
        href = a.get("href", "").strip()
        if not href or href.startswith(("#", "javascript:", "mailto:", "tel:")):
            continue
        abs_h = urljoin(url, href)
        if root_domain in urlparse(abs_h).netloc:
            internal_links.append(abs_h)
        else:
            external_links.append(abs_h)
    add_check("Content & Media", "Internal Linking (Body only)",
              "PASS" if len(internal_links) >= 3 else "WARN",
              f"Body Internal: {len(set(internal_links))} unique ({len(internal_links)} total) | External: {len(set(external_links))} (excl. header/footer/blog widgets)",
              "Ensure strong two-way internal linking in main page body" if len(internal_links) < 3 else "Good body internal link presence; verify two-way linking")

    # Content Word Count check (Body only)
    visible_text = " ".join(soup_body.get_text(separator=" ").split())
    word_count = len(visible_text.split())
    add_check("Content & Quality", "Page Content & Word Count (Body)",
              "PASS" if word_count >= 300 else "WARN",
              f"{word_count} words extracted (excl. header/footer/blog widgets)",
              "Thin content (<300 words); consider adding more descriptive copy" if word_count < 300 else "Good body content depth (>=300 words)")

    # Grammar & Spelling check (Reliable offline pyspellchecker + deterministic grammar rules)
    grammar_issues = []
    blocks = []
    for blk in soup_body.find_all(["p", "h1", "h2", "h3", "h4", "li"]):
        txt = " ".join(blk.get_text(separator=" ").split())
        if len(txt.split()) >= 3:
            blocks.append(txt)

    # 1. Deterministic Grammar Checks
    for sent in blocks:
        # Repeated consecutive word (e.g., "the the", "and and")
        for m in re.finditer(r"\b([a-z]{2,})\s+\1\b", sent, re.I):
            grammar_issues.append(f"[Repeated Word] \"{m.group(0)}\" in: \"{sent[:75]}\"")
        # Standalone lowercase 'i'
        if re.search(r"\s+i\s+", sent):
            grammar_issues.append(f"[Capitalization] lowercase \"i\" in: \"{sent[:75]}\"")

    # 2. Offline Spellcheck via pyspellchecker (never rate-limits or times out)
    sc = _get_spell_checker()
    if sc is not None and blocks:
        seen_typos = set()
        for sent in blocks:
            tokens = re.findall(r"\b[A-Za-z]{3,}\b", sent)
            for idx_t, tok in enumerate(tokens):
                # Skip uppercase acronyms (CAD, BIM, FEA) & capitalized proper nouns mid-sentence
                if tok.isupper():
                    continue
                if idx_t > 0 and tok[0].isupper():
                    continue
                low = tok.lower()
                if low in seen_typos:
                    continue
                if low in sc.unknown([low]):
                    corr = sc.correction(low)
                    if corr and corr != low:
                        seen_typos.add(low)
                        grammar_issues.append(f"[Spelling] \"{tok}\" -> \"{corr}\" in: \"{sent[:75]}\"")
                if len(grammar_issues) >= 12:
                    break
            if len(grammar_issues) >= 12:
                break

    if sc is None and not grammar_issues:
        add_check("Content & Quality", "Grammar & Spelling Check (Body)", "WARN",
                  "Spellcheck engine unavailable", "Check spelling manually")
    else:
        g_val = f"{len(grammar_issues)} issue(s) found across {len(blocks)} content blocks"
        if grammar_issues:
            g_val += "\n" + "\n".join(grammar_issues[:10])
        else:
            g_val += "\nNo spelling or repeated-word mistakes detected"
        add_check("Content & Quality", "Grammar & Spelling Check (Body)",
                  "PASS" if not grammar_issues else "WARN",
                  g_val,
                  "Review flagged word & exact sentence from page above" if grammar_issues else "Clean spelling & basic grammar across body copy")

    passed = sum(1 for c in checks if c["status"] == "PASS")
    warned = sum(1 for c in checks if c["status"] == "WARN")
    failed = sum(1 for c in checks if c["status"] == "FAIL")
    score = int((passed + warned * 0.5) / len(checks) * 100) if checks else 0

    collected_data = {
        "title": title_val,
        "title_length": t_len,
        "description": desc_val,
        "description_length": d_len,
        "keywords": kw_val,
        "canonical": canon_href,
        "hreflang": ", ".join(hreflangs),
        "robots": rob_val,
        "schemas": ", ".join(schema_types),
        "gtm_ids": ", ".join(gtm_ids),
        "theme_color": tc_val,
        "h1s": " | ".join(h1s),
        "h2s": " | ".join(h2s[:5]),
        "total_images": len(imgs),
        "missing_alt": miss_alt,
        "missing_dim": miss_dim,
        "total_links": len(anchors),
        "missing_anchor_titles": miss_a_title,
        "word_count": word_count,
        "internal_links_count": len(set(internal_links))
    }

    if action == "export_excel":
        wb = openpyxl.Workbook()
        header_fill = PatternFill(start_color="223043", end_color="223043", fill_type="solid")
        header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
        pass_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        warn_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        fail_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        border = Border(left=Side(style='thin', color="CCCCCC"),
                        right=Side(style='thin', color="CCCCCC"),
                        top=Side(style='thin', color="CCCCCC"),
                        bottom=Side(style='thin', color="CCCCCC"))

        ws1 = wb.active
        ws1.title = "SEO Checklist Audit"
        h1_cols = ["Sr. #", "Category", "Particular", "Status", "Detected Value", "Remark"]
        for c_idx, text in enumerate(h1_cols, 1):
            cell = ws1.cell(row=1, column=c_idx, value=text)
            cell.fill = header_fill
            cell.font = header_font
            cell.border = border

        wrap_align = Alignment(vertical="top", wrap_text=True)
        for r_idx, chk in enumerate(checks, 2):
            vals = [r_idx - 1, chk["category"], chk["particular"], chk["status"], chk["value"], chk["remark"]]
            for c_idx, v in enumerate(vals, 1):
                cell = ws1.cell(row=r_idx, column=c_idx, value=v)
                cell.border = border
                cell.alignment = wrap_align
                if c_idx == 4:
                    cell.fill = pass_fill if v == "PASS" else (warn_fill if v == "WARN" else fail_fill)

        ws2 = wb.create_sheet("Collected Site Data")
        data_rows = [
            ("Audited URL", url),
            ("Audit Timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            ("Overall Checklist Score", f"{score}%"),
            ("Meta Title", title_val),
            ("Title Length", t_len),
            ("Meta Description", desc_val),
            ("Description Length", d_len),
            ("Meta Keywords", kw_val),
            ("Canonical URL", canon_href),
            ("Hreflang Tags", ", ".join(hreflangs)),
            ("Robots Tag", rob_val),
            ("Schemas Detected", ", ".join(schema_types)),
            ("GTM IDs", ", ".join(gtm_ids)),
            ("Theme Color", tc_val),
            ("H1 Tags", " | ".join(h1s)),
            ("H2 Tags (Top 5)", " | ".join(h2s[:5])),
            ("Body Word Count", word_count),
            ("Body Internal Links", len(set(internal_links))),
            ("Body Images", len(imgs)),
            ("Images Missing Alt", miss_alt),
            ("Images Missing Dimensions", miss_dim),
            ("Body Anchor Links", len(anchors)),
            ("Links Missing Title", miss_a_title),
        ]
        ws2.cell(row=1, column=1, value="Field").fill = header_fill
        ws2.cell(row=1, column=1).font = header_font
        ws2.cell(row=1, column=2, value="Extracted Value").fill = header_fill
        ws2.cell(row=1, column=2).font = header_font
        for r_idx, (k, v) in enumerate(data_rows, 2):
            ws2.cell(row=r_idx, column=1, value=k).border = border
            ws2.cell(row=r_idx, column=2, value=str(v)).border = border
            ws2.cell(row=r_idx, column=2).alignment = wrap_align

        for ws in [ws1, ws2]:
            for col in ws.columns:
                max_len = max(len(str(cell.value or "")) for cell in col)
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 60)

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return send_file(
            buf,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name="full_seo_checklist_report.xlsx"
        )

    return jsonify({
        "url": url,
        "score": score,
        "summary": {"total": len(checks), "passed": passed, "warned": warned, "failed": failed},
        "checks": checks,
        "internal_links": sorted(set(internal_links))[:40],
        "site_checks_cache": site_checks_cache,
        "collected_data": collected_data
    })


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)

