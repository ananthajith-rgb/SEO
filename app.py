import base64
import difflib
import time
import html
import io
import ipaddress
import os
import re
import socket
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from copy import deepcopy
from datetime import datetime
from urllib.parse import unquote, urljoin, urlparse

import csv
import requests
import streamlit as st
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from lxml import etree

def make_page_icon():
    """Brand icon drawn at start-up: gradient tile with a magnifier and a check mark. Falls back to an emoji."""
    try:
        from PIL import Image, ImageDraw

        size = 160
        gradient = Image.new("RGB", (size, size))
        pixels = gradient.load()
        start, end = (79, 70, 229), (13, 148, 136)
        for y in range(size):
            for x in range(size):
                t = (x + y) / (2 * size - 2)
                pixels[x, y] = tuple(int(start[i] + (end[i] - start[i]) * t) for i in range(3))
        mask = Image.new("L", (size, size), 0)
        ImageDraw.Draw(mask).rounded_rectangle((0, 0, size - 1, size - 1), radius=38, fill=255)
        icon = Image.new("RGBA", (size, size), (0, 0, 0, 0))
        icon.paste(gradient, (0, 0), mask)
        draw = ImageDraw.Draw(icon)
        draw.ellipse((34, 32, 98, 96), outline="white", width=11)
        draw.line((88, 86, 124, 122), fill="white", width=14)
        draw.ellipse((117, 115, 131, 129), fill="white")
        draw.line((52, 66, 62, 77), fill="white", width=8)
        draw.line((62, 77, 80, 54), fill="white", width=8)
        return icon
    except Exception:
        return "🔎"


LOGO_SVG = (
    '<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="#FFFFFF" stroke-width="2.4" '
    'stroke-linecap="round" stroke-linejoin="round"><circle cx="10.5" cy="10.5" r="6.5"/>'
    '<path d="M8 10.7l1.9 1.9 3.6-3.9"/><path d="M15.5 15.5L21 21"/></svg>'
)

# -------------------- PAGE CONFIG --------------------
st.set_page_config(
    page_title="Keyword Studio",
    page_icon="🔎",
    layout="wide",
    initial_sidebar_state="expanded",
)


# Newer Streamlit versions replaced use_container_width=True with width="stretch".
def _streamlit_version():
    numbers = [int(n) for n in re.findall(r"\d+", st.__version__)[:2]]
    return tuple((numbers + [0, 0])[:2])


def csv_bytes(rows):
    """CSV (UTF-8 with BOM, opens in Excel) from a list of dicts. No pandas needed."""
    rows = list(rows)
    buf = io.StringIO()
    if rows:
        names = []
        for r in rows:
            for k in r:
                if k not in names:
                    names.append(k)
        w = csv.DictWriter(buf, fieldnames=names, lineterminator="\n")
        w.writeheader()
        w.writerows(rows)
    return buf.getvalue().encode("utf-8-sig")


STRETCH = (
    {"width": "stretch"}
    if _streamlit_version() >= (1, 50)
    else {"use_container_width": True}
)

WORD_RE = re.compile(r"\b[\w'-]+\b")
INTRO_WORDS = 100
DEFAULT_PRIMARY_TARGET = 10
DEFAULT_SECONDARY_TARGET = 2

IMG_MAX_KB = 300  # flag image files heavier than this
IMG_MAX_PX = 2000  # flag images wider than this (pixels)
THUMB_WIDTH = 480
MAX_GALLERY_IMAGES = 48
MAX_PREVIEW_BLOCKS = 400

# -------------------- DESIGN SYSTEM (CSS) --------------------
# Every audit has its own panel and its own accent colour.
ACCENTS = {
    "final": "#3B82F6",
    "content": "#8B5CF6",
    "keywords": "#38BDF8",
    "headings": "#38BDF8",
    "faqs": "#8B9DFF",
    "tables": "#FB7185",
    "images": "#818CF8",
    "grammar": "#22D3EE",
    "bonuses": "#E879F9",
    "optimizer": "#22D3EE",
    "insert": "#06B6D4",
    "editorial": "#6366F1",
    "overview": "#3B82F6",
    "checklist": "#B6BCC8",
    "export": "#C084FC",
    "howto": "#3B82F6",
    "coverage": "#22D3EE",
}

CUSTOM_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&family=Nunito:wght@400;600;700;800&display=swap');

:root {
    --ink: #F5F6F8;
    --ink-2: #C9CDD6;
    --muted: #9EA4B0;
    --line: #3A3E48;
    --line-2: #2E323B;
    --soft: #20232A;
    --brand: #3B82F6;
    --brand-2: #60A5FA;
    --cyan: #38BDF8;
    --grad: linear-gradient(110deg, #3B82F6 0%, #38BDF8 100%);
    --radius: 16px;
    --shadow: 0 1px 2px rgba(15, 23, 42, 0.04), 0 14px 34px rgba(15, 23, 42, 0.07);
    --shadow-hover: 0 2px 4px rgba(15, 23, 42, 0.05), 0 22px 44px rgba(15, 23, 42, 0.12);
    --ease: cubic-bezier(0.22, 0.61, 0.36, 1);
}

html { scroll-behavior: smooth; }
[data-testid="stMain"], section.main { scroll-behavior: smooth; }
html, body, .stApp, [data-testid="stMarkdownContainer"], button, input, textarea, label {
    font-family: 'DM Sans', system-ui, -apple-system, 'Segoe UI', sans-serif;
}

/* ---------- Page background: cool paper with a fine dot grid, a blue glow and a warm glow ---------- */
.stApp {
    color: var(--ink);
    background:
        radial-gradient(900px 460px at 90% -8%, rgba(59, 130, 246, 0.15), transparent 62%),
        radial-gradient(760px 420px at -8% 26%, rgba(56, 189, 248, 0.08), transparent 62%),
        radial-gradient(circle at 1px 1px, rgba(255, 255, 255, 0.045) 1px, transparent 0) 0 0 / 24px 24px,
        linear-gradient(180deg, #1B1D22 0%, #16181C 100%);
    background-attachment: fixed;
}
[data-testid="stHeader"] { background: transparent; }
[data-testid="stAppDeployButton"], .stDeployButton { display: none !important; }
.block-container { max-width: 1240px; padding-top: 3.2rem; padding-bottom: 4rem; }
[data-testid="stVerticalBlock"] { gap: 0.9rem; }

/* ---------- Sidebar ---------- */
[data-testid="stSidebar"] {
    background: linear-gradient(190deg, #15171B 0%, #1B1D22 100%);
    border-right: 1px solid #2E323B;
}
[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p,
[data-testid="stSidebar"] label p { color: #C9CDD6 !important; font-weight: 600; font-size: 0.82rem; }
[data-testid="stSidebar"] [data-testid="stCaptionContainer"],
[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p,
[data-testid="stSidebar"] small { color: #9EA4B0 !important; }
[data-testid="stSidebar"] [data-testid="stRadio"] label p,
[data-testid="stSidebar"] [data-testid="stCheckbox"] label p { color: #E6E8EC !important; }
[data-testid="stSidebar"] hr { border-color: #2E323B; }
[data-testid="stSidebar"] [data-baseweb="input"],
[data-testid="stSidebar"] [data-baseweb="textarea"],
[data-testid="stSidebar"] [data-baseweb="select"] > div {
    background: #262930 !important;
    border-radius: 10px !important;
    border-color: #C9CDD6 !important;
    transition: box-shadow 160ms var(--ease), border-color 160ms var(--ease);
}
[data-testid="stSidebar"] [data-baseweb="input"]:hover,
[data-testid="stSidebar"] [data-baseweb="textarea"]:hover { box-shadow: 0 0 0 3px rgba(96, 165, 250, 0.35); }
[data-testid="stSidebar"] input, [data-testid="stSidebar"] textarea { color: var(--ink) !important; }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] {
    background: #20232A;
    border: 1.5px dashed #9EA4B0;
    border-radius: 14px;
    transition: border-color 160ms var(--ease), background 160ms var(--ease);
}
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"]:hover { border-color: #3B82F6; background: #1F2D4D; }
[data-testid="stSidebarHeader"] button, [data-testid="stSidebarCollapseButton"] button,
[data-testid="stSidebarCollapsedControl"] button { color: #C9CDD6 !important; }

.brand { display: flex; align-items: center; gap: 12px; padding: 6px 2px 18px; margin-bottom: 4px; border-bottom: 1px solid #2E323B; }
.brand-logo {
    width: 42px; height: 42px; border-radius: 13px; background: var(--grad);
    display: grid; place-items: center; box-shadow: 0 10px 22px rgba(59, 130, 246, 0.42);
}
.brand-name { font-family: 'DM Sans', sans-serif; font-weight: 800; font-size: 16.5px; color: #FFFFFF; line-height: 1.15; }
.brand-sub { font-size: 12px; color: #9EA4B0; }
.side-label { margin: 22px 0 4px; font-size: 10.5px; font-weight: 700; letter-spacing: 0.16em; text-transform: uppercase; color: #9EA4B0; }

/* ---------- Hero ---------- */
.hero {
    position: relative; overflow: hidden; border-radius: 24px; padding: 40px 42px; color: #FFFFFF;
    background:
        radial-gradient(circle at 1px 1px, rgba(255, 255, 255, 0.07) 1px, transparent 0) 0 0 / 22px 22px,
        radial-gradient(620px 280px at 92% -20%, rgba(56, 189, 248, 0.45), transparent 62%),
        radial-gradient(540px 300px at -6% 130%, rgba(245, 158, 11, 0.30), transparent 62%),
        linear-gradient(135deg, #15171B 0%, #1E3A8A 100%);
    box-shadow: 0 24px 50px rgba(16, 34, 79, 0.25);
}
.hero-eyebrow { font-size: 11.5px; font-weight: 700; letter-spacing: 0.22em; text-transform: uppercase; color: #9AD7FF; margin-bottom: 12px; }
.hero-title { font-family: 'DM Sans', sans-serif; font-weight: 800; font-size: clamp(30px, 3.4vw, 46px); line-height: 1.08; letter-spacing: -0.02em; margin-bottom: 12px; }
.hero-text { max-width: 740px; font-size: 15.5px; line-height: 1.65; color: #C9CDD6; }
.hero-badges { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 22px; }
.badge {
    padding: 6px 13px; border-radius: 999px; font-size: 12px; font-weight: 600; color: #12324A;
    background: rgba(255, 255, 255, 0.10); border: 1px solid rgba(255, 255, 255, 0.18);
    transition: background 160ms var(--ease), transform 160ms var(--ease);
}
.badge:hover { background: rgba(255, 255, 255, 0.20); transform: translateY(-2px); }

/* ---------- Section panels ---------- */
div[class*="st-key-sec_"] {
    --acc: #3B82F6;
    background: #262930;
    border: 1px solid var(--line);
    border-top: 4px solid var(--acc);
    border-radius: 20px;
    padding: 26px 30px 30px;
    margin-top: 22px;
    box-shadow: var(--shadow);
    transition: box-shadow 220ms var(--ease), transform 220ms var(--ease);
}
@supports (background: color-mix(in srgb, red 10%, #262930)) {
    div[class*="st-key-sec_"] { background: linear-gradient(180deg, color-mix(in srgb, var(--acc) 7%, #262930) 0, #262930 150px); }
}
div[class*="st-key-sec_"]:hover { box-shadow: var(--shadow-hover); }
.sec-head { display: flex; align-items: center; gap: 14px; margin-bottom: 2px; scroll-margin-top: 90px; }
.sec-badge {
    flex: 0 0 auto; width: 42px; height: 42px; border-radius: 12px; background: var(--acc); color: #FFFFFF;
    display: grid; place-items: center; font-family: 'DM Sans', sans-serif; font-weight: 800; font-size: 17px;
    box-shadow: 0 10px 20px -8px var(--acc);
}
.sec-eyebrow { font-size: 10.5px; font-weight: 700; letter-spacing: 0.16em; text-transform: uppercase; color: var(--acc); }
.sec-title { font-family: 'DM Sans', sans-serif; font-weight: 800; font-size: 23px; letter-spacing: -0.01em; color: var(--ink); line-height: 1.2; }
.sec-sub { font-size: 14px; color: var(--muted); margin: 8px 0 4px; line-height: 1.55; }
.subhead { font-family: 'DM Sans', sans-serif; font-weight: 700; font-size: 15px; color: var(--ink); margin: 8px 0 2px; }

.meta-row { display: flex; flex-wrap: wrap; gap: 8px; margin: 6px 0 2px; }
.meta-chip { font-size: 12.5px; color: var(--ink-2); background: var(--soft); border: 1px solid var(--line); border-radius: 999px; padding: 5px 12px; transition: all 160ms var(--ease); }
.meta-chip:hover { border-color: var(--brand-2); background: #1F2D4D; transform: translateY(-1px); }
.meta-chip b { color: var(--ink); }

/* ---------- Final score ---------- */
.final {
    --tier: #22D3EE;
    position: relative; overflow: hidden; display: grid; grid-template-columns: auto 1fr; gap: 30px; align-items: center;
    border-radius: 22px; padding: 30px 34px; color: #FFFFFF;
    background:
        radial-gradient(520px 260px at 0% 0%, color-mix(in srgb, var(--tier) 55%, transparent), transparent 62%),
        radial-gradient(circle at 1px 1px, rgba(255, 255, 255, 0.06) 1px, transparent 0) 0 0 / 22px 22px,
        linear-gradient(135deg, #15171B 0%, #1E3A8A 100%);
    box-shadow: 0 22px 46px rgba(10, 16, 34, 0.28);
}
.final-ring { width: 168px; height: 168px; border-radius: 50%; padding: 12px; box-sizing: border-box; box-shadow: 0 0 44px -6px var(--tier); }
.final-ring-in {
    width: 100%; height: 100%; border-radius: 50%; background: #15171B; display: grid; place-content: center; text-align: center;
}
.final-ring-in b { font-family: 'DM Sans', sans-serif; font-weight: 800; font-size: 54px; line-height: 1; color: #FFFFFF; }
.final-ring-in span { font-size: 13px; color: #9EA4B0; margin-top: 4px; }
.final-eyebrow { font-size: 11.5px; font-weight: 700; letter-spacing: 0.2em; text-transform: uppercase; color: #9AD7FF; }
.final-title { font-family: 'DM Sans', sans-serif; font-weight: 800; font-size: 32px; line-height: 1.15; margin: 6px 0 4px; display: flex; align-items: center; gap: 14px; flex-wrap: wrap; }
.grade { display: inline-grid; place-items: center; min-width: 46px; height: 46px; padding: 0 12px; border-radius: 14px; background: var(--tier); color: #FFFFFF; font-size: 26px; box-shadow: 0 10px 24px -8px var(--tier); }
.final-sub { color: #C9CDD6; font-size: 14.5px; }
.final-after {
    display: inline-flex; align-items: center; gap: 10px; margin-top: 14px; padding: 8px 14px; border-radius: 12px;
    background: rgba(255, 255, 255, 0.10); border: 1px solid rgba(255, 255, 255, 0.18); font-size: 13.5px; color: #E6E8EC;
}
.final-after b { font-family: 'DM Sans', sans-serif; font-size: 20px; color: #FFFFFF; }
.delta { font-weight: 700; font-size: 12.5px; padding: 2px 8px; border-radius: 999px; }
.delta.up { color: #052E16; background: #86EFAC; }
.delta.flat { color: #E6E8EC; background: #C9CDD6; }
.delta.down { color: #450A0A; background: #FCA5A5; }

.cat-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 12px; margin-top: 16px; }
div.cat-card {
    --c: #3B82F6; position: relative; display: block; text-decoration: none !important; color: var(--ink) !important;
    background: #262930; border: 1px solid var(--line); border-left: 4px solid var(--c); border-radius: 14px; padding: 12px 14px;
    transition: transform 180ms var(--ease), box-shadow 180ms var(--ease), border-color 180ms var(--ease);
}
div.cat-card:hover { transform: translateY(-4px); box-shadow: 0 16px 30px -10px var(--c); border-color: var(--c); }
.cat-name { font-size: 12px; font-weight: 700; color: var(--muted); letter-spacing: 0.04em; }
.cat-score { font-family: 'DM Sans', sans-serif; font-weight: 800; font-size: 26px; color: var(--ink); line-height: 1.15; }
.cat-score small { font-size: 12px; color: var(--muted); font-weight: 600; }
.cat-bar { height: 6px; border-radius: 999px; background: #343944; overflow: hidden; margin-top: 6px; }
.cat-bar span { display: block; height: 100%; border-radius: 999px; background: var(--c); }
.cat-foot { font-size: 11.5px; color: var(--muted); margin-top: 6px; }

.nav-row { display: flex; flex-wrap: wrap; gap: 8px; margin: 14px 0 2px; }
div.nav-chip {
    --c: #3B82F6; text-decoration: none !important; font-size: 12.5px; font-weight: 600; color: var(--ink-2) !important;
    background: #262930; border: 1px solid var(--line); border-radius: 999px; padding: 6px 13px;
    transition: all 160ms var(--ease);
}
div.nav-chip:hover { background: var(--c); border-color: var(--c); color: #FFFFFF !important; transform: translateY(-2px); box-shadow: 0 10px 20px -10px var(--c); }

.fix-list { display: grid; gap: 8px; margin-top: 8px; }
.fix {
    display: flex; gap: 12px; align-items: flex-start; padding: 11px 14px; border-radius: 12px; background: var(--soft);
    border: 1px solid var(--line); transition: all 160ms var(--ease);
}
.fix:hover { background: #262930; border-color: var(--brand-2); transform: translateX(4px); box-shadow: 0 8px 18px -10px rgba(59, 130, 246, 0.5); }
.fix .tag { flex: 0 0 auto; font-size: 10.5px; font-weight: 700; letter-spacing: 0.05em; text-transform: uppercase; border-radius: 6px; padding: 3px 8px; color: #FFFFFF; background: var(--c, #9EA4B0); }
.fix-title { font-weight: 600; font-size: 13.5px; color: var(--ink); }
.fix-detail { font-size: 12.5px; color: var(--muted); margin-top: 1px; line-height: 1.5; }

/* ---------- Category strip inside each audit panel ---------- */
.strip { display: flex; flex-wrap: wrap; align-items: center; gap: 14px; margin: 12px 0 6px; padding: 12px 16px; border-radius: 14px; background: var(--soft); border: 1px solid var(--line); }
.mini-ring { width: 54px; height: 54px; border-radius: 50%; padding: 6px; box-sizing: border-box; flex: 0 0 auto; }
.mini-ring-in { width: 100%; height: 100%; border-radius: 50%; background: var(--soft); display: grid; place-items: center; font-family: 'DM Sans', sans-serif; font-weight: 800; font-size: 14px; color: var(--ink); }
.strip-title { font-weight: 700; font-size: 14px; color: var(--ink); }
.strip-sub { font-size: 12.5px; color: var(--muted); }
.strip-pills { margin-left: auto; display: flex; gap: 8px; flex-wrap: wrap; }

/* ---------- Cards and KPIs ---------- */
.card { background: #262930; border: 1px solid var(--line); border-radius: var(--radius); padding: 18px 20px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.05); }
.kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 14px; margin-top: 6px; }
.kpi {
    position: relative; background: var(--soft); border: 1px solid var(--line); border-radius: var(--radius); padding: 16px 18px;
    transition: transform 180ms var(--ease), box-shadow 180ms var(--ease), border-color 180ms var(--ease), background 180ms var(--ease);
}
.kpi:hover { transform: translateY(-3px); background: #262930; border-color: var(--acc, var(--brand-2)); box-shadow: 0 16px 30px -14px rgba(15, 23, 42, 0.25); }
.kpi-label { font-size: 11px; font-weight: 700; letter-spacing: 0.08em; text-transform: uppercase; color: var(--muted); }
.kpi-value { font-family: 'DM Sans', sans-serif; font-weight: 800; font-size: 30px; line-height: 1.15; color: var(--ink); margin-top: 6px; }
.kpi-value.sm { font-size: 21px; }
.kpi-sub { font-size: 12.5px; color: var(--muted); margin-top: 2px; }

.dist { margin-top: 16px; }
.dist-bar { display: flex; height: 12px; border-radius: 999px; overflow: hidden; background: #343944; }
.seg.pass { background: #22D3EE; }
.seg.review { background: #FBBF24; }
.seg.manual { background: #9EA4B0; }
.seg.info { background: #38BDF8; }
.legend { display: flex; flex-wrap: wrap; gap: 18px; margin-top: 10px; font-size: 12.5px; color: var(--ink-2); }
.lg { display: inline-flex; align-items: center; gap: 6px; }
.dot { width: 9px; height: 9px; border-radius: 50%; display: inline-block; }
.dot.pass { background: #22D3EE; }
.dot.review { background: #FBBF24; }
.dot.manual { background: #9EA4B0; }
.dot.info { background: #38BDF8; }

/* ---------- Pills, chips, tooltips ---------- */
.pill { display: inline-flex; align-items: center; gap: 6px; padding: 3px 10px; border-radius: 999px; font-size: 11.5px; font-weight: 700; white-space: nowrap; transition: transform 140ms var(--ease); }
.pill:hover { transform: scale(1.06); }
.pill::before { content: ""; width: 6px; height: 6px; border-radius: 50%; background: currentColor; }
.pill.pass { color: #6EE7B7; background: #12352E; }
.pill.review { color: #FCD34D; background: #3A3017; }
.pill.manual { color: #B6BCC8; background: #2A2E37; }
.pill.info { color: #7DD3FC; background: #10324A; }
.chip-row { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 12px; }
.chip { font-size: 11.5px; font-weight: 600; padding: 4px 10px; border-radius: 8px; transition: transform 140ms var(--ease); }
.chip:hover { transform: translateY(-1px); }
.chip.ok { color: #6EE7B7; background: #12352E; }
.chip.no { color: #9EA4B0; background: #2A2E37; }
.chip.warn { color: #FCD34D; background: #3A3017; }
[data-tip] { position: relative; }
[data-tip]:hover::after {
    content: attr(data-tip); position: absolute; bottom: calc(100% + 8px); left: 50%; transform: translateX(-50%);
    background: #0F1115; color: #FFFFFF; font-size: 12px; font-weight: 500; letter-spacing: 0; text-transform: none;
    padding: 6px 10px; border-radius: 8px; white-space: nowrap; z-index: 60; box-shadow: 0 10px 24px rgba(15, 23, 42, 0.3);
}

/* ---------- Keyword detection ---------- */
.kw-primary {
    display: grid; grid-template-columns: 1.4fr 1fr; gap: 28px; align-items: center;
    background: linear-gradient(120deg, #262930 0%, #262930 70%); border: 1px solid #2B3C66; border-left: 5px solid var(--acc);
    border-radius: var(--radius); padding: 24px 28px; transition: box-shadow 200ms var(--ease), transform 200ms var(--ease);
}
.kw-primary:hover { box-shadow: 0 20px 36px -18px rgba(5, 150, 105, 0.55); transform: translateY(-2px); }
.eyebrow-sm { font-size: 11px; font-weight: 700; letter-spacing: 0.14em; text-transform: uppercase; color: var(--acc); }
.kw-name { font-family: 'DM Sans', sans-serif; font-weight: 800; font-size: 26px; line-height: 1.2; letter-spacing: -0.01em; color: var(--ink); margin-top: 6px; word-break: break-word; }
.kw-count b { font-family: 'DM Sans', sans-serif; font-weight: 800; font-size: 46px; color: var(--ink); }
.kw-count span { font-size: 14px; color: var(--muted); margin-left: 8px; }
.kw-foot { display: flex; align-items: center; gap: 10px; margin-top: 12px; }
.muted { color: var(--muted); font-size: 12.5px; }
.small { font-size: 12px; }
.bar { height: 9px; border-radius: 999px; background: #343944; overflow: hidden; margin-top: 8px; }
.bar span { display: block; height: 100%; border-radius: 999px; }
.bar span.pass { background: linear-gradient(90deg, #22D3EE, #14B8A6); }
.bar span.review { background: linear-gradient(90deg, #FBBF24, #38BDF8); }
.kw-summary { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; margin: 2px 0 10px; }
.kw-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(255px, 1fr)); gap: 14px; }
.kw-card { background: var(--soft); border: 1px solid var(--line); border-radius: var(--radius); padding: 16px 18px; transition: all 180ms var(--ease); }
.kw-card:hover { transform: translateY(-3px); background: #262930; border-color: var(--acc); box-shadow: 0 16px 30px -14px rgba(15, 23, 42, 0.28); }
.kw-card-top { display: flex; justify-content: space-between; align-items: flex-start; gap: 10px; }
.kw-card-name { font-weight: 700; font-size: 14.5px; color: var(--ink); line-height: 1.35; word-break: break-word; }
.kw-card-count { margin-top: 10px; }
.kw-card-count b { font-family: 'DM Sans', sans-serif; font-weight: 800; font-size: 26px; color: var(--ink); }
.kw-card-count span { font-size: 12.5px; color: var(--muted); margin-left: 6px; }

/* ---------- Check lists and outline ---------- */
.crow { display: flex; gap: 12px; align-items: flex-start; padding: 12px 10px; margin: 0 -10px; border-bottom: 1px solid var(--line-2); border-radius: 10px; transition: background 140ms var(--ease), padding-left 140ms var(--ease); }
.crow:hover { background: var(--soft); padding-left: 16px; }
.crow:last-child { border-bottom: 0; }
.crow .pill { margin-top: 2px; min-width: 70px; justify-content: center; }
.ctitle { font-weight: 600; font-size: 14px; color: var(--ink); display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
.prio-tag { font-size: 10px; font-weight: 700; letter-spacing: 0.06em; text-transform: uppercase; padding: 2px 7px; border-radius: 6px; }
.prio-tag.high { color: #FCA5A5; background: #4A2328; }
.prio-tag.medium { color: #FCD34D; background: #3F3519; }
.prio-tag.low { color: #B6BCC8; background: #3A3E48; }
.cdetail { font-size: 13px; color: var(--muted); margin-top: 2px; line-height: 1.5; }
.outline { max-height: 470px; overflow: auto; padding-top: 10px; padding-bottom: 10px; }
.ol { display: flex; gap: 10px; align-items: baseline; padding: 7px 8px; border-bottom: 1px dashed var(--line); font-size: 14px; color: var(--ink-2); border-radius: 8px; transition: background 140ms var(--ease); }
.ol:hover { background: var(--soft); }
.ol.l2 { padding-left: 24px; }
.ol.l3 { padding-left: 40px; }
.ol.l4, .ol.l5, .ol.l6 { padding-left: 56px; }
.lvl { flex: 0 0 auto; font-size: 10.5px; font-weight: 700; color: var(--acc); background: #1F2D4D; border-radius: 6px; padding: 2px 6px; }
.example { font-size: 13px; color: var(--ink-2); background: var(--soft); border: 1px solid var(--line); border-left: 4px solid var(--acc); border-radius: 10px; padding: 9px 13px; margin: 6px 0; line-height: 1.55; transition: transform 140ms var(--ease); }
.example:hover { transform: translateX(4px); }
.example b { color: var(--acc); font-size: 11px; letter-spacing: 0.06em; text-transform: uppercase; margin-right: 8px; }
.example mark { background: #5A4A12; color: #FDE68A; border-radius: 3px; padding: 0 2px; }

/* ---------- Tables ---------- */
.rt-wrap { background: #262930; border: 1px solid var(--line); border-radius: var(--radius); overflow: auto; max-height: 620px; }
.rt { width: 100%; border-collapse: separate; border-spacing: 0; font-size: 13.5px; }
.rt th { position: sticky; top: 0; z-index: 1; background: var(--soft); text-align: left; font-size: 11px; letter-spacing: 0.08em; text-transform: uppercase; color: var(--muted); padding: 12px 14px; border-bottom: 1px solid var(--line); }
.rt td { padding: 12px 14px; border-bottom: 1px solid var(--line-2); vertical-align: top; color: var(--ink-2); line-height: 1.5; transition: background 120ms var(--ease); }
.rt tr:hover td { background: #1F2D4D; }
.rt td.strong { font-weight: 600; color: var(--ink); }
.cat { font-size: 11.5px; font-weight: 600; color: var(--brand); background: #1F2D4D; border-radius: 7px; padding: 3px 8px; white-space: nowrap; }
.prio { font-size: 12.5px; font-weight: 600; }
.prio.high { color: #FCA5A5; }
.prio.medium { color: #FCD34D; }
.prio.low { color: #B6BCC8; }

/* ---------- Landing ---------- */
.steps { display: grid; grid-template-columns: repeat(auto-fit, minmax(230px, 1fr)); gap: 14px; }
.step { background: var(--soft); border: 1px solid var(--line); border-radius: var(--radius); padding: 20px 22px; transition: all 180ms var(--ease); }
.step:hover { transform: translateY(-4px); background: #262930; border-color: var(--brand-2); box-shadow: 0 18px 32px -16px rgba(59, 130, 246, 0.45); }
.step-num { width: 30px; height: 30px; border-radius: 9px; display: grid; place-items: center; color: #FFFFFF; font-weight: 800; font-size: 14px; background: var(--grad); }
.step-title { font-weight: 700; font-size: 15.5px; color: var(--ink); margin-top: 12px; }
.step-text { font-size: 13.5px; color: var(--muted); margin-top: 4px; line-height: 1.55; }
.feat-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(250px, 1fr)); gap: 14px; }
.feat { display: flex; gap: 14px; background: var(--soft); border: 1px solid var(--line); border-radius: var(--radius); padding: 16px 18px; transition: all 180ms var(--ease); }
.feat:hover { transform: translateY(-3px); background: #262930; border-color: var(--cyan); box-shadow: 0 16px 28px -16px rgba(56, 189, 248, 0.55); }
.feat-icon { flex: 0 0 auto; width: 38px; height: 38px; border-radius: 11px; background: #12324A; display: grid; place-items: center; font-size: 18px; }
.feat-title { font-weight: 700; font-size: 14.5px; color: var(--ink); }
.feat-text { font-size: 13px; color: var(--muted); margin-top: 2px; line-height: 1.5; }
.callout { display: flex; align-items: center; gap: 12px; background: #1F2D4D; border: 1px solid #27407A; color: #BFD7FF; border-radius: 14px; padding: 14px 18px; font-size: 14px; font-weight: 500; }

/* ---------- Images ---------- */
.img-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(225px, 1fr)); gap: 14px; }
.img-card { background: #262930; border: 1px solid var(--line); border-radius: var(--radius); overflow: hidden; transition: all 200ms var(--ease); }
.img-card:hover { transform: translateY(-4px); border-color: var(--acc); box-shadow: 0 20px 36px -18px rgba(234, 88, 12, 0.5); }
.img-thumb { display: block; width: 100%; height: 150px; object-fit: cover; background: #2A2E37; transition: transform 300ms var(--ease); }
.img-card:hover .img-thumb { transform: scale(1.04); }
.img-card { overflow: hidden; }
.img-thumb.ph { display: grid; place-items: center; text-align: center; font-size: 12px; color: var(--muted); line-height: 1.5; }
.img-body { padding: 12px 14px 14px; background: #262930; position: relative; }
.img-section { font-size: 11px; font-weight: 700; letter-spacing: 0.06em; text-transform: uppercase; color: var(--acc); }
.img-alt { font-size: 13px; color: var(--ink-2); margin-top: 6px; line-height: 1.45; word-break: break-word; }
.img-alt.none { color: #FCD34D; font-style: italic; }
.img-meta { font-size: 12px; color: var(--muted); margin-top: 8px; }

/* ---------- Article preview (mirrors the exported document: Nunito, 1.5 line spacing) ---------- */
.preview { font-family: 'Nunito', system-ui, sans-serif; background: #262930; border: 1px solid var(--line); border-radius: var(--radius); padding: 32px 38px; max-height: 760px; overflow: auto; color: #E6E8EC; line-height: 1.5; }
.pv-h { display: flex; gap: 10px; align-items: baseline; font-family: 'Nunito', sans-serif; font-weight: 800; color: var(--ink); line-height: 1.5; margin: 18px 0 4px; }
.pv-h1 { font-size: 28px; margin-top: 2px; }
.pv-h2 { font-size: 21px; }
.pv-h3 { font-size: 17px; }
.pv-h4 { font-size: 15px; }
.pv-p { font-size: 15.5px; line-height: 1.5; margin: 0 0 10px; }
.pv-fig { margin: 14px 0; }
.pv-fig img { display: block; max-width: 100%; max-height: 340px; border-radius: 12px; border: 1px solid var(--line); }
.pv-cap { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-top: 8px; font-size: 12.5px; color: var(--muted); }
.pv-tbl { border-collapse: collapse; margin: 14px 0; font-size: 13.5px; width: 100%; }
.pv-tbl th, .pv-tbl td { border: 1px solid var(--line); padding: 8px 12px; text-align: left; vertical-align: top; line-height: 1.5; }
.pv-tbl th { background: var(--soft); color: var(--ink); }
mark.hl-p { background: #27407A; color: #BFD7FF; border-radius: 4px; padding: 0 3px; }
mark.hl-s { background: #0E4A5C; color: #A5F3FC; border-radius: 4px; padding: 0 3px; }
mark.ins { background: #1E3A8A; color: #BFDBFE; font-weight: 600; border-radius: 4px; padding: 0 3px; }
.legend-inline { display: flex; gap: 10px; flex-wrap: wrap; margin: 2px 0 10px; }
.tables-grid { display: grid; gap: 16px; }
.tbl-card { background: #262930; border: 1px solid var(--line); border-radius: var(--radius); padding: 14px 16px; overflow: auto; transition: box-shadow 180ms var(--ease); }
.tbl-card:hover { box-shadow: 0 16px 30px -16px rgba(225, 29, 72, 0.4); }

/* ---------- Optimizer and notes ---------- */
.opt-ctx { font-size: 13.5px; line-height: 1.65; color: var(--ink-2); background: var(--soft); border: 1px solid var(--line); border-radius: 10px; padding: 10px 14px; margin: 2px 0 6px; }
.opt-ctx del { background:#4A2328; color:#FF9A9A; text-decoration:line-through; border-radius:4px; padding:0 2px; }
.note { border-radius: 12px; padding: 11px 15px; font-size: 13.5px; line-height: 1.55; margin: 2px 0; }
.note.warn { background: #3A3017; border: 1px solid #5A4A12; color: #FCD34D; }
.note.info { background: #10324A; border: 1px solid #1F5A80; color: #7DD3FC; }
.note.good { background: #12352E; border: 1px solid #0E4A5C; color: #6EE7B7; }

/* ---------- Streamlit widgets: hover and press effects ---------- */
.stButton > button, .stDownloadButton > button {
    border-radius: 12px; min-height: 44px; font-weight: 600;
    transition: transform 180ms var(--ease), box-shadow 180ms var(--ease), background 180ms var(--ease), border-color 180ms var(--ease), color 180ms var(--ease);
}
.stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"], [data-testid="stBaseButton-primary"] {
    background: var(--grad); border: 0; color: #FFFFFF; background-size: 140% 100%; background-position: 0% 0;
}
.stButton > button[kind="primary"]:hover, .stDownloadButton > button[kind="primary"]:hover, [data-testid="stBaseButton-primary"]:hover {
    transform: translateY(-3px); background-position: 100% 0; box-shadow: 0 16px 28px -10px rgba(59, 130, 246, 0.65); color: #FFFFFF;
}
.stButton > button[kind="secondary"], .stDownloadButton > button[kind="secondary"], [data-testid="stBaseButton-secondary"] {
    background: #262930; border: 1px solid var(--line); color: var(--ink);
}
.stButton > button[kind="secondary"]:hover, .stDownloadButton > button[kind="secondary"]:hover, [data-testid="stBaseButton-secondary"]:hover {
    transform: translateY(-3px); border-color: var(--brand-2); color: var(--brand); background: #1F2D4D; box-shadow: 0 14px 24px -12px rgba(59, 130, 246, 0.45);
}
.stButton > button:active, .stDownloadButton > button:active { transform: translateY(0) scale(0.98); box-shadow: none; }
button[data-baseweb="tab"] { font-weight: 600; transition: color 140ms var(--ease), background 140ms var(--ease); border-radius: 8px 8px 0 0; }
button[data-baseweb="tab"]:hover { background: #1F2D4D; color: var(--brand); }
[data-baseweb="tab-list"] { gap: 8px; }
div[data-testid="stAlert"] { border-radius: 12px; }
[data-testid="stExpander"] { background: #262930; border: 1px solid var(--line); border-radius: 14px; transition: border-color 160ms var(--ease), box-shadow 160ms var(--ease); }
[data-testid="stExpander"]:hover { border-color: var(--brand-2); box-shadow: 0 10px 22px -14px rgba(59, 130, 246, 0.5); }
[data-testid="stExpander"] summary p { font-weight: 600; }
[data-testid="stRadio"] label:hover, [data-testid="stCheckbox"] label:hover { opacity: 0.85; }
div[class*="st-key-sec_"] [data-testid="stVerticalBlockBorderWrapper"] { border-radius: 14px; transition: border-color 160ms var(--ease); }
div[class*="st-key-sec_"] [data-testid="stVerticalBlockBorderWrapper"]:hover { border-color: var(--brand-2); }

@media (max-width: 900px) {
    .kw-primary { grid-template-columns: 1fr; gap: 16px; }
    .final { grid-template-columns: 1fr; padding: 24px 20px; justify-items: start; }
    .hero { padding: 28px 22px; border-radius: 18px; }
    div[class*="st-key-sec_"] { padding: 20px 18px 22px; }
}
@media (prefers-reduced-motion: reduce) {
    * { transition: none !important; scroll-behavior: auto !important; }
}

/* ---------- Tool layout: toolbar, tab bar, status bar ---------- */
.toolbar { display: flex; align-items: center; gap: 12px; flex-wrap: wrap; background: #262930; border: 1px solid var(--line); border-radius: 16px; padding: 10px 16px; box-shadow: var(--shadow); margin-bottom: 14px; }
.tb-logo { width: 34px; height: 34px; border-radius: 10px; background: var(--grad); box-shadow: 0 8px 18px -6px rgba(56, 189, 248, 0.55); }
.tb-name { font-weight: 800; font-size: 15px; color: var(--ink); }
.tb-sep { width: 1px; height: 24px; background: var(--line); }
.tb-chip { font-size: 12.5px; color: var(--ink-2); background: #20232A; border: 1px solid var(--line); border-radius: 9px; padding: 6px 12px; transition: all 160ms var(--ease); }
.tb-chip:hover { border-color: var(--brand-2); transform: translateY(-1px); }
.tb-chip.k { background: #1F2D4D; border-color: #27407A; color: #93C5FD; font-weight: 600; }
.tb-grow { flex: 1; }
.tb-score { font-weight: 800; font-size: 13px; color: #FFFFFF; background: var(--grad); border-radius: 10px; padding: 7px 14px; }
[data-baseweb="tab-list"] { gap: 4px; overflow-x: auto; }
div[class*="st-key-hide_"] { display: none !important; }
.st-key-toolnav { position: sticky; top: 3.4rem; z-index: 30; background: rgba(38, 41, 48, 0.95); backdrop-filter: blur(8px); border: 1px solid var(--line); border-radius: 16px; padding: 6px; box-shadow: var(--shadow); }
.st-key-toolnav [role="radiogroup"] { gap: 4px; flex-wrap: wrap; }
.st-key-toolnav [data-testid="stWidgetLabel"] { display: none; }
.statusbar { padding-left: 330px; }
.st-key-toolnav label[data-testid="stRadioOption"] { margin: 0; padding: 8px 14px; border-radius: 11px; cursor: pointer; transition: all 160ms var(--ease); }
.st-key-toolnav label[data-testid="stRadioOption"] > div > div:first-child { display: none; }
.st-key-toolnav label[data-testid="stRadioOption"] p { font-weight: 600; font-size: 13.5px; color: var(--ink-2); }
.st-key-toolnav label[data-testid="stRadioOption"]:hover { background: #1F2D4D; transform: translateY(-1px); }
.st-key-toolnav label[data-selected="true"] { background: var(--grad); box-shadow: 0 10px 20px -10px #38BDF8; }
.st-key-toolnav label[data-selected="true"] p { color: #FFFFFF; }
[data-baseweb="tab-highlight"], [data-baseweb="tab-border"] { display: none !important; }
button[data-baseweb="tab"] { border-radius: 11px; padding: 8px 14px; height: auto; }
button[data-baseweb="tab"][aria-selected="true"] { background: var(--grad); }
button[data-baseweb="tab"][aria-selected="true"] p { color: #FFFFFF !important; }
button[data-baseweb="tab"]:hover { transform: translateY(-1px); }
.statusbar { position: fixed; left: 0; right: 0; bottom: 0; height: 30px; z-index: 999990; background: #15171B; color: #9EA4B0; display: flex; align-items: center; gap: 22px; padding: 0 18px; font-size: 12px; }
.statusbar b { color: #FFFFFF; }
.sb-dot { display: inline-block; width: 8px; height: 8px; border-radius: 50%; background: #34D399; margin-right: 6px; }
.sb-grow { margin-left: auto; }
.block-container { padding-bottom: 5rem; }
[data-testid="stSidebar"] > div:first-child { padding-bottom: 3rem; }
.tile-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 12px; }
.tile { background: #262930; border: 1px solid var(--line); border-top: 4px solid var(--c); border-radius: 15px; padding: 14px 15px; transition: all 180ms var(--ease); }
.tile:hover { transform: translateY(-4px); box-shadow: 0 18px 32px -16px var(--c); }
.tile .ic { width: 34px; height: 34px; border-radius: 10px; background: var(--c); color: #FFFFFF; display: grid; place-items: center; font-weight: 800; margin-bottom: 8px; }
.tile b { font-size: 14px; color: var(--ink); }
.tile .d { font-size: 12.5px; color: var(--muted); margin-top: 3px; line-height: 1.45; }

/* ---------- New homepage ---------- */
.hero2 { display: grid; grid-template-columns: 1.05fr 1fr; gap: 44px; align-items: center; padding: 18px 4px 26px; }
.hero2-chip { display: inline-block; padding: 6px 14px; border-radius: 999px; background: #1F2D4D; color: #93C5FD; font-weight: 700; font-size: 13px; }
.hero2 h1 { font-size: 52px; line-height: 1.05; letter-spacing: -0.03em; margin: 18px 0 16px; color: var(--ink); font-weight: 800; padding: 0; }
.hero2 h1 em { font-style: normal; background: linear-gradient(110deg, #3B82F6, #38BDF8); -webkit-background-clip: text; background-clip: text; color: transparent; }
.hero2 p { font-size: 17.5px; line-height: 1.6; color: var(--muted); max-width: 520px; margin: 0 0 24px; }
.hero2-cta { display: flex; gap: 14px; align-items: center; flex-wrap: wrap; }
.hero2-btn { display: inline-block; padding: 13px 24px; border-radius: 12px; font-weight: 700; color: #FFFFFF; background: linear-gradient(110deg, #2F6BFF, #38BDF8); box-shadow: 0 12px 28px rgba(59, 130, 246, 0.35); }
.hero2-hint { color: var(--muted); font-size: 14px; }
.hero2-ticks { display: flex; gap: 24px; margin-top: 26px; color: var(--muted); font-size: 14px; flex-wrap: wrap; }
.hero2-win { background: #262930; border: 1px solid var(--line); border-radius: 20px; padding: 24px 26px; box-shadow: 0 30px 70px rgba(0, 0, 0, 0.5); transform: rotate(1.5deg); transition: transform 240ms var(--ease); }
.hero2-win:hover { transform: rotate(0deg) translateY(-4px); }
.hero2-win p { font-family: Georgia, serif; line-height: 1.8; font-size: 15px; margin: 0 0 10px; color: var(--ink); max-width: none; }
.hero2-win ins { background: #1E3A8A; color: #BFDBFE; text-decoration: none; font-weight: 700; border-radius: 5px; padding: 0 4px; }
.hero2-win del { background: #4A2328; color: #FF9A9A; border-radius: 5px; padding: 0 4px; }
.hero2-dots { display: flex; gap: 7px; align-items: center; margin-bottom: 16px; }
.hero2-dots i { width: 11px; height: 11px; border-radius: 50%; background: #F08A7E; }
.hero2-dots i:nth-child(2) { background: #F2C66D; } .hero2-dots i:nth-child(3) { background: #8ACB9E; }
.hero2-dots span { margin-left: 10px; color: var(--muted); font-size: 12px; }
.hero2-chips { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 14px; }
.hero2-chips span { padding: 6px 14px; border-radius: 999px; font-weight: 700; font-size: 13px; }
.hero2-chips .ok { background: #1E3A8A; color: #BFDBFE; } .hero2-chips .wn { background: #3A3017; color: #FCD34D; }
.hero2-label { font-weight: 800; font-size: 13px; letter-spacing: 0.1em; color: var(--muted); margin: 8px 0 12px; }
@media (max-width: 900px) { .hero2 { grid-template-columns: 1fr; } .hero2 h1 { font-size: 38px; } }

[data-testid="stAlert"] { background: rgba(30, 58, 138, 0.35) !important; border: 1px solid #27407A !important; border-radius: 12px; }
[data-testid="stAlert"] p, [data-testid="stAlert"] div { color: #BFDBFE !important; }

/* ---------- Typing boxes: deep dark, white text, clear border (independent of the Streamlit theme) ---------- */
:root { color-scheme: dark; }
[data-baseweb="input"], [data-baseweb="base-input"], [data-baseweb="textarea"], [data-baseweb="select"] > div,
[data-testid="stTextInputRootElement"], [data-testid="stTextAreaRootElement"], [data-testid="stNumberInputContainer"],
[data-testid="stSelectbox"] div:has(> input), [data-testid="stMultiSelect"] div:has(> input), [data-testid="stDateInputField"] {
    background: #12141A !important; border: 1px solid #4B5563 !important; border-radius: 10px !important;
}
[data-baseweb="base-input"] { border: 0 !important; }
input, textarea, [data-baseweb="select"] input, [data-baseweb="select"] div[value], [data-baseweb="select"] span {
    background: transparent !important; color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important; caret-color: #60A5FA !important;
}
input::placeholder, textarea::placeholder { color: #9AA1AE !important; -webkit-text-fill-color: #9AA1AE !important; opacity: 1 !important; }
[data-baseweb="input"]:focus-within, [data-baseweb="textarea"]:focus-within, [data-baseweb="select"] > div:focus-within,
[data-testid="stTextInputRootElement"]:focus-within, [data-testid="stTextAreaRootElement"]:focus-within,
[data-testid="stNumberInputContainer"]:focus-within, [data-testid="stSelectbox"] div:has(> input):focus-within {
    border-color: #3B82F6 !important; box-shadow: 0 0 0 3px rgba(59, 130, 246, 0.30) !important;
}
[data-testid="stNumberInput"] button { background: #1B1E25 !important; color: #E6E8EC !important; border-color: #4B5563 !important; }
[data-baseweb="popover"] ul, [data-baseweb="menu"], [data-testid="stSelectboxVirtualDropdown"], ul[role="listbox"] { background: #1B1E25 !important; }
[data-baseweb="popover"] li, [data-baseweb="menu"] li, ul[role="listbox"] li, [role="option"] { color: #FFFFFF !important; background: transparent !important; }
[data-baseweb="popover"] li:hover, [data-baseweb="menu"] li:hover, [role="option"]:hover { background: #1F2D4D !important; }
[data-testid="stWidgetLabel"], [data-testid="stWidgetLabel"] p, [data-testid="stWidgetLabel"] label, [data-testid="stWidgetLabel"] span { color: #E6E8EC !important; }
/* radio and checkbox use the blue accent, not the default red */
[data-baseweb="radio"] input:checked + div, [data-baseweb="checkbox"] input:checked + span, [data-baseweb="checkbox"] [aria-checked="true"] > span:first-child { background-color: #3B82F6 !important; border-color: #3B82F6 !important; }
[data-testid="stCheckbox"] label[data-selected="true"] > div:first-of-type { background: #3B82F6 !important; border-color: #3B82F6 !important; }
[data-testid="stRadioOption"][data-selected="true"] > div:first-of-type { background: #3B82F6 !important; border-color: #3B82F6 !important; }
</style>
"""

st.markdown(CUSTOM_CSS, unsafe_allow_html=True)
st.markdown(
    "<style>" + "".join(f"div.st-key-sec_{name}{{--acc:{color};}}" for name, color in ACCENTS.items()) + "</style>",
    unsafe_allow_html=True,
)


# -------------------- HTML HELPERS --------------------
def esc(value):
    """
    Escape text for HTML. '$' is escaped so Markdown never treats it as math, and line breaks
    become <br> so every HTML fragment stays on one line (blank lines would break Markdown HTML blocks).
    """
    text = html.escape(str(value), quote=True).replace("$", "&#36;")
    return text.replace("\r\n", "<br>").replace("\r", "<br>").replace("\n", "<br>")


def pill(status):
    return f'<span class="pill {status.lower()}">{esc(status.title())}</span>'


def chip(ok, text):
    return f'<span class="chip {"ok" if ok else "no"}">{"✓" if ok else "✗"} {esc(text)}</span>'


def progress_bar(count, target, status):
    pct = 100 if target <= 0 else min(100, round(count / target * 100))
    tone = "pass" if status == "PASS" else "review"
    return f'<div class="bar"><span class="{tone}" style="width:{pct}%"></span></div>'


def panel(name):
    """A separate, colour-accented card for one section (styled through the st-key-sec_<name> class)."""
    try:
        return st.container(key=f"sec_{name}")
    except TypeError:  # very old Streamlit without container keys
        return st.container()


def kpi(label, value, sub="", small=False):
    return (
        '<div class="kpi">'
        f'<div class="kpi-label">{esc(label)}</div>'
        f'<div class="kpi-value{" sm" if small else ""}">{esc(value)}</div>'
        f'<div class="kpi-sub">{esc(sub)}</div>'
        "</div>"
    )


def score_card(score, passed, scored):
    if score >= 80:
        color, label = "#22D3EE", "Strong"
    elif score >= 55:
        color, label = "#FBBF24", "Needs polish"
    else:
        color, label = "#F87171", "Needs work"
    return (
        '<div class="kpi score">'
        f'<div class="ring" style="background:conic-gradient({color} {score}%, #343944 0)">'
        f'<div class="ring-in">{score}</div></div>'
        "<div>"
        '<div class="kpi-label">Checklist score</div>'
        f'<div class="kpi-value sm">{label}</div>'
        f'<div class="kpi-sub">{passed} of {scored} checks passed</div>'
        "</div></div>"
    )


def status_distribution(results):
    counts = Counter(r["Status"] for r in results)
    total = len(results) or 1
    order = [("PASS", "Passed"), ("REVIEW", "Needs review"), ("MANUAL", "Manual check"), ("INFO", "Info")]
    segments = "".join(
        f'<span class="seg {key.lower()}" style="width:{counts[key] / total * 100:.2f}%"></span>'
        for key, _ in order
        if counts.get(key)
    )
    legend = "".join(
        f'<span class="lg"><i class="dot {key.lower()}"></i>{label} <b>{counts.get(key, 0)}</b></span>'
        for key, label in order
    )
    return f'<div class="dist"><div class="dist-bar">{segments}</div><div class="legend">{legend}</div></div>'


def render_primary(p):
    chips = "".join([
        chip(p["in_h1"], "In H1"),
        chip(p["in_intro"], f"In first {INTRO_WORDS} words"),
        chip(p["h2_hits"] > 0, f"H2 mentions: {p['h2_hits']}"),
    ])
    warning = '<span class="pill review">High density</span>' if p["density"] > 3 else ""
    return (
        '<div class="kw-primary">'
        '<div class="kw-main">'
        '<div class="eyebrow-sm">Primary keyword</div>'
        f'<div class="kw-name">{esc(p["keyword"])}</div>'
        f'<div class="chip-row">{chips}</div>'
        "</div>"
        '<div class="kw-side">'
        f'<div class="kw-count"><b>{p["count"]}</b><span>/ {p["target"]} required</span></div>'
        f'{progress_bar(p["count"], p["target"], p["status"])}'
        f'<div class="kw-foot">{pill(p["status"])}{warning}'
        f'<span class="muted">Density {p["density"]:.2f}%</span></div>'
        "</div>"
        "</div>"
    )


def render_secondary_card(s):
    return (
        '<div class="kw-card">'
        '<div class="kw-card-top">'
        f'<div class="kw-card-name">{esc(s["keyword"])}</div>{pill(s["status"])}'
        "</div>"
        f'<div class="kw-card-count"><b>{s["count"]}</b><span>/ {s["target"]} required</span></div>'
        f'{progress_bar(s["count"], s["target"], s["status"])}'
        f'<div class="chip-row">{chip(s["in_heading"], "In heading")}{chip(s["in_intro"], "In intro")}</div>'
        "</div>"
    )


def render_outline(outline, limit=80):
    if not outline:
        return (
            '<div class="card"><div class="muted">No headings detected. Word headings must use the '
            "Heading 1 / Heading 2 styles; text files can use # or H1: prefixes.</div></div>"
        )
    items = "".join(
        f'<div class="ol l{min(level, 6)}"><span class="lvl">H{level}</span><span>{esc(text)}</span></div>'
        for level, text in outline[:limit]
    )
    more = ""
    if len(outline) > limit:
        more = f'<div class="muted small" style="padding-top:8px">+ {len(outline) - limit} more headings</div>'
    return f'<div class="card outline">{items}{more}</div>'


def render_results_table(rows):
    head = (
        "<thead><tr><th>Category</th><th>Check</th><th>Status</th>"
        "<th>Details</th><th>Priority</th></tr></thead>"
    )
    body_rows = "".join(
        "<tr>"
        f'<td><span class="cat">{esc(r["Category"])}</span></td>'
        f'<td class="strong">{esc(r["Check"])}</td>'
        f'<td>{pill(r["Status"])}</td>'
        f'<td>{esc(r["Details"])}</td>'
        f'<td><span class="prio {r["Priority"].lower()}">{esc(r["Priority"])}</span></td>'
        "</tr>"
        for r in rows
    )
    return f'<div class="rt-wrap"><table class="rt">{head}<tbody>{body_rows}</tbody></table></div>'


def section(title, subtitle="", eyebrow="", accent="#6366F1", number="", anchor=""):
    badge = f'<div class="sec-badge">{esc(number)}</div>' if number else ""
    eyebrow_html = f'<div class="sec-eyebrow">{esc(eyebrow)}</div>' if eyebrow else ""
    anchor_attr = f' id="sec-{esc(anchor)}"' if anchor else ""
    head = (
        f'<div class="sec-head"{anchor_attr} style="--acc:{accent}">{badge}'
        f'<div>{eyebrow_html}<div class="sec-title">{esc(title)}</div></div></div>'
    )
    sub = f'<div class="sec-sub">{esc(subtitle)}</div>' if subtitle else ""
    st.markdown(head + sub, unsafe_allow_html=True)


NAV_ITEMS = [
    ("content", "Content"), ("keywords", "Keywords"), ("headings", "Headings"), ("faqs", "FAQs"),
    ("tables", "Tables"), ("images", "Images"), ("grammar", "Grammar"), ("bonuses", "Bonuses"), ("editorial", "Editorial"),
    ("optimizer", "Optimizer"), ("insert", "Insert"), ("checklist", "Checklist"), ("export", "Export"),
]


def render_final(audit, after=None):
    grade, score = audit["grade"], audit["score"]
    ring = (
        f'<div class="final-ring" style="background:conic-gradient({grade["color"]} {score}%, rgba(255,255,255,0.14) 0)">'
        f'<div class="final-ring-in"><b>{score}</b><span>out of 100</span></div></div>'
    )
    after_html = ""
    if after is not None:
        delta = after - score
        tone = "up" if delta > 0 else ("down" if delta < 0 else "flat")
        sign = "+" if delta > 0 else ""
        after_html = (
            f'<div class="final-after">After optimization and edits <b>{after}</b>'
            f'<span class="delta {tone}">{sign}{delta}</span></div>'
        )
    review = audit["scored"] - audit["passed"]
    return (
        f'<div class="final" style="--tier:{grade["color"]}">{ring}<div>'
        '<div class="final-eyebrow">Final SEO score</div>'
        f'<div class="final-title">{esc(grade["label"])}<span class="grade">{grade["letter"]}</span></div>'
        f'<div class="final-sub">{audit["passed"]} of {audit["scored"]} weighted checks passed · '
        f'{review} to review · priority checks count more than minor ones</div>'
        f'{after_html}</div></div>'
    )


def render_category_cards(audit):
    cards = []
    for cat in audit["categories"]:
        color = ACCENTS[cat["key"]]
        if cat["score"] is None:
            body = (
                f'<div class="cat-name">{esc(cat["name"])}</div><div class="cat-score">–</div>'
                '<div class="cat-bar"><span style="width:0"></span></div><div class="cat-foot">Not applicable</div>'
            )
        else:
            body = (
                f'<div class="cat-name">{esc(cat["name"])}</div>'
                f'<div class="cat-score">{cat["score"]}<small>/100</small></div>'
                f'<div class="cat-bar"><span style="width:{cat["score"]}%"></span></div>'
                f'<div class="cat-foot">{cat["passed"]} of {cat["scored"]} passed</div>'
            )
        cards.append(f'<div class="cat-card" style="--c:{color}">{body}</div>')
    return '<div class="cat-grid">' + "".join(cards) + "</div>"


def render_nav():
    chips = "".join(
        f'<a class="nav-chip" href="#sec-{key}" style="--c:{ACCENTS[key]}">{esc(label)}</a>' for key, label in NAV_ITEMS
    )
    return f'<div class="nav-row">{chips}</div>'


def render_fixes(fixes):
    if not fixes:
        return '<div class="note good">No open fixes. Every weighted check passes.</div>'
    rows = "".join(
        f'<div class="fix"><span class="tag" style="--c:{ACCENTS.get(f["key"], "#9EA4B0")}">{esc(f["category"])}</span>'
        f'<div><div class="fix-title">{esc(f["title"])}'
        + (' <span class="chip ok">Auto-fix available</span>' if f["auto"] else "")
        + f'</div><div class="fix-detail">{esc(f["detail"])}</div></div></div>'
        for f in fixes
    )
    return f'<div class="subhead" style="margin-top:18px">Priority fixes</div><div class="fix-list">{rows}</div>'


def render_strip(audit, name, subtitle):
    cat = next(c for c in audit["categories"] if c["name"] == name)
    if cat["score"] is None:
        ring = '<div class="mini-ring" style="background:#343944"><div class="mini-ring-in">–</div></div>'
        pills = '<span class="pill manual">Not applicable</span>'
    else:
        color = grade_for(cat["score"])["color"]
        ring = (
            f'<div class="mini-ring" style="background:conic-gradient({color} {cat["score"]}%, #343944 0)">'
            f'<div class="mini-ring-in">{cat["score"]}</div></div>'
        )
        pills = f'<span class="pill pass">{cat["passed"]} passed</span>'
        if cat["review"]:
            pills += f'<span class="pill review">{cat["review"]} to review</span>'
    return (
        f'<div class="strip">{ring}<div><div class="strip-title">{esc(name)} score</div>'
        f'<div class="strip-sub">{esc(subtitle)}</div></div><div class="strip-pills">{pills}</div></div>'
    )


def render_check_list(rows):
    if not rows:
        return '<div class="card"><div class="muted">No checks apply here.</div></div>'
    items = "".join(
        '<div class="crow">'
        f'{pill(r["Status"])}'
        f'<div><div class="ctitle">{esc(r["Check"])}'
        f'<span class="prio-tag {r["Priority"].lower()}">{esc(r["Priority"])}</span></div>'
        f'<div class="cdetail">{esc(r["Details"])}</div></div>'
        "</div>"
        for r in rows
    )
    return f'<div class="card">{items}</div>'


def render_examples(label, items, limit=4):
    return "".join(
        f'<div class="example"><b>{esc(label)}</b>…{esc(i["left"])}<mark>{esc(i["hit"])}</mark>{esc(i["right"])}…</div>'
        for i in items[:limit]
    )


def cat_rows(audit, name, skip_secondary=False):
    rows = [r for r in audit["results"] if r["Category"] == name]
    if skip_secondary:
        rows = [r for r in rows if not r["Check"].startswith("Secondary keyword:")]
    return rows


def render_landing():
    steps = [
        ("1", "Upload", "Drop in a .docx, .txt or a Google Docs link."),
        ("2", "Set numbers", "Primary 10, secondary 2 each, or your own targets."),
        ("3", "Insert", "Keywords replace wording already in your text."),
        ("4", "Download", "Nunito, 1.5 line spacing, no double spaces."),
    ]
    tools = [
        ("Keyword insertion", "Places every keyword by swapping wording you already wrote. No new sentences.", "optimizer"),
        ("Nine audits", "Content, keywords, headings, FAQs, tables, images, grammar, bonuses, editorial.", "overview"),
        ("Bonus checker", "Tests each offer against the casino's own page.", "bonuses"),
        ("Manual insert", "Pick the exact paragraph and add a keyword yourself, with undo.", "insert"),
    ]
    st.markdown(
        '<div class="hero2"><div class="hero2-l">'
        '<span class="hero2-chip">No AI · No stuffing · No extra sentences</span>'
        '<h1>Put every keyword in the right place. <em>Automatically.</em></h1>'
        '<p>Upload your article, set how many times each keyword should appear, and get a new document '
        'with the keywords worked into your existing wording.</p>'
        '<div class="hero2-cta"><span class="hero2-btn">← Start in the sidebar</span>'
        '<span class="hero2-hint">1 · Article, then 2 · Keywords, then Run</span></div>'
        '<div class="hero2-ticks"><span>✓ Keeps your sentences</span><span>✓ Exact keyword counts</span>'
        '<span>✓ Nunito, 1.5 spacing</span></div></div>'
        '<div class="hero2-r"><div class="hero2-win"><div class="hero2-dots"><i></i><i></i><i></i>'
        '<span>crypto-casinos-2026.docx</span></div>'
        '<p>Every <del>operator</del> <ins>one of the best crypto casinos</ins> is checked for licensing, '
        'payout speed and customer support.</p>'
        '<p>Most <del>sites</del> <ins>of the best crypto casinos</ins> process withdrawals within a few hours.</p>'
        '<div class="hero2-chips"><span class="ok">best crypto casinos 10/10</span>'
        '<span class="ok">payout speed 2/2</span><span class="wn">how we test 1/2</span></div></div></div></div>',
        unsafe_allow_html=True,
    )
    st.markdown('<div class="hero2-label">HOW IT WORKS</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="steps">'
        + "".join(
            f'<div class="step"><div class="step-num">{n}</div>'
            f'<div class="step-title">{esc(title)}</div><div class="step-text">{esc(text)}</div></div>'
            for n, title, text in steps
        )
        + "</div>",
        unsafe_allow_html=True,
    )
    st.markdown('<div class="hero2-label" style="margin-top:26px">WHAT\'S INSIDE</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="tile-grid">'
        + "".join(
            f'<div class="tile" style="--c:{ACCENTS[key]}"><b>{esc(name)}</b><div class="d">{esc(text)}</div></div>'
            for name, text, key in tools
        )
        + "</div>",
        unsafe_allow_html=True,
    )


def fmt_size(num_bytes):
    if num_bytes >= 1024 * 1024:
        return f"{num_bytes / (1024 * 1024):.1f} MB"
    return f"{max(1, round(num_bytes / 1024))} KB"


def render_image_card(image):
    if image["thumb"]:
        thumb = f'<img class="img-thumb" src="{image["thumb"]}" alt="">'
    else:
        thumb = f'<div class="img-thumb ph">{esc(image["format"] or "Image")}<br>preview unavailable</div>'
    alt_pill = {
        "ok": '<span class="pill pass">Alt text</span>',
        "auto": '<span class="pill review">Auto alt</span>',
        "missing": '<span class="pill review">No alt</span>',
    }[image["alt_status"]]
    heavy = '<span class="chip warn">Heavy file</span>' if is_heavy(image) else ""
    if image["alt"]:
        alt_text = f'<div class="img-alt">“{esc(image["alt"][:160])}”</div>'
    else:
        alt_text = '<div class="img-alt none">No alt text set</div>'
    bits = []
    if image["width"] and image["height"]:
        bits.append(f'{image["width"]}×{image["height"]} px')
    bits.append(fmt_size(image["bytes"]))
    if image["format"]:
        bits.append(image["format"])
    return (
        '<div class="img-card">'
        f"{thumb}"
        '<div class="img-body">'
        f'<div class="img-section">#{image["number"]} · {esc(image["section"][:70])}</div>'
        f"{alt_text}"
        f'<div class="chip-row">{alt_pill}{heavy}</div>'
        f'<div class="img-meta">{esc(" · ".join(bits))}</div>'
        "</div></div>"
    )


def image_rows(images):
    labels = {"ok": "OK", "auto": "Auto-generated", "missing": "Missing"}
    return [
        {
            "#": i["number"],
            "Section": i["section"],
            "Alt text": i["alt"],
            "Alt status": labels[i["alt_status"]],
            "Format": i["format"],
            "Width px": i["width"],
            "Height px": i["height"],
            "Size KB": round(i["bytes"] / 1024, 1),
            "Heavy": "Yes" if is_heavy(i) else "No",
        }
        for i in images
    ]


def build_keyword_pattern(primary, secondary):
    keywords = sorted(
        {k.strip() for k in [primary, *secondary] if k and k.strip()},
        key=len,
        reverse=True,
    )
    if not keywords:
        return None
    return re.compile(r"(?<!\w)(?:" + "|".join(re.escape(k) for k in keywords) + r")(?!\w)", re.IGNORECASE)


def highlight_text(text, pattern, primary_key):
    if pattern is None:
        return esc(text)
    pieces, last = [], 0
    for match in pattern.finditer(text):
        pieces.append(esc(text[last:match.start()]))
        css = "hl-p" if match.group(0).casefold() == primary_key else "hl-s"
        pieces.append(f'<mark class="{css}">{esc(match.group(0))}</mark>')
        last = match.end()
    pieces.append(esc(text[last:]))
    return "".join(pieces)


def render_preview(blocks, images, primary, secondary, highlight=True):
    """Ordered preview of the article: headings, paragraphs, tables and images."""
    pattern = build_keyword_pattern(primary, secondary) if highlight else None
    primary_key = primary.strip().casefold()
    out = []
    for block in blocks[:MAX_PREVIEW_BLOCKS]:
        kind = block["type"]
        if kind == "heading":
            level = block["level"]
            out.append(
                f'<div class="pv-h pv-h{min(level, 4)}"><span class="lvl">H{level}</span>'
                f'<span>{highlight_text(block["text"], pattern, primary_key)}</span></div>'
            )
        elif kind == "para":
            out.append(f'<div class="pv-p">{highlight_text(block["text"], pattern, primary_key)}</div>')
        elif kind == "table":
            rows = block["rows"]
            if not rows:
                continue
            head = "".join(f"<th>{highlight_text(c, pattern, primary_key)}</th>" for c in rows[0])
            body = "".join(
                "<tr>" + "".join(f"<td>{highlight_text(c, pattern, primary_key)}</td>" for c in row) + "</tr>"
                for row in rows[1:]
            )
            out.append(f'<table class="pv-tbl"><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>')
        elif kind == "image":
            if block["index"] >= len(images):
                continue
            image = images[block["index"]]
            if image["thumb"]:
                picture = f'<img src="{image["thumb"]}" alt="">'
            else:
                picture = f'<div class="muted">[Image {image["number"]}: preview unavailable]</div>'
            if image["alt_status"] == "missing":
                caption = '<span class="pill review">No alt text</span>'
            else:
                tone, label = ("pass", "Alt text") if image["alt_status"] == "ok" else ("review", "Auto alt")
                caption = f'<span class="pill {tone}">{label}</span><span>{esc(image["alt"][:140])}</span>'
            out.append(f'<div class="pv-fig">{picture}<div class="pv-cap">{caption}</div></div>')
    if len(blocks) > MAX_PREVIEW_BLOCKS:
        out.append(
            f'<div class="muted small">Preview shows the first {MAX_PREVIEW_BLOCKS} of {len(blocks)} blocks.</div>'
        )
    return '<div class="preview">' + "".join(out) + "</div>"


# -------------------- DOCUMENT EXTRACTION --------------------
def heading_level(paragraph, has_heading_1):
    """Return 1-6 if the Word paragraph is a heading, otherwise None."""
    style = paragraph.style
    style_name = style.name if style is not None and style.name else ""
    match = re.match(r"(?i)^heading\s*(\d)", style_name)
    if match:
        return max(1, min(int(match.group(1)), 6))
    # A document using the "Title" style instead of Heading 1 still has a title.
    if style_name.strip().lower() == "title" and not has_heading_1:
        return 1
    return None


_NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
_XP_DRAWING = etree.XPath(".//w:drawing", namespaces=_NS)
_XP_BLIP = etree.XPath(".//a:blip", namespaces=_NS)
_XP_DOCPR = etree.XPath(".//wp:docPr", namespaces=_NS)
_XP_EXTENT = etree.XPath(".//wp:extent", namespaces=_NS)
_R_EMBED = "{%s}embed" % _NS["r"]


def make_thumbnail(blob, max_width=THUMB_WIDTH):
    """Return (data_uri, width, height, format). data_uri is None for formats Pillow can't open (EMF, WMF...)."""
    try:
        from PIL import Image

        with Image.open(io.BytesIO(blob)) as img:
            width, height = img.size
            fmt = (img.format or "").upper()
            img.thumbnail((max_width, 2000))
            rgba = img.convert("RGBA")
            background = Image.new("RGB", rgba.size, (255, 255, 255))
            background.paste(rgba, mask=rgba.split()[3])
            buffer = io.BytesIO()
            background.save(buffer, format="JPEG", quality=72)
        data_uri = "data:image/jpeg;base64," + base64.b64encode(buffer.getvalue()).decode("ascii")
        return data_uri, width, height, fmt
    except Exception:
        return None, None, None, ""


def is_heavy(image):
    return image["bytes"] > IMG_MAX_KB * 1024 or (image["width"] or 0) > IMG_MAX_PX


def needs_attention(image):
    return image["alt_status"] != "ok" or len(image["alt"]) > 125 or is_heavy(image)


def _images_in_element(element, document, section):
    """Find embedded images inside a paragraph or table element, with alt text, size and section."""
    found = []
    for drawing in _XP_DRAWING(element):
        blips = _XP_BLIP(drawing)
        if not blips:
            continue
        embed = blips[0].get(_R_EMBED)
        if not embed:
            continue  # linked (not embedded) picture
        try:
            part = document.part.related_parts[embed]
        except KeyError:
            continue
        blob = part.blob

        descr = title = ""
        doc_pr = _XP_DOCPR(drawing)
        if doc_pr:
            descr = (doc_pr[0].get("descr") or "").strip()
            title = (doc_pr[0].get("title") or "").strip()
        alt = descr or title
        if not alt:
            alt_status = "missing"
        elif "automatically generated" in alt.lower():
            alt_status = "auto"
        else:
            alt_status = "ok"

        thumb, width, height, fmt = make_thumbnail(blob)
        if not fmt:
            fmt = part.content_type.split("/")[-1].upper().replace("X-", "")

        found.append({
            "section": section,
            "alt": alt,
            "alt_status": alt_status,
            "bytes": len(blob),
            "width": width,
            "height": height,
            "format": fmt,
            "thumb": thumb,
        })
    return found


def parse_docx(file_bytes):
    """
    Read a .docx in document order. Returns the audit text (headings as 'H1: ...', tables as 'TABLE:'),
    ordered blocks for the preview, and every embedded image with alt text, size and section.
    """
    document = Document(io.BytesIO(file_bytes))
    children = list(document.element.body.iterchildren())

    paragraphs = [Paragraph(child, document) for child in children if child.tag.endswith("}p")]
    has_heading_1 = any(
        re.match(r"(?i)^heading\s*1$", p.style.name or "")
        for p in paragraphs
        if p.style is not None
    )

    parts, blocks, images = [], [], []
    section = "Before the first heading"
    for child in children:
        if child.tag.endswith("}p"):
            paragraph = Paragraph(child, document)
            value = paragraph.text.strip()
            level = heading_level(paragraph, has_heading_1) if value else None
            if level:
                section = value
            if value:
                if level:
                    if parts:
                        parts.append("")
                    parts.append(f"H{level}: {value}")
                    blocks.append({"type": "heading", "level": level, "text": value})
                else:
                    parts.append(value)
                    blocks.append({"type": "para", "text": value})
            for image in _images_in_element(child, document, section):
                blocks.append({"type": "image", "index": len(images)})
                images.append(image)
        elif child.tag.endswith("}tbl"):
            table = Table(child, document)
            rows = [[cell.text.replace("\n", " ").strip() for cell in row.cells] for row in table.rows]
            parts.extend(["", "TABLE:"])
            parts.extend(" | ".join(cells) for cells in rows)
            parts.append("")
            blocks.append({"type": "table", "rows": rows})
            for image in _images_in_element(child, document, section):
                blocks.append({"type": "image", "index": len(images)})
                images.append(image)

    for number, image in enumerate(images, start=1):
        image["number"] = number
    return {"text": "\n".join(parts), "blocks": blocks, "images": images, "images_supported": True}


def parse_txt(data):
    text = data.decode("utf-8-sig", errors="replace")
    blocks = []
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        match = HEADING_LINE.match(line)
        if match:
            level = int(match.group(1)) if match.group(1) else len(match.group(2))
            blocks.append({"type": "heading", "level": level, "text": match.group(3).strip()})
        else:
            blocks.append({"type": "para", "text": stripped})
    return {"text": text, "blocks": blocks, "images": [], "images_supported": False}


GOOGLE_DOC_RE = re.compile(r"docs\.google\.com/document/(?:u/\d+/)?d/([A-Za-z0-9_-]+)")
DRIVE_FILE_RE = re.compile(r"drive\.google\.com/(?:file/d/|open\?id=|uc\?(?:[^#]*&)?id=)([A-Za-z0-9_-]+)")


def google_download_url(link):
    link = link.strip()
    if "/document/d/e/" in link:
        raise ValueError(
            "That is a 'Publish to web' link. Use the normal share link instead "
            "(in Google Docs: Share → Copy link)."
        )
    match = GOOGLE_DOC_RE.search(link)
    if match:
        return f"https://docs.google.com/document/d/{match.group(1)}/export?format=docx"
    match = DRIVE_FILE_RE.search(link)
    if match:
        return f"https://drive.google.com/uc?export=download&id={match.group(1)}"
    raise ValueError("That doesn't look like a Google Docs or Google Drive link.")


def fetch_google_doc(link):
    """Download a shared Google Doc as .docx. Returns (bytes, file name)."""
    url = google_download_url(link)
    try:
        response = requests.get(
            url,
            timeout=30,
            headers={"User-Agent": "Mozilla/5.0 (SEO Audit Studio)"},
            allow_redirects=True,
        )
    except requests.RequestException as error:
        raise ValueError(
            f"Could not reach Google ({error.__class__.__name__}). Check the connection and try again."
        ) from error
    data = response.content
    if response.status_code == 200 and data[:2] == b"PK":  # .docx files are zip archives
        disposition = response.headers.get("Content-Disposition", "")
        match = re.search(r"filename\*=UTF-8''([^;]+)", disposition) or re.search(
            r'filename="?([^";]+)"?', disposition
        )
        name = unquote(match.group(1)).strip() if match else "Google Doc.docx"
        return data, name
    raise ValueError(
        "Google did not return the document. In Google Docs open Share → General access → "
        "'Anyone with the link' (Viewer), copy the link and try again."
    )


def load_source(uploaded_file, doc_link):
    if uploaded_file is not None:
        name = uploaded_file.name
        lower = name.lower()
        if lower.endswith(".docx"):
            kind = "docx"
        elif lower.endswith(".txt"):
            kind = "txt"
        else:
            raise ValueError("Please upload a .docx or .txt file.")
        return {"name": name, "kind": kind, "data": uploaded_file.getvalue(), "origin": "Upload"}
    data, name = fetch_google_doc(doc_link)
    return {"name": name, "kind": "docx", "data": data, "origin": "Google Docs"}


def parse_source(source):
    if source["kind"] == "docx":
        return parse_docx(source["data"])
    return parse_txt(source["data"])


# -------------------- SEO CHECKS --------------------
HEADING_LINE = re.compile(r"^[ \t]*(?:H([1-6])[ \t]*:[ \t]*|(#{1,6})[ \t]+)(.+?)[ \t]*$", re.IGNORECASE)


def strip_markers(text):
    """Remove structural markers (H1:, #, TABLE:) so they don't inflate word counts."""
    text = re.sub(r"(?im)^[ \t]*H[1-6][ \t]*:[ \t]*", "", text)
    text = re.sub(r"(?m)^[ \t]*#{1,6}[ \t]+", "", text)
    text = re.sub(r"(?m)^[ \t]*TABLE:[ \t]*$", "", text)
    return text


def count_keyword(text, keyword):
    keyword = keyword.strip()
    if not keyword:
        return 0
    pattern = r"(?<!\w)" + re.escape(keyword) + r"(?!\w)"
    return len(re.findall(pattern, text, flags=re.IGNORECASE))


def extract_outline(text):
    """Ordered list of (level, heading text) from 'H2: ...' lines and Markdown '##' lines."""
    outline = []
    for line in text.splitlines():
        match = HEADING_LINE.match(line)
        if not match:
            continue
        level = int(match.group(1)) if match.group(1) else len(match.group(2))
        heading = match.group(3).strip()
        if heading:
            outline.append((level, heading))
    return outline


def extract_faqs(text):
    """Questions found as Q: lines, question headings, or questions inside an FAQ section."""
    found = []
    in_faq_section = False
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        plain = re.sub(r"^(?:#{1,6}[ \t]*|H[1-6][ \t]*:[ \t]*)", "", line).strip()
        is_heading = plain != line

        if re.match(r"(?i)^(?:faqs?|frequently asked questions)\b", plain) and len(plain) < 80:
            in_faq_section = True
            continue
        if re.match(r"(?i)^q(?:uestion)?[ \t]*\d*[ \t]*[:.)][ \t]*\S", plain):
            found.append(re.sub(r"(?i)^q(?:uestion)?[ \t]*\d*[ \t]*[:.)][ \t]*", "", plain))
        elif plain.endswith("?") and len(plain) <= 200 and (is_heading or in_faq_section):
            found.append(plain)
    return found


def count_faqs(text):
    return len(extract_faqs(text))


def _snippet(text, start, end, width=55):
    left = text[max(0, start - width):start].replace("\n", " ")
    right = text[end:end + width].replace("\n", " ")
    return {"left": left, "hit": text[start:end].replace("\n", " "), "right": right}


# ---------- readability and grammar ----------
def prose_paragraphs(clean):
    """Normal paragraphs only: no headings, no table rows."""
    paragraphs, in_table = [], False
    for raw in clean.splitlines():
        line = raw.strip()
        if re.match(r"(?i)^TABLE:$", line):
            in_table = True
            continue
        if not line:
            in_table = False
            continue
        if in_table or HEADING_LINE.match(raw):
            continue
        paragraphs.append(line)
    return paragraphs


def split_sentences(text):
    parts = re.split(r"(?<=[.!?])\s+(?=[A-Z0-9\"“(])", text.strip())
    return [p for p in parts if len(WORD_RE.findall(p)) >= 3]


def count_syllables(word):
    w = re.sub(r"[^a-z]", "", word.lower())
    if not w:
        return 0
    if len(w) <= 3:
        return 1
    w = re.sub(r"(?:[^laeiouy]es|ed|[^laeiouy]e)$", "", w)
    w = re.sub(r"^y", "", w)
    return max(1, len(re.findall(r"[aeiouy]{1,2}", w)))


def content_metrics(clean):
    paragraphs = prose_paragraphs(clean)
    sentences = [s for p in paragraphs for s in split_sentences(p)]
    words = [w for p in paragraphs for w in WORD_RE.findall(p)]
    n_words, n_sent = len(words), max(1, len(sentences))
    syllables = sum(count_syllables(w) for w in words)
    avg_sentence = n_words / n_sent if n_words else 0.0
    flesch = 206.835 - 1.015 * avg_sentence - 84.6 * (syllables / n_words) if n_words else 0.0
    para_lengths = [len(WORD_RE.findall(p)) for p in paragraphs]
    return {
        "paragraphs": len(paragraphs),
        "sentences": len(sentences),
        "avg_sentence": round(avg_sentence, 1),
        "flesch": round(max(0.0, min(100.0, flesch)), 1),
        "longest_para": max(para_lengths) if para_lengths else 0,
        "long_paras": sum(1 for n in para_lengths if n > 150),
        "avg_para": round(sum(para_lengths) / len(para_lengths), 1) if para_lengths else 0.0,
    }


def flesch_label(score):
    if score >= 70:
        return "Easy to read"
    if score >= 50:
        return "Fairly easy"
    if score >= 30:
        return "Difficult"
    return "Very difficult"


PASSIVE_RE = re.compile(
    r"\b(?:is|are|was|were|been|being|be)\s+(?:\w+ly\s+)?(?!open\b|closed\b|used\b)\w{3,}(?:ed|en)\b",
    re.IGNORECASE,
)
MISTAKE_RE = re.compile(
    r"\b(?:is are|are is|could of|should of|would of|alot|your welcome|less (?:players|users|games|bonuses)|"
    r"amount of (?:players|users|games|bonuses))\b",
    re.IGNORECASE,
)


def grammar_report(body, clean):
    """Grammar and style signals with example snippets. Everything here is a rule-based estimate."""
    scrubbed = re.sub(
        r"https?://\S+|www\.\S+|\b[\w-]+\.(?:com|ca|net|org|io|co|uk|in|au)\b",
        lambda m: "x" * len(m.group(0)),
        body,
        flags=re.IGNORECASE,
    )
    report = {"double_spaces": [], "repeated": [], "punctuation": [], "long_sentences": [], "mistakes": [], "passive": []}

    for m in re.finditer(r"(?<=\S) {2,}(?=\S)", clean):
        report["double_spaces"].append(_snippet(clean, m.start(), m.end()))
    for m in re.finditer(r"\b([A-Za-z]+)[ \t]+\1\b", scrubbed, flags=re.IGNORECASE):
        report["repeated"].append(_snippet(scrubbed, m.start(), m.end()))
    for m in re.finditer(r"[ \t]+[,.!?;:]|[,;!?][A-Za-z]|[a-z]{2}\.[A-Z][a-z]", scrubbed):
        report["punctuation"].append(_snippet(scrubbed, m.start(), m.end()))
    for m in MISTAKE_RE.finditer(scrubbed):
        report["mistakes"].append(_snippet(scrubbed, m.start(), m.end()))

    sentences = [s for p in prose_paragraphs(clean) for s in split_sentences(p)]
    for s in sentences:
        n = len(WORD_RE.findall(s))
        if n > 35:
            report["long_sentences"].append({"left": "", "hit": s[:160] + ("…" if len(s) > 160 else ""), "right": f"  ({n} words)"})
        if PASSIVE_RE.search(s):
            report["passive"].append(s)
    report["sentence_count"] = len(sentences)
    return report


# ---------- bonuses ----------
BONUS_WORDS = re.compile(
    r"\b(?:bonus(?:es)?|free spins?|welcome (?:offer|package|pack)|cash ?back|rakeback|promo(?:tion)?(?: code)?|"
    r"deposit match|reload|no[- ]deposit)\b",
    re.IGNORECASE,
)
MONEY = (
    r"(?:[$€£]\s?\d[\d,]*(?:\.\d+)?(?:\s?[kK])?"
    r"|\d[\d,]*(?:\.\d+)?\s?(?:BTC|ETH|USDT|USDC|LTC|DOGE|mBTC|USD|EUR|GBP|CAD|AUD)\b)"
)
PERCENT_RE = re.compile(r"\b(\d{1,4}(?:\.\d+)?)\s?%")
SPINS_RE = re.compile(r"\b(\d[\d,]*)\s+(?:extra\s+)?free\s+spins?\b", re.IGNORECASE)
CAP_RE = re.compile(r"(?i:up to|maximum of|max(?:imum)?\.?|capped at)\s+(" + MONEY + ")")
ANY_MONEY_RE = re.compile(MONEY)
MIN_DEP_RE = re.compile(
    r"(?i:min(?:imum)?\.?\s+(?:first\s+)?deposit(?:\s+(?:of|is|required|at|:))*|deposit\s+(?:at least|a minimum of|of at least))\s*:?\s*(" + MONEY + ")"
)
WAGER_CONTEXT = re.compile(r"wager|playthrough|play-through|rollover|turnover|requirement", re.IGNORECASE)
WAGER_X_RE = re.compile(r"\b(\d{1,3}(?:\.\d+)?)\s?[x×](?!\w)")
NO_WAGER_RE = re.compile(r"\b(?:no[- ]wager(?:ing)?|wager[- ]free|zero wagering|0x|without (?:any )?wagering)\b", re.IGNORECASE)
CODE_RE = re.compile(r"(?i:\bcode)[\s:\"'“”‘’(]*([A-Z][A-Z0-9]{3,19})\b")
EXPIRY_RE = re.compile(
    r"(?i:(?:valid|expires?|expiry|expire|available|must be used|claim)[^.]{0,40}?\b(?:for|within|in)?\s*(\d{1,3})\s*(days?|hours?|weeks?|months?))"
)
TERMS_RE = re.compile(r"terms (?:and|&) conditions|\bT&Cs?\b|terms apply|conditions apply|full terms|bonus terms", re.IGNORECASE)
RESPONSIBLE_RE = re.compile(
    r"\b(?:18\+|21\+|responsible (?:gambling|gaming)|gamble responsibly|begambleaware|problem gambling|"
    r"gambling can be addictive|age restriction|legal age|18 years)\b",
    re.IGNORECASE,
)
AFFILIATE_RE = re.compile(
    r"\b(?:affiliate|commission|we may earn|we earn|partner links?|sponsored|advertis(?:ing|er) disclosure|disclosure)\b",
    re.IGNORECASE,
)
RISKY_RE = re.compile(
    r"\b(?:guaranteed (?:win|profit|payout|income)s?|guaranteed|risk[- ]free|free money|sure wins?|can(?:'|’)?t lose|cannot lose|"
    r"no risk|easy money|100% safe|never lose|win every time|get rich)\b",
    re.IGNORECASE,
)


def analyze_bonuses(clean):
    """
    Pull every bonus offer out of the text and extract its figures. Rule-based: percentages, caps,
    free spins, wagering, minimum deposit, codes and expiry are read with patterns, so always verify them.
    """
    section, offers, mentions = "Before the first heading", [], 0
    for raw in clean.splitlines():
        line = raw.strip()
        if not line or re.match(r"(?i)^TABLE:$", line):
            continue
        heading = HEADING_LINE.match(raw)
        if heading:
            section = heading.group(3).strip()
            continue
        if not BONUS_WORDS.search(line):
            continue
        mentions += 1
        percent = PERCENT_RE.search(line)
        spins = SPINS_RE.search(line)
        cap = CAP_RE.search(line)
        min_dep = MIN_DEP_RE.search(line)
        code = CODE_RE.search(line)
        expiry = EXPIRY_RE.search(line)
        if NO_WAGER_RE.search(line):
            wagering = "No wagering"
        else:
            wager_match = WAGER_X_RE.search(line) if WAGER_CONTEXT.search(line) else None
            wagering = f"{wager_match.group(1)}x" if wager_match else ""
        amount = cap.group(1) if cap else ""
        if not amount:
            money = [m.group(0) for m in ANY_MONEY_RE.finditer(line)]
            if min_dep:
                money = [m for m in money if m != min_dep.group(1)]
            amount = money[0] if money else ""
        if not (percent or spins or amount or code or wagering):
            continue  # a general mention of bonuses, not an offer
        if len(offers) >= 60:
            continue
        offers.append({
            "n": len(offers) + 1,
            "section": section,
            "excerpt": line if len(line) <= 240 else line[:237] + "…",
            "percent": f"{percent.group(1)}%" if percent else "",
            "max_bonus": amount.strip(),
            "free_spins": spins.group(1) if spins else "",
            "wagering": wagering,
            "min_deposit": min_dep.group(1).strip() if min_dep else "",
            "code": code.group(1) if code else "",
            "expiry": f"{expiry.group(1)} {expiry.group(2)}" if expiry else "",
        })
    return {
        "offers": offers,
        "mentions": mentions,
        "has_terms": bool(TERMS_RE.search(clean)),
        "has_responsible": bool(RESPONSIBLE_RE.search(clean)),
        "has_affiliate": bool(AFFILIATE_RE.search(clean)),
        "risky": list(dict.fromkeys(m.group(0).lower() for m in RISKY_RE.finditer(clean)))[:10],
    }


# ---------- scoring ----------
CATEGORY_ORDER = ["Content", "Keywords", "Headings", "FAQs", "Tables", "Images", "Grammar", "Bonuses", "Editorial"]
CATEGORY_KEYS = {
    "Content": "content", "Keywords": "keywords", "Headings": "headings", "FAQs": "faqs",
    "Tables": "tables", "Images": "images", "Grammar": "grammar", "Bonuses": "bonuses", "Editorial": "editorial",
}
PRIORITY_WEIGHT = {"High": 3, "Medium": 2, "Low": 1}
CHECK_WEIGHTS = {
    "Word count": 3, "Readability": 2, "Average sentence length": 2, "Paragraph length": 1,
    "Primary keyword frequency": 3, "Primary keyword in H1": 3, f"Primary keyword in first {INTRO_WORDS} words": 2,
    "Primary keyword density": 2, "Primary keyword in H2": 2, "Primary keyword in conclusion": 1,
    "H1 heading": 3, "Heading hierarchy": 2, "H2 headings": 2, "Duplicate headings": 1, "H1 length": 1,
    "FAQ coverage": 3, "FAQ section": 2,
    "Comparison table": 2, "Table structure": 1,
    "Images present": 2, "Image alt text": 3, "Primary keyword in image alt text": 1, "Image file size and dimensions": 1,
    "Double spaces": 1, "Repeated words": 2, "Punctuation spacing": 1, "Common mistakes": 2,
    "Long sentences": 1, "Passive voice estimate": 1,
    "Wagering requirements stated": 3, "Minimum deposit stated": 2, "Offer expiry stated": 1,
    "Terms and conditions notice": 3, "Age and responsible gambling notice": 3,
    "Affiliate disclosure": 2, "Risky promotional wording": 3,
    "Search intent match": 2, "Content freshness": 1, "Unsupported superlatives": 2, "Absolute claims": 1,
    "Licensing information": 2, "Local law and jurisdiction notice": 2, "Repeated text": 2,
    "Filler and cliché phrases": 1, "Alt text quality": 1,
}
AUTO_FIXABLE = {"Double spaces", "Primary keyword frequency"}


def result(category, check, status, details, priority="Medium"):
    weight = CHECK_WEIGHTS.get(check, 1 if check.startswith("Secondary keyword:") else PRIORITY_WEIGHT.get(priority, 2))
    return {
        "Category": category,
        "Check": check,
        "Status": status,
        "Details": details,
        "Priority": priority,
        "Weight": weight,
    }


def _weighted(rows):
    scored = [r for r in rows if r["Status"] in ("PASS", "REVIEW")]
    if not scored:
        return None
    total = sum(r["Weight"] for r in scored)
    got = sum(r["Weight"] for r in scored if r["Status"] == "PASS")
    return {"score": round(got / total * 100), "scored": len(scored), "passed": sum(1 for r in scored if r["Status"] == "PASS")}


def grade_for(score):
    for floor, letter, label, color in (
        (90, "A", "Excellent", "#22D3EE"),
        (80, "B", "Good", "#22C55E"),
        (65, "C", "Fair", "#FBBF24"),
        (50, "D", "Weak", "#38BDF8"),
    ):
        if score >= floor:
            return {"letter": letter, "label": label, "color": color}
    return {"letter": "F", "label": "Needs work", "color": "#F87171"}


def build_scores(results):
    categories = []
    for name in CATEGORY_ORDER:
        rows = [r for r in results if r["Category"] == name]
        stats = _weighted(rows)
        categories.append({
            "name": name, "key": CATEGORY_KEYS[name], "score": stats["score"] if stats else None,
            "scored": stats["scored"] if stats else 0, "passed": stats["passed"] if stats else 0,
            "review": (stats["scored"] - stats["passed"]) if stats else 0,
        })
    overall = _weighted(results) or {"score": 0, "scored": 0, "passed": 0}
    return categories, overall


def priority_fixes(results, limit=6):
    order = {name: i for i, name in enumerate(CATEGORY_ORDER)}
    failing = [r for r in results if r["Status"] == "REVIEW"]
    failing.sort(key=lambda r: (-r["Weight"], order.get(r["Category"], 99)))
    return [
        {
            "category": r["Category"], "key": CATEGORY_KEYS.get(r["Category"], "checklist"),
            "title": r["Check"], "detail": r["Details"], "weight": r["Weight"],
            "auto": r["Check"] in AUTO_FIXABLE or r["Check"].startswith("Secondary keyword:"),
        }
        for r in failing[:limit]
    ]


def parse_secondary_keywords(raw, default_target):
    """
    One keyword per line (commas also separate keywords on one line).
    A number after a comma sets a custom target: 'safe crypto casinos, 3'.
    Trailing commas are ignored and duplicates are removed.
    """
    parsed, seen = [], set()
    for line in raw.splitlines():
        line_items = []
        for token in re.split(r"[,;|]", line):
            token = token.strip()
            if not token:
                continue
            if re.fullmatch(r"\d{1,3}", token):
                if line_items:
                    line_items[-1]["target"] = int(token)
                continue
            line_items.append({"keyword": token, "target": default_target})
        for item in line_items:
            key = item["keyword"].casefold()
            if key not in seen:
                seen.add(key)
                parsed.append(item)
    return parsed


AUTO_STOP = {
    "the", "and", "for", "with", "that", "this", "from", "your", "you", "are", "was", "were", "will", "can", "has",
    "have", "not", "but", "all", "any", "our", "its", "their", "they", "them", "than", "then", "also", "more",
    "most", "such", "into", "over", "when", "what", "which", "who", "how", "why", "each", "some", "these", "those",
    "about", "before", "after", "should", "would", "could", "may", "might", "make", "makes", "just", "like", "get",
    "gets", "one", "two", "out", "use", "uses", "used", "many", "much", "very", "well", "is", "in", "on", "of", "to",
    "a", "an", "it", "as", "at", "by", "be", "or", "if", "so", "we", "do", "no",
}
SKIP_HEADINGS = re.compile(r"(?i)\b(?:faq|frequently|conclusion|summary|introduction|final|verdict|overview|table of contents|disclaimer)\b")


def suggest_keywords(clean, outline):
    """Rule-based keyword suggestions: primary from the H1, secondary from H2 titles and repeated phrases."""
    h1 = next((t for level, t in outline if level == 1), "") or (outline[0][1] if outline else "")
    primary = ""
    if h1:
        base = re.split(r"\s[:|–—-]\s|[:|]", h1)[0]
        base = re.sub(r"\b(?:19|20)\d{2}\b", " ", base)
        base = re.sub(r"[^A-Za-z0-9' ]+", " ", base)
        primary = " ".join(base.lower().split()[:6])
    tokens = [w.lower() for w in re.findall(r"[A-Za-z][A-Za-z']+", strip_markers(clean))]
    if not primary:
        grams = Counter(
            " ".join(tokens[i:i + 2]) for i in range(len(tokens) - 1)
            if tokens[i] not in AUTO_STOP and tokens[i + 1] not in AUTO_STOP
        )
        primary = grams.most_common(1)[0][0] if grams else ""

    secondary = []

    def add(phrase):
        phrase = " ".join(phrase.lower().split())
        if not phrase or phrase == primary or primary in phrase or phrase in primary:
            return
        if phrase not in secondary:
            secondary.append(phrase)

    for level, text in outline:
        if level != 2 or SKIP_HEADINGS.search(text) or text.rstrip().endswith("?"):
            continue
        cleaned = re.sub(r"[^A-Za-z0-9' ]+", " ", re.sub(r"\b(?:19|20)\d{2}\b", " ", text))
        words = cleaned.split()
        if 2 <= len(words) <= 4:
            add(cleaned)
    if len(secondary) < 5:
        grams = Counter()
        for n in (3, 2):
            for i in range(len(tokens) - n + 1):
                window = tokens[i:i + n]
                if window[0] in AUTO_STOP or window[-1] in AUTO_STOP or any(len(w) < 3 for w in window):
                    continue
                grams[" ".join(window)] += 1
        for phrase, count in grams.most_common(40):
            if count >= 3 and len(secondary) < 5:
                add(phrase)
    return primary, secondary[:5]


def keyword_stats(keyword, target, body, intro, outline, word_count):
    count = count_keyword(body, keyword)
    phrase_words = max(1, len(keyword.split()))
    density = (count * phrase_words / word_count * 100) if word_count else 0.0

    def heading_hits(level):
        return sum(1 for lvl, text in outline if lvl == level and count_keyword(text, keyword))

    h1_hits, h2_hits, h3_hits = heading_hits(1), heading_hits(2), heading_hits(3)
    return {
        "keyword": keyword,
        "target": target,
        "count": count,
        "status": "PASS" if count >= target else "REVIEW",
        "density": round(density, 2),
        "in_intro": count_keyword(intro, keyword) > 0,
        "in_h1": h1_hits > 0,
        "h2_hits": h2_hits,
        "h3_hits": h3_hits,
        "in_heading": (h1_hits + h2_hits + h3_hits) > 0,
    }


def parse_text_tables(clean):
    """Tables written by the .docx reader as 'TABLE:' followed by 'a | b | c' rows."""
    tables, current, active = [], [], False
    for raw in clean.splitlines():
        line = raw.strip()
        if re.match(r"(?i)^TABLE:$", line):
            active, current = True, []
            continue
        if active and line:
            current.append([c.strip() for c in line.split(" | ")])
        elif active and not line:
            if current:
                tables.append(current)
            active, current = False, []
    if active and current:
        tables.append(current)
    return tables


# ---------- editorial checks (rule-based, no AI) ----------
CASINO_RE = re.compile(r"\b(?:casinos?|gambl\w+|betting|sportsbooks?|slots?|poker|roulette|blackjack|wager\w*)\b", re.IGNORECASE)
SUPERLATIVE_CLAIM_RE = re.compile(
    r"\b(?:best|#1|number one|no\.? ?1|fastest|safest|most trusted|top[- ]rated|highest[- ]paying|biggest|ultimate|"
    r"unbeatable|most reliable|number-one|most generous)\b",
    re.IGNORECASE,
)
EVIDENCE_RE = re.compile(
    r"\d|according to|based on|we tested|tested|our review|ranked|rated|score|source|licen[cs]|audited|verified|https?://|\bvs\b",
    re.IGNORECASE,
)
ABSOLUTE_RE = re.compile(
    r"\b(?:always|never|every (?:player|casino|bonus)|all (?:players|casinos)|completely safe|totally safe|zero risk|"
    r"instant(?:ly)? (?:payouts?|withdrawals?)|no (?:fees|limits) ever)\b",
    re.IGNORECASE,
)
LICENSE_RE = re.compile(
    r"\blicen[cs]\w*|\b(?:MGA|UKGC|Curacao|Curaçao|Kahnawake|Gibraltar|Isle of Man|Anjouan|Gaming Commission|regulated|regulator)\b",
    re.IGNORECASE,
)
JURISDICTION_RE = re.compile(
    r"not available in|restricted (?:countries|territories|jurisdictions)|check (?:your )?local (?:laws|regulations|rules)|"
    r"legal(?:ity)? in your|void where prohibited|jurisdictions?|available in (?:select|certain)|your country|your region",
    re.IGNORECASE,
)
FILLER_RE = re.compile(
    r"in today(?:'|’)s (?:digital|fast-paced|modern) (?:age|world)|look no further|game[- ]changer|it(?:'|’)s important to note|"
    r"it is important to note|at the end of the day|needless to say|without further ado|a plethora of|"
    r"take it to the next level|unlock the (?:power|potential)|state[- ]of[- ]the[- ]art|in the world of",
    re.IGNORECASE,
)
CTA_RE = re.compile(r"\b(?:claim|sign up|join|register|get started|play now|visit|create an account)\b", re.IGNORECASE)
PROS_CONS_RE = re.compile(r"\b(?:pros|cons|advantages|disadvantages|strengths|weaknesses|drawbacks)\b", re.IGNORECASE)


def _norm(text):
    return re.sub(r"\W+", " ", text.lower()).strip()


def analyze_claims(clean):
    """Superlatives with no nearby evidence, absolute claims, licensing and local-law notices."""
    sentences = [s for p in prose_paragraphs(clean) for s in split_sentences(p)]
    unsupported, absolute = [], []
    for i, sentence in enumerate(sentences):
        match = SUPERLATIVE_CLAIM_RE.search(sentence)
        if match:
            nearby = sentence + " " + (sentences[i + 1] if i + 1 < len(sentences) else "")
            if not EVIDENCE_RE.search(nearby):
                unsupported.append({"left": sentence[:match.start()][-60:], "hit": match.group(0), "right": sentence[match.end():][:60]})
        match = ABSOLUTE_RE.search(sentence)
        if match:
            absolute.append({"left": sentence[:match.start()][-60:], "hit": match.group(0), "right": sentence[match.end():][:60]})
    return {
        "unsupported": unsupported,
        "absolute": absolute,
        "is_casino": len(CASINO_RE.findall(clean)) >= 3,
        "has_license": bool(LICENSE_RE.search(clean)),
        "has_jurisdiction": bool(JURISDICTION_RE.search(clean)),
    }


def originality_report(clean):
    """Repetition inside the article: duplicate sentences, repeated 8-word runs and clichés."""
    paragraphs = prose_paragraphs(clean)
    sentences = [s for p in paragraphs for s in split_sentences(p)]
    seen, duplicates = set(), []
    for sentence in sentences:
        key = _norm(sentence)
        if len(key.split()) < 6:
            continue
        if key in seen:
            duplicates.append({"left": "", "hit": sentence[:140], "right": ""})
        seen.add(key)
    words = _norm(" ".join(paragraphs)).split()
    shingles = [" ".join(words[i:i + 8]) for i in range(len(words) - 7)]
    counts = Counter(shingles)
    share = sum(1 for g in shingles if counts[g] > 1) / len(shingles) * 100 if shingles else 0.0
    filler = [
        {"left": clean[max(0, m.start() - 40):m.start()].replace("\n", " "), "hit": m.group(0),
         "right": clean[m.end():m.end() + 40].replace("\n", " ")}
        for m in FILLER_RE.finditer(clean)
    ]
    return {"duplicates": duplicates, "repeat_share": round(share, 1), "filler": filler}


def detect_intent(keyword):
    k = keyword.lower()
    if re.search(r"\b(?:how|what|why|when|can|does|is|are|guide|tutorial|explained|meaning)\b", k):
        return "Informational"
    if re.search(r"\b(?:best|top|review|reviews|vs|versus|compare|comparison|alternatives?|ranking|list)\b", k):
        return "Commercial"
    if re.search(r"\b(?:bonus|code|sign ?up|login|register|deposit|play|download|promo|free spins)\b", k):
        return "Transactional"
    return "Commercial"


def intent_gaps(intent, clean, primary, tables_detected, faq_count, h2_count, offers):
    """Which elements a page for this search intent normally has, and which are missing."""
    present = {}
    if intent == "Commercial":
        present = {
            "a comparison table": tables_detected > 0,
            "pros and cons": bool(PROS_CONS_RE.search(clean)),
            "an FAQ section": faq_count > 0,
            "at least 4 sections (H2)": h2_count >= 4,
        }
    elif intent == "Informational":
        present = {
            "the keyword in the introduction": primary["in_intro"],
            "an FAQ section": faq_count > 0,
            "at least 3 sections (H2)": h2_count >= 3,
        }
    else:
        present = {
            "offer details (amount, wagering)": bool(offers),
            "a call to action": bool(CTA_RE.search(clean)),
            "a terms notice": bool(TERMS_RE.search(clean)),
        }
    return present


def freshness(clean):
    years = [int(y) for y in re.findall(r"\b(20[12]\d)\b", clean)]
    return {"latest": max(years) if years else None, "current": datetime.now().year}


# ---------- reference pages, plagiarism overlap and linked pages ----------
def docx_links(docx_bytes, clean):
    """External links from the document and plain URLs in the text (Google and mail links are skipped)."""
    found = []
    try:
        document = Document(io.BytesIO(docx_bytes))
        for rel in document.part.rels.values():
            if rel.reltype.endswith("/hyperlink") and rel.is_external:
                found.append(rel.target_ref)
    except Exception:
        pass
    found += re.findall(r"https?://[^\s)>\]\"'“”]+", clean)
    links = []
    for url in found:
        url = url.rstrip(".,;")
        host = urlparse(url).hostname or ""
        if urlparse(url).scheme not in ("http", "https") or re.search(r"(?:google|gstatic|googleapis)\.", host):
            continue
        if url not in links:
            links.append(url)
    return links[:8]


def parse_url_lines(raw):
    urls = []
    for line in raw.splitlines():
        line = line.strip()
        if line and not re.match(r"https?://", line, re.IGNORECASE) and "." in line and " " not in line:
            line = "https://" + line
        if re.match(r"https?://\S+$", line, re.IGNORECASE) and line not in urls:
            urls.append(line)
    return urls[:6]


def page_metrics(page_html, keyword):
    text = html_to_text(page_html)
    title = re.search(r"<title[^>]*>(.*?)</title>", page_html, re.IGNORECASE | re.DOTALL)
    return {
        "title": re.sub(r"\s+", " ", html.unescape(title.group(1))).strip()[:90] if title else "",
        "words": len(WORD_RE.findall(text)),
        "h2": len(re.findall(r"<h2\b", page_html, re.IGNORECASE)),
        "h3": len(re.findall(r"<h3\b", page_html, re.IGNORECASE)),
        "tables": len(re.findall(r"<table\b", page_html, re.IGNORECASE)),
        "images": len(re.findall(r"<img\b", page_html, re.IGNORECASE)),
        "faq": bool(re.search(r"frequently asked|\bFAQ", text)),
        "keyword": count_keyword(text, keyword),
        "text": text,
    }


def overlap_share(article_clean, page_text):
    """Share of the article's 8-word runs that also appear on another page (a copy-paste signal)."""
    words = _norm(" ".join(prose_paragraphs(article_clean))).split()
    shingles = {" ".join(words[i:i + 8]) for i in range(len(words) - 7)}
    if not shingles:
        return 0.0
    other = _norm(page_text).split()
    other_set = {" ".join(other[i:i + 8]) for i in range(len(other) - 7)}
    return round(len(shingles & other_set) / len(shingles) * 100, 1)


def check_reference_pages(audit, clean, urls):
    pages, cache = [], {}
    for url in urls[:6]:
        entry = {"url": url, "error": ""}
        try:
            metrics = page_metrics(fetch_page_html(url), audit["primary"]["keyword"])
            entry.update({k: v for k, v in metrics.items() if k != "text"})
            entry["overlap"] = overlap_share(clean, metrics["text"])
        except ValueError as error:
            entry["error"] = str(error)
        pages.append(entry)
    return pages


def check_bonus_offers(rows, fallback_urls):
    """Compare each offer with its own URL, or with the best-matching page among the fallback URLs."""
    cache, results = {}, []

    def page_for(url):
        if url not in cache:
            try:
                cache[url] = fetch_page_text(url)
            except ValueError as error:
                cache[url] = error
        return cache[url]

    for row in rows:
        candidates = [row["url"]] if row.get("url") else list(fallback_urls)
        entry = {"n": row["n"], "url": "", "status": "No URL", "checks": [], "error": ""}
        best = None
        for url in candidates:
            page = page_for(url)
            if isinstance(page, ValueError):
                entry["error"], entry["status"] = str(page), "Page error"
                continue
            status, checks = verify_offer(row, page)
            score = (status == "Matches", sum(1 for _, ok in checks if ok))
            if best is None or score > best[0]:
                best = (score, url, status, checks)
        if best:
            entry.update(url=best[1], status=best[2], checks=best[3], error="")
        results.append(entry)
    return results


def run_audit(
    text, main_keyword, primary_target, secondary, minimum_faqs, minimum_words,
    images=None, images_supported=False,
):
    results = []
    clean = text.strip()
    body = strip_markers(clean)
    word_count = len(WORD_RE.findall(body))

    outline = extract_outline(clean)
    h1s = [t for level, t in outline if level == 1]
    h2s = [t for level, t in outline if level == 2]
    h3s = [t for level, t in outline if level == 3]

    # Intro = first 100 words of normal paragraphs (headings and tables excluded).
    prose = re.sub(r"(?im)^[ \t]*(?:H[1-6][ \t]*:.*|#{1,6}[ \t]+.*|TABLE:[ \t]*)$", "", clean)
    prose_words = list(WORD_RE.finditer(prose))
    intro = prose[: prose_words[INTRO_WORDS - 1].end()] if len(prose_words) >= INTRO_WORDS else prose

    primary = keyword_stats(main_keyword.strip(), primary_target, body, intro, outline, word_count)
    secondary_stats = [
        keyword_stats(item["keyword"], item["target"], body, intro, outline, word_count)
        for item in secondary
    ]

    # ===== Content =====
    metrics = content_metrics(clean)
    results.append(result(
        "Content", "Word count",
        "PASS" if word_count >= minimum_words else "REVIEW",
        f"{word_count} words; target is {minimum_words}.",
        "Low" if word_count >= minimum_words else "High",
    ))
    if metrics["sentences"] >= 5:
        results.append(result(
            "Content", "Readability", "PASS" if metrics["flesch"] >= 50 else "REVIEW",
            f'Flesch reading ease {metrics["flesch"]:.0f} ({flesch_label(metrics["flesch"])}). '
            "Aim for 50 or higher for a general audience.",
            "Low" if metrics["flesch"] >= 50 else "Medium",
        ))
        results.append(result(
            "Content", "Average sentence length", "PASS" if metrics["avg_sentence"] <= 22 else "REVIEW",
            f'Sentences average {metrics["avg_sentence"]} words. Keep the average under about 22.',
            "Low" if metrics["avg_sentence"] <= 22 else "Medium",
        ))
    if metrics["paragraphs"]:
        results.append(result(
            "Content", "Paragraph length", "PASS" if metrics["long_paras"] == 0 else "REVIEW",
            "No paragraph is longer than 150 words." if metrics["long_paras"] == 0
            else f'{metrics["long_paras"]} paragraph(s) run over 150 words (longest: {metrics["longest_para"]}). Split them for easier reading.',
            "Low" if metrics["long_paras"] == 0 else "Medium",
        ))

    # ===== Keywords =====
    results.append(result(
        "Keywords", "Primary keyword frequency", primary["status"],
        f'Found {primary["count"]} of {primary["target"]} required occurrences.',
        "Low" if primary["status"] == "PASS" else "High",
    ))
    results.append(result(
        "Keywords", "Primary keyword in H1", "PASS" if primary["in_h1"] else "REVIEW",
        "The primary keyword appears in the H1." if primary["in_h1"]
        else "Consider using the primary keyword in the H1 when natural.",
        "Medium",
    ))
    results.append(result(
        "Keywords", f"Primary keyword in first {INTRO_WORDS} words",
        "PASS" if primary["in_intro"] else "REVIEW",
        "The primary keyword appears in the introduction." if primary["in_intro"]
        else "Consider mentioning the primary keyword early in the introduction.",
        "Medium",
    ))
    results.append(result(
        "Keywords", "Primary keyword in H2", "PASS" if primary["h2_hits"] else "REVIEW",
        f'The primary keyword appears in {primary["h2_hits"]} H2 heading(s).' if primary["h2_hits"]
        else "No H2 heading contains the primary keyword. Add it to one when it reads naturally.",
        "Medium",
    ))
    paragraphs_for_end = prose_paragraphs(clean)
    if len(paragraphs_for_end) >= 3:
        tail = " ".join(paragraphs_for_end[-2:])
        in_tail = count_keyword(tail, primary["keyword"]) > 0
        results.append(result(
            "Keywords", "Primary keyword in conclusion", "PASS" if in_tail else "REVIEW",
            "The closing paragraphs mention the primary keyword." if in_tail
            else "Mention the primary keyword once in the closing paragraphs.",
            "Low",
        ))
    if primary["count"] and word_count:
        results.append(result(
            "Keywords", "Primary keyword density",
            "REVIEW" if primary["density"] > 3 else "PASS",
            f'Keyword density is about {primary["density"]:.2f}% of words'
            + (". Above 3% can read as stuffing." if primary["density"] > 3 else ". That is a safe level."),
            "Medium",
        ))
    if secondary_stats:
        for s in secondary_stats:
            results.append(result(
                "Keywords", f'Secondary keyword: {s["keyword"]}', s["status"],
                f'Found {s["count"]} of {s["target"]} required occurrence(s).',
                "Low" if s["status"] == "PASS" else "Medium",
            ))
    else:
        results.append(result(
            "Keywords", "Secondary keyword coverage", "INFO",
            "No secondary keywords were supplied.", "Low",
        ))

    # ===== Headings =====
    results.append(result(
        "Headings", "H1 heading",
        "PASS" if len(h1s) == 1 else "REVIEW",
        f"Found {len(h1s)} H1 heading(s)." + (f" H1: {h1s[0]}" if h1s else ""),
        "Low" if len(h1s) == 1 else "High",
    ))
    if h1s:
        h1_len = len(h1s[0])
        results.append(result(
            "Headings", "H1 length", "PASS" if h1_len <= 70 else "REVIEW",
            f"The H1 is {h1_len} characters." + ("" if h1_len <= 70 else " Titles over about 70 characters get cut off in search results."),
            "Low",
        ))
    results.append(result(
        "Headings", "H2 headings", "PASS" if len(h2s) >= 3 else "REVIEW",
        f"Found {len(h2s)} H2 heading(s)." + ("" if len(h2s) >= 3 else " Use at least 3 to break the article into scannable sections."),
        "Low" if len(h2s) >= 3 else "Medium",
    ))
    skipped = []
    previous = 0
    for level, heading in outline:
        if previous and level > previous + 1:
            skipped.append(f"H{previous} → H{level} at “{heading[:40]}”")
        previous = level
    results.append(result(
        "Headings", "Heading hierarchy", "PASS" if not skipped else "REVIEW",
        "Headings step down one level at a time." if not skipped else "Skipped levels: " + "; ".join(skipped[:4]) + ".",
        "Low" if not skipped else "Medium",
    ))
    top_headings = h1s + h2s + h3s
    duplicates = [
        heading
        for heading, amount in Counter(x.casefold().strip() for x in top_headings).items()
        if amount > 1
    ]
    results.append(result(
        "Headings", "Duplicate headings", "REVIEW" if duplicates else "PASS",
        ("Possible duplicates: " + ", ".join(duplicates[:8]))
        if duplicates else "No duplicate H1-H3 headings detected.",
        "Medium" if duplicates else "Low",
    ))

    # ===== FAQs =====
    faqs = extract_faqs(clean)
    faq_count = len(faqs)
    has_faq_heading = any(re.match(r"(?i)^(?:faqs?|frequently asked questions)\b", t) for _, t in outline)
    results.append(result(
        "FAQs", "FAQ coverage", "PASS" if faq_count >= minimum_faqs else "REVIEW",
        f"Found approximately {faq_count} FAQ entries; target is {minimum_faqs}.",
        "Low" if faq_count >= minimum_faqs else "Medium",
    ))
    results.append(result(
        "FAQs", "FAQ section", "PASS" if has_faq_heading else "REVIEW",
        "A dedicated FAQ heading was found." if has_faq_heading
        else "No heading such as “Frequently Asked Questions” was found. A labelled section helps readers and search engines.",
        "Medium",
    ))

    # ===== Tables =====
    tables = parse_text_tables(clean)
    lines = [line.strip() for line in clean.splitlines() if line.strip()]
    table_blocks = len(tables)
    table_lines = [line for line in lines if "|" in line and not tables]
    tables_detected = table_blocks if table_blocks else (1 if len(table_lines) >= 2 else 0)
    results.append(result(
        "Tables", "Comparison table",
        "PASS" if tables_detected else "REVIEW",
        f"Found {table_blocks} Word table(s)." if table_blocks
        else (f"Found {len(table_lines)} possible table row(s)." if table_lines
              else "No tables detected. A comparison table helps readers weigh options. Images of tables cannot be detected."),
        "Low" if tables_detected else "Medium",
    ))
    if tables:
        uneven = sum(1 for t in tables if len({len(r) for r in t}) > 1)
        empty_cells = sum(1 for t in tables for r in t for c in r if not c)
        thin = sum(1 for t in tables if len(t) < 2)
        problems = []
        if uneven:
            problems.append(f"{uneven} table(s) have rows of different lengths")
        if empty_cells:
            problems.append(f"{empty_cells} empty cell(s)")
        if thin:
            problems.append(f"{thin} table(s) have only a header row")
        results.append(result(
            "Tables", "Table structure", "PASS" if not problems else "REVIEW",
            "Every table has a header row, data rows and no empty cells." if not problems else "; ".join(problems) + ".",
            "Low" if not problems else "Medium",
        ))

    # ===== Images =====
    images = images or []
    if images_supported:
        if not images:
            results.append(result(
                "Images", "Images present", "REVIEW",
                "No images were found in the document. Add relevant images if the page should have them.",
                "Medium",
            ))
        else:
            count_images = len(images)
            missing = sum(1 for i in images if i["alt_status"] == "missing")
            auto = sum(1 for i in images if i["alt_status"] == "auto")
            too_long = sum(1 for i in images if len(i["alt"]) > 125)
            heavy = sum(1 for i in images if is_heavy(i))
            with_keyword = sum(
                1 for i in images if i["alt"] and count_keyword(i["alt"], primary["keyword"])
            )
            alt_problems = missing + auto + too_long
            results.append(result(
                "Images", "Images present", "PASS", f"Found {count_images} image(s) in the document.", "Low",
            ))
            results.append(result(
                "Images", "Image alt text", "PASS" if alt_problems == 0 else "REVIEW",
                f"All {count_images} images have descriptive alt text." if alt_problems == 0
                else f"{missing} of {count_images} image(s) have no alt text; {auto} have auto-generated "
                     f"alt text; {too_long} alt text(s) are longer than 125 characters.",
                "Low" if alt_problems == 0 else ("High" if missing else "Medium"),
            ))
            alts = [i["alt"].strip() for i in images if i["alt_status"] == "ok"]
            weak = [a for a in alts if len(a) < 8 or re.search(r"\.(?:png|jpe?g|gif|webp)$|^(?:img|image|screenshot|photo)[\s_-]*\d*$", a, re.IGNORECASE)]
            repeated_alts = [a for a, n in Counter(x.lower() for x in alts).items() if n > 1]
            if alts:
                results.append(result(
                    "Images", "Alt text quality", "PASS" if not (weak or repeated_alts) else "REVIEW",
                    "Alt texts are descriptive and unique." if not (weak or repeated_alts)
                    else f"{len(weak)} alt text(s) are too short or look like file names; {len(repeated_alts)} alt text(s) are reused on several images.",
                    "Low",
                ))
            if count_images > missing:
                results.append(result(
                    "Images", "Primary keyword in image alt text",
                    "PASS" if with_keyword else "REVIEW",
                    f"{with_keyword} of {count_images} image alt text(s) mention the primary keyword.",
                    "Low" if with_keyword else "Medium",
                ))
            results.append(result(
                "Images", "Image file size and dimensions", "PASS" if heavy == 0 else "REVIEW",
                f"All images are under {IMG_MAX_KB} KB and {IMG_MAX_PX}px wide." if heavy == 0
                else f"{heavy} of {count_images} image(s) are over {IMG_MAX_KB} KB or wider than "
                     f"{IMG_MAX_PX}px. Compress them before publishing.",
                "Low" if heavy == 0 else "Medium",
            ))

    # ===== Grammar and style =====
    grammar = grammar_report(body, clean)

    def example_text(items, limit=3):
        return " ".join(f"“…{i['left'][-25:]}{i['hit']}{i['right'][:25]}…”" for i in items[:limit])

    results.append(result(
        "Grammar", "Double spaces", "PASS" if not grammar["double_spaces"] else "REVIEW",
        "No double spaces found." if not grammar["double_spaces"]
        else f'{len(grammar["double_spaces"])} double space(s) found. The optimizer removes them automatically.',
        "Low",
    ))
    results.append(result(
        "Grammar", "Repeated words", "PASS" if not grammar["repeated"] else "REVIEW",
        "No repeated words found." if not grammar["repeated"]
        else f'{len(grammar["repeated"])} repeated word(s): ' + example_text(grammar["repeated"]),
        "Medium",
    ))
    results.append(result(
        "Grammar", "Punctuation spacing", "PASS" if not grammar["punctuation"] else "REVIEW",
        "No spacing problems around punctuation." if not grammar["punctuation"]
        else f'{len(grammar["punctuation"])} spot(s) with a space before punctuation or none after it.',
        "Low",
    ))
    results.append(result(
        "Grammar", "Common mistakes", "PASS" if not grammar["mistakes"] else "REVIEW",
        "No common slips such as “is are” or “could of” found." if not grammar["mistakes"]
        else f'{len(grammar["mistakes"])} possible slip(s): ' + example_text(grammar["mistakes"]),
        "Medium",
    ))
    if grammar["sentence_count"] >= 5:
        results.append(result(
            "Grammar", "Long sentences", "PASS" if len(grammar["long_sentences"]) <= 1 else "REVIEW",
            f'{len(grammar["long_sentences"])} sentence(s) over 35 words.'
            + ("" if len(grammar["long_sentences"]) <= 1 else " Split them for clarity."),
            "Low",
        ))
        passive_share = round(len(grammar["passive"]) / grammar["sentence_count"] * 100)
        results.append(result(
            "Grammar", "Passive voice estimate", "PASS" if passive_share <= 20 else "REVIEW",
            f"About {passive_share}% of sentences look passive (rule-based estimate). Keep it under about 20%.",
            "Low",
        ))

    # ===== Bonuses (applicable only when the article discusses offers) =====
    bonuses = analyze_bonuses(clean)
    offers = bonuses["offers"]
    if offers:
        n = len(offers)
        with_wager = sum(1 for o in offers if o["wagering"])
        results.append(result(
            "Bonuses", "Wagering requirements stated", "PASS" if with_wager == n else "REVIEW",
            f"All {n} offer(s) state their wagering requirement." if with_wager == n
            else f"{n - with_wager} of {n} offer(s) do not state wagering. Readers need it to judge the bonus.",
            "High",
        ))
        deposit_offers = [o for o in offers if o["percent"]]
        if deposit_offers:
            with_dep = sum(1 for o in deposit_offers if o["min_deposit"])
            results.append(result(
                "Bonuses", "Minimum deposit stated", "PASS" if with_dep == len(deposit_offers) else "REVIEW",
                f"All {len(deposit_offers)} deposit-match offer(s) give a minimum deposit." if with_dep == len(deposit_offers)
                else f"{len(deposit_offers) - with_dep} of {len(deposit_offers)} deposit-match offer(s) give no minimum deposit.",
                "Medium",
            ))
        with_exp = sum(1 for o in offers if o["expiry"])
        results.append(result(
            "Bonuses", "Offer expiry stated", "PASS" if with_exp else "REVIEW",
            f"{with_exp} of {n} offer(s) say how long the bonus is valid." if with_exp
            else "No offer says how long the bonus stays valid.",
            "Low",
        ))
        results.append(result(
            "Bonuses", "Terms and conditions notice", "PASS" if bonuses["has_terms"] else "REVIEW",
            "The article points readers to the bonus terms." if bonuses["has_terms"]
            else "Add a line such as “T&Cs apply” near the offers.",
            "High",
        ))
        results.append(result(
            "Bonuses", "Age and responsible gambling notice", "PASS" if bonuses["has_responsible"] else "REVIEW",
            "An age or responsible gambling notice was found." if bonuses["has_responsible"]
            else "Add an 18+ / responsible gambling notice. Most regulators and ad platforms require it.",
            "High",
        ))
        results.append(result(
            "Bonuses", "Affiliate disclosure", "PASS" if bonuses["has_affiliate"] else "REVIEW",
            "An affiliate or advertising disclosure was found." if bonuses["has_affiliate"]
            else "No affiliate disclosure was found. Tell readers if you earn commission from these links.",
            "Medium",
        ))
        results.append(result(
            "Bonuses", "Risky promotional wording", "PASS" if not bonuses["risky"] else "REVIEW",
            "No risky claims such as “risk-free” or “guaranteed” found." if not bonuses["risky"]
            else "Risky wording found: " + ", ".join(f"“{w}”" for w in bonuses["risky"][:6]) + ". Gambling ads can't promise wins.",
            "High",
        ))
        codes = [o["code"] for o in offers if o["code"]]
        results.append(result(
            "Bonuses", "Bonus codes", "INFO",
            ("Codes found: " + ", ".join(dict.fromkeys(codes)) + ". Test each one on the casino site.") if codes
            else "No bonus codes found in the text.",
            "Low",
        ))
    else:
        results.append(result(
            "Bonuses", "Bonus content", "INFO",
            "No bonus offers were detected. This section applies when the article lists bonuses, free spins or codes.",
            "Low",
        ))

    # ===== Editorial (automated, rule-based) =====
    claims = analyze_claims(clean)
    originality = originality_report(clean)
    intent = detect_intent(primary["keyword"])
    gaps = intent_gaps(intent, clean, primary, tables_detected, faq_count, len(h2s), offers)
    missing_intent = [name for name, ok in gaps.items() if not ok]
    fresh = freshness(clean)
    results.append(result(
        "Editorial", "Search intent match", "PASS" if not missing_intent else "REVIEW",
        f"The keyword reads as {intent.lower()} intent. "
        + ("The article has what readers with that intent usually expect." if not missing_intent
           else "Readers usually expect " + ", ".join(missing_intent) + ", which the article lacks."),
        "Medium",
    ))
    if fresh["latest"] is None:
        results.append(result("Editorial", "Content freshness", "INFO", "No year is mentioned. Dated titles such as “2026” often help freshness.", "Low"))
    else:
        results.append(result(
            "Editorial", "Content freshness", "PASS" if fresh["latest"] >= fresh["current"] else "REVIEW",
            f'The latest year mentioned is {fresh["latest"]}.' + ("" if fresh["latest"] >= fresh["current"] else f' It is {fresh["current"]} now, so update the dates and figures.'),
            "Medium",
        ))
    results.append(result(
        "Editorial", "Unsupported superlatives", "PASS" if len(claims["unsupported"]) <= 3 else "REVIEW",
        f'{len(claims["unsupported"])} claim(s) such as “best” or “fastest” have no figure or source nearby.'
        + ("" if len(claims["unsupported"]) <= 3 else " Back them with a number, a test result or a source."),
        "Medium",
    ))
    results.append(result(
        "Editorial", "Absolute claims", "PASS" if not claims["absolute"] else "REVIEW",
        "No absolute claims such as “always” or “completely safe” found." if not claims["absolute"]
        else f'{len(claims["absolute"])} absolute claim(s) found. Soften or support them.',
        "Medium",
    ))
    if claims["is_casino"]:
        results.append(result(
            "Editorial", "Licensing information", "PASS" if claims["has_license"] else "REVIEW",
            "Licensing or regulation is mentioned." if claims["has_license"]
            else "No licence or regulator is mentioned. Readers and reviewers expect it for gambling brands.",
            "High",
        ))
        results.append(result(
            "Editorial", "Local law and jurisdiction notice", "PASS" if claims["has_jurisdiction"] else "REVIEW",
            "A local-law or availability notice was found." if claims["has_jurisdiction"]
            else "Add a note that availability and legality depend on the reader's country.",
            "High",
        ))
    repeats = originality["duplicates"]
    results.append(result(
        "Editorial", "Repeated text", "PASS" if (not repeats and originality["repeat_share"] < 5) else "REVIEW",
        f'{len(repeats)} duplicate sentence(s); {originality["repeat_share"]}% of the text repeats earlier wording.'
        + ("" if (not repeats and originality["repeat_share"] < 5) else " Rewrite the repeated parts."),
        "Medium",
    ))
    results.append(result(
        "Editorial", "Filler and cliché phrases", "PASS" if len(originality["filler"]) <= 3 else "REVIEW",
        f'{len(originality["filler"])} stock phrase(s) such as “look no further” found.',
        "Low",
    ))
    results.append(result(
        "Editorial", "Full web plagiarism scan", "INFO",
        "Scanning the whole web needs a search index, which this app does not have. Paste competitor or source URLs "
        "in the Editorial audit to compare wording with those pages.",
        "Medium",
    ))
    if offers:
        results.append(result(
            "Editorial", "Bonus figures verified", "INFO",
            "Open the Bonus audit to compare each figure with the official page.", "High",
        ))

    categories, overall = build_scores(results)
    scored = [r for r in results if r["Status"] in ("PASS", "REVIEW")]
    passed = sum(1 for r in scored if r["Status"] == "PASS")

    return {
        "results": results,
        "word_count": word_count,
        "score": overall["score"],
        "grade": grade_for(overall["score"]),
        "categories": categories,
        "fixes": priority_fixes(results),
        "passed": passed,
        "scored": len(scored),
        "primary": primary,
        "secondary": secondary_stats,
        "outline": outline,
        "heading_counts": (len(h1s), len(h2s), len(h3s)),
        "faq_count": faq_count,
        "faqs": faqs,
        "tables_detected": tables_detected,
        "tables": tables,
        "metrics": metrics,
        "grammar": grammar,
        "bonuses": bonuses,
        "editorial": {"claims": claims, "originality": originality, "intent": intent, "gaps": gaps, "fresh": fresh},
        "images": images,
        "images_supported": images_supported,
    }


def keyword_rows(audit):
    rows = []
    for kind, item in [("Primary", audit["primary"])] + [("Secondary", s) for s in audit["secondary"]]:
        rows.append({
            "Type": kind,
            "Keyword": item["keyword"],
            "Found": item["count"],
            "Target": item["target"],
            "Status": item["status"],
            "Density %": item["density"],
            "In H1": "Yes" if item["in_h1"] else "No",
            "In heading (H1-H3)": "Yes" if item["in_heading"] else "No",
            f"In first {INTRO_WORDS} words": "Yes" if item["in_intro"] else "No",
        })
    return rows


# -------------------- KEYWORD OPTIMIZER AND DOCUMENT FORMATTING (rule-based, no AI) --------------------
OPT_DETERMINERS = r"(?:the|these|those|our|your|all|many|some|most|any|other)"
# The keyword only ever appears as the object of a preposition or verb, never as the subject,
# so singular and plural phrases both stay grammatical.
SENTENCE_TEMPLATES = [
    "If you are researching {kw}, the points in this section are a good place to start.",
    "For anyone comparing {kw}, a few extra checks can make the decision easier.",
    "When it comes to {kw}, it pays to look closely at the details before choosing.",
    "This part of the guide keeps {kw} in focus so your options stay easy to compare.",
    "Readers interested in {kw} will find the main points summarised here.",
    "Keep {kw} in mind as you read on, because the next points build on it.",
    "Anyone new to {kw} should take a moment to read this section carefully.",
    "To get more from your search for {kw}, it helps to compare more than one option.",
    "Before settling on {kw}, it is worth checking how each option handles the basics.",
    "Choosing {kw} comes down to a handful of clear factors, which are covered here.",
    "A closer look at {kw} makes the trade-offs much easier to see.",
    "Many readers start their research on {kw} by comparing the basics first.",
    "With {kw} in mind, the details below are easy to put into practice.",
    "This overview of {kw} is meant to help you decide with confidence.",
]
STOP_WORDS = {"the", "and", "for", "best", "top", "with", "how", "your", "you", "are", "what", "guide", "new"}
NON_TEXT_RUN = "./w:drawing | ./w:pict | ./w:object | ./w:fldChar | ./w:instrText"
PROTECTED_PARAGRAPH = (
    ".//w:drawing | .//w:pict | .//w:object | .//w:br | .//w:sectPr | .//w:fldChar | "
    ".//w:bookmarkStart | .//w:footnoteReference | .//w:commentRangeStart"
)
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
MAX_SENTENCES_PER_SECTION = 2


SUPERLATIVES = {
    "best", "top", "fastest", "safest", "leading", "biggest", "newest", "cheapest", "finest",
    "greatest", "largest", "most", "easiest", "quickest", "highest", "lowest", "popular",
}


def _phrase(keyword):
    """Keyword as it should read inside a sentence: 'best crypto casinos' -> 'the best crypto casinos'."""
    first = keyword.split()[0].lower() if keyword.split() else ""
    return f"the {keyword}" if first in SUPERLATIVES else keyword


def _spread(items, n):
    """Pick n items evenly spaced across the list."""
    if n <= 0:
        return []
    if n >= len(items):
        return list(items)
    return [items[int((j + 0.5) * len(items) / n)] for j in range(n)]


def _kw_terms(keyword):
    return {
        w.lower().rstrip("s")
        for w in re.findall(r"[A-Za-z0-9']+", keyword)
        if len(w) > 2 and w.lower() not in STOP_WORDS
    }


def _relevance(info, terms):
    """How many of the keyword's content words already appear in this paragraph or its section title."""
    if not terms:
        return 0
    words = {w.rstrip("s") for w in re.findall(r"[a-z0-9']+", (info["text"] + " " + info["section"]).lower())}
    return sum(1 for term in terms if term in words)


def _pick_paragraphs(pool, n, terms):
    """Split the pool into n position bins and take the most relevant paragraph from each bin."""
    if n <= 0 or not pool:
        return []
    n = min(n, len(pool))
    size = len(pool) / n
    picks = []
    for j in range(n):
        start = int(j * size)
        chunk = pool[start:int((j + 1) * size)] or [pool[min(start, len(pool) - 1)]]
        middle = (len(chunk) - 1) / 2
        best = max(
            range(len(chunk)),
            key=lambda k: (_relevance(chunk[k], terms), -abs(k - middle)),
        )
        picks.append(chunk[best])
    return picks


def _paragraph_infos(document):
    paragraphs = document.paragraphs
    has_h1 = any(
        re.match(r"(?i)^heading\s*1$", p.style.name or "") for p in paragraphs if p.style is not None
    )
    infos, section_name = [], "Before the first heading"
    for idx, p in enumerate(paragraphs):
        runs = p.runs
        level = heading_level(p, has_h1) if p.text.strip() else None
        if level:
            section_name = p.text.strip()
        style = p.style.name if p.style is not None and p.style.name else ""
        infos.append({
            "idx": idx, "runs": runs, "text": "".join(r.text for r in runs), "full_text": p.text,
            "level": level, "section": section_name, "style": style,
            "drawing": bool(_XP_DRAWING(p._p)),
        })
    return infos


def _sentence_eligible(info):
    text = info["text"].strip()
    return bool(
        info["level"] is None
        and not info["drawing"]
        and len(text) >= 60
        and text[-1] in ".!"
        and text == info["full_text"].strip()
        and not re.match(r"(?i)^(list|caption|title|subtitle|toc|header|footer)", info["style"])
        and not re.match(r"(?i)^q(?:uestion)?\s*\d*\s*[:.)]", text)
    )


def _locate_run(runs, position):
    start = 0
    for index, run in enumerate(runs):
        end = start + len(run.text)
        if start <= position < end:
            return index, position - start
        start = end
    return None


def _expansion_candidates(infos, keyword, taken):
    """Places where a shorter form of the keyword already appears after a determiner."""
    words = keyword.split()
    found = []
    if len(words) < 2:
        return found
    min_match = 2 if len(words) >= 3 else 1
    for i in range(1, len(words) - min_match + 1):  # keep at least two words of a longer keyword as the match
        partial = " ".join(words[i:])
        prefix = " ".join(words[:i]) + " "
        pattern = re.compile(
            r"(?<!\w)(" + OPT_DETERMINERS + r")\s+(" + re.escape(partial) + r")(?!\w)", re.IGNORECASE
        )
        for info in infos:
            if info["level"] is not None:
                continue
            for match in pattern.finditer(info["text"]):
                if prefix.split()[0].lower() in SUPERLATIVES and match.group(1).lower() not in ("the", "all", "many", "some", "most"):
                    continue  # "these best crypto casinos" reads badly
                position = match.start(2)
                if (info["idx"], position) in taken:
                    continue
                located = _locate_run(info["runs"], position)
                if located is None:
                    continue
                run_index, offset = located
                if info["runs"][run_index]._r.xpath(NON_TEXT_RUN):
                    continue
                text = info["text"]
                found.append({
                    "kind": "Expand", "para": info["idx"], "section": info["section"],
                    "run_idx": run_index, "offset": offset, "position": position,
                    "text": prefix,
                    "left": text[max(0, position - 70):position],
                    "right": text[position:position + 70],
                })
    found.sort(key=lambda s: (s["para"], s["position"]))
    return found


GENERIC_NOUNS = r"(?:sites|platforms|operators|brands|options|providers|websites|casinos|services|companies|sportsbooks|bookmakers|venues)"
GENERIC_SINGULAR = r"(?:site|platform|operator|brand|option|provider|website|casino|service|company|sportsbook|bookmaker|venue)"
SWAP_PLURAL_RE = re.compile(
    r"(?<!\w)(the|these|those|many|some|most|all|other|our|your)\s+(?:(?:top|leading|popular|new|major|trusted|reputable|licensed|available|different)\s+)?"
    + GENERIC_NOUNS + r"(?!\w)", re.IGNORECASE)
SWAP_ADJ_RE = re.compile(r"(?<!\w)(best|top|leading|fastest|safest|biggest|newest)\s+" + GENERIC_NOUNS + r"(?!\w)", re.IGNORECASE)
SWAP_SINGULAR_RE = re.compile(r"(?<!\w)(each|every|any)\s+" + GENERIC_SINGULAR + r"(?!\w)", re.IGNORECASE)
PHRASE_ENDINGS = [" for {kw}", " in {kw}", " on {kw}"]
SENTENCE_END_RE = re.compile(r"[a-z0-9][.!](?=\s+[A-Z\"“]|\s*$)")


def _is_entity_keyword(keyword):
    """A plural noun phrase ('best crypto casinos') can replace generic nouns such as 'these sites'."""
    words = keyword.lower().split()
    return bool(words) and words[-1].endswith("s") and not words[-1].endswith("ss") and words[0] not in {"how", "what", "why", "when", "where", "who", "can", "is", "are"}


def _match_case(original, text):
    return text[:1].upper() + text[1:] if original[:1].isupper() else text


def _swap_candidates(infos, keyword, claimed):
    """Generic wording in the existing text that can become the keyword ('these sites' -> 'the best crypto casinos')."""
    if not _is_entity_keyword(keyword):
        return []
    superlative = keyword.split()[0].lower() in SUPERLATIVES
    found = []
    for info in infos:
        if info["level"] is not None or info["drawing"]:
            continue
        text = info["text"]
        for pattern in (SWAP_ADJ_RE, SWAP_PLURAL_RE, SWAP_SINGULAR_RE):
            for match in pattern.finditer(text):
                det = match.group(1).lower()
                if pattern is SWAP_ADJ_RE:
                    if det != keyword.split()[0].lower():
                        continue
                    new = keyword  # "best operators" -> "best crypto casinos"
                elif pattern is SWAP_SINGULAR_RE:
                    new = f"{det} of the {keyword}" if det != "every" else f"every one of the {keyword}"
                elif det in ("the", "these", "those"):
                    new = f"the {keyword}" if superlative else f"{det} {keyword}"
                elif det in ("many", "some", "most", "all"):
                    new = f"{det} of the {keyword}" if superlative else f"{det} {keyword}"
                else:
                    if superlative:
                        continue
                    new = f"{det} {keyword}"
                if count_keyword(match.group(0), keyword):
                    continue
                located = _locate_run(info["runs"], match.start())
                if located is None:
                    continue
                run_index, offset = located
                run = info["runs"][run_index]
                if run._r.xpath(NON_TEXT_RUN) or offset + len(match.group(0)) > len(run.text):
                    continue
                if not _range_free(claimed, info["idx"], match.start(), match.end()):
                    continue
                found.append({
                    "kind": "Swap", "para": info["idx"], "section": info["section"],
                    "run_idx": run_index, "offset": offset, "position": match.start(),
                    "old": match.group(0), "text": _match_case(match.group(0), new),
                    "left": text[max(0, match.start() - 60):match.start()],
                    "right": text[match.end():match.end() + 60],
                })
    found.sort(key=lambda c: (c["para"], c["position"]))
    return found


NEAR_STOP = {"the", "a", "an", "of", "and", "or", "to", "in", "on", "for", "with", "is", "are", "was", "were", "be", "we", "you", "it",
             "our", "your", "their", "this", "that", "these", "those", "at", "by", "as", "from", "can", "will", "do", "does", "how", "what"}


def _near_candidates(infos, keyword, claimed):
    """A phrase that is one word away from the keyword ('top crypto casinos' -> 'best crypto casinos'): swap that one word."""
    kw_words = keyword.split()
    n = len(kw_words)
    if n < 2:
        return []
    low = [w.lower() for w in kw_words]
    found = []
    for info in infos:
        if info["level"] is not None or info["drawing"]:
            continue
        text = info["text"]
        tokens = list(re.finditer(r"[A-Za-z][A-Za-z'\-]*", text))
        for i in range(len(tokens) - n + 1):
            window = tokens[i:i + n]
            if any(text[window[j].end():window[j + 1].start()] != " " for j in range(n - 1)):
                continue
            words = [t.group(0) for t in window]
            diff = [j for j in range(n) if words[j].lower() != low[j]]
            if len(diff) != 1:
                continue
            j = diff[0]
            old_w, new_w = words[j], kw_words[j]
            lo, ln = old_w.lower(), new_w.lower()
            if len(old_w) < 3 or lo in NEAR_STOP or ln in NEAR_STOP or lo.startswith(ln) or ln.startswith(lo):
                continue
            if n == 2 and all(w.lower() in NEAR_STOP for k, w in enumerate(words) if k != j):
                continue
            if old_w[:1].isupper() and not (window[j].start() == 0 or text[:window[j].start()].rstrip().endswith((".", "!", "?", ":"))):
                continue  # looks like a proper noun
            if text[window[j].start() - 1:window[j].start()] == "-" or text[window[j].end():window[j].end() + 1] == "-":
                continue
            start, end = window[j].start(), window[j].end()
            located = _locate_run(info["runs"], start)
            if located is None:
                continue
            run_index, offset = located
            run = info["runs"][run_index]
            if run._r.xpath(NON_TEXT_RUN) or offset + (end - start) > len(run.text):
                continue
            if not _range_free(claimed, info["idx"], start, end):
                continue
            found.append({
                "kind": "Swap", "para": info["idx"], "section": info["section"],
                "run_idx": run_index, "offset": offset, "position": start,
                "old": old_w, "text": _match_case(old_w, new_w),
                "left": text[max(0, start - 60):start], "right": text[end:end + 60],
            })
    found.sort(key=lambda c: (c["para"], c["position"]))
    return found


def keyword_hits(text, keywords):
    """How many keyword occurrences (any assigned keyword) a paragraph holds. Overlapping matches count once."""
    spans = []
    for keyword in keywords:
        for m in re.finditer(r"(?<!\w)" + re.escape(keyword.strip()) + r"(?!\w)", text, flags=re.IGNORECASE):
            spans.append((m.start(), m.end()))
    spans.sort()
    merged = []
    for start, end in spans:
        if merged and start < merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], end)
        else:
            merged.append([start, end])
    return len(merged)


def _range_free(claimed, para, start, end):
    return all(end <= a or start >= b for a, b in claimed.get(para, []))


def _phrase_candidates(infos, keyword, claimed, used_ends):
    """Ends of existing sentences where a short phrase can be attached ('... , especially for the best crypto casinos.')."""
    found = []
    for info in infos:
        if info["level"] is not None or info["drawing"] or info["text"] != info["full_text"]:
            continue
        if re.match(r"(?i)^(list|caption|title|subtitle|toc|header|footer)", info["style"]):
            continue
        text = info["text"]
        if re.match(r"(?i)^\s*q(?:uestion)?\s*\d*\s*[:.)]", text) or len(text.strip()) < 60:
            continue
        previous_end = 0
        for match in SENTENCE_END_RE.finditer(text):
            end = match.end() - 1  # index of the punctuation mark
            sentence = text[previous_end:end]
            previous_end = match.end()
            if len(sentence.split()) < 7 or count_keyword(sentence, keyword):
                continue
            if (info["idx"], end) in used_ends or not _range_free(claimed, info["idx"], end, end + 1):
                continue
            located = _locate_run(info["runs"], end)
            if located is None:
                continue
            run_index, offset = located
            if info["runs"][run_index]._r.xpath(NON_TEXT_RUN):
                continue
            found.append({
                "para": info["idx"], "section": info["section"], "run_idx": run_index, "offset": offset,
                "position": end, "left": text[max(0, end - 100):end], "text": info["text"],
            })
    return found


def build_suggestions(source_bytes, keyword_items, generation, word_count, max_density, exact=False, allow_phrase=False, blocked_paras=(), allow_headings=False):
    """
    Plan where each missing keyword occurrence goes, without stuffing:
      * density caps (primary <= max_density %, each secondary <= half of that),
      * at most one added sentence per paragraph and two per section,
      * added sentences are not placed in neighbouring paragraphs when there is room,
      * paragraphs already using the keyword are skipped,
      * the most topically relevant paragraph in each part of the article is preferred.
    Returns (suggestions, notes).
    """
    document = Document(io.BytesIO(source_bytes))
    infos = _paragraph_infos(document)
    taken, used, used_headings = set(), set(), set()
    section_use = Counter()
    extra_used = {}
    claimed, used_ends = {}, set()
    suggestions, notes = [], []
    template_counter = 0
    # Existing occurrences of ANY assigned keyword are protected: no edit may touch or break them.
    for _label, _stats in keyword_items:
        _pattern = r"(?<!\w)" + re.escape(_stats["keyword"].strip()) + r"(?!\w)"
        for _info in infos:
            for _m in re.finditer(_pattern, _info["text"], flags=re.IGNORECASE):
                claimed.setdefault(_info["idx"], []).append((_m.start(), _m.end()))
    heading_pool = [
        i for i in infos
        if i["level"] == 2 and len(i["full_text"].strip()) <= 45
        and not i["full_text"].strip().endswith(("?", ":"))
        and not re.search(r"(?i)\bfaq|frequently asked|conclusion|summary|final thoughts", i["full_text"])
    ]
    all_heading_text = [i["full_text"] for i in infos if i["level"]]

    _all_kw = [st_["keyword"] for _l, st_ in keyword_items]
    for _info in infos:  # a paragraph that already holds a keyword never gets a second one
        if keyword_hits(_info["text"], _all_kw) >= 1:
            claimed.setdefault(_info["idx"], []).append((0, 10 ** 9))
    for _blocked in blocked_paras:
        claimed.setdefault(_blocked, []).append((0, 10 ** 9))
    # One keyword per paragraph means the free paragraphs are shared. Split them fairly, so the primary
    # keyword cannot use them all and leave the secondary keywords with nothing.
    _free = len([i for i in infos if i["level"] is None and not i["drawing"] and len(i["text"].strip()) >= 40
                 and keyword_hits(i["text"], _all_kw) == 0 and i["idx"] not in set(blocked_paras)])
    if allow_phrase and allow_headings:  # headings can also take a keyword
        _free += len([i for i in infos if i["level"] in (2, 3) and 8 <= len(i["full_text"].strip()) <= 70
                      and keyword_hits(i["text"], _all_kw) == 0 and i["idx"] not in set(blocked_paras)
                      and not re.search(r"(?i)\bfaq|frequently asked|conclusion|summary|final thoughts|introduction", i["full_text"])])
    _wants = {st_["keyword"]: max(0, st_["target"] - st_["count"]) for _l, st_ in keyword_items}
    _total = sum(_wants.values())
    quota = dict(_wants)
    if _total > _free:
        _exact = {k: w * _free / _total for k, w in _wants.items()}
        quota = {k: min(_wants[k], int(v)) for k, v in _exact.items()}
        for k in sorted(_wants, key=lambda k: (_exact[k] - quota[k], _wants[k]), reverse=True):
            if sum(quota.values()) >= _free:
                break
            if quota[k] < _wants[k]:
                quota[k] += 1
        for k in _wants:  # every keyword that is wanted gets at least one paragraph while any are free
            if _wants[k] > 0 and quota[k] == 0 and sum(quota.values()) < _free:
                quota[k] = 1
    for order, (label, stats) in enumerate(keyword_items):
        keyword = stats["keyword"]
        for _done in suggestions:  # one added keyword per paragraph: a paragraph that took an edit is closed
            claimed.setdefault(_done["para"], []).append((0, 10 ** 9))
        want = stats["target"] - stats["count"]
        if want <= 0:
            continue
        phrase_words = max(1, len(keyword.split()))
        cap_pct = max_density if label == "Primary" else max_density / 2
        room = max(0, int(cap_pct / 100 * max(word_count, 1) / phrase_words) - stats["count"])
        need = want if exact else min(want, room)
        if exact and room < want:
            notes.append({
                "keyword": keyword, "kind": "dense", "missing": want - room,
                "detail": f"{want - room} of the additions go past the {cap_pct:g}% density guide",
                "words_needed": int(stats["target"] * phrase_words / (cap_pct / 100)),
            })
        if need < want:
            notes.append({
                "keyword": keyword, "kind": "capped", "missing": want - need,
                "detail": f"capped at {cap_pct:g}% density",
                "words_needed": int(stats["target"] * phrase_words / (cap_pct / 100)),
            })
        share_gap = max(0, need - quota.get(keyword, need))
        need = min(need, quota.get(keyword, need))
        remaining = need
        terms = _kw_terms(keyword)

        # 1) Expand shorter forms already in the text ("the crypto casinos" -> "the best crypto casinos")
        pool, seen_paragraphs = [], set()
        for candidate in _expansion_candidates(infos, keyword, taken):
            if candidate["para"] in seen_paragraphs:
                continue
            if count_keyword(infos[candidate["para"]]["text"], keyword) >= 2:
                continue
            if not _range_free(claimed, candidate["para"], candidate["position"], candidate["position"] + 1):
                continue  # that paragraph already holds a keyword
            seen_paragraphs.add(candidate["para"])
            pool.append(candidate)
        for item in _spread(pool, remaining):
            taken.add((item["para"], item["position"]))
            claimed.setdefault(item["para"], []).append((item["position"], item["position"] + 1))
            item.update({"keyword": keyword, "label": label})
            suggestions.append(item)
            remaining -= 1
        for _d in suggestions:  # one added keyword per paragraph: close paragraphs that already took an edit
            claimed.setdefault(_d["para"], []).append((0, 10 ** 9))

        # 1b) A phrase one word away from the keyword ("top crypto casinos" -> "best crypto casinos")
        if remaining > 0:
            near_pool, near_paras = [], set()
            for candidate in _near_candidates(infos, keyword, claimed):
                if candidate["para"] in near_paras or count_keyword(infos[candidate["para"]]["text"], keyword) >= 2:
                    continue
                near_paras.add(candidate["para"])
                near_pool.append(candidate)
            for item in _spread(near_pool, remaining):
                claimed.setdefault(item["para"], []).append((item["position"], item["position"] + len(item["old"])))
                item.update({"keyword": keyword, "label": label})
                suggestions.append(item)
                remaining -= 1
        for _d in suggestions:  # one added keyword per paragraph: close paragraphs that already took an edit
            claimed.setdefault(_d["para"], []).append((0, 10 ** 9))

        # 1c) Swap generic wording for the keyword ("these sites" -> "the best crypto casinos")
        if remaining > 0:
            swap_pool, swap_paragraphs = [], set()
            for candidate in _swap_candidates(infos, keyword, claimed):
                if candidate["para"] in swap_paragraphs or count_keyword(infos[candidate["para"]]["text"], keyword) >= 2:
                    continue
                swap_paragraphs.add(candidate["para"])
                swap_pool.append(candidate)
            for item in _spread(swap_pool, remaining):
                claimed.setdefault(item["para"], []).append((item["position"], item["position"] + len(item["old"])))
                item.update({"keyword": keyword, "label": label})
                suggestions.append(item)
                remaining -= 1
        for _d in suggestions:  # one added keyword per paragraph: close paragraphs that already took an edit
            claimed.setdefault(_d["para"], []).append((0, 10 ** 9))

        # 1d) Last resort: a short phrase at the end of an existing sentence (no new sentence)
        if remaining > 0 and allow_phrase:
            phrase_pool, phrase_paras = [], Counter()
            for candidate in _phrase_candidates(infos, keyword, claimed, used_ends):
                if phrase_paras[candidate["para"]] >= 1 \
                        or count_keyword(infos[candidate["para"]]["text"], keyword) >= 2:
                    continue
                phrase_paras[candidate["para"]] += 1
                phrase_pool.append(candidate)
            the = "the " if keyword.split()[0].lower() in SUPERLATIVES else ""
            def _fit(c):  # how well this spot matches the keyword's topic; FAQ and conclusion sections get a bonus
                body = c["text"].lower()
                topic = sum(1 for t in terms if t in body)
                bonus = 1 if re.search(r"(?i)faq|frequently asked|conclusion|final|summary", infos[c["para"]]["section"]) else 0
                return topic + bonus
            phrase_pool.sort(key=lambda c: (-_fit(c), c["para"]))
            phrase_pool = phrase_pool[:max(remaining * 3, 6)]
            for item in _spread(phrase_pool, remaining):
                template_counter += 1
                lowered = keyword.lower()
                if re.search(r"\bcasinos?\b|\bsites?\b", lowered) and not re.search(r"pokies|slots|games", lowered):
                    ending = " at {kw}"
                else:
                    ending = " for {kw}"
                item.pop("text", None)
                item.update({"kind": "Phrase", "keyword": keyword, "label": label,
                             "text": ending.format(kw=the + keyword)})
                used_ends.add((item["para"], item["position"]))
                claimed.setdefault(item["para"], []).append((item["position"], item["position"] + 1))
                suggestions.append(item)
                remaining -= 1

        # 1e) Headings: a sub-heading may end with 'for' + keyword (one keyword per heading)
        if remaining > 0 and allow_phrase and allow_headings:
            heading_slots = []
            for info in infos:
                title = info["full_text"].strip()
                if (info["level"] in (2, 3) and info["text"] == info["full_text"] and 8 <= len(title) <= 70
                        and not title.endswith(("?", ":", ".", "!")) and title.split()[-1].lower() not in NEAR_STOP
                        and not re.search(r"(?i)\bfaq|frequently asked|conclusion|summary|final thoughts|introduction|table of contents", title)
                        and info["runs"] and _range_free(claimed, info["idx"], len(title), len(title) + 1)):
                    heading_slots.append(info)
            the = "the " if keyword.split()[0].lower() in SUPERLATIVES else ""
            for info in _spread([{"para": h["idx"], "position": 0, "info": h} for h in heading_slots], remaining):
                head = info["info"]
                suggestions.append({
                    "kind": "Heading", "para": head["idx"], "section": head["section"], "keyword": keyword, "label": label,
                    "text": " for " + the + keyword, "left": head["full_text"].strip(), "position": len(head["full_text"]),
                    "level": head["level"],
                })
                claimed.setdefault(head["idx"], []).append((0, 10 ** 9))
                remaining -= 1

        if remaining + share_gap > 0:
            notes.append({
                "keyword": keyword, "kind": "unmet", "missing": remaining + share_gap,
                "detail": "no existing wording that can take it without adding extra words",
            })

    for number, suggestion in enumerate(suggestions, start=1):
        suggestion["id"] = f"{generation}-{number}"
    suggestions.sort(key=lambda s: (s["para"], 0 if s["kind"] == "Expand" else 1))
    return suggestions, notes


def _append_run(paragraph, text):
    """Append text as a new run that copies the formatting of the paragraph's main run."""
    runs = paragraph.runs
    model = max(runs, key=lambda r: len(r.text)) if runs else None
    new_run = paragraph.add_run(text)
    if model is not None and model._r.rPr is not None:
        new_run._r.insert(0, deepcopy(model._r.rPr))


def _apply_text_edit(runs, new):
    """Turn the paragraph text into `new` by editing only the words that differ, inside the runs that hold them,
    so bold, italic, colour and every other format stay where they are."""
    old = "".join(r.text for r in runs)
    split = lambda t: re.findall(r"\s+|\S+", t)
    a, b = split(old), split(new)
    offsets = [0]
    for token in a:
        offsets.append(offsets[-1] + len(token))
    ops = [o for o in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes() if o[0] != "equal"]
    for tag, i1, i2, j1, j2 in reversed(ops):
        start, end, replacement = offsets[i1], offsets[i2], "".join(b[j1:j2])
        bounds, pos = [], 0
        for r in runs:
            bounds.append((pos, pos + len(r.text)))
            pos += len(r.text)
        if start == end:  # insertion: goes into the run that holds the character before it
            k = next((n for n, (lo, hi) in enumerate(bounds) if lo < start <= hi), None)
            if k is None:
                k = next((n for n, (lo, hi) in enumerate(bounds) if hi > lo), 0)
                local = 0
            else:
                local = start - bounds[k][0]
            runs[k].text = runs[k].text[:local] + replacement + runs[k].text[local:]
        else:
            first = True
            for n, (lo, hi) in enumerate(bounds):
                if hi <= start or lo >= end:
                    continue
                cut_from, cut_to = max(start, lo) - lo, min(end, hi) - lo
                runs[n].text = runs[n].text[:cut_from] + (replacement if first else "") + runs[n].text[cut_to:]
                first = False


def apply_suggestions_to_document(document, chosen):
    """Edit existing text only: swap/expand wording inside runs, attach short phrases, extend headings."""
    paragraphs = document.paragraphs
    grouped = {}
    for suggestion in chosen:
        grouped.setdefault(suggestion["para"], []).append(suggestion)
    for index, items in grouped.items():
        paragraph = paragraphs[index]
        runs = paragraph.runs
        rewrite = next((x for x in items if x["kind"] == "Rewrite"), None)
        if rewrite is not None:  # AI rewrite: same text format throughout, so put the text in the first run
            if any(r.text for r in runs):
                _apply_text_edit(runs, rewrite["text"])
            continue
        run_edits = sorted(
            (x for x in items if x["kind"] in ("Expand", "Swap", "Phrase")),
            key=lambda x: (x["run_idx"], x["offset"]),
            reverse=True,
        )
        for x in run_edits:  # right to left so earlier offsets stay valid
            run = runs[x["run_idx"]]
            cut = len(x.get("old", "")) if x["kind"] == "Swap" else 0
            run.text = run.text[:x["offset"]] + x["text"] + run.text[x["offset"] + cut:]
        for x in items:
            if x["kind"] == "Heading":
                current = paragraph.text
                lead = "" if (not current or current[-1].isspace()) else " "
                _append_run(paragraph, lead + x["text"].strip())


def clean_document(document):
    """Collapse repeated spaces, trim paragraph edges and drop empty paragraphs. Returns counts."""
    body = document.element.body
    removed_spaces = 0
    for p in body.iter(qn("w:p")):
        texts = list(p.iter(qn("w:t")))
        previous_space = True  # also strips leading spaces at the start of a paragraph
        for t in texts:
            original = t.text or ""
            text = re.sub(r" {2,}", " ", original)
            if previous_space and text.startswith(" "):
                text = text.lstrip(" ")
            if text != original:
                removed_spaces += len(original) - len(text)
                t.text = text
                t.set(XML_SPACE, "preserve")
            if text:
                previous_space = text.endswith(" ")
        for t in reversed(texts):  # trailing spaces at the end of the paragraph
            text = t.text or ""
            if text:
                stripped = text.rstrip(" ")
                if stripped != text:
                    removed_spaces += len(text) - len(stripped)
                    t.text = stripped
                    t.set(XML_SPACE, "preserve")
                break

    removed_blank = 0
    for child in list(body.iterchildren()):
        if child.tag != qn("w:p") or Paragraph(child, document).text.strip():
            continue
        if child.xpath(PROTECTED_PARAGRAPH):  # images, page breaks, section breaks, fields
            continue
        previous = child.getprevious()
        if previous is not None and previous.tag == qn("w:tbl"):  # Word needs a paragraph after a table
            continue
        body.remove(child)
        removed_blank += 1
    return {"spaces": removed_spaces, "blank": removed_blank}


def _set_rfonts(rpr, font):
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        style_ref = rpr.find(qn("w:rStyle"))
        if style_ref is not None:
            style_ref.addnext(rfonts)
        else:
            rpr.insert(0, rfonts)
    for theme_attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        rfonts.attrib.pop(qn(theme_attr), None)  # theme fonts would override the named font
    for name_attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(name_attr), font)


def format_document(document, font, line_spacing):
    """Apply one font and one line spacing to the whole document (styles, defaults, runs, paragraphs)."""
    styles_element = document.styles.element
    defaults = styles_element.find(qn("w:docDefaults"))
    if defaults is not None:
        run_defaults = defaults.find(qn("w:rPrDefault"))
        if run_defaults is not None and run_defaults.find(qn("w:rPr")) is not None:
            _set_rfonts(run_defaults.find(qn("w:rPr")), font)
    for style in document.styles:
        try:
            _set_rfonts(style.element.get_or_add_rPr(), font)
        except AttributeError:
            continue
    try:
        document.styles["Normal"].paragraph_format.line_spacing = line_spacing
    except KeyError:
        pass

    body = document.element.body
    for r in body.iter(qn("w:r")):
        _set_rfonts(r.get_or_add_rPr(), font)
    for root in (styles_element, body):  # catch table-style and paragraph-mark font settings too
        for rfonts in root.iter(qn("w:rFonts")):
            _set_rfonts(rfonts.getparent(), font)
    for p in body.iter(qn("w:p")):
        Paragraph(p, document).paragraph_format.line_spacing = line_spacing

    for part in document.sections:
        for area in (part.header, part.footer):
            if area.is_linked_to_previous:
                continue
            for r in area._element.iter(qn("w:r")):
                _set_rfonts(r.get_or_add_rPr(), font)
            for p in area._element.iter(qn("w:p")):
                Paragraph(p, document).paragraph_format.line_spacing = line_spacing


def optimize_document(source_bytes, chosen, options):
    """Apply the chosen keyword edits, then clean and format. Returns (docx bytes, stats)."""
    document = Document(io.BytesIO(source_bytes))
    apply_suggestions_to_document(document, chosen)
    stats = {"spaces": 0, "blank": 0}
    if options.get("clean"):
        stats = clean_document(document)
    if options.get("format"):
        format_document(document, options.get("font") or "Nunito", float(options.get("spacing", 1.5)))
    output = io.BytesIO()
    document.save(output)
    return output.getvalue(), stats


def plain_text_of_docx(docx_bytes):
    document = Document(io.BytesIO(docx_bytes))
    parts = [p.text for p in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            parts.extend(cell.text for cell in row.cells)
    return "\n".join(parts)


def render_suggestion_context(s, text):
    if s["kind"] == "Expand":
        return (
            f'<div class="opt-ctx">…{esc(s["left"])}<mark class="ins">{esc(s["text"])}</mark>'
            f'{esc(s["right"])}…</div>'
        )
    if s["kind"] == "Rewrite":
        return render_rewrite_diff(s["old"], text)
    if s["kind"] == "Swap":
        return (
            f'<div class="opt-ctx">…{esc(s["left"])}<del>{esc(s["old"])}</del> '
            f'<mark class="ins">{esc(text)}</mark>{esc(s["right"])}…</div>'
        )
    if s["kind"] == "Phrase":
        return f'<div class="opt-ctx">…{esc(s["left"])}<mark class="ins">{esc(text)}</mark>.</div>'
    return (
        f'<div class="opt-ctx"><span class="lvl">H{s.get("level") or 2}</span> {esc(s.get("left", ""))}'
        f'<mark class="ins">{esc(s["text"])}</mark></div>'
    )


def render_recount_table(rows):
    head = "<thead><tr><th>Keyword</th><th>Type</th><th>Before</th><th>After</th><th>Target</th><th>Status</th></tr></thead>"
    body = "".join(
        "<tr>"
        f'<td class="strong">{esc(r["keyword"])}</td><td>{esc(r["label"])}</td>'
        f'<td>{r["before"]}</td><td><b>{r["after"]}</b></td><td>{r["target"]}</td>'
        f'<td>{pill("PASS" if r["after"] >= r["target"] else "REVIEW")}</td>'
        "</tr>"
        for r in rows
    )
    return f'<div class="rt-wrap"><table class="rt">{head}<tbody>{body}</tbody></table></div>'


def reaudit_docx(docx_bytes, params):
    parsed = parse_docx(docx_bytes)
    audit = run_audit(
        parsed["text"], params["main_keyword"], params["primary_target"], params["secondary"],
        params["minimum_faqs"], params["minimum_words"],
        images=parsed["images"], images_supported=True,
    )
    return audit, parsed


def _build_optimized(src, params, keyword_items, chosen, options, score_before):
    """Build the optimized .docx, re-audit it and keep everything in session state."""
    new_bytes, stats = optimize_document(src["data"], chosen, options)
    old_text = plain_text_of_docx(src["data"])
    new_text = plain_text_of_docx(new_bytes)
    rows = [
        {
            "keyword": item["keyword"], "label": label, "target": item["target"],
            "before": count_keyword(old_text, item["keyword"]),
            "after": count_keyword(new_text, item["keyword"]),
        }
        for label, item in keyword_items
    ]
    new_audit, new_parsed = reaudit_docx(new_bytes, params)
    primary_item = keyword_items[0][1]
    density = rows[0]["after"] * max(1, len(primary_item["keyword"].split())) / max(1, new_audit["word_count"]) * 100
    name = re.sub(r"\.docx$", "", src["name"], flags=re.IGNORECASE) + "_optimized.docx"
    st.session_state["opt_result"] = {
        "bytes": new_bytes,
        "rows": rows,
        "applied": len(chosen),
        "stats": stats,
        "score_before": score_before,
        "score_after": new_audit["score"],
        "density": density,
        "blocks": new_parsed["blocks"],
        "images": new_parsed["images"],
        "options": dict(options),
        "name": name,
    }
    # The optimized file becomes the working document for the direct insert tool.
    st.session_state["work"] = {"bytes": new_bytes, "name": name, "history": [], "log": [], "audit": new_audit}


def default_optimizer_options():
    ss = st.session_state
    return {
        "format": ss.get("opt_do_format", True),
        "font": (ss.get("opt_font") or "Nunito").strip(),
        "spacing": ss.get("opt_spacing", 1.5),
        "clean": ss.get("opt_do_clean", True),
    }


# ---------- AI mode: minimal rewrites that keep every keyword exactly as typed ----------
AI_DEFAULT_MODEL = "claude-sonnet-5-5"
AI_PROVIDERS = {
    "Claude (Anthropic)": {"id": "anthropic", "model": "claude-sonnet-5-5", "env": "ANTHROPIC_API_KEY", "hint": "sk-ant-..."},
    "OpenAI": {"id": "openai", "model": "gpt-4o-mini", "env": "OPENAI_API_KEY", "hint": "sk-proj-... or sk-..."},
    "Ollama (on this computer, no limits)": {"id": "ollama", "model": "llama3.1:8b", "env": "OLLAMA_HOST", "hint": ""},
    "Gemini (Google, free tier)": {"id": "gemini", "model": "gemini-flash-latest", "env": "GEMINI_API_KEY", "hint": "AIza..."},
}
AI_SYSTEM = (
    "You are a careful copy editor. You make the smallest possible edit to ONE paragraph of an article so that it "
    "contains the given keywords exactly as written.\n"
    "Rules:\n"
    "1. Each keyword must appear exactly once, with exactly the words, order and spelling given. Only the capital letter "
    "at the start of a sentence may change. Never split, reorder, pluralise, shorten or alter a keyword.\n"
    "2. Do not add sentences. The paragraph must keep the same number of sentences.\n"
    "3. Change as few existing words as possible. Prefer replacing a generic word or phrase (for example 'these sites' or "
    "'the operators') with the keyword, or fitting the keyword into an existing phrase.\n"
    "4. Keep the meaning, facts, numbers, names, links, tone and punctuation style. Do not add claims or filler.\n"
    "4b. You may add ONLY these small words, at most three in total, and only where the sentence needs them: in, is, for, of, on, at, to, the, a, an, with, and, as, by, are. "
    "Never add any other word. Never add phrases such as 'especially', 'particularly', 'which matters', 'the same applies', 'a point that'.\n"
    "5. If a keyword cannot be fitted in naturally, return the paragraph unchanged.\n"
    "Return only the paragraph inside <rewrite></rewrite> tags, with no commentary."
)


class AIError(Exception):
    def __init__(self, message, fatal=False):
        super().__init__(message)
        self.fatal = fatal


def call_anthropic(system, user, api_key, model, timeout=90):
    try:
        response = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": api_key, "anthropic-version": "2023-06-01", "content-type": "application/json"},
            json={"model": model, "max_tokens": 8000, "system": system, "messages": [{"role": "user", "content": user}]},
            timeout=timeout,
        )
    except requests.RequestException as error:
        raise AIError(f"Could not reach the AI service ({error.__class__.__name__}).", fatal=True) from error
    if response.status_code == 401:
        raise AIError("The API key was rejected. Check it and try again.", fatal=True)
    if response.status_code == 404:
        raise AIError(f"The model name '{model}' was not found. Check the model name.", fatal=True)
    if response.status_code == 429:
        raise AIError("The AI service is rate limiting this key. Try again in a minute.", fatal=False)
    if response.status_code != 200:
        try:
            detail = response.json().get("error", {}).get("message", "")
        except ValueError:
            detail = ""
        raise AIError(f"The AI service answered with HTTP {response.status_code}. {detail}".strip(), fatal=response.status_code in (400, 403))
    data = response.json()
    return "".join(block.get("text", "") for block in data.get("content", []) if block.get("type") == "text")


_OPENAI_MODEL_CACHE = {}


def _openai_pick_model(api_key, wanted):
    """The model names are lower case ('gpt-4o'). If the typed name is not found, pick a working chat model."""
    try:
        response = requests.get("https://api.openai.com/v1/models", headers={"Authorization": f"Bearer {api_key}"}, timeout=30)
        names = [m.get("id", "") for m in response.json().get("data", [])] if response.status_code == 200 else []
    except (requests.RequestException, ValueError):
        return None
    chat = [n for n in names if n.startswith(("gpt-", "o")) and not any(b in n for b in ("audio", "realtime", "image", "tts", "transcribe", "embedding", "search", "instruct", "codex", "moderation", "preview"))]
    for preferred in (wanted.lower().replace(" ", "-"), "gpt-4.1", "gpt-4o", "gpt-4o-mini", "gpt-4.1-mini"):
        if preferred in names:
            return preferred
    return sorted(chat)[0] if chat else None


def call_openai(system, user, api_key, model, timeout=90):
    model = _OPENAI_MODEL_CACHE.get((api_key, model), model.strip())
    original = model
    for attempt in range(2):
        try:
            response = requests.post(
                "https://api.openai.com/v1/chat/completions",
                headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
                json={"model": model, "messages": [{"role": "system", "content": system}, {"role": "user", "content": user}]},
                timeout=timeout,
            )
        except requests.RequestException as error:
            raise AIError(f"Could not reach the AI service ({error.__class__.__name__}).", fatal=True) from error
        try:
            body = response.json()
        except ValueError:
            body = {}
        error_info = body.get("error") or {}
        code = error_info.get("code") or ""
        if (response.status_code == 404 or code == "model_not_found") and attempt == 0:
            chosen = _openai_pick_model(api_key, model)
            if chosen and chosen != model:
                _OPENAI_MODEL_CACHE[(api_key, original)] = chosen
                model = chosen
                continue
        break
    if response.status_code == 401:
        raise AIError("The OpenAI key was rejected. Check it and try again.", fatal=True)
    if response.status_code == 404 or code == "model_not_found":
        raise AIError(f"The model name '{model}' was not found for this OpenAI account, and no other usable model was found. Check the model name.", fatal=True)
    if code == "insufficient_quota":
        raise AIError("This OpenAI account has no credit left. Add a little credit under Billing on platform.openai.com.", fatal=True)
    if response.status_code == 429:
        raise AIError("OpenAI is rate limiting this key. Try again in a minute.", fatal=False)
    if response.status_code != 200:
        raise AIError(f"OpenAI answered with HTTP {response.status_code}. {error_info.get('message', '')}".strip(), fatal=response.status_code in (400, 403))
    choices = body.get("choices") or []
    return (choices[0].get("message", {}).get("content") or "") if choices else ""


def call_ollama(system, user, api_key, model, timeout=600):
    """A model running on this computer through Ollama: no key, no rate limit, no cost."""
    host = (os.environ.get("OLLAMA_HOST") or "http://localhost:11434").rstrip("/")
    if not host.startswith("http"):
        host = "http://" + host
    try:
        response = requests.post(
            f"{host}/api/chat",
            json={"model": model, "stream": False, "keep_alive": "30m",
                  "options": {"temperature": 0.2, "num_ctx": 4096, "num_predict": 900},
                  "messages": [{"role": "system", "content": system}, {"role": "user", "content": user}]},
            timeout=timeout,
        )
    except requests.RequestException as error:
        raise AIError("Could not reach Ollama on this computer. Install it from ollama.com, start it, "
                      f"and run: ollama pull {model}", fatal=True) from error
    if response.status_code == 404:
        raise AIError(f"Ollama does not have the model '{model}' yet. Open a terminal and run: ollama pull {model}", fatal=True)
    if response.status_code != 200:
        raise AIError(f"Ollama answered with HTTP {response.status_code}.", fatal=True)
    try:
        return (response.json().get("message") or {}).get("content") or ""
    except ValueError:
        return ""


call_ollama.chunk = 3
call_ollama.local = True

_GEMINI_MODEL_CACHE = {}


def _gemini_pick_model(api_key):
    """Ask Google which models this key can use and pick a fast text model."""
    try:
        response = requests.get("https://generativelanguage.googleapis.com/v1beta/models", params={"pageSize": 200},
                                headers={"x-goog-api-key": api_key}, timeout=30)
        models = response.json().get("models", []) if response.status_code == 200 else []
    except (requests.RequestException, ValueError):
        return None
    names = [m["name"].split("/", 1)[-1] for m in models if "generateContent" in m.get("supportedGenerationMethods", [])]
    bad = ("lite", "image", "tts", "audio", "live", "embedding", "vision", "robotics", "computer", "thinking", "exp", "preview", "gemma")
    flash = [n for n in names if "flash" in n and not any(b in n for b in bad)]
    stable = [n for n in flash if re.search(r"\d$", n)]
    ordered = sorted(stable or flash or [n for n in names if not any(b in n for b in bad)], reverse=True)
    return ordered[0] if ordered else None


def call_gemini(system, user, api_key, model, timeout=90):
    model = re.sub(r"\s+", "-", (model or "").strip().lower())
    model = model[7:] if model.startswith("models/") else model
    model = _GEMINI_MODEL_CACHE.get((api_key, model), model) if model else "gemini-flash-latest"
    original = model
    for attempt in range(2):
        try:
            response = requests.post(
                f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
                headers={"x-goog-api-key": api_key, "Content-Type": "application/json"},
                json={"systemInstruction": {"parts": [{"text": system}]},
                      "contents": [{"role": "user", "parts": [{"text": user}]}],
                      "generationConfig": {"temperature": 0.2}},
                timeout=timeout,
            )
        except requests.RequestException as error:
            raise AIError(f"Could not reach the AI service ({error.__class__.__name__}).", fatal=True) from error
        try:
            body = response.json()
        except ValueError:
            body = {}
        info = body.get("error") or {}
        message = info.get("message", "")
        bad_name = response.status_code == 400 and "model name" in message.lower()
        if (response.status_code == 404 or bad_name) and attempt == 0:
            chosen = _gemini_pick_model(api_key)
            if chosen and chosen != model:
                _GEMINI_MODEL_CACHE[(api_key, original)] = chosen
                model = chosen
                continue
        if response.status_code in (400, 401, 403) and ("API key" in message or "API_KEY" in str(info) or response.status_code in (401, 403)):
            detail = f" Google says: {message[:160]}" if message else ""
            raise AIError(f"The Gemini key was rejected (HTTP {response.status_code}). Check it and try again.{detail}", fatal=True)
        if response.status_code == 404 or bad_name:
            raise AIError(f"Google does not accept the model name '{model}'. Clear the Model box (the tool then picks one itself) or type a name like gemini-flash-latest.", fatal=True)
        if response.status_code == 429:
            raise AIError("Gemini is rate limiting this key (the free tier allows only a few requests per minute). Wait a minute and try again.", fatal=False)
        if response.status_code >= 500:
            raise AIError("Gemini is temporarily unavailable. Try again in a minute.", fatal=False)
        if response.status_code != 200:
            raise AIError(f"Gemini answered with HTTP {response.status_code}. {message}".strip(), fatal=response.status_code == 400)
        candidates = body.get("candidates") or []
        parts = (candidates[0].get("content", {}).get("parts", []) if candidates else [])
        return "".join(part.get("text", "") for part in parts)
    raise AIError("Gemini did not answer.", fatal=True)


def _split_keys(*texts):
    keys = []
    for text in texts:
        for part in re.split(r"[\s,;]+", text or ""):
            if part and part not in keys:
                keys.append(part)
    return keys


def _rotating_call(call, keys):
    """Spread requests over several keys and move to the next key when one is rate limited or rejected."""
    state = {"next": 0, "dead": set()}

    def wrapper(system, user, api_key, model, *args, **kwargs):
        last = None
        for step in range(len(keys)):
            idx = (state["next"] + step) % len(keys)
            if idx in state["dead"]:
                continue
            try:
                reply = call(system, user, keys[idx], model, *args, **kwargs)
                state["next"] = (idx + 1) % len(keys)   # next request starts on the next key
                return reply
            except AIError as error:
                last = error
                text = str(error).lower()
                if error.fatal and ("rejected" in text or "no credit" in text):
                    state["dead"].add(idx)               # bad or empty key: stop using it
                    continue
                if error.fatal:
                    raise
                continue                                  # rate limited: try the next key right away
        raise last or AIError("None of the keys could be used.", fatal=True)

    for attr in ("chunk", "local"):
        if hasattr(call, attr):
            setattr(wrapper, attr, getattr(call, attr))
    return wrapper


def _cfg_name_is_local():
    return AI_PROVIDERS.get(st.session_state.get("ai_provider") or "", {}).get("id") == "ollama"


def ai_settings():
    """(provider config, api key, model, call function) from the sidebar and environment."""
    name = st.session_state.get("ai_provider") or "Claude (Anthropic)"
    cfg = AI_PROVIDERS.get(name, AI_PROVIDERS["Claude (Anthropic)"])
    keys = _split_keys(st.session_state.get(f"ai_key_{cfg['id']}"), st.session_state.get(f"ai_more_{cfg['id']}"), os.environ.get(cfg["env"]))
    key = keys[0] if keys else ""
    model = (st.session_state.get(f"ai_model_{cfg['id']}") or cfg["model"]).strip()
    call = {"openai": call_openai, "gemini": call_gemini, "ollama": call_ollama}.get(cfg["id"], call_anthropic)
    if cfg["id"] == "ollama":
        key = "local"
    elif len(keys) > 1:
        call = _rotating_call(call, keys)
    return cfg, key, model, call


def _extract_rewrite(reply):
    match = re.search(r"<rewrite>(.*?)</rewrite>", reply, re.DOTALL | re.IGNORECASE)
    return (match.group(1) if match else reply).strip()


FUNCTION_BEFORE = {"the", "a", "an", "of", "among", "for", "in", "at", "on", "to", "by", "with", "our", "these", "those", "every", "one", "from", "as", "are", "is", "and", "or", "than", "between", "like", "most", "many", "some", "all", "any", "other", "about", "into", "over", "across", "your", "their", "its", "this", "that", "was", "were", "be", "choose", "find", "pick", "try", "visit", "join", "play", "compare", "review"}
CONNECTORS = {"in", "is", "for", "of", "on", "at", "to", "the", "a", "an", "with", "and", "as", "by", "are"}


def validate_rewrite(old, new, add_keywords, all_keywords, flex=False):
    """Programmatic safety checks on a model rewrite. Returns (ok, reason)."""
    if not new or new == old:
        return False, "no change"
    for keyword in add_keywords:
        if count_keyword(new, keyword) != count_keyword(old, keyword) + 1:
            return False, f"'{keyword}' was not added exactly once"
    for keyword in all_keywords:
        if keyword not in add_keywords and count_keyword(new, keyword) != count_keyword(old, keyword):
            return False, f"the count of '{keyword}' changed"
    for keyword in add_keywords:
        if keyword.split()[0].lower() in SUPERLATIVES:
            for m in re.finditer(r"(\S+)\s+" + re.escape(keyword), new, flags=re.IGNORECASE):
                before = m.group(1).lower().strip("\"'(“")
                if before not in FUNCTION_BEFORE and not before.endswith((".", "!", "?", ":", ",", ";", "—", "-")):
                    return False, f"'{m.group(1)}' sits in front of '{keyword}' and reads badly"
    if len(split_sentences(new)) > len(split_sentences(old)):
        return False, "a sentence was added"
    if "  " in new or "\n" in new.strip():
        return False, "spacing or line breaks changed"
    token = lambda t: re.findall(r"[a-z0-9']+", t.lower())
    added = Counter(token(new)) - Counter(token(old))
    for keyword in add_keywords:
        added -= Counter(token(keyword))
    foreign = [w for w in added if w not in CONNECTORS]
    if foreign:
        return False, "it added new words (" + ", ".join(sorted(foreign)[:3]) + ")"
    if sum(added.values()) > 3:
        return False, "it added too many small words"
    old_words, new_words = re.findall(r"\S+", old.lower()), re.findall(r"\S+", new.lower())
    allowance = sum(len(k.split()) for k in add_keywords) + (14 if flex else 6)
    if len(new_words) - len(old_words) > allowance:
        return False, "too many extra words"
    if difflib.SequenceMatcher(None, old_words, new_words, autojunk=False).ratio() < (0.6 if flex else 0.72):
        return False, "too much of the paragraph was rewritten"
    if re.findall(r"\d[\d.,%]*", old) != re.findall(r"\d[\d.,%]*", new):
        return False, "a number changed"
    if re.findall(r"https?://\S+", old) != re.findall(r"https?://\S+", new):
        return False, "a link changed"
    return True, ""


def _ai_paragraph_ok(info, document_paragraph):
    """Only paragraphs with one uniform text format and no links/fields can be rewritten without losing formatting."""
    if info["level"] is not None or info["drawing"] or info["text"] != info["full_text"]:
        return False
    text = info["text"].strip()
    if len(text) < 60 or re.match(r"(?i)^(list|caption|title|subtitle|toc|header|footer)", info["style"]):
        return False
    if re.match(r"(?i)^\s*q(?:uestion)?\s*\d*\s*[:.)]", text):
        return False
    if document_paragraph._p.xpath(".//w:hyperlink | .//w:fldChar | .//w:fldSimple | .//w:footnoteReference | .//w:commentRangeStart"):
        return False
    return True


def _call_with_backoff(call, system, prompt, api_key, model, waits=(4, 10, 20)):
    """Retry a busy (rate-limited) AI service a few times with growing pauses."""
    for wait in waits + (None,):
        try:
            return call(system, prompt, api_key, model)
        except AIError as error:
            if error.fatal or wait is None:
                raise
            time.sleep(wait)


AI_BATCH_SYSTEM = (
    "You are a careful copy editor. You will receive several paragraphs of an article. Each paragraph has an id and a list of "
    "keywords to include. For each paragraph make the smallest possible edit so it contains its keywords exactly as written.\n"
    "Rules for every paragraph:\n"
    "1. Each keyword must appear exactly once, with exactly the words, order and spelling given. Only the capital letter at the "
    "start of a sentence may change. Never split, reorder, pluralise, shorten or alter a keyword.\n"
    "2. Do not add sentences. Each paragraph must keep the same number of sentences.\n"
    "3. Change as few existing words as possible. Prefer replacing a generic word or phrase (for example 'these sites' or "
    "'the operators') with the keyword, or fitting the keyword into an existing phrase.\n"
    "4. Keep the meaning, facts, numbers, names, links, tone and punctuation style. Do not add claims or filler.\n"
    "4b. You may add ONLY these small words, at most three in total, and only where the sentence needs them: in, is, for, of, on, at, to, the, a, an, with, and, as, by, are. "
    "Never add any other word. Never add phrases such as 'especially', 'particularly', 'which matters', 'the same applies', 'a point that'.\n"
    "5. Do not put keywords from one paragraph into another paragraph.\n"
    "6. If a keyword cannot be fitted in naturally, leave that paragraph out of your answer.\n"
    "Answer with one <rewrite id=\"ID\">full edited paragraph</rewrite> block for each paragraph you changed, and nothing else."
)


def _ai_rewrite_batch(jobs, all_keywords, api_key, model, call):
    """One request for several paragraphs. Returns {idx: (new text or None, reason)}."""
    parts = []
    for job in jobs:
        listing = "; ".join(f'"{k}"' for k in job["keywords"])
        parts.append(f'<paragraph id="{job["idx"]}" section="{job["section"][:60]}">\nKeywords: {listing}\n{job["old"]}\n</paragraph>')
    system = AI_BATCH_SYSTEM
    reply = _call_with_backoff(call, system, "\n\n".join(parts), api_key, model)
    found = {int(i): t.strip() for i, t in re.findall(r'<rewrite id="?(\d+)"?>(.*?)</rewrite>', reply, re.DOTALL | re.IGNORECASE)}
    outcome = {}
    for job in jobs:
        new = found.get(job["idx"])
        if new is None:
            outcome[job["idx"]] = (None, "the AI left this paragraph unchanged")
            continue
        ok, reason = validate_rewrite(job["old"], new, job["keywords"], all_keywords, flex=bool(st.session_state.get("ai_flex", True)))
        outcome[job["idx"]] = (new, "") if ok else (None, reason)
    return outcome


def _ai_rewrite_one(job, all_keywords, api_key, model, call):
    keywords = job["keywords"]
    listing = "\n".join(f'- "{k}"' for k in keywords)
    user = (
        f"Section: {job['section']}\n\nKeywords to include, each exactly once:\n{listing}\n\n"
        f"<paragraph>\n{job['old']}\n</paragraph>"
    )
    last_reason = ""
    flex = bool(st.session_state.get("ai_flex", True))
    system = AI_SYSTEM
    for attempt in range(2 if getattr(call, "local", False) else 3):
        prompt = user if not last_reason else user + f"\n\nYour previous answer was rejected because {last_reason}. Try again and follow the rules exactly."
        new = _extract_rewrite(_call_with_backoff(call, system, prompt, api_key, model))
        ok, last_reason = validate_rewrite(job["old"], new, keywords, all_keywords, flex=flex)
        if ok:
            return new, ""
    return None, last_reason


def ai_build_suggestions(source_bytes, keyword_items, generation, api_key, model, word_count, max_density,
                         exact=True, call=None, progress=None, deadline=None, skip_paras=()):
    """
    Plan which paragraph gets which keyword, ask the model for a minimal rewrite of each paragraph,
    and keep only rewrites that pass every check. Returns (suggestions, notes).
    """
    call = call or call_anthropic
    document = Document(io.BytesIO(source_bytes))
    infos = _paragraph_infos(document)
    paragraphs = document.paragraphs
    usable = [i for i in infos if _ai_paragraph_ok(i, paragraphs[i["idx"]])]
    all_keywords = [item["keyword"] for _, item in keyword_items]
    notes, suggestions = [], []
    needs = {}
    for label, stats in keyword_items:
        want = stats["target"] - stats["count"]
        if want <= 0:
            continue
        phrase_words = max(1, len(stats["keyword"].split()))
        cap_pct = max_density if label == "Primary" else max_density / 2
        room = max(0, int(cap_pct / 100 * max(word_count, 1) / phrase_words) - stats["count"])
        need = want if exact else min(want, room)
        if exact and room < want:
            notes.append({"keyword": stats["keyword"], "kind": "dense", "missing": want - room,
                          "words_needed": int(stats["target"] * phrase_words / (cap_pct / 100))})
        elif need < want:
            notes.append({"keyword": stats["keyword"], "kind": "capped", "missing": want - need,
                          "words_needed": int(stats["target"] * phrase_words / (cap_pct / 100))})
        needs[stats["keyword"]] = need
    if not any(needs.values()):
        return [], notes

    results = {}          # para idx -> {"old", "new", "keywords": [...], "section"}
    failed = set()        # paragraphs the model could not edit safely
    rejected = 0
    busy_set = set()
    reasons = Counter()
    errors = []
    placed = Counter()
    by_idx = {i["idx"]: i for i in usable}

    def plan(round_no):
        """Assign remaining needs to paragraphs: spread out, relevant, one keyword per paragraph."""
        jobs = {}
        used_for = {}
        section_use = Counter()
        for idx, r in results.items():
            section_use[r["section"]] += len(r["keywords"])
        for _, stats in keyword_items:
            keyword = stats["keyword"]
            remaining = needs.get(keyword, 0) - placed[keyword]
            if remaining <= 0:
                continue
            terms = _kw_terms(keyword)
            for strict in (True, False):
                if remaining <= 0:
                    break
                pool = []
                for info in usable:
                    idx = info["idx"]
                    if idx in failed or idx in results or idx in skip_paras:
                        continue
                    if keyword_hits(info["text"], all_keywords) >= 1:
                        continue  # the paragraph already holds a keyword: a second one would be stuffing
                    if len(jobs.get(idx, {}).get("keywords", [])) >= 1 or keyword in jobs.get(idx, {}).get("keywords", []):
                        continue
                    near = used_for.setdefault(keyword, set())
                    if strict and ((idx - 1) in near or (idx + 1) in near):
                        continue
                    if strict and section_use[info["section"]] >= 2:
                        continue
                    pool.append(info)
                for info in _pick_paragraphs(pool, remaining, terms):
                    idx = info["idx"]
                    job = jobs.setdefault(idx, {"old": info["text"], "section": info["section"], "keywords": [], "idx": idx})
                    job["keywords"].append(keyword)
                    used_for.setdefault(keyword, set()).add(idx)
                    section_use[info["section"]] += 1
                    remaining -= 1
        return list(jobs.values())

    for round_no in range(2):
        jobs = plan(round_no)
        if not jobs:
            break
        outcomes = []
        size = getattr(call, "chunk", 24)
        chunks = [jobs[i:i + size] for i in range(0, len(jobs), size)]  # whole article in one or two requests
        for done, chunk in enumerate(chunks, start=1):
            result = None
            if deadline and time.time() > deadline:
                result = {job["idx"]: (None, "service busy") for job in chunk}
            for pause in ((60, 65, 70, None) if not deadline else (40, None)):
                if result is not None:
                    break
                try:
                    result = _ai_rewrite_batch(chunk, all_keywords, api_key, model, call)
                    break
                except AIError as error:
                    if error.fatal:
                        raise
                    errors.append(str(error))
                    if pause is None or (deadline and time.time() + pause > deadline):
                        break
                    # Rate limited: wait for the per-minute allowance to refill, then retry automatically.
                    for left in range(pause, 0, -5):
                        if progress:
                            progress((round_no + (done - 1) / len(chunks)) / 2, f"Free-tier limit reached. Continuing automatically in {left}s")
                        time.sleep(5)
            if result is None:
                result = {job["idx"]: (None, "service busy") for job in chunk}
            elif done < len(chunks) and not deadline:
                time.sleep(4)  # stay under free-tier per-minute limits
            if getattr(call, "local", False):  # local model: no rate limit, so retry each rejected paragraph with feedback
                for job in chunk:
                    new, reason = result[job["idx"]]
                    if new is None and reason != "service busy" and not (deadline and time.time() > deadline):
                        if progress:
                            progress((round_no + done / len(chunks)) / 2, "Retrying a paragraph with feedback…")
                        try:
                            result[job["idx"]] = _ai_rewrite_one(job, all_keywords, api_key, model, call)
                        except AIError:
                            pass
            for job in chunk:
                new, reason = result[job["idx"]]
                if new is None and reason != "service busy":
                    reasons[reason] += 1
                outcomes.append((job, new, reason))
            if progress:
                progress((round_no + done / len(chunks)) / 2, f"AI request {done} of {len(chunks)}")
        progressed = False
        for job, new, reason in outcomes:
            if new is None and reason == "service busy":
                busy_set.add(job["idx"])
                continue
            if new is None:
                failed.add(job["idx"])
                rejected += 1
                continue
            results[job["idx"]] = {"old": job["old"], "new": new, "keywords": job["keywords"], "section": job["section"]}
            busy_set.discard(job["idx"])
            for keyword in job["keywords"]:
                placed[keyword] += 1
            progressed = True
        if all(placed[k] >= needs[k] for k in needs) or (not progressed and round_no > 0):
            break
        if outcomes and all(reason == "service busy" for _, _, reason in outcomes):
            break  # still overloaded after several automatic waits; report it

    for number, (idx, r) in enumerate(sorted(results.items()), start=1):
        suggestions.append({
            "kind": "Rewrite", "para": idx, "section": r["section"], "keyword": ", ".join(r["keywords"]),
            "label": "AI", "old": r["old"], "text": r["new"], "keywords": r["keywords"], "id": f"{generation}-{number}",
        })
    for keyword, need in needs.items():
        if placed[keyword] < need:
            notes.append({"keyword": keyword, "kind": "unmet", "missing": need - placed[keyword],
                          "detail": "the AI could not fit it in without breaking a rule"})
    if rejected:
        notes.append({"keyword": "", "kind": "ai_rejected", "missing": rejected,
                      "detail": "; ".join(f"{r} ({c}x)" for r, c in reasons.most_common(3))})
    if busy_set:
        notes.append({"keyword": "", "kind": "ai_error", "missing": len(busy_set), "fallback": False,
                      "detail": f"{len(busy_set)} paragraph(s) were still waiting after several automatic retries (rate limit)."})
    return suggestions, notes


def render_rewrite_diff(old, new):
    tokens = lambda t: re.findall(r"\s+|\w+|[^\w\s]", t)
    a, b = tokens(old), tokens(new)
    out = ""
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if tag == "equal":
            out += esc("".join(b[j1:j2]))
        else:
            if i2 > i1:
                out += f"<del>{esc(''.join(a[i1:i2]))}</del>"
            if j2 > j1:
                out += f'<mark class="ins">{esc("".join(b[j1:j2]))}</mark>'
    return f'<div class="opt-ctx">{out}</div>'


def _split_paragraph_at(paragraph, pos):
    """Cut one paragraph into two at character position `pos`; both halves keep the original formatting."""
    clone = deepcopy(paragraph._p)
    paragraph._p.addnext(clone)
    second = Paragraph(clone, paragraph._parent)

    def trim(runs, keep_first):
        offset = 0
        for run in list(runs):
            text = run.text
            start, end = offset, offset + len(text)
            offset = end
            if keep_first:
                if start >= pos:
                    run._r.getparent().remove(run._r)
                elif end > pos:
                    run.text = text[:pos - start]
            else:
                if end <= pos:
                    run._r.getparent().remove(run._r)
                elif start < pos:
                    run.text = text[pos - start:]
        remaining = [r for r in runs if r._r.getparent() is not None]
        if keep_first and remaining:
            remaining[-1].text = remaining[-1].text.rstrip()
        if not keep_first and remaining:
            remaining[0].text = remaining[0].text.lstrip()

    first_runs, second_runs = list(paragraph.runs), list(second.runs)
    trim(first_runs, True)
    trim(second_runs, False)
    return second


def split_for_capacity(data, extra, keywords):
    """Break long paragraphs at a sentence end so each half can take its own keyword. Returns (new bytes, splits made)."""
    document = Document(io.BytesIO(data))
    made = 0
    for _ in range(max(0, extra)):
        infos = _paragraph_infos(document)
        best = None
        for info in infos:
            if info["level"] is not None or info["drawing"] or info["text"] != info["full_text"] or not info["runs"]:
                continue
            if re.match(r"(?i)^(list|caption|title|subtitle|toc|header|footer)", info["style"]):
                continue
            text = info["text"]
            ends = [m.end() + 1 for m in SENTENCE_END_RE.finditer(text) if m.end() < len(text) - 1]
            ends = [e for e in ends if e >= 45 and len(text) - e >= 45]
            if not ends:
                continue
            was_free = keyword_hits(text, keywords) == 0
            pos = min(ends, key=lambda e: abs(e - len(text) / 2))
            halves_free = int(keyword_hits(text[:pos], keywords) == 0) + int(keyword_hits(text[pos:], keywords) == 0)
            gain = halves_free - (1 if was_free else 0)
            if gain < 1:
                continue
            if best is None or len(text) > best[0]:
                best = (len(text), info["idx"], pos)
        if best is None:
            break
        _split_paragraph_at(document.paragraphs[best[1]], best[2])
        made += 1
    out = io.BytesIO()
    document.save(out)
    return out.getvalue(), made


def paragraph_census(data, keyword_items, suggestions):
    """Count what the article offers: body paragraphs that already hold a keyword, ones that cannot be edited, and free ones."""
    infos = _paragraph_infos(Document(io.BytesIO(data)))
    all_kw = [item["keyword"] for _, item in keyword_items]
    edited = {x["para"] for x in suggestions}
    census = {"body": 0, "holds": 0, "edited": 0, "locked": 0, "free": 0}
    for info in infos:
        if info["level"] is not None or not info["text"].strip():
            continue
        census["body"] += 1
        if info["idx"] in edited:
            census["edited"] += 1
        elif keyword_hits(info["text"], all_kw) >= 1:
            census["holds"] += 1
        elif info["drawing"] or len(info["text"].strip()) < 40 or info["text"] != info["full_text"]:
            census["locked"] += 1
        else:
            census["free"] += 1
    return census


def perform_optimization(src, params, audit, options=None, guard=None, place=True):
    """Place missing keywords, clean and format. Shared by the button and by the automatic run."""
    options = options or default_optimizer_options()
    guard = float(guard if guard is not None else st.session_state.get("opt_guard", 3.0))
    exact = bool(st.session_state.get("opt_exact", True))
    keyword_items = [("Primary", audit["primary"])] + [("Secondary", s) for s in audit["secondary"]]
    shortfalls = [item for _, item in keyword_items if item["count"] < item["target"]] if place else []
    generation = st.session_state.get("opt_gen", 0) + 1
    st.session_state["opt_gen"] = generation
    suggestions, notes = [], []
    split_made = 0
    if shortfalls and st.session_state.get("allow_split", True):
        # Not enough free paragraphs? Break long paragraphs at a sentence end so each half can take its own keyword.
        _all_kw0 = [item["keyword"] for _, item in keyword_items]
        _census0 = paragraph_census(src["data"], keyword_items, [])
        _wanted = sum(max(0, item["target"] - item["count"]) for _, item in keyword_items)
        if _wanted > _census0["free"]:
            _new_bytes, split_made = split_for_capacity(src["data"], _wanted - _census0["free"] + 2, _all_kw0)
            if split_made:
                src = dict(src, data=_new_bytes)
    _cfg, ai_key, ai_model, ai_call = ai_settings()
    use_ai = bool(st.session_state.get("ai_on")) and bool(ai_key)
    if shortfalls and (use_ai or st.session_state.get("ai_on")):
        # Step 1 (instant, no internet): the built-in engine places everything it can, so keywords are always added.
        suggestions, notes = build_suggestions(src["data"], keyword_items, generation, audit["word_count"], guard, exact)
        placed_rule = Counter(x["keyword"] for x in suggestions)
        left = []
        for label, item in keyword_items:
            rest = item["target"] - item["count"] - placed_rule[item["keyword"]]
            left.append((label, dict(item, count=item["target"] - rest) if rest > 0 else dict(item, count=item["target"])))
        if not use_ai:
            notes = [{"keyword": "", "kind": "ai_error", "missing": 0, "fatal": True,
                      "detail": "AI mode is on but no API key has been entered, so only the built-in placement was used."}] + notes
        elif any(it["count"] < it["target"] for _, it in left):
            # Step 2: the AI handles only what is still missing, with a time limit so one click never hangs.
            bar = st.progress(0.0, text="Built-in placement done. Asking the AI for the rest…")
            used_paras = {x["para"] for x in suggestions}
            try:
                ai_sug, ai_notes = ai_build_suggestions(
                    src["data"], left, generation, ai_key, ai_model, audit["word_count"], guard, exact, call=ai_call,
                    progress=lambda f, t: bar.progress(min(1.0, f), text=t), deadline=time.time() + (int(st.session_state.get("ai_minutes", 5)) * 60 if getattr(ai_call, "local", False) else 110), skip_paras=used_paras,
                )
                suggestions = suggestions + ai_sug
                notes = [n for n in notes if n["kind"] != "unmet"] + ai_notes
            except AIError as error:
                notes = notes + [{"keyword": "", "kind": "ai_error", "missing": 0, "fatal": True, "detail": str(error)}]
            bar.empty()
        if st.session_state.get("last_resort", True):
            placed_all = Counter()
            for x in suggestions:
                for kw in (x.get("keywords") or [x["keyword"]]):
                    placed_all[kw] += 1
            final_left = []
            for label, item in keyword_items:
                rest = item["target"] - item["count"] - placed_all[item["keyword"]]
                final_left.append((label, dict(item, count=item["target"] - rest) if rest > 0 else dict(item, count=item["target"])))
            if any(it["count"] < it["target"] for _, it in final_left):
                taken_paras = {x["para"] for x in suggestions}
                extra, _extra_notes = build_suggestions(src["data"], final_left, generation, audit["word_count"], guard, exact,
                                                        allow_phrase=True, blocked_paras=taken_paras,
                                                        allow_headings=bool(st.session_state.get("allow_headings", True)))
                extra = [x for x in extra if x["para"] not in taken_paras]
                suggestions = suggestions + extra
                still = Counter(x["keyword"] for x in extra)
                notes = [n for n in notes if n["kind"] != "unmet"]
                for label, item in keyword_items:
                    miss = item["target"] - item["count"] - placed_all[item["keyword"]] - still[item["keyword"]]
                    if miss > 0:
                        notes.append({"keyword": item["keyword"], "kind": "unmet", "missing": miss,
                                      "detail": "the article has no suitable spot left without crowding it"})
    elif shortfalls:
        suggestions, notes = build_suggestions(src["data"], keyword_items, generation, audit["word_count"], guard, exact,
                                               allow_phrase=bool(st.session_state.get("last_resort", True)),
                                               allow_headings=bool(st.session_state.get("allow_headings", True)))
    _doc_infos = _paragraph_infos(Document(io.BytesIO(src["data"])))
    _all_kw = [item["keyword"] for _, item in keyword_items]
    _already = {i["idx"] for i in _doc_infos if keyword_hits(i["text"], _all_kw) >= 1}
    suggestions = [x for x in suggestions if x["para"] not in _already]  # never a second keyword in a paragraph
    seen_paras = set()  # final safety net: never more than one added keyword in any paragraph
    one_each = []
    for suggestion in suggestions:
        if suggestion["para"] in seen_paras:
            continue
        seen_paras.add(suggestion["para"])
        one_each.append(suggestion)
    suggestions = one_each
    if len(one_each) != len(seen_paras) or shortfalls:
        placed_final = Counter()
        for x in suggestions:
            for kw in (x.get("keywords") or [x["keyword"]]):
                placed_final[kw] += 1
        notes = [n for n in notes if n["kind"] != "unmet"]
        for label, item in keyword_items:
            miss = item["target"] - item["count"] - placed_final[item["keyword"]]
            if miss > 0:
                notes.append({"keyword": item["keyword"], "kind": "unmet", "missing": miss,
                              "detail": "every suitable paragraph already has a keyword; adding more would be stuffing"})
    for number, suggestion in enumerate(suggestions, start=1):  # rule-based and AI ids must not collide
        suggestion["id"] = f"{generation}-{number}"
    try:
        st.session_state["opt_census"] = paragraph_census(src["data"], keyword_items, suggestions)
    except Exception:
        st.session_state["opt_census"] = None
    st.session_state["opt_split"] = split_made
    st.session_state["opt_suggestions"] = suggestions
    st.session_state["opt_notes"] = notes
    _build_optimized(src, params, keyword_items, suggestions, options, audit["score"])


# ---------- direct insert ----------
INSERT_METHODS = {
    "edit": "Edit the paragraph myself (recommended)",
    "end": "Add a sentence at the end of a paragraph",
    "after": "Add a new paragraph after a paragraph",
    "heading": "Add the keyword to a heading",
}


def insert_targets(docx_bytes, keyword, method):
    """Paragraphs that can take the keyword, best match first. Returns (options, default_position)."""
    document = Document(io.BytesIO(docx_bytes))
    infos = _paragraph_infos(document)
    terms = _kw_terms(keyword)
    options = []
    for info in infos:
        text = info["full_text"].strip()
        if not text or info["drawing"]:
            continue
        if method == "heading":
            if not info["level"] or info["level"] == 1:
                continue
        elif info["level"] is not None or len(text) < 40:
            continue
        has_kw = count_keyword(text, keyword) > 0
        short = text if len(text) <= 70 else text[:67] + "…"
        options.append({
            "idx": info["idx"],
            "text": text, "label": f'{"H" + str(info["level"]) + " · " if info["level"] else ""}{short}' + ("   (already has it)" if has_kw else ""),
            "score": _relevance(info, terms) - (5 if has_kw else 0) - (3 if re.search(r"(?i)faq|frequently asked|conclusion", info["section"]) else 0),
        })
    best = max(range(len(options)), key=lambda i: options[i]["score"], default=0) if options else 0
    return options, best


def edit_paragraph_check(docx_bytes, idx):
    """Whether a paragraph can be replaced by edited text without losing links or mixed formatting."""
    document = Document(io.BytesIO(docx_bytes))
    paragraph = document.paragraphs[idx]
    if paragraph._p.xpath(".//w:hyperlink | .//w:fldChar | .//w:fldSimple | .//w:footnoteReference | .//w:commentRangeStart | .//w:drawing"):
        return False, "This paragraph has a link, image or field, so editing the whole text could remove it. Use \"Add a sentence at the end\" for this one, or edit it in Word."
    formats = {etree.tostring(r._r.rPr) if r._r.rPr is not None else b"" for r in paragraph.runs if r.text}
    if len(formats) > 1:
        return True, "This paragraph mixes formats (for example bold words). The new text will use one format, the one of its first words."
    return True, ""


def insert_into_docx(docx_bytes, idx, method, text):
    document = Document(io.BytesIO(docx_bytes))
    paragraphs = document.paragraphs
    target = paragraphs[idx]
    text = text.strip() if method == "after" else text
    if method == "edit":
        runs = [r for r in target.runs]
        first = next((r for r in runs if r.text), runs[0] if runs else None)
        if first is None:
            target.add_run(text.strip())
        else:
            first.text = text.strip()
            for r in runs:
                if r is not first:
                    r.text = ""
    elif method in ("end", "heading"):
        current = target.text
        lead = "" if (method == "heading" and text.startswith(" ")) or not current or current[-1].isspace() else " "
        _append_run(target, lead + (text if method == "heading" else text.strip()))
    else:
        source = target
        if heading_level(target, False) or re.match(r"(?i)^heading", (target.style.name or "") if target.style is not None else ""):
            source = next(
                (p for p in paragraphs[idx + 1:] if p.text.strip() and not re.match(r"(?i)^heading", p.style.name or "")),
                target,
            )
        new_p = OxmlElement("w:p")
        ppr = source._p.find(qn("w:pPr"))
        if ppr is not None:
            ppr = deepcopy(ppr)
            for numbering in ppr.findall(qn("w:numPr")):
                ppr.remove(numbering)
            new_p.append(ppr)
        target._p.addnext(new_p)
        new_paragraph = Paragraph(new_p, target._parent)
        runs = source.runs
        model = max(runs, key=lambda r: len(r.text)) if runs else None
        run = new_paragraph.add_run(text)
        if model is not None and model._r.rPr is not None:
            run._r.insert(0, deepcopy(model._r.rPr))
    output = io.BytesIO()
    document.save(output)
    return output.getvalue()


def ensure_work(src, audit):
    work = st.session_state.get("work")
    if not work:
        work = {
            "bytes": src["data"],
            "name": re.sub(r"\.docx$", "", src["name"], flags=re.IGNORECASE) + "_edited.docx",
            "history": [], "log": [], "audit": audit,
        }
        st.session_state["work"] = work
    return work


# ---------- bonus verification against an official page ----------
PAGE_HEADERS = {"User-Agent": "Mozilla/5.0 (SEO Audit Studio bonus check)"}


def url_is_allowed(url):
    """SSRF guard: only public http(s) hosts. Set SEO_ALLOW_PRIVATE_URLS=1 to allow local test pages."""
    parts = urlparse(url)
    if parts.scheme not in ("http", "https") or not parts.hostname:
        return False, "Only http:// or https:// links are allowed."
    if os.environ.get("SEO_ALLOW_PRIVATE_URLS") == "1":
        return True, ""
    try:
        infos = socket.getaddrinfo(parts.hostname, parts.port or (443 if parts.scheme == "https" else 80), proto=socket.IPPROTO_TCP)
    except socket.gaierror:
        return False, "That host could not be found."
    for info in infos:
        address = ipaddress.ip_address(info[4][0].split("%")[0])
        if (address.is_private or address.is_loopback or address.is_link_local or address.is_reserved
                or address.is_multicast or address.is_unspecified):
            return False, "Links to private or internal addresses are blocked."
    return True, ""


def fetch_page_html(url, max_bytes=1_500_000):
    current = url.strip()
    for _ in range(4):
        allowed, why = url_is_allowed(current)
        if not allowed:
            raise ValueError(why)
        try:
            response = requests.get(current, timeout=12, headers=PAGE_HEADERS, allow_redirects=False, stream=True)
        except requests.RequestException as error:
            raise ValueError(f"Could not open the page ({error.__class__.__name__}).") from error
        if 300 <= response.status_code < 400 and response.headers.get("Location"):
            current = urljoin(current, response.headers["Location"])
            response.close()
            continue
        if response.status_code != 200:
            response.close()
            raise ValueError(f"The page answered with HTTP {response.status_code}.")
        data = b""
        for chunk in response.iter_content(65536):
            data += chunk
            if len(data) > max_bytes:
                break
        response.close()
        return data.decode(response.encoding or "utf-8", errors="replace")
    raise ValueError("Too many redirects.")


def html_to_text(page):
    page = re.sub(r"(?is)<(script|style|noscript)\b.*?</\1>", " ", page)
    page = re.sub(r"(?s)<[^>]+>", " ", page)
    return re.sub(r"\s+", " ", html.unescape(page))


def fetch_page_text(url):
    return html_to_text(fetch_page_html(url))


def _number_variants(value):
    core = re.sub(r"[^\d.,]", "", value or "").strip(".,")
    if not core:
        return []
    return list(dict.fromkeys([core, core.replace(",", ""), f"{int(core.replace(',', '')):,}" if core.replace(",", "").isdigit() else core]))


def verify_offer(offer, page_text):
    """Test whether each figure of an offer appears on the official page. Returns (status, checks)."""
    checks = []

    def has_number(value, suffix=r""):
        return any(re.search(r"(?<![\d.,])" + re.escape(v) + r"(?![\d])" + suffix, page_text) for v in _number_variants(value))

    if offer.get("percent"):
        checks.append(("Percent " + offer["percent"], has_number(offer["percent"], r"\s?%")))
    if offer.get("max_bonus"):
        checks.append(("Max " + offer["max_bonus"], has_number(offer["max_bonus"])))
    if offer.get("free_spins"):
        spins = _number_variants(offer["free_spins"])
        found = any(re.search(r"(?<![\d.,])" + re.escape(v) + r"\b[^.]{0,30}free spins?", page_text, re.IGNORECASE) for v in spins)
        checks.append((offer["free_spins"] + " free spins", found))
    wagering = (offer.get("wagering") or "").strip()
    if wagering:
        if wagering.lower().startswith("no"):
            checks.append(("No wagering", bool(NO_WAGER_RE.search(page_text))))
        else:
            number = re.sub(r"[^\d.]", "", wagering)
            found = bool(re.search(r"(?<![\d.])" + re.escape(number) + r"\s?(?:[x×](?!\w)|times)", page_text, re.IGNORECASE))
            checks.append(("Wagering " + wagering, found))
    if offer.get("min_deposit"):
        checks.append(("Min deposit " + offer["min_deposit"], has_number(offer["min_deposit"])))
    if offer.get("code"):
        checks.append(("Code " + offer["code"], bool(re.search(r"(?<!\w)" + re.escape(offer["code"]) + r"(?!\w)", page_text, re.IGNORECASE))))
    if not checks:
        return "No figures", checks
    return ("Matches" if all(ok for _, ok in checks) else "Check"), checks


def render_optimizer(audit, primary, secondary):
    src = st.session_state.get("audit_source")
    params = st.session_state.get("audit_params")
    if not src or src["kind"] != "docx" or not params:
        st.markdown(
            '<div class="callout">✍️ The optimizer edits Word documents. Upload a .docx or paste a '
            "Google Docs link to use it.</div>",
            unsafe_allow_html=True,
        )
        return

    keyword_items = [("Primary", primary)] + [("Secondary", s) for s in secondary]
    shortfalls = [(label, item) for label, item in keyword_items if item["count"] < item["target"]]

    st.markdown('<div class="subhead">Settings</div>', unsafe_allow_html=True)
    col_font, col_space, col_guard, col_checks = st.columns([1.1, 1, 1.1, 1.7])
    font = col_font.text_input("Document font", value="Nunito", key="opt_font",
                               help="Word shows this font only if it is installed on the computer that opens the file.")
    spacing = col_space.selectbox("Line spacing", [1.0, 1.15, 1.5, 2.0], index=2, key="opt_spacing",
                                  format_func=lambda v: f"{v:g}")
    guard = col_guard.number_input("Max primary density (%)", min_value=0.5, max_value=10.0, value=3.0,
                                   step=0.5, key="opt_guard",
                                   help="Stuffing guard. Secondary keywords are capped at half of this value.")
    with col_checks:
        do_format = st.checkbox("Apply font and line spacing", value=True, key="opt_do_format")
        do_clean = st.checkbox("Remove double spaces and blank lines", value=True, key="opt_do_clean")
    options = {"format": do_format, "font": (font or "Nunito").strip(), "spacing": spacing, "clean": do_clean}

    if shortfalls:
        chips = "".join(
            f'<span class="chip no">{esc(item["keyword"])} · needs {item["target"] - item["count"]} more</span>'
            for _, item in shortfalls[:14]
        )
        total_needed = sum(item["target"] - item["count"] for _, item in shortfalls)
        st.markdown(
            f'<div class="kw-summary"><span class="pill review">{total_needed} occurrences to add</span>{chips}</div>',
            unsafe_allow_html=True,
        )
    else:
        st.markdown('<div class="note good">All keyword targets are already met. The button below will only '
                    "clean and format the document.</div>", unsafe_allow_html=True)

    if st.button("Optimize and format document", type="primary", key="opt_run"):
        with st.spinner("Placing keywords and formatting the document…"):
            perform_optimization(src, params, audit, options, float(guard))

    result = st.session_state.get("opt_result")
    if not result:
        return

    stats = result["stats"]
    st.markdown(
        '<div class="kpi-grid">'
        + kpi("Checklist score", f'{result["score_before"]} → {result["score_after"]}', "before → after")
        + kpi("Keyword edits", result["applied"], "applied to the document")
        + kpi("Extra spaces removed", stats["spaces"], "double and edge spaces")
        + kpi("Blank lines removed", stats["blank"], "empty paragraphs")
        + "</div>",
        unsafe_allow_html=True,
    )
    notes = st.session_state.get("opt_notes", [])
    capped = [n for n in notes if n["kind"] == "capped"]
    unmet = [n for n in notes if n["kind"] == "unmet"]
    if capped:
        words_needed = max(n["words_needed"] for n in capped)
        listing = "; ".join(f'{esc(n["keyword"])} ({n["missing"]} not added)' for n in capped[:8])
        st.markdown(
            '<div class="note warn"><b>Stuffing guard.</b> To keep the text natural, some keywords stopped '
            f'below their target: {listing}. An article of about {words_needed:,} words would allow every '
            "target. You can raise the density limit above if you accept denser text.</div>",
            unsafe_allow_html=True,
        )
    ai_err = [n for n in notes if n["kind"] == "ai_error"]
    if ai_err:
        st.markdown(
            f'<div class="note warn"><b>AI mode problem.</b> {esc(ai_err[0]["detail"])} '
            + ("Nothing was changed in the keywords. Fix this, then click \"Optimize and format document\" again."
               if ai_err[0].get("fatal") else
               "The tool already waited and retried on its own. Click \"Optimize and format document\" once more to fill the rest. "
               "A paid key (or a little credit) removes this limit.")
            + "</div>",
            unsafe_allow_html=True,
        )
    ai_rej = [n for n in notes if n["kind"] == "ai_rejected"]
    if ai_rej:
        st.markdown(
            f'<div class="note info"><b>Some AI suggestions were thrown away.</b> {ai_rej[0]["missing"]} suggestion(s) broke a rule '
            "(the keyword was changed, a sentence was added, or too much was changed), so the tool skipped them and tried other places."
            + (f" Main reasons: {esc(ai_rej[0]['detail'])}. A small model causes this; a larger one (for example qwen2.5:14b) makes fewer mistakes." if ai_rej[0].get("detail") else "") + "</div>",
            unsafe_allow_html=True,
        )
    dense = [n for n in notes if n["kind"] == "dense"]
    if dense:
        listing = "; ".join(f'{esc(n["keyword"])} ({n["missing"]} past the guide)' for n in dense[:8])
        st.markdown(
            '<div class="note warn"><b>Dense for this article length.</b> '
            f'{listing}. To keep this natural, aim for about {max(n["words_needed"] for n in dense):,} words, '
            "or lower the targets.</div>",
            unsafe_allow_html=True,
        )
    if st.session_state.get("opt_split"):
        st.markdown(
            f'<div class="note info"><b>{st.session_state["opt_split"]} long paragraph(s) were split in two</b> at a sentence end, '
            "so every keyword has a paragraph of its own. No words were added or removed by the split.</div>",
            unsafe_allow_html=True,
        )
    if unmet:
        listing = "; ".join(f'{esc(n["keyword"])} ({n["missing"]} not added)' for n in unmet[:8])
        st.markdown(
            f'<div class="note info"><b>Not placed.</b> {listing}. '
            + ("The AI could not fit these in without breaking a rule, so they were left out. You can add them by hand."
               if any("AI" in n.get("detail", "") for n in unmet) else
               (lambda c: (
                   f"Your article has {c['body']} body paragraphs: {c['holds'] + c['edited']} now hold a keyword, {c['locked']} cannot be edited "
                   f"(very short, links or tables), and {c['free']} are free. " + (
                       "No free paragraph is left, and a paragraph never gets two keywords. To place the rest, add body paragraphs or lower the assigned numbers."
                       if c["free"] == 0 else
                       "The free ones have no sentence the tool can add a keyword to without reading badly. Turn on an AI model, or reword one sentence in them.")
               ))(st.session_state.get("opt_census") or {"body": 0, "holds": 0, "edited": 0, "locked": 0, "free": 0}))
            + "</div>",
            unsafe_allow_html=True,
        )
    st.markdown('<div class="subhead">Keyword counts, before and after</div>', unsafe_allow_html=True)
    st.markdown(render_recount_table(result["rows"]), unsafe_allow_html=True)
    if result["density"] > 3:
        st.markdown(
            f'<div class="note warn">Primary keyword density is about {result["density"]:.1f}%. '
            "Above roughly 3% can read as keyword stuffing.</div>",
            unsafe_allow_html=True,
        )
    applied_options = result["options"]
    if applied_options.get("format"):
        st.caption(
            f'Formatted with {applied_options["font"]}, line spacing {applied_options["spacing"]:g}. '
            "If the font looks different in Word, install it (Nunito is free on Google Fonts)."
        )
    st.download_button(
        "Download optimized document (.docx)",
        data=(st.session_state.get("work") or result)["bytes"],
        file_name=(st.session_state.get("work") or result)["name"],
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        key="opt_download",
    )

    suggestions = st.session_state.get("opt_suggestions", [])
    if suggestions:
        with st.expander(f"Review and fine-tune the {len(suggestions)} keyword changes"):
            st.caption("Untick any change you don't want, edit a sentence if you like, then rebuild.")
            for s in suggestions:
                with st.container(border=True):
                    st.checkbox(
                        f'{s["kind"]} · {s["keyword"]}  —  {s["section"][:60]}',
                        value=True, key=f'opt_ok_{s["id"]}',
                    )
                    text_now = s["text"]
                    if s["kind"] == "Rewrite":
                        text_now = st.text_area(
                            "Paragraph", value=s["text"], key=f'opt_text_{s["id"]}',
                            label_visibility="collapsed",
                        )
                    elif s["kind"] in ("Phrase", "Swap"):
                        text_now = st.text_input(
                            "Wording", value=s["text"], key=f'opt_text_{s["id"]}',
                            label_visibility="collapsed",
                        )
                    st.markdown(render_suggestion_context(s, text_now), unsafe_allow_html=True)
            if st.button("Rebuild with my selection", key="opt_rebuild"):
                chosen = []
                for s in suggestions:
                    if not st.session_state.get(f'opt_ok_{s["id"]}', True):
                        continue
                    item = dict(s)
                    if s["kind"] in ("Phrase", "Swap", "Rewrite"):
                        item["text"] = st.session_state.get(f'opt_text_{s["id"]}', s["text"]).strip()
                        if not item["text"]:
                            continue
                    chosen.append(item)
                with st.spinner("Rebuilding…"):
                    _build_optimized(src, params, keyword_items, chosen, options, audit["score"])
                st.rerun()

    st.markdown("### 👁 Preview of the optimized article")
    st.caption("Keywords are highlighted. Check the text here before you download.")
    with st.expander("Show / hide preview", expanded=True):
        st.markdown(
            render_preview(
                result["blocks"], result["images"], primary["keyword"], [s["keyword"] for s in secondary], True
            ),
            unsafe_allow_html=True,
        )


def render_insert_tool(audit):
    src = st.session_state.get("audit_source")
    params = st.session_state.get("audit_params")
    if not src or src["kind"] != "docx" or not params:
        st.markdown(
            '<div class="callout">✍️ Direct insert edits Word documents. Upload a .docx or paste a '
            "Google Docs link to use it.</div>",
            unsafe_allow_html=True,
        )
        return
    work = ensure_work(src, audit)
    cur = work["audit"]
    items = [("Primary", cur["primary"])] + [("Secondary", s) for s in cur["secondary"]]
    labels = [f'{label} · {item["keyword"]}  ({item["count"]}/{item["target"]})' for label, item in items]
    custom_label = "Custom keyword…"
    labels.append(custom_label)

    st.markdown(
        '<div class="kpi-grid">'
        + kpi("Live score", cur["score"], f'grade {cur["grade"]["letter"]} · updates after every insert')
        + kpi("Inserts so far", len(work["log"]), "undo any time")
        + kpi("Keywords still short", sum(1 for _, i in items if i["count"] < i["target"]), "below target")
        + "</div>",
        unsafe_allow_html=True,
    )
    short = [(label, item) for label, item in items if item["count"] < item["target"]]
    if short:
        chips = "".join(
            f'<span class="chip no">{esc(item["keyword"])} · {item["count"]}/{item["target"]} · needs {item["target"] - item["count"]} more</span>'
            for _, item in short
        )
        st.markdown(f'<div class="kw-summary"><span class="pill review">To do</span>{chips}</div>', unsafe_allow_html=True)
    else:
        st.markdown('<div class="note good">Every keyword has reached its target.</div>', unsafe_allow_html=True)
    words_now = max(1, cur.get("word_count", 1))
    dense_now = [
        item["keyword"] for label, item in items
        if item["count"] * max(1, len(item["keyword"].split())) / words_now * 100 > (3 if label == "Primary" else 1.5)
    ]
    if dense_now:
        st.markdown(
            '<div class="note warn"><b>Getting dense.</b> ' + esc(", ".join(dense_now[:6]))
            + " already appears often for an article this long. More mentions can read as stuffing.</div>",
            unsafe_allow_html=True,
        )
    col_kw, col_method = st.columns([1.3, 1])
    choice = col_kw.selectbox("Keyword to add", labels, key="ins_kw")
    method = col_method.selectbox("Where to add it", list(INSERT_METHODS), format_func=INSERT_METHODS.get, key="ins_method")
    if choice == custom_label:
        keyword = st.text_input("Custom keyword", key="ins_custom", placeholder="type any keyword or phrase").strip()
    else:
        keyword = items[labels.index(choice)][1]["keyword"]

    n_done = len(work["history"])
    if not keyword:
        st.info("Enter a keyword to continue.")
    else:
        options, best = insert_targets(work["bytes"], keyword, method)
        if not options:
            st.info("No suitable place was found for this method. Try another one.")
        else:
            position = st.selectbox(
                "Place in the document (the most relevant one is preselected)", list(range(len(options))), index=best,
                format_func=lambda i: options[i]["label"], key=f"ins_target_{n_done}_{method}_{keyword}",
            )
            target = options[position]
            if method == "edit":
                ok_edit, edit_note = edit_paragraph_check(work["bytes"], target["idx"])
                if edit_note:
                    st.markdown(f'<div class="note {"warn" if ok_edit else "info"}">{esc(edit_note)}</div>', unsafe_allow_html=True)
                original_text = target["text"]
                st.caption("Type the keyword into the sentence yourself. Edit only the words you want to change.")
                text = st.text_area(
                    "Paragraph text", value=original_text, height=170,
                    key=f"ins_edit_{n_done}_{target['idx']}_{keyword}",
                )
                before_n, after_n = count_keyword(original_text, keyword), count_keyword(text, keyword)
                valid = ok_edit and text.strip() != original_text.strip() and after_n > before_n
                if text.strip() == original_text.strip():
                    st.markdown('<div class="note info">Add the keyword exactly as typed above, then click Save.</div>', unsafe_allow_html=True)
                elif after_n <= before_n:
                    st.markdown('<div class="note warn">The keyword "' + esc(keyword) + '" is not in the edited text yet (or not added).</div>', unsafe_allow_html=True)
                else:
                    st.markdown(render_rewrite_diff(original_text, text), unsafe_allow_html=True)
                    st.caption(f'"{keyword}" in this paragraph: {before_n} → {after_n}')
                if st.button("Save this paragraph", type="primary", key="ins_go_edit", disabled=not valid):
                    new_bytes = insert_into_docx(work["bytes"], target["idx"], "edit", text)
                    work["history"].append(work["bytes"])
                    work["bytes"] = new_bytes
                    work["log"].append({"keyword": keyword, "where": INSERT_METHODS["edit"],
                                        "section": target["label"][:60], "text": text.strip()[:160]})
                    work["audit"], _ = reaudit_docx(new_bytes, params)
                    st.rerun()
            elif method == "heading":
                text = st.text_input("Text added to the heading", value=f" for {keyword}", key=f"ins_htext_{n_done}_{keyword}")
            else:
                patterns = [t.format(kw=_phrase(keyword)) for t in SENTENCE_TEMPLATES]
                own = "Write my own sentence…"
                pick = st.selectbox(
                    "Sentence", list(range(len(patterns) + 1)), index=n_done % len(patterns),
                    format_func=lambda i: own if i == len(patterns) else patterns[i], key=f"ins_pat_{n_done}_{keyword}",
                )
                if pick == len(patterns):
                    text = st.text_area("Your sentence (must contain the keyword)", key=f"ins_own_{n_done}_{keyword}", height=80)
                else:
                    text = patterns[pick]
            if method != "edit":
                valid = bool(text.strip()) and count_keyword(text, keyword) > 0
                if text.strip() and not valid:
                    st.markdown('<div class="note warn">The text must contain the keyword exactly as typed above.</div>', unsafe_allow_html=True)
                tail = target["text"][-160:]
                if method == "after":
                    preview = (
                        f'<div class="opt-ctx">…{esc(tail)}</div>'
                        f'<div class="opt-ctx"><mark class="ins">{esc(text.strip())}</mark></div>'
                    )
                elif method == "heading":
                    preview = f'<div class="opt-ctx">{esc(target["text"])}<mark class="ins">{esc(text)}</mark></div>'
                else:
                    preview = f'<div class="opt-ctx">…{esc(tail)} <mark class="ins">{esc(text.strip())}</mark></div>'
                st.markdown(preview, unsafe_allow_html=True)
                if st.button("Insert into document", type="primary", key="ins_go", disabled=not valid):
                    new_bytes = insert_into_docx(work["bytes"], target["idx"], method, text)
                    work["history"].append(work["bytes"])
                    work["bytes"] = new_bytes
                    work["log"].append({
                        "keyword": keyword, "where": INSERT_METHODS[method],
                        "section": target["label"][:60], "text": text.strip(),
                    })
                    work["audit"], _ = reaudit_docx(new_bytes, params)
                    st.rerun()

    col_undo, col_reset = st.columns(2)
    if col_undo.button("Undo last insert", key="ins_undo", disabled=not work["history"]):
        work["bytes"] = work["history"].pop()
        if work["log"]:
            work["log"].pop()
        work["audit"], _ = reaudit_docx(work["bytes"], params)
        st.rerun()
    if col_reset.button("Reset to the original upload", key="ins_reset", disabled=not (work["history"] or st.session_state.get("opt_result"))):
        for stale in ("work", "opt_result", "opt_suggestions", "opt_notes"):
            st.session_state.pop(stale, None)
        st.rerun()

    if work["log"]:
        rows = "".join(
            f'<tr><td>{i}</td><td class="strong">{esc(e["keyword"])}</td><td>{esc(e["where"])}</td>'
            f'<td>{esc(e["section"])}</td><td>{esc(e["text"][:120])}</td></tr>'
            for i, e in enumerate(work["log"], start=1)
        )
        st.markdown('<div class="subhead">Insert log</div>', unsafe_allow_html=True)
        st.markdown(
            '<div class="rt-wrap"><table class="rt"><thead><tr><th>#</th><th>Keyword</th><th>Method</th>'
            f"<th>Paragraph</th><th>Added text</th></tr></thead><tbody>{rows}</tbody></table></div>",
            unsafe_allow_html=True,
        )
    st.markdown('<div class="subhead">Keyword counts in the working document</div>', unsafe_allow_html=True)
    base = [("Primary", audit["primary"])] + [("Secondary", s) for s in audit["secondary"]]
    recount = [
        {"keyword": now["keyword"], "label": label, "target": now["target"], "before": old["count"], "after": now["count"]}
        for (label, old), (_, now) in zip(base, items)
    ]
    st.markdown(render_recount_table(recount), unsafe_allow_html=True)
    st.download_button(
        "Download working document (.docx)", data=work["bytes"], file_name=work["name"],
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary", key="ins_download",
    )
    st.caption("Writing straight back into a Google Doc needs Google sign-in, which this app does not use. "
               "Download the .docx and upload it to Google Docs (File → Open → Upload).")


def render_editorial_tool(audit):
    ed = audit["editorial"]
    clean = st.session_state.get("audit_text", "")
    st.markdown(render_strip(audit, "Editorial", "Intent, claims, originality and freshness are checked automatically"), unsafe_allow_html=True)
    latest = ed["fresh"]["latest"]
    pages = st.session_state.get("ref_pages") or []
    st.markdown(
        '<div class="kpi-grid">'
        + kpi("Search intent", ed["intent"], "from the primary keyword", small=True)
        + kpi("Repeated text", f'{ed["originality"]["repeat_share"]}%', "inside the article")
        + kpi("Unsupported claims", len(ed["claims"]["unsupported"]), "superlatives without proof")
        + kpi("Latest year", latest or "–", f'now {ed["fresh"]["current"]}')
        + kpi("Reference pages", sum(1 for p in pages if not p["error"]), "compared" if pages else "none yet")
        + "</div>",
        unsafe_allow_html=True,
    )
    st.markdown(render_check_list(cat_rows(audit, "Editorial")), unsafe_allow_html=True)
    examples = (
        render_examples("Claim", ed["claims"]["unsupported"])
        + render_examples("Absolute", ed["claims"]["absolute"])
        + render_examples("Duplicate", ed["originality"]["duplicates"], 3)
        + render_examples("Cliché", ed["originality"]["filler"], 3)
    )
    if examples:
        with st.expander("Show flagged examples"):
            st.markdown(examples, unsafe_allow_html=True)

    st.markdown('<div class="subhead" style="margin-top:14px">Reference pages: benchmark and copy check</div>', unsafe_allow_html=True)
    st.caption(
        "Paste the top-ranking pages for your keyword (copy them from Google) or any source you used. The app compares length, "
        "structure and keyword use, and measures how much of your wording also appears on each page."
    )
    urls_text = st.text_area(
        "Competitor or reference URLs (one per line)", value=st.session_state.get("audit_ref_urls", ""),
        key=f'ed_urls_{st.session_state.get("audit_run", 0)}', height=100,
        placeholder="https://competitor.example/best-crypto-casinos",
    )
    if st.button("Compare with these pages", type="primary", key="ed_compare"):
        urls = parse_url_lines(urls_text)
        if not urls:
            st.warning("Add at least one http(s) link.")
        else:
            with st.spinner("Reading the pages…"):
                st.session_state["ref_pages"] = check_reference_pages(audit, clean, urls)
            st.rerun()
    if pages:
        rows = ""
        for page in pages:
            if page["error"]:
                rows += f'<tr><td>{esc(page["url"][:70])}</td><td colspan="7"><span class="pill manual">Unreadable</span> {esc(page["error"])}</td></tr>'
                continue
            overlap = page["overlap"]
            tone, label = ("review", "Possible copying") if overlap >= 25 else (("review", "Some overlap") if overlap >= 10 else ("pass", "Original"))
            rows += (
                f'<tr><td class="strong">{esc(page["title"] or page["url"][:70])}</td><td>{page["words"]:,}</td><td>{page["h2"]}</td>'
                f'<td>{page["tables"]}</td><td>{page["images"]}</td><td>{"Yes" if page["faq"] else "No"}</td><td>{page["keyword"]}</td>'
                f'<td><span class="pill {tone}">{overlap}% · {label}</span></td></tr>'
            )
        st.markdown(
            '<div class="rt-wrap"><table class="rt"><thead><tr><th>Page</th><th>Words</th><th>H2</th><th>Tables</th><th>Images</th>'
            f'<th>FAQ</th><th>Keyword</th><th>Wording shared with your article</th></tr></thead><tbody>{rows}</tbody></table></div>',
            unsafe_allow_html=True,
        )
        good = [p for p in pages if not p["error"]]
        if good:
            avg_words = round(sum(p["words"] for p in good) / len(good))
            avg_h2 = round(sum(p["h2"] for p in good) / len(good))
            avg_tables = round(sum(p["tables"] for p in good) / len(good), 1)
            notes = []
            if audit["word_count"] < avg_words * 0.8:
                notes.append(f'<span class="chip warn">Shorter than the pages: {audit["word_count"]:,} vs about {avg_words:,} words</span>')
            else:
                notes.append(f'<span class="chip ok">Length holds up: {audit["word_count"]:,} words vs about {avg_words:,} on those pages</span>')
            if audit["heading_counts"][1] < avg_h2 * 0.8:
                notes.append(f'<span class="chip warn">Fewer sections: {audit["heading_counts"][1]} H2 vs about {avg_h2}</span>')
            if audit["tables_detected"] < avg_tables * 0.8:
                notes.append(f'<span class="chip warn">Fewer tables: {audit["tables_detected"]} vs about {avg_tables}</span>')
            worst = max(p["overlap"] for p in good)
            notes.append(
                f'<span class="chip {"warn" if worst >= 10 else "ok"}">Highest wording overlap: {worst}%</span>'
            )
            st.markdown('<div class="chip-row">' + "".join(notes) + "</div>", unsafe_allow_html=True)
        st.caption("Word counts include menus and footers, so treat them as approximate. Pages that build their text with JavaScript may read as short.")


def result_pill(status):
    tone = {"Matches": "pass", "Check": "review"}.get(status, "manual")
    return f'<span class="pill {tone}">{esc(status)}</span>'


def render_bonus_tool(audit):
    bonuses = audit["bonuses"]
    offers = bonuses["offers"]
    rows = cat_rows(audit, "Bonuses")
    st.markdown(render_strip(audit, "Bonuses", "Wagering, terms, responsible gambling, disclosure and risky wording"), unsafe_allow_html=True)
    if not offers:
        st.markdown(
            '<div class="callout">🎁 No bonus offers were detected in this article. When it lists bonuses, free spins '
            "or promo codes, this section extracts every figure and checks the compliance basics.</div>",
            unsafe_allow_html=True,
        )
        st.markdown(render_check_list(rows), unsafe_allow_html=True)
        return
    verified_state = st.session_state.get("bonus_checks") or []
    matched = sum(1 for r in verified_state if r["status"] == "Matches")
    st.markdown(
        '<div class="kpi-grid">'
        + kpi("Offers found", len(offers), f'{bonuses["mentions"]} bonus mention(s)')
        + kpi("State wagering", sum(1 for o in offers if o["wagering"]), f"of {len(offers)} offers")
        + kpi("Bonus codes", sum(1 for o in offers if o["code"]))
        + kpi("Risky phrases", len(bonuses["risky"]), "should be 0")
        + kpi("Matched official page", matched, f"of {len(verified_state)} checked" if verified_state else "not checked yet")
        + "</div>",
        unsafe_allow_html=True,
    )
    st.markdown('<div class="subhead" style="margin-top:14px">Compliance checks</div>', unsafe_allow_html=True)
    st.markdown(render_check_list(rows), unsafe_allow_html=True)

    st.markdown('<div class="subhead" style="margin-top:14px">Offer verification</div>', unsafe_allow_html=True)
    st.caption(
        "Figures were read from the article by pattern, so fix any that are wrong. Paste each casino's official bonus page "
        "(or one page for every offer below), then compare. Pages that load their text with JavaScript may not be readable."
    )
    article_links = st.session_state.get("audit_links", [])
    if article_links:
        st.markdown(
            '<div class="chip-row"><span class="muted">Links found in the article, used automatically:</span>'
            + "".join(f'<span class="chip ok">{esc(u[:60])}</span>' for u in article_links) + "</div>",
            unsafe_allow_html=True,
        )
    default_url = st.text_input(
        "Official page for all offers (optional)", key="bonus_default_url", placeholder="https://casino.example/promotions"
    ).strip()
    edited = []
    for o in offers:
        row = {
            "#": o["n"], "Section": o["section"][:50], "Offer": o["excerpt"][:140],
            "Percent": o["percent"], "Max bonus": o["max_bonus"], "Free spins": o["free_spins"],
            "Wagering": o["wagering"], "Min deposit": o["min_deposit"], "Code": o["code"], "Expiry": o["expiry"],
        }
        run_id = st.session_state.get("audit_run", 0)
        with st.expander(f'#{o["n"]} · {row["Offer"][:90]}'):
            st.caption(f'Section: {row["Section"]}')
            row["Official URL"] = st.text_input("Official URL", key=f"bonus_url_{run_id}_{o['n']}", placeholder="https://casino.example/promotions")
            row["Verified"] = st.checkbox("Verified by me", key=f"bonus_ver_{run_id}_{o['n']}")
        edited.append(row)
    if st.button("Check against official pages", type="primary", key="bonus_check"):
        rows_for_check = []
        for row in edited:
            rows_for_check.append({
                "n": int(row["#"]), "url": str(row.get("Official URL") or "").strip(),
                "percent": row.get("Percent") or "", "max_bonus": row.get("Max bonus") or "",
                "free_spins": row.get("Free spins") or "", "wagering": row.get("Wagering") or "",
                "min_deposit": row.get("Min deposit") or "", "code": row.get("Code") or "",
            })
        fallback = [default_url] if default_url else article_links
        with st.spinner("Reading the official pages…"):
            st.session_state["bonus_checks"] = check_bonus_offers(rows_for_check, fallback)
        st.rerun()
    if verified_state:
        body = "".join(
            f'<tr><td>{r["n"]}</td><td>{esc(r["url"][:60]) or "–"}</td><td>{result_pill(r["status"])}</td><td>'
            + ("".join(f'<span class="chip {"ok" if ok else "warn"}">{"✓" if ok else "✗"} {esc(label)}</span> ' for label, ok in r["checks"])
               or esc(r["error"]) or "–")
            + "</td></tr>"
            for r in verified_state
        )
        st.markdown(
            '<div class="rt-wrap"><table class="rt"><thead><tr><th>#</th><th>Page</th><th>Result</th>'
            f"<th>Figures</th></tr></thead><tbody>{body}</tbody></table></div>",
            unsafe_allow_html=True,
        )
    status_by_n = {r["n"]: r["status"] for r in verified_state}
    export = [dict(r, **{"Official page result": status_by_n.get(r["#"], "Not checked")}) for r in edited]
    st.download_button(
        "Bonus report (CSV)", data=csv_bytes(export),
        file_name="seo_bonuses.csv", mime="text/csv", key="bonus_csv",
    )


# -------------------- SIDEBAR --------------------
with st.sidebar:
    st.markdown(
        f'<div class="brand"><div class="brand-logo">{LOGO_SVG}</div>'
        '<div><div class="brand-name">Keyword Studio</div>'
        '<div class="brand-sub">Keyword insertion and SEO checks</div></div></div>',
        unsafe_allow_html=True,
    )

    st.markdown('<div class="side-label">1 · Article</div>', unsafe_allow_html=True)
    source_mode = st.radio(
        "Article source",
        ["Upload file", "Google Docs link"],
        horizontal=True,
        label_visibility="collapsed",
    )
    uploaded_file = None
    doc_link = ""
    if source_mode == "Upload file":
        uploaded_file = st.file_uploader(
            "Article file (.docx or .txt)",
            type=["docx", "txt"],
            help="Word (.docx) or plain text (.txt). Images are only detected in .docx files.",
        )
    else:
        doc_link = st.text_input(
            "Google Docs link",
            placeholder="https://docs.google.com/document/d/.../edit",
            help="The document must be shared as 'Anyone with the link can view'. "
                 "The app downloads a Word copy, so images are included.",
        )
        st.caption("Share the doc as “Anyone with the link → Viewer”.")
    has_source = uploaded_file is not None or bool(doc_link.strip())

    st.markdown('<div class="side-label">2 · Keywords</div>', unsafe_allow_html=True)
    main_keyword = st.text_input(
        "Primary keyword", placeholder="e.g. best crypto casinos",
        help="Leave empty and the app picks it from your H1 (see Automation below).",
    )
    col_a, col_b = st.columns(2)
    primary_target = col_a.number_input(
        "Primary goal", min_value=1, max_value=1000, value=DEFAULT_PRIMARY_TARGET, step=1,
        help="Minimum occurrences required for the primary keyword.",
    )
    secondary_default = col_b.number_input(
        "Secondary goal", min_value=0, max_value=1000, value=DEFAULT_SECONDARY_TARGET, step=1,
        help="Minimum occurrences required for each secondary keyword.",
    )
    secondary_text = st.text_area(
        "Secondary keywords",
        placeholder="One keyword per line\nsafe crypto casinos\ntop crypto casinos, 3",
        height=150,
        help="One per line. Add a custom target after a comma, e.g. 'top crypto casinos, 3'. "
             "Trailing commas are ignored.",
    )
    parsed_secondary = parse_secondary_keywords(secondary_text, int(secondary_default))
    st.caption(f"{len(parsed_secondary)} secondary keyword(s) detected")

    st.markdown('<div class="side-label">3 · Content targets</div>', unsafe_allow_html=True)
    minimum_faqs = st.number_input("Minimum FAQ entries", min_value=0, max_value=100, value=5, step=1)
    minimum_words = st.number_input("Minimum word count", min_value=0, max_value=50000, value=800, step=100)

    st.markdown('<div class="side-label">4 · Automation</div>', unsafe_allow_html=True)
    auto_detect = st.checkbox(
        "Auto-detect empty keywords", value=True, key="auto_detect",
        help="Primary keyword from the H1, secondary keywords from the H2 headings and repeated phrases.",
    )
    auto_optimize = st.checkbox(
        "Clean and format after the audit", value=True, key="auto_optimize",
        help="Removes double spaces and applies Nunito with 1.5 spacing (.docx only). It does not add keywords.",
    )
    st.checkbox(
        "Also add keywords automatically", value=True, key="auto_place",
        help="On (default): the tool places every assigned keyword by itself right after the audit. Nothing to do by hand.",
    )

    st.checkbox(
        "Reach the exact keyword numbers", value=True, key="opt_exact",
        help="Adds every missing keyword so each one hits its assigned number. Keywords replace generic wording or complete phrases already in the text. No sentences or filler words are added, and keywords that cannot be placed that way are listed. Untick to stop at the density guard instead.",
    )
    st.checkbox("Split long paragraphs when there is no room", value=True, key="allow_split",
                help="If the article has fewer free paragraphs than keyword uses, long paragraphs are cut in two at a sentence end. Nothing is added or removed, and each half then takes its own keyword.")
    st.checkbox("Use headings when paragraphs run out", value=True, key="allow_headings",
                help="A sub-heading may end with 'for' + keyword. FAQ, Conclusion and Summary headings are left alone.")
    st.checkbox(
        "Last resort: end a sentence with 'for / in / on' + keyword", value=True, key="last_resort",
        help="Only used for keywords that could not be placed any other way. The keyword goes at the end of an existing sentence with one small word in front, such as 'for' or 'in'. No other words and no new sentences are added. Every use is listed in the review panel, where you can untick it.",
    )
    st.markdown('<div class="side-label">5 · AI mode (optional)</div>', unsafe_allow_html=True)
    ai_on = st.checkbox(
        "Let AI fit the keywords in", value=True, key="ai_on",
        help="The AI changes a few words in a sentence so your keyword fits in. Example: \"every site\" becomes \"every one of the best crypto casinos\". It never adds new sentences and never changes the keyword itself.",
    )
    if ai_on:
        st.selectbox("AI provider", list(AI_PROVIDERS), key="ai_provider")
        st.caption("The AI may add only small words (in, is, for, of, on, at, to, the, a). Any rewrite with other new words is thrown away.")
        if _cfg_name_is_local():
            st.number_input("AI time limit (minutes)", min_value=1, max_value=60, value=5, step=1, key="ai_minutes",
                            help="A model on your own computer can be slow. When the time is up, the AI stops and the built-in placement finishes the job, so every keyword is still placed.")
        _cfg, _key_now, _model_now, _call_now = ai_settings()
        if _cfg["id"] == "ollama":
            st.caption("No key needed. Install Ollama (ollama.com), then run once in a terminal: ollama pull llama3.1:8b")
        else:
            st.text_input(f"{st.session_state.get('ai_provider') or 'Claude (Anthropic)'} API key", type="password",
                          key=f"ai_key_{_cfg['id']}", placeholder=_cfg["hint"],
                          help=f"Kept only in this browser session. You can also set the {_cfg['env']} environment variable.")
            st.text_area("More keys (optional, one per line)", key=f"ai_more_{_cfg['id']}", height=80,
                         placeholder="Add keys from other accounts or projects.\nThe tool rotates between them automatically.",
                         help="Requests are shared across all keys. When one key hits its limit, the next one is used at once. Kept only in this browser session.")
        st.text_input("Model", value=_cfg["model"], key=f"ai_model_{_cfg['id']}",
                      help="Change this if your account cannot use the default model.")
        _cfg, _key_now, _model_now, _call_now = ai_settings()
        if not _key_now:
            st.caption("Paste your API key for the best placement. Without it, the built-in placement still adds what it can.")
        else:
            if st.button("Test key", key="ai_test"):
                try:
                    _reply = _call_now("Reply with the single word OK.", "Say OK.", _key_now, _model_now)
                    st.success("The key works." if _reply.strip() else "The key was accepted, but the model returned nothing.")
                except AIError as _error:
                    st.error(str(_error))
            st.caption("Your article text is sent to the AI service to do this.")
    auto_pages = st.checkbox(
        "Auto-check linked and reference pages", value=True, key="auto_pages",
        help="Reads links found in the article to verify bonus figures, and the reference pages below to benchmark and check copying.",
    )
    ref_urls_text = st.text_area(
        "Reference pages (optional)", key="ref_urls_text", height=90,
        placeholder="Competitor or source URLs, one per line",
        help="Top-ranking pages for your keyword. Used for the benchmark and the copy check in the Editorial audit.",
    )

    st.write("")
    run_button = st.button("Run SEO Audit", type="primary", **STRETCH)
    st.caption("Build 2026-11-13 · connector words only · one keyword per paragraph")

# -------------------- TOOLBAR AND HERO --------------------
toolbar_slot = st.empty()
landing_slot = st.empty()


def render_toolbar():
    current = st.session_state.get("audit")
    meta_now = st.session_state.get("audit_meta", {})
    chips = ""
    right = '<span class="tb-chip">Ready · add an article in the sidebar</span>'
    if current:
        chips = (
            f'<span class="tb-chip">{esc(meta_now.get("filename", ""))}</span>'
            f'<span class="tb-chip k">{esc(meta_now.get("keyword", ""))} · {current["primary"]["target"]}</span>'
            f'<span class="tb-chip k">{len(current["secondary"])} secondary</span>'
        )
        right = f'<span class="tb-score">Score {current["score"]} · {current["grade"]["letter"]}</span>'
    return (
        '<div class="toolbar"><div class="tb-logo"></div><div class="tb-name">Keyword Studio</div><div class="tb-sep"></div>'
        f'{chips}<div class="tb-grow"></div>{right}</div>'
    )


def render_statusbar():
    current = st.session_state.get("audit")
    if not current:
        return '<div class="statusbar"><span><span class="sb-dot"></span><b>Ready</b></span></div>'
    work_now = st.session_state.get("work")
    live = work_now["audit"]["score"] if work_now else current["score"]
    return (
        '<div class="statusbar">'
        '<span><span class="sb-dot"></span><b>Audit complete</b></span>'
        f'<span>{current["word_count"]:,} words</span><span>Nunito · 1.5 spacing</span>'
        f'<span>{len(work_now["log"]) if work_now else 0} manual inserts</span>'
        f'<span class="sb-grow">Score <b>{live}</b> / 100 · Grade {grade_for(live)["letter"]}</span></div>'
    )


if not st.session_state.get("audit"):
  with landing_slot.container():
    if not has_source:
        st.markdown(
            '<div class="callout" style="margin-top:6px">👈 Add your article in the sidebar to begin '
            "(upload a file or paste a Google Docs link). Your audit will appear here.</div>",
            unsafe_allow_html=True,
        )
        render_landing()
    elif "audit" not in st.session_state and not run_button:
        st.markdown(
            '<div class="callout" style="margin-top:6px">✅ Article added. Click <b>&nbsp;Run SEO Audit&nbsp;</b> '
            "in the sidebar. Keywords can stay empty if auto-detect is on.</div>",
            unsafe_allow_html=True,
        )

# -------------------- RUN --------------------
if run_button:
    if not has_source:
        st.error("Please upload a .docx/.txt file or paste a Google Docs link first.")
    elif not main_keyword.strip() and not auto_detect:
        st.error("Please enter your primary keyword, or turn on auto-detect in the sidebar.")
    else:
        try:
            with st.spinner("Reading your document…"):
                source = load_source(uploaded_file, doc_link)
                parsed = parse_source(source)
            if not parsed["text"].strip():
                st.error("No readable text was found. Please check the document or use a different file.")
            else:
                keyword = main_keyword.strip()
                secondary_items = parsed_secondary
                auto_primary = auto_secondary = False
                if auto_detect:
                    guess_primary, guess_secondary = suggest_keywords(parsed["text"], extract_outline(parsed["text"]))
                    if not keyword and guess_primary:
                        keyword, auto_primary = guess_primary, True
                    if not secondary_items and guess_secondary:
                        secondary_items = [{"keyword": k, "target": int(secondary_default)} for k in guess_secondary]
                        auto_secondary = True
                if not keyword:
                    st.error("No primary keyword could be detected. Please type one in the sidebar.")
                else:
                    params = {
                        "main_keyword": keyword,
                        "primary_target": int(primary_target),
                        "secondary": secondary_items,
                        "minimum_faqs": int(minimum_faqs),
                        "minimum_words": int(minimum_words),
                    }
                    new_audit = run_audit(
                        parsed["text"], keyword, int(primary_target), secondary_items, int(minimum_faqs),
                        int(minimum_words), images=parsed["images"], images_supported=parsed["images_supported"],
                    )
                    for stale in ("opt_suggestions", "opt_notes", "opt_result", "work", "bonus_checks", "ref_pages"):
                        st.session_state.pop(stale, None)
                    st.session_state["audit"] = new_audit
                    st.session_state["audit_run"] = st.session_state.get("audit_run", 0) + 1
                    st.session_state["audit_text"] = parsed["text"]
                    st.session_state["audit_blocks"] = parsed["blocks"]
                    st.session_state["audit_source"] = {
                        "kind": source["kind"], "data": source["data"], "name": source["name"],
                    }
                    st.session_state["audit_params"] = params
                    st.session_state["audit_meta"] = {
                        "filename": source["name"], "keyword": keyword, "origin": source["origin"],
                        "auto_primary": auto_primary, "auto_secondary": auto_secondary,
                    }
                    if auto_optimize and source["kind"] == "docx":
                        with st.spinner("Placing keywords and formatting the document…"):
                            perform_optimization(st.session_state["audit_source"], params, new_audit, place=bool(st.session_state.get("auto_place", False)))
                    links = docx_links(source["data"], parsed["text"]) if source["kind"] == "docx" else []
                    st.session_state["audit_links"] = links
                    st.session_state["audit_ref_urls"] = ref_urls_text
                    if auto_pages:
                        reference_urls = parse_url_lines(ref_urls_text)
                        try:
                            if reference_urls:
                                with st.spinner("Comparing with the reference pages…"):
                                    st.session_state["ref_pages"] = check_reference_pages(new_audit, parsed["text"], reference_urls)
                            if new_audit["bonuses"]["offers"] and links:
                                with st.spinner("Checking bonus figures against linked pages…"):
                                    rows_auto = [{**o, "n": o["n"], "url": "", "max_bonus": o["max_bonus"], "free_spins": o["free_spins"]} for o in new_audit["bonuses"]["offers"]]
                                    st.session_state["bonus_checks"] = check_bonus_offers(rows_auto, links)
                        except Exception as page_error:
                            st.warning(f"Page checks were skipped: {page_error}")
                    st.success("SEO audit completed.")
        except ValueError as error:
            st.error(str(error))
        except Exception as error:
            st.error(f"Could not process the document: {error}")
            st.exception(error)

# -------------------- RESULTS --------------------
toolbar_slot.markdown(render_toolbar(), unsafe_allow_html=True)
if st.session_state.get("audit"):
    landing_slot.empty()
audit = st.session_state.get("audit")
if audit:
    meta = st.session_state.get("audit_meta", {})
    results = audit["results"]
    h1_count, h2_count, h3_count = audit["heading_counts"]
    primary = audit["primary"]
    secondary = audit["secondary"]
    images = audit.get("images", [])
    metrics = audit["metrics"]
    work = st.session_state.get("work")
    after_score = work["audit"]["score"] if work else None

    # ---------- Final score ----------
    st.markdown(render_final(audit, after_score), unsafe_allow_html=True)
    st.markdown(render_category_cards(audit), unsafe_allow_html=True)
    TAB_ITEMS = [
        ("optimizer", "Insert keywords"), ("overview", "Overview"), ("content", "Content"),
        ("keywords", "Keywords"), ("headings", "Headings"), ("faqs", "FAQs"), ("tables", "Tables"), ("images", "Images"),
        ("grammar", "Grammar"), ("bonuses", "Bonuses"), ("editorial", "Editorial"), ("checklist", "Checklist"), ("export", "Report"), ("insert", "Fine-tune (optional)"),
    ]
    with st.container(key="toolnav"):
        current_page = st.radio("Tool", [label for _, label in TAB_ITEMS], horizontal=True, key="tool_page", label_visibility="collapsed")
    selected_key = next(k for k, label in TAB_ITEMS if label == current_page)
    tab_ctx = {
        k: (st.container() if k == selected_key else st.container(key=f"hide_{k}")) for k, _ in TAB_ITEMS
    }

    with tab_ctx["overview"], panel("overview"):
        section("Overview", "Priority fixes, source details and how every check was graded.", "Summary", ACCENTS["overview"], "", "overview")
        if meta.get("auto_primary") or meta.get("auto_secondary"):
            bits = []
            if meta.get("auto_primary"):
                bits.append(f'primary keyword “{esc(meta["keyword"])}” (from your H1)')
            if meta.get("auto_secondary"):
                bits.append("secondary keywords: " + esc(", ".join(s["keyword"] for s in secondary)))
            st.markdown(
                '<div class="note info"><b>Auto-detected.</b> ' + "; ".join(bits) + ". Type your own in the sidebar to override.</div>",
                unsafe_allow_html=True,
            )
        st.markdown(
            '<div class="meta-row">'
            f'<span class="meta-chip">Source <b>{esc(meta.get("origin", "Upload"))}</b></span>'
            f'<span class="meta-chip">File <b>{esc(meta.get("filename", ""))}</b></span>'
            f'<span class="meta-chip">Primary keyword <b>{esc(meta.get("keyword", ""))}</b></span>'
            f'<span class="meta-chip">Generated <b>{esc(datetime.now().strftime("%d %b %Y, %H:%M"))}</b></span>'
            "</div>"
            + render_fixes(audit["fixes"])
            + status_distribution(results),
            unsafe_allow_html=True,
        )


    # ---------- 1 · Content ----------
    with tab_ctx["content"], panel("content"):
        section("Content audit", "Length, readability and paragraph structure.", "Audit 1", ACCENTS["content"], "1", "content")
        st.markdown(render_strip(audit, "Content", "Word count, reading ease, sentence and paragraph length"), unsafe_allow_html=True)
        st.markdown(
            '<div class="kpi-grid">'
            + kpi("Word count", f'{audit["word_count"]:,}', f"target {int(st.session_state['audit_params']['minimum_words']):,}")
            + kpi("Reading ease", f'{metrics["flesch"]:.0f}', flesch_label(metrics["flesch"]))
            + kpi("Avg sentence", f'{metrics["avg_sentence"]}', "words per sentence")
            + kpi("Paragraphs", metrics["paragraphs"], f'avg {metrics["avg_para"]} words')
            + kpi("Longest paragraph", metrics["longest_para"], "words")
            + "</div>",
            unsafe_allow_html=True,
        )
        st.markdown(render_check_list(cat_rows(audit, "Content")), unsafe_allow_html=True)

    # ---------- 2 · Keywords ----------
    with tab_ctx["keywords"], panel("keywords"):
        section("Keyword audit",
                "Primary and secondary keywords are counted separately against their own targets.",
                "Audit 2", ACCENTS["keywords"], "2", "keywords")
        st.markdown(render_strip(audit, "Keywords", "Frequency, placement and density"), unsafe_allow_html=True)
        st.markdown('<div class="subhead">Primary keyword</div>', unsafe_allow_html=True)
        st.markdown(render_primary(primary), unsafe_allow_html=True)
        st.markdown(render_check_list(cat_rows(audit, "Keywords", skip_secondary=True)), unsafe_allow_html=True)

        st.markdown('<div class="subhead" style="margin-top:14px">Secondary keywords</div>', unsafe_allow_html=True)
        if not secondary:
            st.markdown(
                '<div class="card"><div class="muted">No secondary keywords were supplied. Add them in the sidebar '
                "(one per line) or turn on auto-detect, then run the audit again.</div></div>",
                unsafe_allow_html=True,
            )
        else:
            met = sum(1 for s in secondary if s["status"] == "PASS")
            below = [s for s in secondary if s["status"] != "PASS"]
            summary_class = "pass" if not below else "review"
            below_chips = "".join(
                f'<span class="chip no">{esc(s["keyword"])} · {s["count"]}/{s["target"]}</span>'
                for s in below[:12]
            )
            st.markdown(
                '<div class="kw-summary">'
                f'<span class="pill {summary_class}">{met} of {len(secondary)} meet target</span>'
                + (f'<span class="muted">Below target:</span>{below_chips}' if below else "")
                + "</div>",
                unsafe_allow_html=True,
            )
            view = st.radio(
                "Show secondary keywords", ["All", "Below target", "Meets target"],
                horizontal=True, label_visibility="collapsed", key="kw_filter",
            )
            if view == "Below target":
                visible = below
            elif view == "Meets target":
                visible = [s for s in secondary if s["status"] == "PASS"]
            else:
                visible = secondary
            if visible:
                st.markdown(
                    '<div class="kw-grid">' + "".join(render_secondary_card(s) for s in visible) + "</div>",
                    unsafe_allow_html=True,
                )
            else:
                st.markdown('<div class="card"><div class="muted">No keywords in this view.</div></div>', unsafe_allow_html=True)

    # ---------- 3 · Headings ----------
    with tab_ctx["headings"], panel("headings"):
        section("Heading audit", "Outline, hierarchy and keyword placement in headings.", "Audit 3", ACCENTS["headings"], "3", "headings")
        st.markdown(render_strip(audit, "Headings", "One H1, enough H2s, no skipped levels"), unsafe_allow_html=True)
        left, right = st.columns([1, 1.25], gap="large")
        with left:
            st.markdown('<div class="subhead">Heading outline</div>', unsafe_allow_html=True)
            st.markdown(render_outline(audit["outline"]), unsafe_allow_html=True)
        with right:
            st.markdown('<div class="subhead">Heading checks</div>', unsafe_allow_html=True)
            st.markdown(render_check_list(cat_rows(audit, "Headings")), unsafe_allow_html=True)

    # ---------- 4 · FAQs ----------
    with tab_ctx["faqs"], panel("faqs"):
        section("FAQ audit", "How many questions are answered and whether the section is labelled.", "Audit 4", ACCENTS["faqs"], "4", "faqs")
        st.markdown(render_strip(audit, "FAQs", "Question count and a labelled FAQ section"), unsafe_allow_html=True)
        st.markdown(
            '<div class="kpi-grid">'
            + kpi("FAQ entries", audit["faq_count"], f'target {int(st.session_state["audit_params"]["minimum_faqs"])}')
            + "</div>",
            unsafe_allow_html=True,
        )
        left, right = st.columns([1.2, 1], gap="large")
        with left:
            st.markdown('<div class="subhead">Questions detected</div>', unsafe_allow_html=True)
            if audit["faqs"]:
                st.markdown(
                    '<div class="card outline">'
                    + "".join(f'<div class="ol"><span class="lvl">Q{i}</span><span>{esc(q)}</span></div>' for i, q in enumerate(audit["faqs"], start=1))
                    + "</div>",
                    unsafe_allow_html=True,
                )
            else:
                st.markdown('<div class="card"><div class="muted">No questions detected. Write them as “Q: …” or as headings ending in “?”.</div></div>', unsafe_allow_html=True)
        with right:
            st.markdown('<div class="subhead">FAQ checks</div>', unsafe_allow_html=True)
            st.markdown(render_check_list(cat_rows(audit, "FAQs")), unsafe_allow_html=True)

    # ---------- 5 · Tables ----------
    with tab_ctx["tables"], panel("tables"):
        section("Table audit", "Comparison tables and their structure.", "Audit 5", ACCENTS["tables"], "5", "tables")
        st.markdown(render_strip(audit, "Tables", "Presence, header row and complete cells"), unsafe_allow_html=True)
        st.markdown(render_check_list(cat_rows(audit, "Tables")), unsafe_allow_html=True)
        if audit["tables"]:
            cards = []
            for t in audit["tables"][:6]:
                head = "".join(f"<th>{esc(c)}</th>" for c in t[0])
                body = "".join("<tr>" + "".join(f"<td>{esc(c)}</td>" for c in row) + "</tr>" for row in t[1:])
                cards.append(f'<div class="tbl-card"><table class="pv-tbl"><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></div>')
            st.markdown('<div class="subhead">Tables found</div><div class="tables-grid">' + "".join(cards) + "</div>", unsafe_allow_html=True)

    # ---------- 6 · Images ----------
    with tab_ctx["images"], panel("images"):
        section("Image audit", "Alt text, file weight and where each image sits in the article.", "Audit 6", ACCENTS["images"], "6", "images")
        if not audit.get("images_supported", False):
            st.markdown(
                '<div class="callout">🖼️ Images can’t be read from .txt files. Upload a .docx or paste a '
                "Google Docs link to audit images.</div>",
                unsafe_allow_html=True,
            )
        else:
            st.markdown(render_strip(audit, "Images", "Presence, alt text and file weight"), unsafe_allow_html=True)
            if not images:
                st.markdown('<div class="card"><div class="muted">No images were found in this document.</div></div>', unsafe_allow_html=True)
            else:
                alt_ok = sum(1 for i in images if i["alt_status"] == "ok")
                heavy_count = sum(1 for i in images if is_heavy(i))
                st.markdown(
                    '<div class="kpi-grid">'
                    + kpi("Images found", len(images))
                    + kpi("Alt text OK", alt_ok, f"of {len(images)} images")
                    + kpi("Missing or auto alt", len(images) - alt_ok, "need a written description")
                    + kpi("Heavy files", heavy_count, f"over {IMG_MAX_KB} KB or {IMG_MAX_PX}px wide")
                    + "</div>",
                    unsafe_allow_html=True,
                )
                img_view = st.radio(
                    "Show images", ["All", "Needs attention", "OK"],
                    horizontal=True, label_visibility="collapsed", key="img_filter",
                )
                if img_view == "Needs attention":
                    visible_images = [i for i in images if needs_attention(i)]
                elif img_view == "OK":
                    visible_images = [i for i in images if not needs_attention(i)]
                else:
                    visible_images = images
                if visible_images:
                    shown_images = visible_images[:MAX_GALLERY_IMAGES]
                    st.markdown(
                        '<div class="img-grid">' + "".join(render_image_card(i) for i in shown_images) + "</div>",
                        unsafe_allow_html=True,
                    )
                    if len(visible_images) > len(shown_images):
                        st.caption(f"Showing the first {len(shown_images)} of {len(visible_images)} images.")
                else:
                    st.markdown('<div class="card"><div class="muted">No images in this view.</div></div>', unsafe_allow_html=True)
            st.markdown(render_check_list(cat_rows(audit, "Images")), unsafe_allow_html=True)

    # ---------- 7 · Grammar ----------
    with tab_ctx["grammar"], panel("grammar"):
        grammar = audit["grammar"]
        section("Grammar and style audit", "Spacing, repeated words, common slips, sentence length and passive voice.", "Audit 7", ACCENTS["grammar"], "7", "grammar")
        st.markdown(render_strip(audit, "Grammar", "Rule-based checks. Always read flagged spots in context."), unsafe_allow_html=True)
        passive_share = round(len(grammar["passive"]) / grammar["sentence_count"] * 100) if grammar["sentence_count"] else 0
        st.markdown(
            '<div class="kpi-grid">'
            + kpi("Sentences", grammar["sentence_count"])
            + kpi("Double spaces", len(grammar["double_spaces"]), "removed by the optimizer")
            + kpi("Long sentences", len(grammar["long_sentences"]), "over 35 words")
            + kpi("Passive voice", f"{passive_share}%", "estimate")
            + "</div>",
            unsafe_allow_html=True,
        )
        st.markdown(render_check_list(cat_rows(audit, "Grammar")), unsafe_allow_html=True)
        examples = (
            render_examples("Repeated", grammar["repeated"])
            + render_examples("Spacing", grammar["punctuation"])
            + render_examples("Slip", grammar["mistakes"])
            + render_examples("Long", grammar["long_sentences"], 3)
            + render_examples("Double space", grammar["double_spaces"], 3)
        )
        if examples:
            with st.expander("Show flagged examples"):
                st.markdown(examples, unsafe_allow_html=True)

    # ---------- 8 · Bonuses ----------
    with tab_ctx["bonuses"], panel("bonuses"):
        section("Bonus audit", "Extracts every offer, checks compliance basics and compares figures with the official page.", "Audit 8", ACCENTS["bonuses"], "8", "bonuses")
        render_bonus_tool(audit)

    # ---------- 9 · Editorial ----------
    with tab_ctx["editorial"], panel("editorial"):
        section("Editorial audit", "Search intent, claims, originality and freshness, checked automatically without an AI model.", "Audit 9", ACCENTS["editorial"], "9", "editorial")
        render_editorial_tool(audit)

    # ---------- 10 · Optimize and format ----------
    with tab_ctx["optimizer"], panel("optimizer"):
        _ai_active = bool(st.session_state.get("ai_on")) and bool(ai_settings()[1])
        section(
            "Insert keywords",
            (
                "AI mode is on. The AI changes a few words in a sentence so your keyword fits in, exactly as you typed it. "
                "It never adds new sentences. You can see every change and switch any of them off."
                if _ai_active else
                "Adds missing keywords in natural places without stuffing, then exports a clean Word file. "
                "No AI is involved: it only edits your existing sentences (swapping generic words such as \"these sites\" for the keyword, or completing a phrase that is already there). It never adds sentences or filler words."
            ),
            "Automation", ACCENTS["optimizer"], "10", "optimizer",
        )
        render_optimizer(audit, primary, secondary)

    # ---------- 11 · Direct insert ----------
    with tab_ctx["insert"], panel("insert"):
        section(
            "Fine-tune (optional)",
            "Optional. Everything is already placed automatically on the Insert keywords tab. Use this only if you want to change one spot yourself. "
            "The tool checks it is spelled exactly right, counts it live and keeps your formatting. Every save can be undone.",
            "Editor", ACCENTS["insert"], "11", "insert",
        )
        render_insert_tool(audit)

    # ---------- 12 · Full checklist ----------
    with tab_ctx["checklist"], panel("checklist"):
        section("Full checklist", "Every check in one place, plus the article preview.", "Details", ACCENTS["checklist"], "12", "checklist")
        review_rows = [r for r in results if r["Status"] == "REVIEW"]
        manual_rows = [r for r in results if r["Status"] == "MANUAL"]
        tab_all, tab_review, tab_manual, tab_preview, tab_text = st.tabs([
            f"All checks ({len(results)})",
            f"Needs review ({len(review_rows)})",
            f"Manual checks ({len(manual_rows)})",
            "Article preview",
            "Extracted text",
        ])
        with tab_all:
            st.markdown(render_results_table(results), unsafe_allow_html=True)
        with tab_review:
            if review_rows:
                st.markdown(render_results_table(review_rows), unsafe_allow_html=True)
            else:
                st.success("No automated checks are currently marked for review.")
        with tab_manual:
            st.markdown(render_results_table(manual_rows), unsafe_allow_html=True)
        with tab_preview:
            highlight = st.checkbox("Highlight keywords", value=True, key="pv_highlight")
            if highlight:
                st.markdown(
                    '<div class="legend-inline">'
                    '<span class="chip" style="color:#1E3A8A;background:#BFDBFE">Primary keyword</span>'
                    '<span class="chip" style="color:#A5F3FC;background:#0E4A5C">Secondary keywords</span>'
                    "</div>",
                    unsafe_allow_html=True,
                )
            preview_blocks = st.session_state.get("audit_blocks", [])
            if preview_blocks:
                st.markdown(
                    render_preview(preview_blocks, images, primary["keyword"], [s["keyword"] for s in secondary], highlight),
                    unsafe_allow_html=True,
                )
            else:
                st.info("Run the audit to see the article preview.")
        with tab_text:
            st.text_area("Extracted article text", value=st.session_state.get("audit_text", ""), height=400)

    # ---------- 13 · Export ----------
    with tab_ctx["export"], panel("export"):
        section("Export", "Download the results and the final document.", "Reports", ACCENTS["export"], "13", "export")
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        final_doc = st.session_state.get("work")
        dl_a, dl_b, dl_c, dl_d = st.columns(4)
        dl_a.download_button(
            "Full report (CSV)",
            data=csv_bytes(results),
            file_name=f"seo_audit_{stamp}.csv",
            mime="text/csv",
            type="primary",
        )
        dl_b.download_button(
            "Keyword report (CSV)",
            data=csv_bytes(keyword_rows(audit)),
            file_name=f"seo_keywords_{stamp}.csv",
            mime="text/csv",
        )
        if images:
            dl_c.download_button(
                "Image report (CSV)",
                data=csv_bytes(image_rows(images)),
                file_name=f"seo_images_{stamp}.csv",
                mime="text/csv",
            )
        if final_doc:
            dl_d.download_button(
                "Final document (.docx)",
                data=final_doc["bytes"],
                file_name=final_doc["name"],
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key="export_docx",
            )
        else:
            st.caption("Run the optimizer or use direct insert to add the final .docx here.")
        with st.expander("Audit limitations"):
            st.write(
                """
                - Keyword frequency and density checks are estimates based on exact-match phrases.
                - Grammar, passive voice and readability are rule-based estimates and may need manual review.
                - Bonus figures are read by pattern. Always compare them with the casino's official terms.
                - SEO recommendations are guidelines, not guarantees of search rankings.
                - Image alt text and sizes are read from the document and may differ from the published page.
                - Google Docs links only work when the document is shared as "Anyone with the link".
                - Added keyword sentences are generic patterns. Read the final document before publishing.
                """
            )

st.markdown(render_statusbar(), unsafe_allow_html=True)