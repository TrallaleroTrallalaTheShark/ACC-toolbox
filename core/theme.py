# -*- coding: utf-8 -*-
"""Giao diện Dark Mode Minimalist: Tối giản, hiện đại, tương phản cao và mượt mà."""
import base64
from html import escape as escape_html
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st

from core import pixel_icons
from core.registry import TOOLS

ROOT = Path(__file__).resolve().parent.parent
INK, ACCENT = "#F8FAFC", "#FF5A1F"


def html(s: str) -> str:
    """Gộp HTML về một dòng để markdown không hiểu nhầm phần thụt đầu dòng là khối code."""
    return "".join(line.strip() for line in s.splitlines())


def logo_img(size=32) -> str:
    """Biểu tượng đồng xu titan viền cam thương hiệu dạng Pixel Art Lo-Fi."""
    uri = pixel_icons.get_data_uri("brand")
    return f'<img class="brand-mark px-icon" alt="Logo" aria-hidden="true" width="{size}" height="{size}" src="{uri}">'


CSS = """
:root{
  color-scheme: dark;
  --ink:#F8FAFC;--ink2:#E2E8F0;--muted:#94A3B8;--line:rgba(255,255,255,0.12);--line2:rgba(255,255,255,0.25);
  --canvas:#0B0F19;--paper:rgba(19, 27, 46, 0.55);--paper-hover:rgba(26, 37, 62, 0.70);--accent:#FF5A1F;--accent-glow:rgba(255,90,31,0.30);
  --glass-border:rgba(255, 255, 255, 0.15);--glass-highlight:rgba(255, 255, 255, 0.24);
  --ok:#10B981;--warn:#F59E0B;--bad:#EF4444;--ease:cubic-bezier(.2,.7,.2,1);
  --display:'Plus Jakarta Sans','Segoe UI',system-ui,sans-serif;--body:'Inter','Segoe UI',system-ui,sans-serif;
}

/* Nền Trong Suốt đón Live Wallpaper */
html, body {
  font-family:var(--body);color:var(--ink) !important;
  background-color:#0B0F19 !important;color-scheme:dark;overflow-x:hidden;
}

.stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {
  background-color:transparent !important;
  background:transparent !important;
  background-image:none !important;
}

/* Live Wallpaper Fullscreen Engine */
.live-wallpaper-container {
  position: fixed !important;
  inset: 0 !important;
  top: 0 !important;
  left: 0 !important;
  right: 0 !important;
  bottom: 0 !important;
  width: 100vw !important;
  height: 100vh !important;
  z-index: -999999 !important;
  pointer-events: none !important;
  overflow: hidden !important;
  background-color: transparent !important;
  will-change: transform;
  transform: translateZ(0);
}
.live-wallpaper-video,
.live-wallpaper-media {
  position: absolute !important;
  top: 0 !important;
  left: 0 !important;
  width: 100% !important;
  height: 100% !important;
  object-fit: cover !important;
  object-position: center center !important;
  filter: saturate(106%) contrast(102%);
  will-change: transform;
  backface-visibility: hidden;
  transform: none !important;
}
.live-wallpaper-overlay {
  position: absolute !important;
  inset: 0 !important;
  top: 0 !important;
  left: 0 !important;
  width: 100% !important;
  height: 100% !important;
  background: radial-gradient(circle at 50% 50%, rgba(11, 15, 25, 0.0) 0%, rgba(11, 15, 25, 0.08) 65%, rgba(11, 15, 25, 0.18) 100%) !important;
  pointer-events: none !important;
  transition: background 0.3s ease;
}

.live-wallpaper-container ~ .live-wallpaper-container {
  display: none !important;
}

[data-testid="stHeader"], [data-testid="stBottom"], [data-testid="stToolbar"] {
  background:transparent !important;background-color:transparent !important;
}

#MainMenu, footer, [data-testid="stDecoration"] {display:none;}
.block-container {max-width:min(1480px, 94vw);padding-top:2.2rem;padding-bottom:5rem;}

/* TOÀN BỘ CHỮ SÁNG RÕ, TUYỆT ĐỐI KHÔNG BỊ ĐEN */
body, .stApp, p, span, label, h1, h2, h3, h4, h5, h6,
[data-testid="stMarkdownContainer"] p,
[data-testid="stMarkdownContainer"] span,
[data-testid="stMarkdownContainer"] li,
[data-testid="stMarkdownContainer"] h1,
[data-testid="stMarkdownContainer"] h2,
[data-testid="stMarkdownContainer"] h3,
[data-testid="stMarkdownContainer"] h4,
[data-testid="stWidgetLabel"] label,
[data-testid="stWidgetLabel"] p,
[data-testid="stWidgetLabel"] span,
div[data-testid="stMarkdownContainer"] *,
.stMarkdown *,
.stRadio label,
.stCheckbox label,
[data-testid="stExpander"] summary span,
[data-baseweb="tab"],
label {
  color:#F8FAFC !important;
}

h1,h2,h3,h4 {font-family:var(--display);color:#F8FAFC !important;letter-spacing:-.02em;text-shadow:0 2px 8px rgba(0,0,0,0.5);}
h2 {font-size:1.25rem;font-weight:700;margin-top:1.6rem;}

.stCaption, [data-testid="stCaptionContainer"], small, .step-sub, p.meta {
  color:#94A3B8 !important;
}

::selection {background:rgba(255,90,31,0.35);color:#fff;}
:focus-visible {outline:2px solid var(--accent);outline-offset:2px;}

@keyframes rise {from{opacity:0;transform:translateY(10px)}to{opacity:1;transform:none}}

/* thanh cuộn */
::-webkit-scrollbar {width:7px;height:7px;}
::-webkit-scrollbar-track {background:rgba(11,15,25,0.7);}
::-webkit-scrollbar-thumb {background:rgba(255,255,255,0.18);border-radius:4px;}
::-webkit-scrollbar-thumb:hover {background:rgba(255,90,31,0.45);}

/* thanh bên (Sidebar) Liquid Glass */
[data-testid="stSidebar"] {
  min-width: 310px !important;
  background: linear-gradient(180deg, rgba(14, 20, 36, 0.72) 0%, rgba(10, 15, 28, 0.86) 100%) !important;
  backdrop-filter: blur(24px) saturate(190%) !important;
  -webkit-backdrop-filter: blur(24px) saturate(190%) !important;
  border-right: 1px solid var(--glass-border) !important;
  box-shadow: 4px 0 24px rgba(0,0,0,0.35) !important;
}
[data-testid="stSidebar"] [data-testid="stSidebarContent"] {
  min-width: 310px !important;
  padding-top: 1.2rem;
  background: transparent !important;
}

.brand {display:flex;align-items:center;gap:.75rem;margin:0 0 1.4rem;user-select:none;}
.brand-mark {flex:none;cursor:pointer;transition:transform .3s var(--ease),filter .3s var(--ease);image-rendering:pixelated !important;image-rendering:crisp-edges !important;}
.brand-mark:hover {transform:rotate(-12deg) scale(1.15);filter:drop-shadow(0 0 14px rgba(255,90,31,0.75));}
.brand-mark.flip {animation:flip 1s var(--ease);}
@keyframes flip {0%{transform:rotateY(0)}60%{transform:rotateY(1440deg) scale(1.3)}100%{transform:rotateY(1440deg) scale(1)}}

/* LỚP CHUNG CHO TOÀN BỘ PIXEL ART ICONS */
.px-icon {
  display: inline-block;
  vertical-align: middle;
  image-rendering: pixelated !important;
  image-rendering: -moz-crisp-edges !important;
  image-rendering: crisp-edges !important;
  shape-rendering: crispEdges !important;
}
.banner .dot .px-icon {
  margin: 0;
  display: grid;
  place-items: center;
}
.vpill .px-icon {
  margin-right: 4px;
  vertical-align: -2px;
}

.brand b {display:block;font:700 1.05rem/1.15 var(--display);letter-spacing:-.01em;color:#F8FAFC !important;}
.brand small {color:var(--muted) !important;font-size:.78rem;}

[data-testid="stPageLink"] a, [data-testid="stPageLink-NavLink"] {
  position:relative;border-radius:9px;padding:.55rem .85rem;font-weight:600;color:#CBD5E1 !important;
  text-decoration:none;background:transparent;border:1px solid transparent;transition:all .18s var(--ease);
}
[data-testid="stPageLink"] a::before, [data-testid="stPageLink-NavLink"]::before {
  content:"";position:absolute;left:0;top:20%;bottom:20%;width:3px;border-radius:3px;
  background:var(--accent);transform:scaleY(0);transition:transform .2s var(--ease);
}
[data-testid="stPageLink"] a:hover, [data-testid="stPageLink-NavLink"]:hover {
  background:rgba(255,255,255,0.08) !important;color:#FFFFFF !important;border-color:rgba(255,255,255,0.12);
  padding-left:1.05rem;
}
[data-testid="stPageLink"] a:hover::before, [data-testid="stPageLink-NavLink"]:hover::before {transform:scaleY(1);}
[data-testid="stPageLink"] a[aria-current="page"], [data-testid="stPageLink-NavLink"][aria-current="page"] {
  background:rgba(255,90,31,0.16) !important;color:#FF5A1F !important;border-color:rgba(255,90,31,0.3) !important;
}
[data-testid="stPageLink"] a[aria-current="page"]::before, [data-testid="stPageLink-NavLink"][aria-current="page"]::before {transform:scaleY(1);}

.side-note {margin-top:1.6rem;padding-top:1rem;border-top:1px solid var(--line);font-size:.82rem;line-height:1.5;color:var(--muted) !important;}

/* Khung nội dung Liquid Glass */
[class*="st-key-card_"], [class*="st-key-step_"], .st-key-result, [data-testid="stExpander"] details, .po-card {
  background: linear-gradient(135deg, rgba(19, 27, 46, 0.55) 0%, rgba(15, 23, 42, 0.40) 100%) !important;
  backdrop-filter: blur(20px) saturate(180%) !important;
  -webkit-backdrop-filter: blur(20px) saturate(180%) !important;
  border: 1px solid var(--glass-border) !important;
  border-radius: 16px !important;
  padding: 1.35rem 1.55rem;
  box-shadow: 0 10px 32px rgba(0,0,0,0.38), inset 0 1px 1px 0 var(--glass-highlight) !important;
  color: #F8FAFC !important;
  transition: all .25s var(--ease);
}
[class*="st-key-step_"] {animation:rise .4s var(--ease) both;}
[class*="st-key-card_"] {animation:rise .45s var(--ease) both;}
[data-testid="stColumn"]:nth-child(2) [class*="st-key-card_"] {animation-delay:.06s;}
[class*="st-key-card_"]:hover, [class*="st-key-step_"]:hover, .po-card:hover {
  background: linear-gradient(135deg, rgba(26, 37, 62, 0.70) 0%, rgba(19, 27, 46, 0.52) 100%) !important;
  border-color: rgba(255,90,31,0.5) !important;
  box-shadow: 0 16px 40px rgba(0,0,0,0.52), 0 0 20px rgba(255,90,31,0.22), inset 0 1px 2px var(--glass-highlight) !important;
  transform: translateY(-2px);
}
.st-key-result {animation:rise .5s var(--ease) both;}

.step-h {display:flex;align-items:center;gap:.75rem;margin:0 0 .3rem;}
.step-n {
  flex:none;width:1.75rem;height:1.75rem;border-radius:50%;background:rgba(255,90,31,0.15);color:var(--accent);
  border:1px solid rgba(255,90,31,0.35);display:grid;place-items:center;font:700 .85rem/1 var(--display);
}
.step-h h3 {margin:0;padding:0;font-size:1.15rem;line-height:1.3;font-weight:700;color:#F8FAFC !important;}
.step-sub {margin:0 0 .9rem 2.5rem;color:var(--muted) !important;font-size:.93rem;}

/* Mở đầu trang Hero */
.hero {margin:0 0 2rem;animation:rise .5s var(--ease) both;}
.hero h1 {margin:0;padding:0;font-weight:800;font-size:clamp(2rem,4vw,2.7rem);line-height:1.1;letter-spacing:-.035em;color:#F8FAFC !important;}
.hero p {margin:.75rem 0 0;max-width:38rem;color:var(--muted) !important;font-size:1.02rem;line-height:1.6;}
.hero::after {
  content:"";display:block;width:2.6rem;height:3.5px;border-radius:4px;
  background:var(--accent);margin-top:1.2rem;transform-origin:left;animation:grow .7s .2s var(--ease) both;
}
@keyframes grow {from{transform:scaleX(0)}to{transform:scaleX(1)}}

/* Thẻ công cụ chính (Tool card) */
.tool-ico {
  width:2.85rem;height:2.85rem;border-radius:12px;display:grid;place-items:center;font-size:1.35rem;margin-bottom:1rem;
  background:rgba(255,255,255,0.05);border:1px solid rgba(255,255,255,0.08);transition:transform .25s var(--ease);
}
.tool-ico .px-icon {
  filter: drop-shadow(0 4px 8px rgba(0,0,0,0.45));
  transition: transform .25s var(--ease), filter .25s var(--ease);
}
[class*="st-key-card_"]:hover .tool-ico {transform:scale(1.08) rotate(-4deg);}
[class*="st-key-card_"]:hover .tool-ico .px-icon {
  transform: scale(1.15);
  filter: drop-shadow(0 0 12px var(--tone, rgba(255,90,31,0.6)));
}
.tool-card h3 {margin:0 0 .4rem;font-size:1.25rem;font-weight:700;color:#F8FAFC !important;}
.tool-card p {margin:0 0 1rem;color:var(--muted) !important;line-height:1.6;font-size:.92rem;}

.chips {display:flex;flex-wrap:wrap;gap:.45rem;margin:0 0 .8rem;}
.chip {
  display:inline-flex;align-items:center;gap:.45rem;padding:.18rem .75rem;border:1px solid rgba(255,255,255,0.1);
  border-radius:999px;font-weight:600;font-size:.8rem;color:#CBD5E1 !important;background:rgba(255,255,255,0.04);
}
.chip.ok::before, .chip.no::before {content:"";width:.45rem;height:.45rem;border-radius:50%;}
.chip.ok::before {background:var(--ok);box-shadow:0 0 6px var(--ok);}
.chip.no::before {background:var(--warn);box-shadow:0 0 6px var(--warn);}

[class*="st-key-card_"] [data-testid="stPageLink"] a {
  display:inline-flex;border:1px solid rgba(255,255,255,0.14) !important;background:rgba(255,255,255,0.04) !important;
  color:#F8FAFC !important;padding:.45rem .95rem;border-radius:8px;font-weight:600;font-size:.88rem;transition:all .2s var(--ease);
}
[class*="st-key-card_"] [data-testid="stPageLink"] a:hover {
  background:var(--accent) !important;border-color:var(--accent) !important;color:#FFFFFF !important;
  box-shadow:0 4px 14px rgba(255,90,31,0.35);transform:translateY(-1px);
}

.empty-card {
  border:1px dashed rgba(255,255,255,0.15);border-radius:14px;padding:1.4rem 1.6rem;height:100%;
  color:var(--muted) !important;line-height:1.6;background:rgba(255,255,255,0.02);animation:rise .5s .1s var(--ease) both;
}
.empty-card b {display:block;color:#F8FAFC !important;font:700 1.1rem var(--display);margin-bottom:.4rem;}
.empty-card code {background:rgba(255,255,255,0.08);border-radius:6px;padding:.1rem .4rem;color:#CBD5E1 !important;}

/* Kết quả & Banner */
.banner {
  position:relative;display:flex;align-items:center;gap:.9rem;padding:.9rem 1.15rem;border:1px solid;
  border-radius:12px;margin:0 0 1.1rem;line-height:1.5;animation:rise .4s var(--ease) both;
}
.banner.ok {background:rgba(16,185,129,0.14);border-color:rgba(16,185,129,0.35);}
.banner.bad {background:rgba(239,68,68,0.14);border-color:rgba(239,68,68,0.35);}
.banner b {display:block;font:700 1.05rem var(--display);color:#F8FAFC !important;}
.banner span.t {color:#CBD5E1 !important;font-size:.93rem;}
.dot {position:relative;flex:none;width:2rem;height:2rem;border-radius:50%;display:grid;place-items:center;color:#fff;font:700 1rem/1 var(--display);}
.banner.ok .dot {background:var(--ok);}
.banner.bad .dot {background:var(--bad);}

.metrics {display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:14px;margin:0 0 1.3rem;}
.metric {
  position:relative;
  border:1px solid var(--glass-border) !important;
  border-radius:16px !important;
  padding:1.1rem 1.25rem;
  background: linear-gradient(135deg, rgba(19, 27, 46, 0.55) 0%, rgba(15, 23, 42, 0.40) 100%) !important;
  backdrop-filter: blur(20px) saturate(180%) !important;
  -webkit-backdrop-filter: blur(20px) saturate(180%) !important;
  box-shadow: 0 10px 32px rgba(0,0,0,0.38), inset 0 1px 1px 0 var(--glass-highlight) !important;
  animation:rise .45s var(--ease) both;animation-delay:calc(var(--i,0)*60ms);
  transition:border-color .2s var(--ease),transform .2s var(--ease),box-shadow .2s var(--ease),background .2s var(--ease);
}
.metric:hover {
  border-color:rgba(255,90,31,0.5) !important;
  background: linear-gradient(135deg, rgba(26, 37, 62, 0.70) 0%, rgba(19, 27, 46, 0.52) 100%) !important;
  transform:translateY(-2px);
  box-shadow:0 16px 40px rgba(0,0,0,0.52), 0 0 20px rgba(255,90,31,0.22), inset 0 1px 2px var(--glass-highlight) !important;
}
.metric .v {font:800 1.95rem/1.15 var(--display);letter-spacing:-.02em;color:#F8FAFC !important;display:flex;align-items:baseline;gap:3px;flex-wrap:wrap;}
.metric .v .currency {font-size:1.15rem;font-weight:700;color:var(--accent);margin-left:2px;}
.metric .l {font-weight:700;margin-top:.35rem;font-size:.95rem;letter-spacing:-.01em;color:#CBD5E1 !important;}
.metric .s {display:flex;align-items:center;gap:.4rem;color:var(--muted) !important;font-size:.85rem;margin-top:.3rem;line-height:1.4;}
.metric .s::before {content:"";flex:none;width:.45rem;height:.45rem;border-radius:50%;background:var(--ok);}
.metric.look .s::before {background:var(--bad);}
.metric.note .s::before, .metric.warn .s::before {background:var(--warn);}

/* Tone variants Liquid Glass */
.metric.accent {border-color:rgba(255,90,31,0.45) !important;background:linear-gradient(135deg, rgba(255,90,31,0.22) 0%, rgba(19, 27, 46, 0.60) 100%) !important;box-shadow:0 8px 24px rgba(255,90,31,0.2) !important;}
.metric.accent .v {color:#FF7A3D !important;}
.metric.accent .v .currency {color:#FF7A3D;}

.metric.info {border-color:rgba(56,189,248,0.35) !important;background:linear-gradient(135deg, rgba(56,189,248,0.18) 0%, rgba(19, 27, 46, 0.60) 100%) !important;}
.metric.info .v {color:#38BDF8 !important;}
.metric.info .v .currency {color:#38BDF8;}

.metric.purple {border-color:rgba(192,132,252,0.35) !important;background:linear-gradient(135deg, rgba(168,85,247,0.18) 0%, rgba(19, 27, 46, 0.60) 100%) !important;}
.metric.purple .v {color:#C084FC !important;}
.metric.purple .v .currency {color:#C084FC;}

.metric.warn {border-color:rgba(251,191,36,0.35) !important;background:linear-gradient(135deg, rgba(245,158,11,0.18) 0%, rgba(19, 27, 46, 0.60) 100%) !important;}
.metric.warn .v {color:#FBBF24 !important;}
.metric.warn .v .currency {color:#FBBF24;}

/* Badges & Ranges */
.metric-top {display:flex;justify-content:space-between;align-items:center;margin-bottom:.45rem;}
.metric .badge {display:inline-block;padding:2px 8px;border-radius:5px;font-size:.72rem;font-weight:700;letter-spacing:.03em;text-transform:uppercase;}
.metric .badge.accent {background:rgba(255,90,31,0.2);color:#FF7A3D;border:1px solid rgba(255,90,31,0.4);}
.metric .badge.info {background:rgba(56,189,248,0.18);color:#38BDF8;border:1px solid rgba(56,189,248,0.35);}
.metric .badge.purple {background:rgba(168,85,247,0.18);color:#C084FC;border:1px solid rgba(168,85,247,0.35);}
.metric .badge.warn {background:rgba(245,158,11,0.18);color:#FBBF24;border:1px solid rgba(245,158,11,0.35);}

.metric .unc-range {font-size:.82rem;color:var(--muted);margin-top:.55rem;padding-top:.45rem;border-top:1px dashed rgba(255,255,255,0.09);display:flex;align-items:center;justify-content:space-between;}
.metric .unc-range b {color:#F8FAFC;font-family:ui-monospace, monospace;background:rgba(255,255,255,0.08);padding:1px 6px;border-radius:4px;}

/* Nút bấm, ô tải file, ô nhập Liquid Glass */
.stButton>button, .stDownloadButton>button, [data-testid^="stBaseButton"] {
  border-radius:10px;font-weight:600;border:1px solid rgba(255,255,255,0.18) !important;
  background:rgba(26, 35, 56, 0.72) !important;
  backdrop-filter:blur(12px) saturate(180%) !important;
  -webkit-backdrop-filter:blur(12px) saturate(180%) !important;
  color:#F8FAFC !important;min-height:2.45rem;
  box-shadow:0 4px 14px rgba(0,0,0,0.25), inset 0 1px 1px rgba(255,255,255,0.15) !important;
  transition:all .2s var(--ease);
}
.stButton>button:hover, .stDownloadButton>button:hover, [data-testid^="stBaseButton"]:hover {
  transform:translateY(-1px);box-shadow:0 6px 18px rgba(0,0,0,0.35);
  border-color:rgba(255,255,255,0.3) !important;background:rgba(35, 48, 76, 0.85) !important;color:#FFFFFF !important;
}
.stButton>button:active, .stDownloadButton>button:active {transform:translateY(0) scale(.98);box-shadow:none;}

[data-testid="stBaseButton-primary"], button[kind="primary"] {
  background:linear-gradient(135deg, #FF5A1F 0%, #E04810 100%) !important;
  color:#FFFFFF !important;
  border:1px solid rgba(255,255,255,0.35) !important;
  box-shadow:0 4px 18px rgba(255,90,31,0.45), inset 0 1px 1px rgba(255,255,255,0.4) !important;
  backdrop-filter:blur(8px) !important;
}
[data-testid="stBaseButton-primary"]:hover, button[kind="primary"]:hover {
  background:linear-gradient(135deg, #FF6F38 0%, #F04F15 100%) !important;
  box-shadow:0 8px 25px rgba(255,90,31,0.65), inset 0 1px 2px rgba(255,255,255,0.5) !important;
  transform:translateY(-2px);
}
button:disabled {opacity:.45;transform:none!important;box-shadow:none!important;}

[data-testid="stFileUploaderDropzone"] {
  border:1.5px dashed rgba(255,255,255,0.22) !important;border-radius:14px;
  background:rgba(19, 27, 46, 0.55) !important;
  backdrop-filter:blur(14px) saturate(180%) !important;
  color:#F8FAFC !important;transition:border-color .2s var(--ease),background .2s var(--ease);
}
[data-testid="stFileUploaderDropzone"]:hover {border-color:var(--accent) !important;background:rgba(255,90,31,0.10) !important;}

[data-baseweb="input"], [data-baseweb="select"]>div, [data-baseweb="base-input"], textarea {
  border-radius:10px;
  background:rgba(15, 23, 42, 0.65) !important;
  backdrop-filter:blur(14px) saturate(180%) !important;
  -webkit-backdrop-filter:blur(14px) saturate(180%) !important;
  border:1px solid rgba(255,255,255,0.15) !important;
  color:#F8FAFC !important;transition:border-color .2s var(--ease),box-shadow .2s var(--ease);
}
input, textarea {color:#F8FAFC !important;background:transparent !important;}
[data-baseweb="input"]:focus-within, [data-baseweb="base-input"]:focus-within, textarea:focus {
  border-color:var(--accent) !important;box-shadow:0 0 12px rgba(255,90,31,0.35) !important;
}

[data-testid="stExpander"] details {border:1px solid var(--glass-border);border-radius:14px;background:var(--paper);}
[data-testid="stExpander"] summary {color:#F8FAFC !important;}

/* LIQUID GLASS TABS DOCK & PANELS */
[data-baseweb="tab-list"] {
  background: linear-gradient(135deg, rgba(19, 27, 46, 0.72) 0%, rgba(15, 23, 42, 0.58) 100%) !important;
  backdrop-filter: blur(20px) saturate(180%) !important;
  -webkit-backdrop-filter: blur(20px) saturate(180%) !important;
  border: 1px solid rgba(255, 255, 255, 0.12) !important;
  border-radius: 12px !important;
  padding: 5px 8px !important;
  gap: 6px !important;
  margin-bottom: 0.9rem !important;
  box-shadow: 0 4px 20px rgba(0, 0, 0, 0.3) !important;
}

[data-baseweb="tab"] {
  background: transparent !important;
  border: 1px solid transparent !important;
  border-radius: 8px !important;
  padding: 0.5rem 1rem !important;
  font-weight: 600 !important;
  font-size: 0.92rem !important;
  color: #94A3B8 !important;
  transition: all 0.2s cubic-bezier(.2,.7,.2,1) !important;
  outline: none !important;
}

[data-baseweb="tab"]:hover {
  background: rgba(255, 255, 255, 0.08) !important;
  color: #F8FAFC !important;
}

[data-baseweb="tab"][aria-selected="true"] {
  background: linear-gradient(135deg, rgba(255, 90, 31, 0.22) 0%, rgba(255, 90, 31, 0.10) 100%) !important;
  border: 1px solid rgba(255, 90, 31, 0.45) !important;
  color: #FF8A50 !important;
  box-shadow: 0 2px 10px rgba(255, 90, 31, 0.25) !important;
}

[data-baseweb="tab-border"] { display: none !important; }
[data-baseweb="tab-highlight"] { display: none !important; }

[data-baseweb="tab-panel"] {
  background: linear-gradient(135deg, rgba(14, 20, 36, 0.52) 0%, rgba(10, 15, 28, 0.42) 100%) !important;
  backdrop-filter: blur(16px) saturate(180%) !important;
  -webkit-backdrop-filter: blur(16px) saturate(180%) !important;
  border: 1px solid rgba(255, 255, 255, 0.08) !important;
  border-radius: 14px !important;
  padding: 1.25rem 1.4rem !important;
  margin-top: 0.4rem !important;
  box-shadow: 0 8px 30px rgba(0, 0, 0, 0.25) !important;
}

[data-baseweb="tab-panel"] [data-baseweb="tab-panel"] {
  background: rgba(14, 20, 36, 0.35) !important;
  border: 1px solid rgba(255, 255, 255, 0.06) !important;
  padding: 1rem 1.1rem !important;
  box-shadow: none !important;
}
[data-testid="stDataFrame"] {border:1px solid var(--glass-border);border-radius:12px;background:rgba(14, 20, 36, 0.65) !important;backdrop-filter:blur(18px) saturate(180%) !important;overflow:hidden;}

/* BẢNG DỮ LIỆU TRỰC QUAN (VISUAL TABLE) LIQUID GLASS */
.vtable-wrap {
  position: relative;
  border: 1px solid var(--glass-border);
  border-radius: 14px;
  background: rgba(14, 20, 36, 0.68) !important;
  backdrop-filter: blur(18px) saturate(180%) !important;
  -webkit-backdrop-filter: blur(18px) saturate(180%) !important;
  overflow: hidden;
  box-shadow: 0 10px 30px rgba(0, 0, 0, 0.38);
  margin: 0.8rem 0 1.2rem;
}
.vtable-scroll {
  max-height: 520px;
  overflow-y: auto;
  overflow-x: auto;
}
.vtable {
  width: 100%;
  border-collapse: collapse;
  font-size: 0.88rem;
  line-height: 1.5;
  color: #F8FAFC;
  text-align: left;
}
.vtable th {
  position: sticky;
  top: 0;
  z-index: 10;
  background: #182238;
  color: #94A3B8;
  font-weight: 700;
  font-size: 0.76rem;
  letter-spacing: 0.05em;
  text-transform: uppercase;
  padding: 0.75rem 0.95rem;
  border-bottom: 1px solid rgba(255, 255, 255, 0.12);
  white-space: nowrap;
}
.vtable td {
  padding: 0.75rem 0.95rem;
  border-bottom: 1px solid rgba(255, 255, 255, 0.05);
  vertical-align: middle;
  word-break: break-word;
  color: #F1F5F9;
}
.vtable tr:hover td {
  background: rgba(255, 255, 255, 0.04);
}
.vtable tr:last-child td {
  border-bottom: none;
}
.vtable tr:nth-child(even) {
  background: rgba(255, 255, 255, 0.015);
}

.vtable .center { text-align: center; white-space: nowrap; }
.vtable .num {
  text-align: right;
  font-variant-numeric: tabular-nums;
  font-weight: 600;
  white-space: nowrap;
}
.vtable .long-text {
  max-width: 420px;
  word-break: break-word;
  white-space: normal;
  line-height: 1.48;
}

/* Badges & Pills */
.vpill {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  padding: 2.5px 8.5px;
  border-radius: 9999px;
  font-size: 0.74rem;
  font-weight: 700;
  white-space: nowrap;
  letter-spacing: 0.02em;
}
.vpill.cyan { background: rgba(56, 189, 248, 0.15); color: #38BDF8; border: 1px solid rgba(56, 189, 248, 0.35); }
.vpill.purple { background: rgba(168, 85, 247, 0.15); color: #C084FC; border: 1px solid rgba(168, 85, 247, 0.35); }
.vpill.amber { background: rgba(245, 158, 11, 0.15); color: #FBBF24; border: 1px solid rgba(245, 158, 11, 0.35); }
.vpill.green { background: rgba(16, 185, 129, 0.15); color: #34D399; border: 1px solid rgba(16, 185, 129, 0.35); }
.vpill.red { background: rgba(239, 68, 68, 0.15); color: #F87171; border: 1px solid rgba(239, 68, 68, 0.35); }
.vpill.gray { background: rgba(148, 163, 184, 0.12); color: #94A3B8; border: 1px solid rgba(148, 163, 184, 0.22); }
.vpill.orange { background: rgba(255, 90, 31, 0.15); color: #FF7A3D; border: 1px solid rgba(255, 90, 31, 0.35); }

.vcode {
  font-family: ui-monospace, 'SF Mono', Consolas, monospace;
  font-size: 0.82rem;
  background: rgba(255, 255, 255, 0.07);
  padding: 2px 7px;
  border-radius: 5px;
  color: #E2E8F0;
  border: 1px solid rgba(255, 255, 255, 0.1);
  white-space: nowrap;
}
.vamount {
  font-weight: 700;
  color: #F8FAFC;
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
}
.vdiff-pos {
  color: #34D399;
  font-weight: 700;
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
}
.vdiff-neg {
  color: #F87171;
  font-weight: 700;
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
}
.vdiff-zero {
  color: #64748B;
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
}
.vtable-empty {
  padding: 2.2rem 1rem;
  text-align: center;
  color: var(--muted);
  font-size: 0.95rem;
  background: #111827;
  border-radius: 12px;
  border: 1px dashed var(--line2);
  margin: 0.8rem 0;
}

/* THẺ NOTE PO */
.po-card {
  border: 1px solid var(--line);
  border-radius: 12px;
  background: #131B2E;
  padding: 1.1rem 1.3rem;
  margin-bottom: 0.9rem;
  transition: transform 0.2s var(--ease), border-color 0.2s var(--ease);
}
.po-card:hover {
  transform: translateY(-1px);
  border-color: var(--line2);
}
.po-card.has-note {
  border-left: 3px solid var(--accent);
}
.po-card.no-note {
  border-left: 3px solid rgba(255, 255, 255, 0.15);
}
.po-card.missing {
  border-left: 3px solid var(--bad);
  background: rgba(239, 68, 68, 0.05);
}
.po-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin-bottom: 0.6rem;
  flex-wrap: wrap;
  gap: 8px;
}
.po-title {
  font-size: 1.05rem;
  font-weight: 700;
  color: #F8FAFC;
  display: flex;
  align-items: center;
  gap: 8px;
}
.note-item {
  background: rgba(255, 255, 255, 0.035);
  border: 1px solid rgba(255, 255, 255, 0.06);
  border-radius: 8px;
  padding: 0.7rem 0.9rem;
  margin-top: 0.5rem;
  font-size: 0.9rem;
  line-height: 1.5;
  color: #E2E8F0;
}
.note-meta {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 0.8rem;
  color: var(--muted);
  margin-bottom: 0.35rem;
}

/* Easter egg */
[data-testid="stElementContainer"]:has(.egg-host) {display:none;}
.egg-toast {
  position:fixed;left:50%;bottom:2rem;transform:translate(-50%,16px);background:#182238;color:#fff;
  padding:.75rem 1.25rem;border-radius:10px;border:1px solid rgba(255,255,255,0.15);font:600 .92rem var(--body);
  opacity:0;pointer-events:none;z-index:99999;box-shadow:0 12px 30px rgba(0,0,0,.6);transition:opacity .3s var(--ease),transform .3s var(--ease);
}
.egg-toast.in {opacity:1;transform:translate(-50%,0);}
.egg-rain {position:fixed;inset:0;pointer-events:none;overflow:hidden;z-index:99998;}
.egg-rain span {
  position:absolute;top:-40px;color:var(--accent);font-weight:800;animation:fall linear forwards;
}

/* Thanh thông tin pháp nhân (Entity Strip) */
.entity-strip {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
  gap: 0.85rem;
  margin: 0.85rem 0 1.25rem;
}
.entity-card {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 0.75rem 1.15rem;
  background: rgba(18, 26, 44, 0.65);
  backdrop-filter: blur(20px) saturate(180%);
  -webkit-backdrop-filter: blur(20px) saturate(180%);
  border: 1px solid rgba(255, 255, 255, 0.08);
  border-radius: 12px;
  box-shadow: 0 4px 18px rgba(0, 0, 0, 0.25), inset 0 1px 1px rgba(255, 255, 255, 0.15);
  transition: transform 0.2s ease, border-color 0.2s ease;
}
.entity-card:hover {
  transform: translateY(-2px);
  border-color: rgba(255, 255, 255, 0.18);
}
.entity-card .ec-left {
  display: flex;
  align-items: center;
  gap: 0.7rem;
}
.entity-card .ec-icon {
  font-size: 1.3rem;
  line-height: 1;
  display: grid;
  place-items: center;
}
.entity-card .ec-icon .px-icon {
  filter: drop-shadow(0 2px 6px rgba(0,0,0,0.45));
  transition: transform 0.25s var(--ease), filter 0.25s var(--ease);
}
.entity-card:hover .ec-icon .px-icon {
  transform: scale(1.2) rotate(4deg);
}
.entity-card.adg:hover .ec-icon .px-icon {
  filter: drop-shadow(0 0 10px rgba(192, 132, 252, 0.75));
}
.entity-card.htech:hover .ec-icon .px-icon {
  filter: drop-shadow(0 0 10px rgba(251, 191, 36, 0.75));
}
.entity-card.blien:hover .ec-icon .px-icon {
  filter: drop-shadow(0 0 10px rgba(56, 189, 248, 0.75));
}
.entity-card .ec-title {
  font-size: 0.84rem;
  font-weight: 700;
  color: #F8FAFC;
  letter-spacing: 0.02em;
}
.entity-card .ec-count {
  font-size: 1.2rem;
  font-weight: 800;
  color: #F8FAFC;
  font-variant-numeric: tabular-nums;
  display: flex;
  align-items: baseline;
  gap: 4px;
}
.entity-card .ec-amount {
  font-size: 0.76rem;
  color: #94A3B8;
  font-variant-numeric: tabular-nums;
  margin-top: 1px;
}
.entity-card.adg {
  border-left: 3px solid #C084FC;
}
.entity-card.htech {
  border-left: 3px solid #FBBF24;
}
.entity-card.blien {
  border-left: 3px solid #38BDF8;
}

@media (prefers-reduced-motion:reduce) {
  *,*::before,*::after {animation-duration:.001ms!important;animation-delay:0s!important;transition:none!important;}
}
@media (max-width:760px) {.block-container {padding-top:1.4rem;}}
"""

JS = """
(function(){
  if (window.__hdnEggs) return;
  window.__hdnEggs = true;
  var d = document;
  function toast(msg){
    var t=d.createElement('div');t.className='egg-toast';t.textContent=msg;d.body.appendChild(t);
    requestAnimationFrame(function(){t.classList.add('in');});
    setTimeout(function(){t.classList.remove('in');setTimeout(function(){t.remove();},350);},2800);
  }
  var clicks=[];
  d.addEventListener('click',function(e){
    var el=e.target.closest&&e.target.closest('.brand-mark'); if(!el) return;
    var now=Date.now(); clicks=clicks.filter(function(t){return now-t<700;}); clicks.push(now);
    if(clicks.length>=3){clicks=[];el.classList.remove('flip');void el.offsetWidth;el.classList.add('flip');
      toast(Math.random()<.5?'Ngửa. Số liệu hôm nay chắc sẽ khớp.':'Sấp. Kiểm tra lại cột chênh lệch nhé.');}
  });
  var seq=['ArrowUp','ArrowUp','ArrowDown','ArrowDown','ArrowLeft','ArrowRight','ArrowLeft','ArrowRight','b','a'],pos=0;
  function rain(){
    if(window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    var box=d.createElement('div');box.className='egg-rain';
    for(var i=0;i<38;i++){var s=d.createElement('span');s.textContent='\\u20AB';
      s.style.cssText='left:'+Math.random()*100+'%;animation-delay:'+Math.random()*1.2+'s;animation-duration:'+(2+Math.random()*1.6)+'s;font-size:'+(14+Math.random()*20)+'px';box.appendChild(s);}
    d.body.appendChild(box);setTimeout(function(){box.remove();},4400);
  }
  d.addEventListener('keydown',function(e){
    var tag=(e.target.tagName||'');if(/INPUT|TEXTAREA|SELECT/.test(tag)) return;
    var k=e.key.length===1?e.key.toLowerCase():e.key;
    pos=(k===seq[pos])?pos+1:(k===seq[0]?1:0);
    if(pos===seq.length){pos=0;rain();toast('Mưa \\u20AB trên Dashboard.');}
  });
})();
"""


_fonts_css: str = ""

def _get_fonts_css() -> str:
    global _fonts_css
    if not _fonts_css:
        font_path = ROOT / "static" / "fonts" / "fonts.css"
        if font_path.exists():
            _fonts_css = font_path.read_text(encoding="utf-8")
    return _fonts_css


def find_live_wallpaper() -> str:
    static_dir = ROOT / "static"
    if not static_dir.exists():
        return ""
    # Hỗ trợ cả video động và hình nền tĩnh chuẩn 1080p
    media_exts = (".mp4", ".webm", ".mov", ".mkv", ".png", ".jpg", ".jpeg", ".webp", ".gif")
    for ext in media_exts:
        matches = list(static_dir.glob(f"*{ext}"))
        if matches:
            return matches[0].name
    return ""


def inject():
    fonts = _get_fonts_css()
    tones = "".join(f".st-key-card_{t.id}{{--tone:{t.accent};}}" for t in TOOLS)
    sidebar_pixel_css = pixel_icons.get_css_sidebar_overrides()
    st.markdown(f"<style>{fonts}{tones}{CSS}{sidebar_pixel_css}</style>", unsafe_allow_html=True)
    st.html(f'<div class="egg-host"><script>{JS}</script></div>', unsafe_allow_javascript=True)

    wp = find_live_wallpaper()
    if wp:
        # Tùy chỉnh độ tối lớp phủ viền background (0% - 100%)
        darkness = int(st.session_state.get("wp_darkness", 15))
        center_op = round((darkness / 100.0) * 0.20, 3)
        mid_op = round((darkness / 100.0) * 0.50, 3)
        edge_op = round((darkness / 100.0), 3)

        overlay_style = (
            f"<style>"
            f".live-wallpaper-overlay {{"
            f"  background: radial-gradient(circle at 50% 50%, "
            f"rgba(11, 15, 25, {center_op}) 0%, "
            f"rgba(11, 15, 25, {mid_op}) 65%, "
            f"rgba(11, 15, 25, {edge_op}) 100%) !important;"
            f"}}"
            f"</style>"
        )

        ext = Path(wp).suffix.lower()
        if ext in (".png", ".jpg", ".jpeg", ".webp", ".gif"):
            media_html = f'<img src="app/static/{wp}" class="live-wallpaper-video live-wallpaper-media" alt="wallpaper">'
        else:
            media_html = (
                f'<video autoplay loop muted playsinline class="live-wallpaper-video live-wallpaper-media">'
                f'<source src="app/static/{wp}" type="video/mp4">'
                f'</video>'
            )

        st.markdown(
            f'{overlay_style}'
            f'<div class="live-wallpaper-container">'
            f'{media_html}'
            f'<div class="live-wallpaper-overlay"></div></div>',
            unsafe_allow_html=True,
        )


def sidebar_darkness_control():
    """Thanh trượt tùy chỉnh độ tối viền nền (vignette darkness) trực quan trên sidebar."""
    wp = find_live_wallpaper()
    if not wp:
        return
    current = int(st.session_state.get("wp_darkness", 15))
    with st.expander("🌓 Độ tối viền nền", expanded=False):
        val = st.slider(
            "Độ tối viền:",
            min_value=0,
            max_value=100,
            value=current,
            step=5,
            format="%d%%",
            key="wp_darkness_slider",
            help="Kéo để chỉnh độ tối của lớp phủ viền (vignette). 0% là sáng trong suốt, 100% là tối sâu.",
        )
        if val != current:
            st.session_state["wp_darkness"] = val
            st.rerun()


def sidebar_brand():
    st.markdown(html(f'<div class="brand">{logo_img(32)}<div><b>Dashboard</b><small>Công cụ kế toán nội bộ</small></div></div>'),
                unsafe_allow_html=True)


def sidebar_note():
    st.markdown(html('<div class="side-note">File bạn tải lên chỉ được xử lý trên máy đang chạy công cụ này. '
                     'Bản sao tạm bị xóa ngay khi đối chiếu xong.</div>'), unsafe_allow_html=True)


def page_header(title: str, sub: str):
    st.markdown(html(f'<div class="hero"><h1>{title}</h1><p>{sub}</p></div>'), unsafe_allow_html=True)


def step(n: int, title: str, sub: str = ""):
    s = f'<p class="step-sub">{sub}</p>' if sub else ""
    st.markdown(html(f'<div class="step-h"><span class="step-n">{n}</span><h3>{title}</h3></div>{s}'), unsafe_allow_html=True)


def tool_card_html(t) -> str:
    chips = "".join(f'<span class="chip">{x}</span>' for x in t.tags)
    px_ico = pixel_icons.get_svg(t.id, size=32)
    ico_html = px_ico if px_ico else t.icon
    return html(f'<div class="tool-card"><div class="tool-ico">{ico_html}</div><h3>{t.title}</h3><p>{t.blurb}</p>'
                f'<div class="chips">{chips}</div></div>')


def empty_card_html() -> str:
    return html('<div class="empty-card"><b>Chỗ cho công cụ tiếp theo</b>'
                'Thêm một dòng <code>Tool(...)</code> vào <code>core/registry.py</code> và một file trong <code>views/</code>, '
                'thẻ mới sẽ hiện ở đây và trên menu.</div>')


def metric_html(value, label, sub, tone="", i=0, count=False) -> str:
    if count:
        try:
            val_int = int(str(value).replace(",", "").replace(".", "").strip())
            v = f'<span class="count" style="--to:{val_int}"></span><span class="sr">{val_int}</span>'
        except (ValueError, TypeError):
            v = f"{value}"
    else:
        v = f"{value}"
    return html(f'<div class="metric {tone}" style="--i:{i}"><div class="v">{v}</div><div class="l">{label}</div><div class="s">{sub}</div></div>')


def rich_metric_html(value: str, label: str, sub: str, badge: str = "", tone: str = "", unc_range: str = "", i: int = 0) -> str:
    badge_html = f'<div class="metric-top"><span class="badge {tone}">{badge}</span></div>' if badge else ""
    unc_html = f'<div class="unc-range">{unc_range}</div>' if unc_range else ""
    return html(
        f'<div class="metric {tone}" style="--i:{i}">'
        f'{badge_html}'
        f'<div class="v">{value}</div>'
        f'<div class="l">{label}</div>'
        f'<div class="s">{sub}</div>'
        f'{unc_html}'
        f'</div>'
    )


def metric_card(label: str, value: str, sub: str = "", is_highlight: bool = False, badge: str = "", tone: str = ""):
    """Helper tiện ích render trực tiếp 1 thẻ metric card bằng st.markdown."""
    t = "accent" if is_highlight else (tone or "info")
    card_str = rich_metric_html(str(value), str(label), str(sub), badge=badge, tone=t)
    st.markdown(f'<div class="metrics">{card_str}</div>', unsafe_allow_html=True)


def banner_html(kind: str, title: str, text: str, celebrate=False) -> str:
    if kind == "ok":
        glyph = pixel_icons.get_svg("check", 18, extra_class="banner-px") or "✓"
    elif kind in ("bad", "warn"):
        glyph = pixel_icons.get_svg("alert", 18, extra_class="banner-px") or "!"
    elif kind == "note":
        glyph = pixel_icons.get_svg("bulb", 18, extra_class="banner-px") or "💡"
    else:
        glyph = pixel_icons.get_svg("brand", 18, extra_class="banner-px") or "•"
    pop = ""
    if celebrate:
        cols = ["var(--accent)", "var(--ok)", "var(--warn)", "#FFFFFF"]
        pop = '<span class="pop">' + "".join(f'<i style="--a:{k * 30}deg;--d:{34 + (k % 3) * 8}px;--c:{cols[k % 4]}"></i>' for k in range(12)) + "</span>"
    return html(f'<div class="banner {kind}"><span class="dot">{glyph}{pop}</span><div><b>{title}</b><span class="t">{text}</span></div></div>')


def entity_strip_html(entities_data: List[Dict[str, Any]]) -> str:
    """Tạo thanh thẻ pháp nhân Liquid Glass: Bách Liên, Anh Đức Glass (ADG), HTECH."""
    cards_html = []
    for ent in entities_data:
        key = str(ent.get("key", "blien")).lower()
        title = ent.get("title", "")
        count = ent.get("count", 0)
        amount_str = ent.get("amount_str", "")
        px_ico = pixel_icons.get_svg(key, size=24, extra_class="ec-pixel-icon")
        icon_display = px_ico if px_ico else ent.get("icon", "🏢")
        cards_html.append(
            f'<div class="entity-card {key}">'
            f'<div class="ec-left">'
            f'<span class="ec-icon">{icon_display}</span>'
            f'<div>'
            f'<div class="ec-title">{escape_html(title)}</div>'
            f'<div class="ec-amount">{escape_html(amount_str)}</div>'
            f'</div>'
            f'</div>'
            f'<div class="ec-count">{count} <small style="font-size:0.75rem;font-weight:500;color:#94A3B8;">đơn</small></div>'
            f'</div>'
        )
    return html(f'<div class="entity-strip">{"".join(cards_html)}</div>')


def format_cell_value(val: Any, col_name: str) -> str:
    """Định dạng ô dữ liệu thông minh với badge màu, căn lề và định dạng số."""
    if val is None or pd.isna(val):
        return '<span class="vpill gray">-</span>'
    s = str(val).strip()
    if not s:
        return ""

    col_l = col_name.lower()

    # Nhận diện cột chênh lệch
    if "chênh lệch" in col_l:
        s_clean = s.replace(",", "").replace(".", "").replace(" ", "").replace("đ", "").replace("₫", "")
        try:
            num = float(s_clean)
            if num > 0:
                return f'<span class="vdiff-pos">+{abs(num):,.0f} đ</span>'
            elif num < 0:
                return f'<span class="vdiff-neg">-{abs(num):,.0f} đ</span>'
            else:
                return '<span class="vdiff-zero">0 đ</span>'
        except ValueError:
            if s.startswith("-"):
                return f'<span class="vdiff-neg">{escape_html(s)}</span>'
            elif s.startswith("+"):
                return f'<span class="vdiff-pos">{escape_html(s)}</span>'
            return f'<span class="vdiff-zero">{escape_html(s)}</span>'

    # Nhận diện cột số tiền
    if any(k in col_l for k in ("số tiền", "tiền", "amount", "debit", "credit")):
        s_clean = s.replace(",", "").replace(".", "").replace(" ", "").replace("đ", "").replace("₫", "")
        try:
            num = float(s_clean)
            return f'<span class="vamount">{num:,.0f} ₫</span>'
        except ValueError:
            return f'<span class="vamount">{escape_html(s)}</span>'

    # Nhận diện cột mã chứng từ / mã PO / STT ngắn
    if any(k in col_l for k in ("po", "số chứng từ", "mã gd", "mã", "unc")):
        if len(s) < 30 and " " not in s and "/" not in s:
            return f'<span class="vcode">{escape_html(s)}</span>'

    s_up = s.upper()

    # Nhận diện tài khoản thanh toán
    if "030" in s_up or "MSB" in s_up:
        return f'<span class="vpill cyan">{escape_html(s)}</span>'
    if "MB" in s_up:
        return f'<span class="vpill cyan">{escape_html(s)}</span>'
    if "TCB" in s_up or "TECHCOMBANK" in s_up:
        if "ADG" in s_up:
            return f'<span class="vpill purple">{escape_html(s)}</span>'
        elif "HTECH" in s_up:
            return f'<span class="vpill amber">{escape_html(s)}</span>'
        return f'<span class="vpill orange">{escape_html(s)}</span>'

    # Nhận diện pháp nhân
    if s_up in ("ADG", "ANH ĐỨC GLASS", "ANH DUC GLASS", "ANH ĐỨC GLASS (ADG)"):
        return f'<span class="vpill purple">{pixel_icons.get_svg("adg", 14)} {escape_html(s)}</span>'
    if s_up in ("HTECH", "H-TECH"):
        return f'<span class="vpill amber">{pixel_icons.get_svg("htech", 14)} {escape_html(s)}</span>'
    if s_up in ("BÁCH LIÊN", "BACH LIEN", "BLIEN"):
        return f'<span class="vpill cyan">{pixel_icons.get_svg("blien", 14)} {escape_html(s)}</span>'

    # Nhận diện buổi làm việc (Sáng / Chiều)
    if "SÁNG" in s_up:
        return f'<span class="vpill cyan">{pixel_icons.get_svg("sun", 14)} Sáng</span>'
    if "CHIỀU" in s_up:
        return f'<span class="vpill purple">{pixel_icons.get_svg("moon", 14)} Chiều</span>'

    # Nhận diện đơn gấp
    if any(k in s_up for k in ("GẤP", "GAP", "KHẨN")):
        return f'<span class="vpill red">{pixel_icons.get_svg("flame", 14)} GẤP</span>'

    # Nhận diện danh mục & trạng thái thành badge
    if s_up in ("16-WEBSITE", "WEBSITE"):
        return f'<span class="vpill cyan">{escape_html(s)}</span>'
    if s_up in ("31-CPCONGTAC", "CPCONGTAC", "CÔNG TÁC"):
        return f'<span class="vpill purple">{escape_html(s)}</span>'
    if "DMH" in s_up and len(s) < 20:
        return f'<span class="vpill amber">{escape_html(s)}</span>'
    if any(k == s_up for k in ("THU", "CÓ")):
        return f'<span class="vpill green">{escape_html(s)}</span>'
    if any(k == s_up for k in ("CHI", "NỢ")):
        return f'<span class="vpill orange">{escape_html(s)}</span>'
    if any(k in s_up for k in ("KHỚP", "ĐẠT", "OK", "HOÀN TẤT", "SẴN SÀNG", "XUẤT MISA")):
        label = s.replace("✓", "").strip()
        return f'<span class="vpill green">{pixel_icons.get_svg("check", 14)} {escape_html(label)}</span>'
    if any(k in s_up for k in ("LỆCH", "LỖI", "THIẾU", "KHÔNG TÌM THẤY", "CHƯA KHỚP")):
        return f'<span class="vpill red">{pixel_icons.get_svg("alert", 14)} {escape_html(s)}</span>'
    if any(k in s_up for k in ("BỎ QUA", "CHƯA XỬ LÝ", "THEO DÕI", "CHỜ")):
        return f'<span class="vpill gray">{escape_html(s)}</span>'

    # Text thông thường (cho phép tự động xuống dòng không bị cắt)
    return escape_html(s)


def render_visual_table(df: pd.DataFrame, max_height: str = "520px") -> str:
    """Tạo bảng HTML trực quan, tương phản cao, tự động wrap text và gắn badge màu."""
    if df is None or df.empty:
        return html('<div class="vtable-empty">Không có dữ liệu để hiển thị.</div>')

    cols = list(df.columns)
    lines = [f'<div class="vtable-wrap"><div class="vtable-scroll" style="max-height:{max_height};"><table class="vtable">']

    # thead
    lines.append('<thead><tr>')
    for c in cols:
        c_l = str(c).lower()
        align_cls = "center" if any(k in c_l for k in ("stt", "ngày", "loại", "trạng thái", "tk", "mã", "đơn vị")) else ("num" if any(k in c_l for k in ("số tiền", "chênh lệch", "tiền")) else "")
        lines.append(f'<th class="{align_cls}">{escape_html(str(c))}</th>')
    lines.append('</tr></thead><tbody>')

    # tbody
    for _, row in df.iterrows():
        lines.append('<tr>')
        for c in cols:
            c_l = str(c).lower()
            cell_val = row[c]
            align_cls = "center" if any(k in c_l for k in ("stt", "ngày", "loại", "trạng thái", "tk", "mã", "đơn vị")) else ("num" if any(k in c_l for k in ("số tiền", "chênh lệch", "tiền")) else "")
            long_cls = " long-text" if any(k in c_l for k in ("nội dung", "diễn giải", "ghi chú", "gợi ý", "lý do", "hành động", "tên", "notes")) else ""
            formatted = format_cell_value(cell_val, str(c))
            lines.append(f'<td class="{align_cls}{long_cls}">{formatted}</td>')
        lines.append('</tr>')

    lines.append('</tbody></table></div></div>')
    return html("".join(lines))
