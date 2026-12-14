#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
VDM Prijslijst Studio — Lokale Web/Desktop Interface (v1.2.0)
Draait 100% lokaal op 127.0.0.1 (Mac & Windows HP EliteBook, geen externe pakketten nodig).
Inclusief Markdown Mail Template Studio, Variabele Datums & Auto-Updater.
"""

import os
import sys
import json
import time
import socket
import subprocess
import threading
import traceback
import urllib.request
import webbrowser
from urllib.parse import parse_qs, urlparse
from http.server import HTTPServer, BaseHTTPRequestHandler

import base64
from vdm_engine import (
    APP_VERSION,
    BASE_DIR,
    RAW_DIR,
    OUT_DIR,
    LOGO_PATH,
    CONFIG_JSON_PATH,
    VOORWAARDEN_PATH,
    MASTER_EXCEL_PATH,
    MASTER_5TAB_TAB_COLUMNS,
    ALL_TAB_LABELS,
    get_files_status,
    load_config_json,
    save_config_json,
    load_campaign_settings,
    save_campaign_settings,
    get_date_variables,
    format_smart_greeting,
    list_mail_templates,
    save_mail_template,
    render_customer_mail_content,
    get_active_mail_logo,
    save_custom_mail_logo,
    reset_custom_mail_logo,
    parse_voorwaarden_excel,
    parse_master_klantenconfig_complete,
    generate_master_klantenconfig_excel,
    generate_customer_workbook,
    generate_customer_eml,
    generate_dynamics_fo_export,
    audit_workbook_security,
    check_and_apply_updates,
)

try:
    import pakbon_engine
    import weekplan_engine
except ModuleNotFoundError:
    check_and_apply_updates()
    import pakbon_engine
    import weekplan_engine

PORT = int(os.environ.get("VDM_PORT", "8107"))

HTML_UI = r"""<!DOCTYPE html>
<html lang="nl" data-theme="light">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>VDM Studio — Prijslijsten, Pakbon & Weekplanning</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@500;600;700;800&display=swap" rel="stylesheet">
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" crossorigin="">
<link rel="stylesheet" href="/static/weekplan.css">
<script>
  (function(){
    try {
      var saved = localStorage.getItem('vdm_theme');
      if (saved === 'dark' || saved === 'light') {
        document.documentElement.setAttribute('data-theme', saved);
      }
    } catch (e) {}
  })();
</script>
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js" crossorigin="" defer></script>
<script src="/static/weekplan.js" defer></script>
<style>
  /* ==========================================================================
     VDM Studio — clean-saas-electric Design System
     Monochroom Canvas · Electric Blue (#0053FF) · WCAG AA/AAA · Light & Dark
     ========================================================================== */
  :root {
    /* Surfaces */
    --bg-page: #f5f5f5;
    --bg-canvas: #ffffff;
    --bg-surface: #f5f5f5;
    --bg-elevated: #ffffff;
    --bg-subtle: #eef1f5;
    --bg-inverse: #1d2129;
    --bg-header: rgba(255, 255, 255, 0.88);

    /* Text & Contrast (WCAG AA/AAA) */
    --text-primary: #1d2129;
    --text-secondary: #4b5563;
    --text-muted: #59636e;
    --text-on-accent: #ffffff;
    --text-on-inverse: #f3f4f6;

    /* Actions, Accents & Borders */
    --accent-primary: #0053ff;
    --accent-primary-hover: #0043cc;
    --accent-primary-soft: #ebf1ff;
    --accent-primary-border: rgba(0, 83, 255, 0.22);
    --accent-secondary: #c8105b;
    --accent-secondary-soft: #fdebf2;

    --border-subtle: #dcdcdc;
    --border-hairline: #eaecef;
    --border-strong: #b8bec7;
    --focus-ring: #0053ff;

    /* Semantic Status */
    --status-success: #0f766e;
    --status-success-soft: #ecfdf5;
    --status-success-border: #a7f3d0;
    --status-warning: #b45309;
    --status-warning-soft: #fffbeb;
    --status-warning-border: #fde68a;
    --status-danger: #be123c;
    --status-danger-soft: #fff1f2;
    --status-danger-border: #fecdd3;
    --status-purple: #6d28d9;
    --status-purple-soft: #f5f3ff;
    --status-purple-border: #ddd6fe;
    --status-info: #0053ff;

    /* Typography */
    --font-display: "Plus Jakarta Sans", -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
    --font-sans: -apple-system, BlinkMacSystemFont, "Inter", "Segoe UI", Roboto, sans-serif;
    --font-mono: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;

    --text-xs: 0.78125rem;
    --text-sm: 0.875rem;
    --text-base: 0.9375rem;
    --text-lg: 1.0625rem;
    --text-xl: 1.375rem;

    --leading-tight: 1.15;
    --leading-snug: 1.35;
    --leading-normal: 1.5;
    --tracking-tight: -0.025em;
    --tracking-wide: 0.05em;

    /* Geometry & Elevation */
    --radius-sm: 4px;
    --radius-md: 7px;
    --radius-lg: 16px;
    --radius-pill: 9999px;

    --elevation-1: 0 0 0 1px rgba(29, 33, 41, 0.06), 0 1px 3px rgba(29, 33, 41, 0.08);
    --elevation-2: 0 0 0 1px rgba(29, 33, 41, 0.07), 0 6px 20px rgba(29, 33, 41, 0.08);
    --elevation-3: 0 4px 10px rgba(29, 33, 41, 0.06), 0 20px 50px rgba(29, 33, 41, 0.14);
    --ring-focus-shadow: 0 0 0 2px var(--bg-canvas), 0 0 0 4px var(--focus-ring);

    /* Motion */
    --ease-out-snappy: cubic-bezier(0.16, 1, 0.3, 1);
    --duration-fast: 150ms;
    --duration-base: 220ms;

    /* Legacy compatibility aliases */
    --vdm-green: var(--accent-primary);
    --vdm-green-light: var(--accent-primary-soft);
    --vdm-accent: var(--accent-primary);
    --bg: var(--bg-page);
    --card: var(--bg-elevated);
    --text: var(--text-primary);
    --muted: var(--text-muted);
    --border: var(--border-subtle);
    --danger: var(--status-danger);
    --blue: var(--accent-primary);
  }

  :root[data-theme="dark"] {
    --bg-page: #14171d;
    --bg-canvas: #1d2129;
    --bg-surface: #242933;
    --bg-elevated: #1d2129;
    --bg-subtle: #2c323e;
    --bg-inverse: #0d1015;
    --bg-header: rgba(20, 23, 29, 0.88);

    --text-primary: #f3f4f6;
    --text-secondary: #c3c9d4;
    --text-muted: #9aa3b2;
    --text-on-accent: #ffffff;
    --text-on-inverse: #f3f4f6;

    --accent-primary: #4d88ff;
    --accent-primary-hover: #6c9eff;
    --accent-primary-soft: rgba(77, 136, 255, 0.16);
    --accent-primary-border: rgba(77, 136, 255, 0.34);
    --accent-secondary: #ff4d94;
    --accent-secondary-soft: rgba(255, 77, 148, 0.16);

    --border-subtle: rgba(255, 255, 255, 0.12);
    --border-hairline: rgba(255, 255, 255, 0.07);
    --border-strong: rgba(255, 255, 255, 0.24);
    --focus-ring: #4d88ff;

    --status-success: #2dd4bf;
    --status-success-soft: rgba(45, 212, 191, 0.14);
    --status-success-border: rgba(45, 212, 191, 0.32);
    --status-warning: #fbbf24;
    --status-warning-soft: rgba(251, 191, 36, 0.14);
    --status-warning-border: rgba(251, 191, 36, 0.32);
    --status-danger: #fb7185;
    --status-danger-soft: rgba(251, 113, 133, 0.15);
    --status-danger-border: rgba(251, 113, 133, 0.34);
    --status-purple: #c084fc;
    --status-purple-soft: rgba(192, 132, 252, 0.16);
    --status-purple-border: rgba(192, 132, 252, 0.34);

    --elevation-1: 0 0 0 1px rgba(255, 255, 255, 0.08), 0 2px 6px rgba(0, 0, 0, 0.35);
    --elevation-2: 0 0 0 1px rgba(255, 255, 255, 0.10), 0 8px 24px rgba(0, 0, 0, 0.45);
    --elevation-3: 0 4px 10px rgba(0, 0, 0, 0.35), 0 20px 50px rgba(0, 0, 0, 0.6);
  }

  @media (prefers-reduced-motion: reduce) {
    *, *::before, *::after {
      animation-duration: 0.01ms !important;
      animation-iteration-count: 1 !important;
      transition-duration: 0.01ms !important;
      scroll-behavior: auto !important;
    }
  }

  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

  body {
    font-family: var(--font-sans);
    background: var(--bg-page);
    color: var(--text-primary);
    font-size: var(--text-base);
    line-height: var(--leading-normal);
    -webkit-font-smoothing: antialiased;
    -moz-osx-font-smoothing: grayscale;
    min-height: 100vh;
  }

  h1, h2, h3, h4 {
    font-family: var(--font-display);
    letter-spacing: var(--tracking-tight);
    color: var(--text-primary);
  }

  code {
    font-family: var(--font-mono);
    font-size: 0.88em;
    background: var(--bg-subtle);
    color: var(--text-primary);
    padding: 1px 5px;
    border-radius: var(--radius-sm);
  }

  .tabular { font-variant-numeric: tabular-nums; }

  /* Crisp inline SVG icons */
  .ico {
    width: 15px;
    height: 15px;
    flex-shrink: 0;
    stroke: currentColor;
    stroke-width: 1.85;
    fill: none;
    stroke-linecap: round;
    stroke-linejoin: round;
    vertical-align: -2px;
  }
  .ico-lg { width: 18px; height: 18px; }
  .ico-xl { width: 28px; height: 28px; stroke-width: 1.6; }

  /* ==========================================================================
     Fons × clean-saas-electric Topbar (‹ Terug · Brand · Theme · Menu Popover)
     ========================================================================== */
  header.site-header {
    position: sticky;
    top: 0;
    z-index: 60;
    background: var(--bg-header);
    backdrop-filter: blur(12px);
    -webkit-backdrop-filter: blur(12px);
    border-bottom: 1px solid var(--border-subtle);
  }
  .site-header-inner {
    max-width: 1360px;
    margin: 0 auto;
    min-height: 60px;
    padding: 8px 24px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 14px;
  }
  .fx-top-left {
    display: flex;
    align-items: center;
    gap: 12px;
    min-width: 0;
  }
  .fx-back {
    height: 36px;
    padding: 0 12px;
    border: 1px solid var(--border-subtle);
    background: var(--bg-canvas);
    border-radius: var(--radius-md);
    font-family: var(--font-sans);
    font-weight: 600;
    font-size: 13px;
    color: var(--text-primary);
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    gap: 5px;
    box-shadow: var(--elevation-1);
    transition: background var(--duration-fast), border-color var(--duration-fast);
  }
  .fx-back:hover {
    background: var(--bg-surface);
    border-color: var(--border-strong);
  }

  .brand {
    display: inline-flex;
    align-items: center;
    gap: 11px;
    min-width: 0;
    text-decoration: none;
    color: inherit;
    cursor: pointer;
  }
  .brand-mark {
    width: 34px;
    height: 34px;
    border-radius: var(--radius-md);
    background: var(--accent-primary);
    color: var(--text-on-accent);
    display: grid;
    place-items: center;
    font-family: var(--font-display);
    font-weight: 800;
    font-size: 12px;
    letter-spacing: -0.03em;
    box-shadow: var(--elevation-1);
    flex-shrink: 0;
  }
  .brand-text {
    display: flex;
    flex-direction: column;
    min-width: 0;
  }
  .brand-title-row {
    display: flex;
    align-items: center;
    gap: 7px;
  }
  .brand h1 {
    font-size: 15.5px;
    font-weight: 700;
    line-height: 1.2;
    color: var(--text-primary);
  }
  .brand-ver {
    font-family: var(--font-mono);
    font-size: 11px;
    font-weight: 600;
    color: var(--text-muted);
    background: var(--bg-subtle);
    padding: 1px 6px;
    border-radius: var(--radius-sm);
  }
  .brand-ver.is-clickable { cursor: pointer; }
  .brand-ver.is-clickable:hover {
    color: var(--accent-primary);
    background: var(--accent-primary-soft);
  }
  .brand-sub {
    font-size: 11.5px;
    color: var(--text-muted);
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
    max-width: 340px;
  }
  @media (max-width: 680px) {
    .brand-sub, .privacy-pill { display: none; }
  }

  .header-right {
    display: flex;
    align-items: center;
    gap: 8px;
    position: relative;
    flex-shrink: 0;
  }
  .privacy-pill {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    background: var(--status-success-soft);
    border: 1px solid var(--status-success-border);
    color: var(--status-success);
    padding: 5px 11px;
    border-radius: var(--radius-pill);
    font-size: 12px;
    font-weight: 600;
    white-space: nowrap;
  }
  .privacy-dot {
    width: 7px;
    height: 7px;
    border-radius: 50%;
    background: var(--status-success);
  }
  .theme-toggle {
    width: 36px;
    height: 36px;
    padding: 0;
    border-radius: var(--radius-md);
    border: 1px solid var(--border-subtle);
    background: var(--bg-canvas);
    color: var(--text-secondary);
    display: inline-flex;
    align-items: center;
    justify-content: center;
    cursor: pointer;
    transition: background var(--duration-fast), color var(--duration-fast), border-color var(--duration-fast);
  }
  .theme-toggle:hover {
    background: var(--bg-surface);
    color: var(--text-primary);
    border-color: var(--border-strong);
  }
  .theme-toggle .icon-sun { display: none; }
  .theme-toggle .icon-moon { display: inline-block; }
  :root[data-theme="dark"] .theme-toggle .icon-sun { display: inline-block; }
  :root[data-theme="dark"] .theme-toggle .icon-moon { display: none; }

  /* Fons-style Menu Button + Popover Dropdown */
  .btn-menu-trigger {
    height: 36px;
    padding: 0 13px;
    background: var(--bg-inverse);
    color: var(--text-on-inverse);
    border: 1px solid rgba(255, 255, 255, 0.14);
    border-radius: var(--radius-md);
    font-family: var(--font-sans);
    font-size: 13px;
    font-weight: 600;
    display: inline-flex;
    align-items: center;
    gap: 7px;
    cursor: pointer;
    box-shadow: var(--elevation-1);
    transition: background var(--duration-fast), transform var(--duration-fast);
  }
  .btn-menu-trigger:hover { opacity: 0.92; }
  .btn-menu-trigger.open { box-shadow: var(--ring-focus-shadow); }
  :root[data-theme="dark"] .btn-menu-trigger {
    background: var(--bg-subtle);
    color: var(--text-primary);
    border-color: var(--border-strong);
  }

  .menu-dropdown {
    display: none;
    position: absolute;
    top: calc(100% + 10px);
    right: 0;
    width: 300px;
    background: var(--bg-canvas);
    border: 1px solid var(--border-subtle);
    border-radius: var(--radius-lg);
    box-shadow: var(--elevation-3);
    padding: 6px;
    z-index: 120;
  }
  .menu-dropdown.open { display: block; }
  .menu-divider {
    height: 1px;
    background: var(--border-hairline);
    margin: 6px 8px;
  }
  .menu-item {
    width: 100%;
    height: auto;
    border: none;
    border-radius: 9px;
    background: transparent;
    padding: 9px 11px;
    display: flex;
    align-items: center;
    justify-content: flex-start;
    gap: 10px;
    font-family: var(--font-sans);
    font-size: 13.5px;
    font-weight: 600;
    color: var(--text-primary);
    text-align: left;
    cursor: pointer;
    transition: background var(--duration-fast), color var(--duration-fast);
  }
  .menu-item:hover { background: var(--bg-surface); }
  .menu-item .ico { color: var(--text-muted); }
  .menu-item.active {
    background: var(--accent-primary-soft);
    color: var(--accent-primary);
    font-weight: 700;
  }
  .menu-item.active .ico { color: var(--accent-primary); }
  .menu-item.is-danger { color: var(--status-danger); }
  .menu-item.is-danger .ico { color: var(--status-danger); }
  .menu-item.is-danger:hover { background: var(--status-danger-soft, rgba(220, 38, 38, 0.08)); }
  .menu-badge {
    margin-left: auto;
    min-width: 22px;
    height: 20px;
    font-size: 11px;
    font-weight: 700;
    font-variant-numeric: tabular-nums;
    padding: 0 7px;
    border-radius: var(--radius-pill);
    background: var(--bg-inverse);
    color: var(--text-on-inverse);
    display: inline-flex;
    align-items: center;
    justify-content: center;
  }
  .menu-badge.soft {
    background: var(--accent-primary-soft);
    color: var(--accent-primary);
    border: 1px solid var(--accent-primary-border);
  }

  /* ==========================================================================
     Fons Startscherm (Hub): 2-Koloms Werkplek + Quick-Search + Taaktegels
     ========================================================================== */
  .fx-hub-wrap {
    max-width: 1280px;
    margin: 24px auto 48px;
    padding: 0 24px;
    display: grid;
    grid-template-columns: minmax(0, 1fr);
    gap: 22px;
    align-items: start;
  }
  @media (min-width: 1024px) {
    .fx-hub-wrap {
      grid-template-columns: minmax(0, 1fr) 368px;
    }
  }
  .fx-h1 {
    font-family: var(--font-display);
    font-size: 26px;
    font-weight: 800;
    letter-spacing: var(--tracking-tight);
    color: var(--text-primary);
    margin-bottom: 14px;
    line-height: 1.15;
  }
  .fx-page-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    margin-bottom: 16px;
    flex-wrap: wrap;
  }
  .fx-page-head h2 {
    font-family: var(--font-display);
    font-size: 22px;
    font-weight: 800;
    letter-spacing: var(--tracking-tight);
    color: var(--text-primary);
    display: flex;
    align-items: center;
    gap: 9px;
  }
  .fx-page-head h2 .ico { color: var(--accent-primary); }

  /* Fons Hero Quick-Search with Autocomplete */
  .fx-search {
    position: relative;
    margin-bottom: 18px;
  }
  .fx-search-box {
    display: flex;
    align-items: center;
    gap: 11px;
    background: var(--bg-elevated);
    border: 1.5px solid var(--border-subtle);
    border-radius: 12px;
    padding: 0 15px;
    height: 50px;
    box-shadow: var(--elevation-1);
    transition: border-color var(--duration-fast), box-shadow var(--duration-fast);
  }
  .fx-search-box:focus-within {
    border-color: var(--accent-primary);
    box-shadow: var(--ring-focus-shadow);
  }
  .fx-search-box .ico {
    width: 18px;
    height: 18px;
    color: var(--accent-primary);
  }
  .fx-search-box input {
    border: none !important;
    background: transparent !important;
    box-shadow: none !important;
    flex: 1;
    height: 100%;
    padding: 0;
    font-size: 15px;
    color: var(--text-primary);
    min-width: 0;
  }
  .fx-search-clear {
    border: none;
    background: var(--bg-subtle);
    color: var(--text-secondary);
    width: 24px;
    height: 24px;
    padding: 0;
    border-radius: 50%;
    display: none;
    align-items: center;
    justify-content: center;
    cursor: pointer;
  }
  .fx-search-clear.show { display: inline-flex; }
  .fx-ac-drop {
    display: none;
    position: absolute;
    top: calc(100% + 6px);
    left: 0;
    right: 0;
    background: var(--bg-canvas);
    border: 1px solid var(--border-subtle);
    border-radius: 14px;
    box-shadow: var(--elevation-3);
    max-height: 360px;
    overflow-y: auto;
    z-index: 90;
  }
  .fx-ac-drop.open { display: block; }
  .fx-ac-item {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    padding: 11px 14px;
    border-bottom: 1px solid var(--border-hairline);
    cursor: pointer;
    transition: background var(--duration-fast);
  }
  .fx-ac-item:last-child { border-bottom: none; }
  .fx-ac-item:hover { background: var(--bg-surface); }

  /* Fons Task Tiles Grid (2 columns on desktop) */
  .fx-tiles {
    display: grid;
    grid-template-columns: 1fr;
    gap: 12px;
  }
  @media (min-width: 680px) {
    .fx-tiles { grid-template-columns: 1fr 1fr; }
  }
  .fx-tile {
    display: flex;
    align-items: center;
    gap: 14px;
    text-align: left;
    width: 100%;
    height: auto;
    min-height: 88px;
    padding: 16px 18px;
    background: var(--bg-elevated);
    border: 1.5px solid var(--border-subtle);
    border-radius: var(--radius-lg);
    box-shadow: var(--elevation-1);
    cursor: pointer;
    font-family: var(--font-sans);
    color: var(--text-primary);
    white-space: normal;
    justify-content: flex-start;
    transition: transform var(--duration-fast) var(--ease-out-snappy),
                border-color var(--duration-fast),
                box-shadow var(--duration-fast),
                background var(--duration-fast);
  }
  .fx-tile:hover {
    border-color: var(--accent-primary);
    transform: translateY(-2px);
    box-shadow: var(--elevation-2);
  }
  .fx-tile.primary {
    border-color: var(--accent-primary-border);
    background: var(--accent-primary-soft);
  }
  .fx-tile.primary:hover {
    border-color: var(--accent-primary);
  }
  .fx-tile-ico {
    width: 44px;
    height: 44px;
    border-radius: 11px;
    background: var(--bg-subtle);
    color: var(--text-secondary);
    display: grid;
    place-items: center;
    flex-shrink: 0;
  }
  .fx-tile.primary .fx-tile-ico {
    background: var(--accent-primary);
    color: var(--text-on-accent);
    box-shadow: var(--elevation-1);
  }
  .fx-tile-txt {
    flex: 1;
    min-width: 0;
  }
  .fx-tile-txt strong {
    display: block;
    font-family: var(--font-display);
    font-size: 16px;
    font-weight: 700;
    letter-spacing: var(--tracking-tight);
    color: var(--text-primary);
    line-height: 1.25;
  }
  .fx-tile-txt span {
    display: block;
    font-size: 12.5px;
    font-weight: 400;
    color: var(--text-muted);
    margin-top: 3px;
    line-height: 1.35;
  }
  .fx-tile-cnt {
    min-width: 32px;
    height: 32px;
    border-radius: var(--radius-pill);
    background: var(--bg-inverse);
    color: var(--text-on-inverse);
    font-family: var(--font-display);
    font-weight: 700;
    font-variant-numeric: tabular-nums;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    padding: 0 10px;
    font-size: 13px;
    flex-shrink: 0;
  }
  .fx-tile-cnt.soft {
    background: var(--accent-primary-soft);
    color: var(--accent-primary);
    border: 1px solid var(--accent-primary-border);
  }
  .fx-tile.primary .fx-tile-cnt {
    background: var(--accent-primary);
    color: var(--text-on-accent);
  }

  /* Fons Sticky Right Aside ("Status & Vandaag") */
  .fx-aside {
    background: var(--bg-elevated);
    border: 1px solid var(--border-subtle);
    border-radius: var(--radius-lg);
    box-shadow: var(--elevation-1);
    overflow: hidden;
  }
  @media (min-width: 1024px) {
    .fx-aside {
      position: sticky;
      top: 80px;
    }
  }
  .fx-aside-head {
    padding: 13px 18px;
    border-bottom: 1px solid var(--border-hairline);
    background: var(--bg-surface);
    font-size: 11.5px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: var(--tracking-wide);
    color: var(--text-muted);
    display: flex;
    align-items: center;
    justify-content: space-between;
  }
  .fx-aside-body {
    padding: 6px 18px 14px;
  }
  .fx-stat {
    display: flex;
    justify-content: space-between;
    align-items: baseline;
    gap: 12px;
    padding: 10px 0;
    border-bottom: 1px solid var(--border-hairline);
    font-size: 13px;
  }
  .fx-stat:last-child { border-bottom: none; }
  .fx-stat-lbl { color: var(--text-muted); font-weight: 500; }
  .fx-stat-val {
    color: var(--text-primary);
    font-weight: 700;
    text-align: right;
    font-variant-numeric: tabular-nums;
  }
  .fx-aside-actions {
    padding: 14px 18px;
    border-top: 1px solid var(--border-hairline);
    background: var(--bg-surface);
    display: flex;
    flex-direction: column;
    gap: 8px;
  }
  .fx-aside-btn-row {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 8px;
  }
  .fx-link-btn {
    background: none;
    border: none;
    height: auto;
    padding: 2px 0;
    color: var(--accent-primary);
    font-size: 12.5px;
    font-weight: 600;
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    gap: 4px;
  }
  .fx-link-btn:hover { text-decoration: underline; }

  #update-banner {
    display: none;
    background: var(--status-success-soft);
    border-bottom: 1px solid var(--status-success-border);
    color: var(--status-success);
    padding: 10px 24px;
    font-size: 13px;
    font-weight: 600;
    text-align: center;
  }

  /* ==========================================================================
     Main Layout & Surface Primitives
     ========================================================================== */
  .container {
    max-width: 1460px;
    margin: 22px auto 40px;
    padding: 0 24px;
  }

  .surface-card {
    background: var(--bg-elevated);
    border-radius: var(--radius-lg);
    box-shadow: var(--elevation-1);
    padding: 18px 20px;
  }

  /* Alert / Onboarding Banner */
  .alert-panel {
    display: none;
    background: var(--status-warning-soft);
    border: 1px solid var(--status-warning-border);
    border-radius: var(--radius-lg);
    padding: 18px 22px;
    margin-bottom: 18px;
  }
  .alert-panel.is-error {
    background: var(--status-danger-soft);
    border-color: var(--status-danger-border);
  }
  .alert-panel.is-neutral {
    background: var(--bg-elevated);
    border-color: var(--border-subtle);
    box-shadow: var(--elevation-1);
  }
  .alert-panel-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 10px;
    gap: 12px;
  }
  .alert-panel-head h3 {
    font-size: 15px;
    font-weight: 700;
    color: var(--text-primary);
    display: flex;
    align-items: center;
    gap: 8px;
  }
  .alert-panel-desc {
    font-size: 13px;
    color: var(--text-secondary);
    margin-bottom: 14px;
  }
  .files-grid {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 14px;
  }
  @media (max-width: 900px) {
    .files-grid { grid-template-columns: 1fr; }
  }
  .file-slot {
    background: var(--bg-canvas);
    border: 1px solid var(--border-subtle);
    border-radius: 11px;
    padding: 14px;
  }
  .file-slot-label {
    font-size: 11px;
    font-weight: 700;
    letter-spacing: var(--tracking-wide);
    text-transform: uppercase;
    color: var(--text-muted);
  }
  .file-slot-status {
    font-size: 13px;
    margin: 6px 0;
    font-weight: 600;
    color: var(--text-primary);
  }
  .file-slot-path {
    font-size: 11.5px;
    color: var(--text-muted);
    margin-bottom: 10px;
  }

  /* Compact Top Grid: Campaign Box + 2 KPI Cards */
  .top-bar-grid {
    display: grid;
    grid-template-columns: 1fr 225px 245px;
    gap: 16px;
    margin-bottom: 16px;
    align-items: stretch;
  }
  @media (max-width: 1100px) {
    .top-bar-grid { grid-template-columns: 1fr 1fr; }
    .campaign-box { grid-column: 1 / -1; }
  }
  .campaign-box {
    background: var(--bg-elevated);
    border-radius: var(--radius-lg);
    box-shadow: var(--elevation-1);
    padding: 16px 20px;
    min-width: 0;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
  }
  .campaign-header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 12px;
    gap: 10px;
    flex-wrap: wrap;
  }
  .campaign-header h3 {
    font-size: 14.5px;
    font-weight: 700;
    color: var(--text-primary);
    display: flex;
    align-items: center;
    gap: 8px;
  }
  .campaign-header h3 .ico { color: var(--accent-primary); }
  .campaign-grid {
    display: grid;
    grid-template-columns: 155px minmax(0, 1fr) minmax(0, 1fr);
    gap: 12px;
    align-items: end;
  }
  @media (max-width: 720px) {
    .campaign-grid { grid-template-columns: 1fr; }
  }
  .field-col { display: flex; flex-direction: column; gap: 4px; min-width: 0; }
  .field-col label {
    font-size: 11px;
    font-weight: 600;
    color: var(--text-muted);
    text-transform: uppercase;
    letter-spacing: var(--tracking-wide);
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .field-col select, .field-col input { width: 100%; max-width: 100%; text-overflow: ellipsis; }
  .date-preview {
    font-size: 11.5px;
    color: var(--text-secondary);
    background: var(--bg-surface);
    border: 1px solid var(--border-hairline);
    padding: 6px 10px;
    border-radius: var(--radius-md);
    margin-top: 10px;
    display: block;
    line-height: 1.45;
  }

  /* KPI Stat Cards */
  .stat-card {
    background: var(--bg-elevated);
    border-radius: var(--radius-lg);
    box-shadow: var(--elevation-1);
    padding: 16px 20px;
    display: flex;
    flex-direction: column;
    justify-content: center;
    gap: 3px;
  }
  .stat-card.clickable {
    cursor: pointer;
    transition: transform var(--duration-fast) var(--ease-out-snappy), box-shadow var(--duration-fast), border-color var(--duration-fast);
    border: 1px solid var(--accent-primary-border);
    background: var(--bg-elevated);
  }
  .stat-card.clickable:hover {
    transform: translateY(-2px);
    box-shadow: var(--elevation-2);
    border-color: var(--accent-primary);
  }
  .stat-card .label {
    font-size: 11.5px;
    text-transform: uppercase;
    letter-spacing: var(--tracking-wide);
    color: var(--text-muted);
    font-weight: 700;
    display: flex;
    align-items: center;
    gap: 6px;
  }
  .stat-card .val {
    font-family: var(--font-display);
    font-size: 26px;
    font-weight: 700;
    line-height: 1.15;
    letter-spacing: var(--tracking-tight);
    font-variant-numeric: tabular-nums;
    margin: 2px 0;
    color: var(--text-primary);
  }
  .stat-card .sub {
    font-size: 12px;
    color: var(--text-muted);
  }
  .stat-card.accent-card .label,
  .stat-card.accent-card .val { color: var(--accent-primary); }
  .stat-card.accent-card .sub { color: var(--text-secondary); font-weight: 500; }

  /* Action Tiles Grid (3-up clean SaaS cards) */
  .action-tiles-grid {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 16px;
    margin-bottom: 18px;
  }
  @media (max-width: 1050px) {
    .action-tiles-grid { grid-template-columns: 1fr; }
  }
  .action-tile {
    background: var(--bg-elevated);
    border-radius: var(--radius-lg);
    box-shadow: var(--elevation-1);
    padding: 16px 18px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 14px;
    transition: box-shadow var(--duration-fast);
  }
  .action-tile:hover { box-shadow: var(--elevation-2); }
  .action-tile-left {
    display: flex;
    align-items: center;
    gap: 12px;
    min-width: 0;
  }
  .tile-icon {
    width: 38px;
    height: 38px;
    border-radius: 10px;
    display: grid;
    place-items: center;
    flex-shrink: 0;
    background: var(--bg-subtle);
    color: var(--text-secondary);
  }
  .action-tile.tile-primary .tile-icon {
    background: var(--accent-primary-soft);
    color: var(--accent-primary);
  }
  .action-tile .tile-info { min-width: 0; }
  .action-tile .tile-title {
    font-family: var(--font-display);
    font-size: 14px;
    font-weight: 700;
    color: var(--text-primary);
  }
  .action-tile .tile-desc {
    font-size: 12px;
    color: var(--text-muted);
    margin-top: 2px;
  }
  .action-tile button { flex-shrink: 0; white-space: nowrap; }

  /* ==========================================================================
     Buttons & Form Controls (7px radius · snappy micro-interactions)
     ========================================================================== */
  button, .btn {
    border: 1px solid transparent;
    border-radius: var(--radius-md);
    padding: 0 15px;
    height: 38px;
    font-family: var(--font-sans);
    font-size: 13px;
    font-weight: 600;
    cursor: pointer;
    transition: transform var(--duration-fast) var(--ease-out-snappy),
                background var(--duration-fast),
                border-color var(--duration-fast),
                box-shadow var(--duration-fast),
                color var(--duration-fast);
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 7px;
    white-space: nowrap;
  }
  button:focus-visible, .btn:focus-visible, input:focus-visible, select:focus-visible, textarea:focus-visible, a:focus-visible {
    outline: none;
    box-shadow: var(--ring-focus-shadow);
  }
  button:active:not(:disabled), .btn:active { transform: scale(0.98); }
  button:disabled { opacity: 0.55; cursor: not-allowed; }

  .btn-primary {
    background: var(--accent-primary);
    color: var(--text-on-accent);
    box-shadow: var(--elevation-1);
  }
  .btn-primary:hover:not(:disabled) {
    background: var(--accent-primary-hover);
    transform: translateY(-1px);
    box-shadow: var(--elevation-2);
  }

  .btn-secondary {
    background: var(--bg-canvas);
    color: var(--text-primary);
    border-color: var(--border-subtle);
  }
  .btn-secondary:hover:not(:disabled) {
    background: var(--bg-surface);
    border-color: var(--border-strong);
  }

  .btn-blue {
    background: var(--accent-primary-soft);
    color: var(--accent-primary);
    border-color: var(--accent-primary-border);
  }
  .btn-blue:hover:not(:disabled) {
    background: var(--accent-primary);
    color: var(--text-on-accent);
    border-color: var(--accent-primary);
  }

  .btn-danger-soft {
    background: var(--bg-canvas);
    color: var(--status-danger);
    border-color: var(--border-subtle);
  }
  .btn-danger-soft:hover:not(:disabled) {
    background: var(--status-danger-soft);
    border-color: var(--status-danger-border);
  }

  .btn-sm {
    height: 30px;
    padding: 0 9px;
    font-size: 12px;
    border-radius: var(--radius-md);
    gap: 5px;
  }

  input[type="text"], input[type="date"], input[type="time"], input[type="password"],
  select, input[type="number"], textarea {
    padding: 7px 11px;
    border: 1px solid var(--border-subtle);
    border-radius: var(--radius-md);
    font-size: 13px;
    background: var(--bg-canvas);
    color: var(--text-primary);
    font-family: var(--font-sans);
    transition: border-color var(--duration-fast), box-shadow var(--duration-fast);
  }
  input[type="text"], input[type="date"], input[type="time"], input[type="password"],
  select, input[type="number"] {
    height: 36px;
  }
  input:hover, select:hover, textarea:hover {
    border-color: var(--border-strong);
  }
  input::placeholder, textarea::placeholder {
    color: var(--text-muted);
    opacity: 0.85;
  }

  /* Filter Toolbar */
  .filters {
    display: flex;
    gap: 10px;
    align-items: center;
    margin-bottom: 14px;
    flex-wrap: wrap;
  }
  .search-wrap {
    position: relative;
    flex: 1;
    min-width: 260px;
    max-width: 440px;
  }
  .search-wrap .ico {
    position: absolute;
    left: 11px;
    top: 50%;
    transform: translateY(-50%);
    color: var(--text-muted);
    pointer-events: none;
  }
  .search-wrap input {
    width: 100%;
    padding-left: 34px;
  }

  /* ==========================================================================
     Data Tables (16px card, subtle hairlines, tabular numerals)
     ========================================================================== */
  .table-card {
    background: var(--bg-elevated);
    border-radius: var(--radius-lg);
    box-shadow: var(--elevation-1);
    overflow-x: auto;
  }
  table {
    width: 100%;
    border-collapse: collapse;
    font-size: 12.5px;
  }
  th {
    background: var(--bg-surface);
    color: var(--text-muted);
    font-weight: 600;
    text-align: left;
    padding: 10px 10px;
    border-bottom: 1px solid var(--border-subtle);
    font-size: 10.5px;
    text-transform: uppercase;
    letter-spacing: var(--tracking-wide);
  }
  td {
    padding: 9px 10px;
    border-bottom: 1px solid var(--border-hairline);
    vertical-align: middle;
    color: var(--text-primary);
  }
  tbody tr:last-child td { border-bottom: none; }
  tbody tr:hover td { background: var(--bg-surface); }

  .td-mono {
    font-family: var(--font-mono);
    font-size: 12px;
    font-weight: 600;
    color: var(--text-secondary);
    font-variant-numeric: tabular-nums;
  }
  .td-num {
    font-variant-numeric: tabular-nums;
    font-weight: 600;
  }
  .td-greeting {
    font-size: 11.5px;
    color: var(--text-muted);
    margin-top: 2px;
    display: flex;
    align-items: center;
    gap: 5px;
    max-width: 240px;
  }
  .td-greeting span {
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }

  /* Badges & Pills */
  .badge {
    display: inline-flex;
    align-items: center;
    padding: 2px 9px;
    border-radius: var(--radius-pill);
    font-size: 11px;
    font-weight: 600;
    white-space: nowrap;
  }
  .badge-rood { background: var(--status-danger-soft); color: var(--status-danger); border: 1px solid var(--status-danger-border); }
  .badge-blauw { background: var(--accent-primary-soft); color: var(--accent-primary); border: 1px solid var(--accent-primary-border); }
  .badge-special { background: var(--status-warning-soft); color: var(--status-warning); border: 1px solid var(--status-warning-border); }
  .badge-inactief { background: var(--bg-subtle); color: var(--text-muted); }
  .badge-nl { background: var(--bg-subtle); color: var(--text-secondary); }
  .badge-fr { background: var(--status-purple-soft); color: var(--status-purple); border: 1px solid var(--status-purple-border); }

  .flag-pill {
    display: inline-block;
    background: var(--bg-subtle);
    color: var(--text-secondary);
    padding: 2px 7px;
    border-radius: var(--radius-sm);
    font-size: 11px;
    font-weight: 600;
    margin: 1px 2px 1px 0;
  }
  .flag-pill.flag-ok {
    background: var(--status-success-soft);
    color: var(--status-success);
  }

  /* ==========================================================================
     Modals
     ========================================================================== */
  .modal-backdrop {
    display: none;
    position: fixed;
    inset: 0;
    background: rgba(13, 16, 21, 0.56);
    backdrop-filter: blur(4px);
    -webkit-backdrop-filter: blur(4px);
    z-index: 100;
    align-items: center;
    justify-content: center;
    padding: 20px;
  }
  .modal-backdrop.open { display: flex; }
  .modal {
    background: var(--bg-canvas);
    color: var(--text-primary);
    border: 1px solid var(--border-subtle);
    border-radius: var(--radius-lg);
    max-width: 960px;
    width: 100%;
    max-height: 92vh;
    overflow-y: auto;
    padding: 24px 26px;
    box-shadow: var(--elevation-3);
  }
  .modal-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 12px;
    padding-bottom: 14px;
    margin-bottom: 16px;
    border-bottom: 1px solid var(--border-hairline);
  }
  .modal h2 {
    font-size: 17px;
    font-weight: 700;
    color: var(--text-primary);
    display: flex;
    align-items: center;
    gap: 8px;
    margin: 0;
  }
  .modal h2 .ico { color: var(--accent-primary); }
  .modal-section-title {
    font-size: 12px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: var(--tracking-wide);
    color: var(--accent-primary);
    margin: 16px 0 8px;
    display: flex;
    align-items: center;
    gap: 6px;
  }
  .modal-inset {
    background: var(--bg-surface);
    border: 1px solid var(--border-subtle);
    border-radius: 12px;
    padding: 14px 16px;
    margin-bottom: 14px;
  }
  .form-grid {
    display: grid;
    grid-template-columns: repeat(2, 1fr);
    gap: 12px;
    margin-bottom: 14px;
  }
  .form-group { display: flex; flex-direction: column; gap: 4px; }
  .form-group label { font-size: 12px; font-weight: 600; color: var(--text-secondary); }
  .tabs-grid {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 8px;
    background: var(--bg-surface);
    padding: 12px 14px;
    border-radius: 10px;
    border: 1px solid var(--border-subtle);
    margin-bottom: 18px;
  }
  .tabs-grid label { font-size: 12.5px; display: flex; align-items: center; gap: 7px; cursor: pointer; color: var(--text-primary); }

  .tpl-split {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 16px;
    margin-top: 12px;
  }
  @media (max-width: 820px) {
    .tpl-split { grid-template-columns: 1fr; }
  }
  .var-chip {
    display: inline-block;
    background: var(--bg-subtle);
    border: 1px solid var(--border-subtle);
    color: var(--text-primary);
    padding: 2px 8px;
    border-radius: var(--radius-sm);
    font-family: var(--font-mono);
    font-size: 11.5px;
    cursor: pointer;
    margin: 2px;
    transition: background var(--duration-fast), border-color var(--duration-fast);
  }
  .var-chip:hover { background: var(--accent-primary-soft); border-color: var(--accent-primary-border); color: var(--accent-primary); }
  .preview-pane {
    background: #ffffff;
    color: #1d2129;
    border: 1px solid var(--border-subtle);
    border-radius: 10px;
    padding: 16px;
    max-height: 420px;
    overflow-y: auto;
    font-size: 13px;
  }

  /* Spin animation & Toast Notification */
  @keyframes vdm-spin {
    from { transform: rotate(0deg); }
    to { transform: rotate(360deg); }
  }
  .ico-spin { animation: vdm-spin 0.85s linear infinite; }

  #toast {
    position: fixed;
    bottom: 24px;
    right: 24px;
    background: var(--bg-inverse);
    color: var(--text-on-inverse);
    border: 1px solid rgba(255, 255, 255, 0.14);
    padding: 12px 18px;
    border-radius: 10px;
    font-size: 13px;
    font-weight: 600;
    box-shadow: var(--elevation-3);
    display: none;
    align-items: center;
    gap: 12px;
    z-index: 200;
    max-width: 520px;
  }
  #toast.is-error {
    background: var(--status-danger);
    color: #fff;
    border-color: rgba(255, 255, 255, 0.22);
  }
  #toast.is-success {
    border-color: rgba(34, 197, 94, 0.45);
  }
  .toast-action-btn {
    background: rgba(255, 255, 255, 0.16);
    color: inherit;
    border: 1px solid rgba(255, 255, 255, 0.28);
    padding: 4px 10px;
    border-radius: 6px;
    font-size: 12px;
    font-weight: 600;
    cursor: pointer;
    white-space: nowrap;
    flex-shrink: 0;
  }
  .toast-action-btn:hover {
    background: rgba(255, 255, 255, 0.26);
  }

  /* ==========================================================================
     Module 2: Magazijn Pakbon & Picklijst (F&O)
     ========================================================================== */
  .pakbon-dropzone {
    background: var(--bg-elevated);
    border: 1.5px dashed var(--border-strong);
    border-radius: var(--radius-lg);
    padding: 20px 24px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 16px;
    margin-bottom: 16px;
    flex-wrap: wrap;
    transition: border-color var(--duration-fast), background var(--duration-fast), box-shadow var(--duration-fast);
  }
  .pakbon-dropzone.dragover {
    border-color: var(--accent-primary);
    background: var(--accent-primary-soft);
    box-shadow: 0 0 0 4px rgba(0, 83, 255, 0.12);
  }
  .pakbon-empty {
    background: var(--bg-elevated);
    border-radius: var(--radius-lg);
    box-shadow: var(--elevation-1);
    padding: 48px 24px;
    text-align: center;
    color: var(--text-muted);
  }
  .empty-icon-circle {
    width: 52px;
    height: 52px;
    border-radius: 14px;
    background: var(--accent-primary-soft);
    color: var(--accent-primary);
    display: inline-grid;
    place-items: center;
    margin-bottom: 14px;
  }
  .pakbon-kpi-grid {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 14px;
    margin-bottom: 16px;
  }
  @media (max-width: 960px) {
    .pakbon-kpi-grid { grid-template-columns: repeat(2, 1fr); }
  }
  .pakbon-export-bar {
    background: var(--bg-elevated);
    border-radius: var(--radius-lg);
    box-shadow: var(--elevation-1);
    padding: 16px 20px;
    display: flex;
    flex-direction: column;
    gap: 14px;
    margin-bottom: 16px;
  }
  .pakbon-export-top {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 14px;
    flex-wrap: wrap;
  }
  .pakbon-role-picker-row {
    display: flex;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
    margin-top: 8px;
  }
  .pakbon-role-picker-lbl {
    font-size: 12px;
    font-weight: 700;
    color: var(--text-secondary);
    margin-right: 2px;
  }
  .pdf-role-chip {
    display: inline-flex;
    align-items: center;
    gap: 7px;
    height: 32px;
    padding: 0 12px;
    border-radius: 8px;
    border: 1.5px solid var(--border-subtle);
    background: var(--bg-subtle);
    color: var(--text-muted);
    font-size: 12.5px;
    font-weight: 700;
    cursor: pointer;
    user-select: none;
    transition: all var(--duration-fast) var(--ease-out-snappy);
  }
  .pdf-role-chip:hover {
    border-color: var(--border-strong);
    color: var(--text-primary);
  }
  .pdf-role-chip .chip-box {
    width: 16px;
    height: 16px;
    border-radius: 4px;
    border: 1.5px solid var(--border-strong);
    background: var(--bg-canvas);
    display: inline-grid;
    place-items: center;
    color: transparent;
    transition: all var(--duration-fast);
  }
  .pdf-role-chip .chip-box svg {
    width: 11px;
    height: 11px;
    stroke-width: 3;
  }
  .pdf-role-chip.is-checked {
    background: var(--bg-canvas);
    color: var(--text-primary);
    box-shadow: var(--elevation-1);
  }
  .pdf-role-chip.role-picker.is-checked {
    border-color: #166534;
    background: var(--status-success-soft);
  }
  .pdf-role-chip.role-picker.is-checked .chip-box {
    background: #166534;
    border-color: #166534;
    color: #ffffff;
  }
  .pdf-role-chip.role-chauf.is-checked {
    border-color: var(--accent-primary);
    background: var(--accent-primary-soft);
  }
  .pdf-role-chip.role-chauf.is-checked .chip-box {
    background: var(--accent-primary);
    border-color: var(--accent-primary);
    color: #ffffff;
  }
  .pdf-role-chip.role-nick.is-checked {
    border-color: #475569;
    background: var(--bg-canvas);
  }
  .pdf-role-chip.role-nick.is-checked .chip-box {
    background: #334155;
    border-color: #334155;
    color: #ffffff;
  }
  .pdf-role-all-btn {
    background: transparent;
    border: 1px dashed var(--border-strong);
    color: var(--accent-primary);
    border-radius: 7px;
    height: 28px;
    padding: 0 10px;
    font-size: 11.5px;
    font-weight: 700;
    cursor: pointer;
  }
  .pdf-role-all-btn:hover {
    background: var(--accent-primary-soft);
    border-color: var(--accent-primary);
  }
  .pakbon-note-bar {
    border-top: 1px solid var(--border-hairline);
    padding-top: 12px;
    display: flex;
    align-items: flex-start;
    gap: 10px;
    flex-wrap: wrap;
  }
  .pakbon-note-label {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    font-size: 12.5px;
    font-weight: 700;
    color: var(--text-primary);
    height: 36px;
    white-space: nowrap;
  }
  .pakbon-note-input-wrap {
    flex: 1 1 320px;
    display: flex;
    align-items: flex-start;
    gap: 8px;
  }
  .pakbon-note-input {
    width: 100%;
    min-height: 36px;
    max-height: 120px;
    padding: 7px 12px;
    font-family: var(--font-sans);
    font-size: 13px;
    font-weight: 600;
    line-height: 1.4;
    color: var(--text-primary);
    background: var(--bg-canvas);
    border: 1.5px solid var(--border-subtle);
    border-radius: 8px;
    resize: vertical;
    transition: border-color var(--duration-fast), box-shadow var(--duration-fast);
  }
  .pakbon-note-input:focus {
    outline: none;
    border-color: #d97706;
    box-shadow: 0 0 0 3px rgba(217, 119, 6, 0.16);
  }
  .pakbon-note-input.has-value {
    background: var(--status-warning-soft);
    border-color: #f59e0b;
  }
  .pakbon-note-status {
    font-size: 11.5px;
    font-weight: 600;
    color: var(--status-warning);
    height: 36px;
    display: inline-flex;
    align-items: center;
    white-space: nowrap;
  }
  .pakbon-notice-callout {
    background: #fffbeb;
    border: 1px solid #f59e0b;
    border-left: 5px solid #d97706;
    border-radius: 10px;
    padding: 11px 15px;
    margin-bottom: 12px;
    display: flex;
    align-items: flex-start;
    gap: 12px;
    box-shadow: 0 1px 3px rgba(217, 119, 6, 0.08);
  }
  :root[data-theme="dark"] .pakbon-notice-callout {
    background: rgba(251, 191, 36, 0.14);
    border-color: rgba(245, 158, 11, 0.45);
    border-left-color: #f59e0b;
  }
  .pakbon-notice-badge {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    background: #b45309;
    color: #ffffff;
    font-size: 11px;
    font-weight: 800;
    letter-spacing: 0.04em;
    text-transform: uppercase;
    padding: 3px 9px;
    border-radius: 5px;
    flex-shrink: 0;
    margin-top: 1px;
  }
  .pakbon-notice-text {
    font-size: 14px;
    font-weight: 700;
    color: var(--text-primary);
    line-height: 1.4;
    white-space: pre-wrap;
    word-break: break-word;
  }
  .role-tabs {
    display: inline-flex;
    background: var(--bg-subtle);
    border: 1px solid var(--border-subtle);
    padding: 4px;
    border-radius: 10px;
    gap: 3px;
  }
  .role-tab {
    background: transparent;
    border: 1px solid transparent;
    border-radius: var(--radius-md);
    height: 32px;
    padding: 0 13px;
    font-size: 12.5px;
    font-weight: 600;
    color: var(--text-secondary);
    cursor: pointer;
  }
  .role-tab:hover { color: var(--text-primary); }
  .role-tab.active {
    background: var(--bg-canvas);
    color: var(--text-primary);
    box-shadow: var(--elevation-1);
  }
  .role-hint-bar {
    font-size: 12.5px;
    color: var(--text-secondary);
    background: var(--bg-elevated);
    border: 1px solid var(--border-subtle);
    border-radius: 10px;
    padding: 10px 14px;
    margin-bottom: 12px;
    display: flex;
    align-items: flex-start;
    gap: 9px;
  }
  .role-hint-bar.hint-nick { background: var(--status-warning-soft); border-color: var(--status-warning-border); color: var(--text-primary); }
  .role-hint-bar.hint-picker { background: var(--status-success-soft); border-color: var(--status-success-border); color: var(--text-primary); }
  .role-hint-bar.hint-chauf { background: var(--accent-primary-soft); border-color: var(--accent-primary-border); color: var(--text-primary); }

  /* Functional Warehouse Color Coding (100% preserved for Nick / Picker / Driver) */
  .ral-pill {
    display: inline-block;
    padding: 4px 10px;
    border-radius: 6px;
    font-weight: 700;
    font-size: 11.5px;
    letter-spacing: 0.02em;
    min-width: 86px;
    text-align: center;
    border: 1px solid rgba(15, 23, 42, 0.22);
  }
  .qty-pill {
    display: inline-block;
    padding: 3px 10px;
    border-radius: 6px;
    font-weight: 700;
    font-size: 13px;
    font-variant-numeric: tabular-nums;
    min-width: 44px;
    text-align: right;
  }
  .qty-yellow { background: #fef08a; color: #1d2129; border: 1px solid #eab308; }
  .qty-purple { background: #7c3aed; color: #ffffff; }
  .qty-red { background: #dc2626; color: #ffffff; }
  .qty-plain { background: var(--bg-subtle); color: var(--text-primary); border: 1px solid var(--border-subtle); }

  .btn-status-gelakt {
    background: #fef08a;
    color: #1d2129;
    border: 1px solid #ca8a04;
    height: 30px;
    padding: 0 11px;
    font-size: 11.5px;
    font-weight: 700;
    border-radius: var(--radius-md);
    min-width: 126px;
    justify-content: center;
  }
  .btn-status-gelakt:hover { background: #fde047; }
  .btn-status-niet-gelakt {
    background: #dc2626;
    color: #ffffff;
    border: 1px solid #991b1b;
    height: 30px;
    padding: 0 11px;
    font-size: 11.5px;
    font-weight: 700;
    border-radius: var(--radius-md);
    min-width: 126px;
    justify-content: center;
  }
  .btn-status-niet-gelakt:hover { background: #b91c1c; }
  .badge-retour-pill {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 5px;
    background: #7c3aed;
    color: #ffffff;
    height: 30px;
    padding: 0 11px;
    border-radius: var(--radius-md);
    font-size: 11.5px;
    font-weight: 700;
    min-width: 126px;
  }
  .badge-lever-pill {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 5px;
    background: var(--status-success-soft);
    color: var(--status-success);
    border: 1px solid var(--status-success-border);
    padding: 4px 10px;
    border-radius: var(--radius-md);
    font-size: 11.5px;
    font-weight: 700;
  }
  tr.row-retour td { background: var(--status-purple-soft); }
  tr.row-retour:hover td { background: var(--status-purple-soft); }
  tr.row-niet-gelakt td { background: var(--status-danger-soft); }
  tr.row-niet-gelakt:hover td { background: var(--status-danger-soft); }
  tr.spacer-row td {
    background: var(--bg-surface) !important;
    padding: 4px 0 !important;
    border-top: 1px solid var(--border-subtle);
    border-bottom: 1px solid var(--border-subtle);
  }
  .print-checkbox {
    display: inline-block;
    width: 17px;
    height: 17px;
    border: 1.5px solid var(--border-strong);
    border-radius: 4px;
    background: var(--bg-canvas);
  }
</style>
</head>
<body>

<!-- Crisp inline SVG icon sprite (100% offline, inherits currentColor) -->
<svg aria-hidden="true" style="position:absolute;width:0;height:0;overflow:hidden;">
  <defs>
    <symbol id="ico-chart" viewBox="0 0 24 24"><path d="M3 3v18h18"/><path d="M18 17V9"/><path d="M13 17V5"/><path d="M8 17v-3"/></symbol>
    <symbol id="ico-box" viewBox="0 0 24 24"><path d="M21 8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16Z"/><path d="m3.3 7 8.7 5 8.7-5"/><path d="M12 22V12"/></symbol>
    <symbol id="ico-truck" viewBox="0 0 24 24"><path d="M14 18V6a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2v11a1 1 0 0 0 1 1h2"/><path d="M15 18H9"/><path d="M19 18h2a1 1 0 0 0 1-1v-3.65a1 1 0 0 0-.22-.624l-3.48-4.35A1 1 0 0 0 17.52 8H14"/><circle cx="17" cy="18" r="2"/><circle cx="7" cy="18" r="2"/></symbol>
    <symbol id="ico-sun" viewBox="0 0 24 24"><circle cx="12" cy="12" r="4"/><path d="M12 2v2"/><path d="M12 20v2"/><path d="m4.93 4.93 1.41 1.41"/><path d="m17.66 17.66 1.41 1.41"/><path d="M2 12h2"/><path d="M20 12h2"/><path d="m6.34 17.66-1.41 1.41"/><path d="m19.07 4.93-1.41 1.41"/></symbol>
    <symbol id="ico-moon" viewBox="0 0 24 24"><path d="M12 3a6 6 0 0 0 9 9 9 9 0 1 1-9-9Z"/></symbol>
    <symbol id="ico-calendar" viewBox="0 0 24 24"><rect width="18" height="18" x="3" y="4" rx="2"/><path d="M16 2v4"/><path d="M8 2v4"/><path d="M3 10h18"/></symbol>
    <symbol id="ico-folder" viewBox="0 0 24 24"><path d="M20 20a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-7.9a2 2 0 0 1-1.69-.9L9.6 3.9A2 2 0 0 0 7.93 3H4a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2Z"/></symbol>
    <symbol id="ico-upload" viewBox="0 0 24 24"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" x2="12" y1="3" y2="15"/></symbol>
    <symbol id="ico-download" viewBox="0 0 24 24"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" x2="12" y1="15" y2="3"/></symbol>
    <symbol id="ico-mail" viewBox="0 0 24 24"><rect width="20" height="16" x="2" y="4" rx="2"/><path d="m22 7-8.97 5.7a1.94 1.94 0 0 1-2.06 0L2 7"/></symbol>
    <symbol id="ico-zap" viewBox="0 0 24 24"><polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/></symbol>
    <symbol id="ico-table" viewBox="0 0 24 24"><rect width="18" height="18" x="3" y="3" rx="2"/><path d="M3 9h18"/><path d="M3 15h18"/><path d="M9 3v18"/></symbol>
    <symbol id="ico-search" viewBox="0 0 24 24"><circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/></symbol>
    <symbol id="ico-sliders" viewBox="0 0 24 24"><line x1="21" x2="14" y1="4" y2="4"/><line x1="10" x2="3" y1="4" y2="4"/><line x1="21" x2="12" y1="12" y2="12"/><line x1="8" x2="3" y1="12" y2="12"/><line x1="21" x2="16" y1="20" y2="20"/><line x1="12" x2="3" y1="20" y2="20"/><line x1="14" x2="14" y1="2" y2="6"/><line x1="8" x2="8" y1="10" y2="14"/><line x1="16" x2="16" y1="18" y2="22"/></symbol>
    <symbol id="ico-refresh" viewBox="0 0 24 24"><path d="M3 12a9 9 0 0 1 9-9 9.75 9.75 0 0 1 6.74 2.74L21 8"/><path d="M21 3v5h-5"/><path d="M21 12a9 9 0 0 1-9 9 9.75 9.75 0 0 1-6.74-2.74L3 16"/><path d="M8 16H3v5"/></symbol>
    <symbol id="ico-book" viewBox="0 0 24 24"><path d="M4 19.5v-15A2.5 2.5 0 0 1 6.5 2H20v20H6.5a2.5 2.5 0 0 1 0-5H20"/></symbol>
    <symbol id="ico-route" viewBox="0 0 24 24"><circle cx="6" cy="19" r="3"/><path d="M9 19h8.5a3.5 3.5 0 0 0 0-7h-11a3.5 3.5 0 0 1 0-7H15"/><circle cx="18" cy="5" r="3"/></symbol>
    <symbol id="ico-printer" viewBox="0 0 24 24"><polyline points="6 9 6 2 18 2 18 9"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect width="12" height="8" x="6" y="14"/></symbol>
    <symbol id="ico-edit" viewBox="0 0 24 24"><path d="M17 3a2.85 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z"/></symbol>
    <symbol id="ico-trash" viewBox="0 0 24 24"><path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/></symbol>
    <symbol id="ico-x" viewBox="0 0 24 24"><path d="M18 6 6 18"/><path d="m6 6 12 12"/></symbol>
    <symbol id="ico-check" viewBox="0 0 24 24"><polyline points="20 6 9 17 4 12"/></symbol>
    <symbol id="ico-alert" viewBox="0 0 24 24"><path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3Z"/><line x1="12" x2="12" y1="9" y2="13"/><line x1="12" x2="12.01" y1="17" y2="17"/></symbol>
    <symbol id="ico-pin" viewBox="0 0 24 24"><path d="M12 17v5"/><path d="M9 10.76a2 2 0 0 1-1.11 1.79l-1.78.9A2 2 0 0 0 5 15.24V16a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-.76a2 2 0 0 0-1.11-1.79l-1.78-.9A2 2 0 0 1 15 10.76V7a1 1 0 0 1 1-1 2 2 0 0 0 0-4H8a2 2 0 0 0 0 4 1 1 0 0 1 1 1Z"/></symbol>
    <symbol id="ico-map" viewBox="0 0 24 24"><path d="M20 10c0 6-8 12-8 12s-8-6-8-12a8 8 0 0 1 16 0Z"/><circle cx="12" cy="10" r="3"/></symbol>
    <symbol id="ico-clock" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/></symbol>
    <symbol id="ico-plus" viewBox="0 0 24 24"><path d="M5 12h14"/><path d="M12 5v14"/></symbol>
    <symbol id="ico-image" viewBox="0 0 24 24"><rect width="18" height="18" x="3" y="3" rx="2"/><circle cx="9" cy="9" r="2"/><path d="m21 15-3.086-3.086a2 2 0 0 0-2.828 0L6 21"/></symbol>
    <symbol id="ico-external" viewBox="0 0 24 24"><path d="M15 3h6v6"/><path d="M10 14 21 3"/><path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"/></symbol>
    <symbol id="ico-list" viewBox="0 0 24 24"><line x1="8" x2="21" y1="6" y2="6"/><line x1="8" x2="21" y1="12" y2="12"/><line x1="8" x2="21" y1="18" y2="18"/><line x1="3" x2="3.01" y1="6" y2="6"/><line x1="3" x2="3.01" y1="12" y2="12"/><line x1="3" x2="3.01" y1="18" y2="18"/></symbol>
    <symbol id="ico-save" viewBox="0 0 24 24"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></symbol>
    <symbol id="ico-info" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/><path d="M12 16v-4"/><path d="M12 8h.01"/></symbol>
    <symbol id="ico-home" viewBox="0 0 24 24"><path d="m3 9 9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><polyline points="9 22 9 12 15 12 15 22"/></symbol>
    <symbol id="ico-chevron-left" viewBox="0 0 24 24"><polyline points="15 18 9 12 15 6"/></symbol>
    <symbol id="ico-menu" viewBox="0 0 24 24"><line x1="3" x2="21" y1="6" y2="6"/><line x1="3" x2="21" y1="12" y2="12"/><line x1="3" x2="21" y1="18" y2="18"/></symbol>
  </defs>
</svg>

<header class="site-header">
  <div class="site-header-inner">
    <div class="fx-top-left">
      <button type="button" id="fx-back" class="fx-back" onclick="switchModule('home')" style="display:none;">
        <svg class="ico"><use href="#ico-chevron-left"/></svg>
        <span>Terug</span>
      </button>
      <a href="#home" class="brand" onclick="event.preventDefault(); switchModule('home')" title="Startscherm">
        <div class="brand-mark">VDM</div>
        <div class="brand-text">
          <div class="brand-title-row">
            <h1>VDM Studio</h1>
            <span class="brand-ver is-clickable" onclick="event.preventDefault(); event.stopPropagation(); checkForUpdates();" title="Klik om direct op software-updates te controleren">v__APP_VERSION__</span>
          </div>
          <p class="brand-sub" id="header-sub">Bronfile laden...</p>
        </div>
      </a>
    </div>

    <div class="header-right">
      <div class="privacy-pill" title="Alle klantdata blijft 100% lokaal op deze laptop">
        <span class="privacy-dot"></span>
        <span>Lokaal &amp; discreet</span>
      </div>
      <button type="button" class="theme-toggle" id="btn-theme-toggle" onclick="toggleTheme()" title="Wissel tussen Light &amp; Dark Mode" aria-label="Wissel thema">
        <svg class="ico ico-lg icon-moon"><use href="#ico-moon"/></svg>
        <svg class="ico ico-lg icon-sun"><use href="#ico-sun"/></svg>
      </button>
      <button type="button" id="btn-menu-trigger" class="btn-menu-trigger" onclick="toggleTopMenu(event)" aria-expanded="false" aria-controls="top-menu-dropdown">
        <svg class="ico"><use href="#ico-menu"/></svg>
        <span>Menu</span>
      </button>
      <div id="top-menu-dropdown" class="menu-dropdown" role="menu">
        <button type="button" class="menu-item active" id="nav-tab-home" onclick="switchModule('home'); closeTopMenu();">
          <svg class="ico"><use href="#ico-home"/></svg>
          <span>Start</span>
        </button>
        <div class="menu-divider"></div>
        <button type="button" class="menu-item" id="nav-tab-prijslijsten" onclick="switchModule('prijslijsten'); closeTopMenu();">
          <svg class="ico"><use href="#ico-chart"/></svg>
          <span>Prijslijsten &amp; Mails</span>
          <span class="menu-badge soft" id="nav-cust-pill" style="display:none;">0</span>
        </button>
        <button type="button" class="menu-item" id="nav-tab-pakbon" onclick="switchModule('pakbon'); closeTopMenu();">
          <svg class="ico"><use href="#ico-box"/></svg>
          <span>Pakbon &amp; Picklijst</span>
          <span class="menu-badge" id="nav-pakbon-pill" style="display:none;">0</span>
        </button>
        <button type="button" class="menu-item" id="nav-tab-weekplanning" onclick="switchModule('weekplanning'); closeTopMenu();">
          <svg class="ico"><use href="#ico-truck"/></svg>
          <span>Weekplanning (Ma–Vr)</span>
          <span class="menu-badge" id="nav-weekplan-pill" style="display:none;">0</span>
        </button>
        <div class="menu-divider"></div>
        <button type="button" class="menu-item" onclick="closeTopMenu(); openTemplateModal();">
          <svg class="ico"><use href="#ico-mail"/></svg>
          <span>Mail Templates</span>
          <span class="menu-badge soft" id="nav-tpl-pill" style="display:none;">0</span>
        </button>
        <button type="button" class="menu-item" onclick="closeTopMenu(); openWpAddressBookFromAnywhere();">
          <svg class="ico"><use href="#ico-book"/></svg>
          <span>Leveringsadresboek</span>
        </button>
        <button type="button" class="menu-item" onclick="closeTopMenu(); switchModule('prijslijsten'); toggleFilesBox(true);">
          <svg class="ico"><use href="#ico-folder"/></svg>
          <span>Bronbestanden beheren</span>
        </button>
        <button type="button" class="menu-item" onclick="closeTopMenu(); openWpSettingsFromAnywhere();">
          <svg class="ico"><use href="#ico-sliders"/></svg>
          <span>Rit- &amp; EU-Instellingen</span>
        </button>
        <div class="menu-divider"></div>
        <button type="button" class="menu-item" id="btn-menu-update" onclick="closeTopMenu(); checkForUpdates();">
          <svg class="ico"><use href="#ico-refresh"/></svg>
          <span>Update controleren</span>
        </button>
        <button type="button" class="menu-item is-danger" id="btn-menu-shutdown" onclick="closeTopMenu(); shutdownStudio();">
          <svg class="ico"><use href="#ico-x"/></svg>
          <span>VDM Studio afsluiten</span>
        </button>
      </div>
    </div>
  </div>
</header>

<div id="update-banner">
  Er is automatisch een nieuwe software-update geïnstalleerd (<span id="update-files-txt"></span>). Je werkt nu met versie v__APP_VERSION__.
</div>

<!-- =========================================================================
     MODULE 0: FONS STARTSCHERM HUB ("Wat wil je doen?" + Sticky Zijpaneel)
     ========================================================================= -->
<div id="module-home">
  <div class="fx-hub-wrap">
    <main>
      <div class="fx-h1">Wat wil je doen?</div>

      <!-- Fons Hero Klant-Quick-Search -->
      <div class="fx-search">
        <div class="fx-search-box">
          <svg class="ico"><use href="#ico-search"/></svg>
          <input type="text" id="hub-search-inp" autocomplete="off"
                 placeholder="Zoek direct een klant (naam, klantnr of contactpersoon)..."
                 onfocus="onHubSearch(this)" oninput="onHubSearch(this)">
          <button type="button" id="hub-search-clear" class="fx-search-clear" onclick="clearHubSearch()" aria-label="Wissen">
            <svg class="ico" style="width:12px;height:12px;"><use href="#ico-x"/></svg>
          </button>
        </div>
        <div id="hub-search-drop" class="fx-ac-drop"></div>
      </div>

      <!-- Waarschuwing op Hub indien bronbestanden nog ontbreken -->
      <div id="hub-missing-alert" class="alert-panel is-error" style="display:none; padding:14px 18px; margin-bottom:16px;">
        <div style="display:flex; align-items:center; justify-content:space-between; gap:12px; flex-wrap:wrap;">
          <div style="display:flex; align-items:center; gap:9px; font-size:13.5px; font-weight:600; color:var(--status-danger);">
            <svg class="ico ico-lg"><use href="#ico-alert"/></svg>
            <span>Gevoelige bronbestanden ontbreken nog in <code>confidential/</code></span>
          </div>
          <button type="button" class="btn-primary btn-sm" onclick="switchModule('prijslijsten'); toggleFilesBox(true);">
            <svg class="ico"><use href="#ico-upload"/></svg> Bestanden koppelen
          </button>
        </div>
      </div>

      <!-- Fons 2-Koloms Taaktegels -->
      <div class="fx-tiles">
        <button type="button" class="fx-tile primary" onclick="switchModule('prijslijsten')">
          <div class="fx-tile-ico"><svg class="ico ico-lg"><use href="#ico-chart"/></svg></div>
          <div class="fx-tile-txt">
            <strong>Prijslijsten &amp; Mails</strong>
            <span id="hub-tile-prijs-sub">Klanten, kortingen &amp; Outlook .eml genereren</span>
          </div>
          <span class="fx-tile-cnt" id="hub-cnt-prijs">0</span>
        </button>

        <button type="button" class="fx-tile" onclick="switchModule('pakbon')">
          <div class="fx-tile-ico"><svg class="ico ico-lg"><use href="#ico-box"/></svg></div>
          <div class="fx-tile-txt">
            <strong>Pakbon &amp; Picklijst</strong>
            <span id="hub-tile-pakbon-sub">F&amp;O orderregels voor Picker, Chauffeur &amp; Nick</span>
          </div>
          <span class="fx-tile-cnt soft" id="hub-cnt-pakbon" style="display:none;">0</span>
        </button>

        <button type="button" class="fx-tile" onclick="switchModule('weekplanning')">
          <div class="fx-tile-ico"><svg class="ico ico-lg"><use href="#ico-truck"/></svg></div>
          <div class="fx-tile-txt">
            <strong>Weekplanning (Ma–Vr)</strong>
            <span id="hub-tile-wp-sub">6-vakjes vrachtwagen, EU 561/2006 &amp; weekbord</span>
          </div>
          <span class="fx-tile-cnt soft" id="hub-cnt-wp" style="display:none;">0</span>
        </button>

        <button type="button" class="fx-tile" onclick="openTemplateModal()">
          <div class="fx-tile-ico"><svg class="ico ico-lg"><use href="#ico-mail"/></svg></div>
          <div class="fx-tile-txt">
            <strong>Markdown Mail Templates</strong>
            <span>NL/FR mailteksten, variabelen &amp; logo-handtekening</span>
          </div>
          <span class="fx-tile-cnt soft" id="hub-cnt-tpl">4</span>
        </button>

        <button type="button" class="fx-tile" onclick="generateDynamicsFO(this)">
          <div class="fx-tile-ico"><svg class="ico ico-lg"><use href="#ico-table"/></svg></div>
          <div class="fx-tile-txt">
            <strong>Dynamics 365 F&amp;O Export</strong>
            <span>Importlijst brutoprijzen, staffels &amp; klantkortingen</span>
          </div>
        </button>

        <button type="button" class="fx-tile" onclick="openWpAddressBookFromAnywhere()">
          <div class="fx-tile-ico"><svg class="ico ico-lg"><use href="#ico-book"/></svg></div>
          <div class="fx-tile-txt">
            <strong>Leveringsadresboek</strong>
            <span id="hub-tile-ab-sub">Vaste losadressen, aliassen &amp; sluitingsdagen</span>
          </div>
          <span class="fx-tile-cnt soft" id="hub-cnt-ab" style="display:none;">0</span>
        </button>
      </div>
    </main>

    <!-- Sticky Fons Zijpaneel ("Status & Vandaag") -->
    <aside class="fx-aside" aria-label="Statusoverzicht">
      <div class="fx-aside-head">
        <span>Status &amp; Overzicht</span>
        <span class="brand-ver" id="hub-aside-code">-</span>
      </div>
      <div class="fx-aside-body">
        <div class="fx-stat">
          <span class="fx-stat-lbl">Actieve prijsronde</span>
          <span class="fx-stat-val" id="hub-aside-date">-</span>
        </div>
        <div class="fx-stat">
          <span class="fx-stat-lbl">Actieve klanten</span>
          <span class="fx-stat-val" id="hub-aside-cust">-</span>
        </div>
        <div class="fx-stat">
          <span class="fx-stat-lbl">Bronbestanden</span>
          <span class="fx-stat-val" id="hub-aside-files">Controleren...</span>
        </div>
        <div class="fx-stat">
          <span class="fx-stat-lbl">Actieve Pakbon</span>
          <span class="fx-stat-val" id="hub-aside-pakbon">Geen lijst geladen</span>
        </div>
        <div class="fx-stat">
          <span class="fx-stat-lbl">Weekplanning</span>
          <span class="fx-stat-val" id="hub-aside-wp">0 klanten</span>
        </div>
      </div>
      <div class="fx-aside-actions">
        <button type="button" class="btn-primary" style="width:100%;" onclick="switchModule('prijslijsten'); generateAllActive();">
          <svg class="ico"><use href="#ico-zap"/></svg> Alle Prijslijsten &amp; Mails Genereren
        </button>
        <div class="fx-aside-btn-row">
          <button type="button" class="btn-secondary btn-sm" onclick="openOutputFolder()">
            <svg class="ico"><use href="#ico-folder"/></svg> Output Map
          </button>
          <button type="button" class="btn-secondary btn-sm" onclick="exportMasterExcel(this)">
            <svg class="ico"><use href="#ico-download"/></svg> Master Excel
          </button>
        </div>
        <div style="display:flex; justify-content:space-between; align-items:center; padding-top:4px;">
          <button type="button" class="fx-link-btn" onclick="switchModule('prijslijsten'); toggleFilesBox(true);">
            <svg class="ico"><use href="#ico-upload"/></svg> Bronbestanden
          </button>
          <button type="button" class="fx-link-btn" onclick="openWpSettingsFromAnywhere()">
            <svg class="ico"><use href="#ico-sliders"/></svg> Rit-instellingen
          </button>
        </div>
      </div>
    </aside>
  </div>
</div> <!-- /#module-home -->

<div id="module-prijslijsten" style="display:none;">
<div class="container">
  <div class="fx-page-head">
    <h2><svg class="ico ico-lg"><use href="#ico-chart"/></svg> Prijslijsten &amp; Outlook Mails</h2>
  </div>

  <!-- Onboarding / Bestanden Beheer Paneel -->
  <div id="missing-files-box" class="alert-panel">
    <div class="alert-panel-head">
      <h3 id="files-box-title"><svg class="ico"><use href="#ico-alert"/></svg> Gevoelige Bronbestanden Koppelen of Uploaden</h3>
      <button class="btn-secondary btn-sm" id="btn-close-files-box" onclick="toggleFilesBox(false)" style="display:none;">
        <svg class="ico"><use href="#ico-x"/></svg> Sluiten
      </button>
    </div>
    <p class="alert-panel-desc">
      Om veiligheidsredenen worden je gevoelige Excel-bestanden niet meegeleverd met de software. Je kunt ze hieronder <strong>rechtstreeks inladen/uploaden</strong> (of handmatig in de vermelde map op je laptop zetten):
    </p>
    <div class="files-grid">
      <div class="file-slot">
        <div class="file-slot-label">1. Prijsberekening Bronfile (NL)</div>
        <div id="status-bron-nl" class="file-slot-status">Controleren...</div>
        <div class="file-slot-path">Map: <code>confidential/Art. Prijzen_BRON_....xlsx</code></div>
        <label class="btn btn-secondary btn-sm" style="cursor:pointer;">
          <svg class="ico"><use href="#ico-upload"/></svg> Selecteer Bronfile (NL)
          <input type="file" accept=".xlsx" style="display:none;" onchange="uploadSensitiveFile(this, 'bron_nl')">
        </label>
      </div>
      <div class="file-slot">
        <div class="file-slot-label">2. Master Klantenconfig (.xlsx)</div>
        <div id="status-master-cfg" class="file-slot-status">Controleren...</div>
        <div class="file-slot-path">Map: <code>confidential/00_MASTER_KLANTENCONFIG.xlsx</code></div>
        <label class="btn btn-secondary btn-sm" style="cursor:pointer;">
          <svg class="ico"><use href="#ico-upload"/></svg> Selecteer Master Klantenconfig
          <input type="file" accept=".xlsx" style="display:none;" onchange="uploadSensitiveFile(this, 'master_config')">
        </label>
      </div>
      <div class="file-slot">
        <div class="file-slot-label">3. Bronfile Frans (Optioneel)</div>
        <div id="status-bron-fr" class="file-slot-status">Controleren...</div>
        <div class="file-slot-path">Map: <code>confidential/Art. Prijzen_BRON_FRANS_....xlsx</code></div>
        <label class="btn btn-secondary btn-sm" style="cursor:pointer;">
          <svg class="ico"><use href="#ico-upload"/></svg> Selecteer Bronfile (FR)
          <input type="file" accept=".xlsx" style="display:none;" onchange="uploadSensitiveFile(this, 'bron_fr')">
        </label>
      </div>
    </div>
  </div>

  <div id="bron-preflight-banner" class="alert-panel is-neutral" style="display:none; margin-bottom:14px; padding:10px 14px; font-size:12.5px;"></div>

  <!-- Compacte Bovenbalk: Prijsronde + Actieve Klanten + Markdown Mailer -->
  <div class="top-bar-grid">
    <div class="campaign-box">
      <div class="campaign-header">
        <h3><svg class="ico"><use href="#ico-calendar"/></svg> Prijsronde &amp; Variabelen</h3>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          <button class="btn-secondary btn-sm" onclick="toggleFilesBox(true)">
            <svg class="ico"><use href="#ico-folder"/></svg> Bronbestanden
          </button>
          <button class="btn-secondary btn-sm" onclick="openOutputFolder()">
            <svg class="ico"><use href="#ico-external"/></svg> Output Map
          </button>
        </div>
      </div>
      <div class="campaign-grid">
        <div class="field-col">
          <label>Ingangsdatum</label>
          <input type="date" id="camp-date" onchange="saveCampaignSettings()">
        </div>
        <div class="field-col">
          <label>Mail Template (NL)</label>
          <select id="camp-tpl-nl" onchange="saveCampaignSettings()"></select>
        </div>
        <div class="field-col">
          <label>Mail Template (FR)</label>
          <select id="camp-tpl-fr" onchange="saveCampaignSettings()"></select>
        </div>
      </div>
      <div class="date-preview" id="date-vars-preview">
        Variabelen: <code>{{ingangsdatum_lang}}</code> = 1 juni 2026 • <code>{{ingangsdatum_kort}}</code> = 1/6/26 • Code = <code>20260601</code>
      </div>
    </div>

    <div class="stat-card">
      <div class="label">Actieve Klanten</div>
      <div class="val" id="stat-active">-</div>
      <div class="sub" id="stat-breakdown">Standaard, Blauw &amp; Specials</div>
    </div>

    <div class="stat-card clickable accent-card" onclick="openTemplateModal()" title="Klik om de Markdown e-mail templates te bekijken en bewerken">
      <div class="label"><svg class="ico"><use href="#ico-mail"/></svg> Markdown Mailer <svg class="ico" style="margin-left:auto;"><use href="#ico-external"/></svg></div>
      <div class="val" id="stat-tpls">4 Templates</div>
      <div class="sub">Templates &amp; handtekening beheren</div>
    </div>
  </div>

  <!-- 3 Strakke Actie-Tegels -->
  <div class="action-tiles-grid">
    <div class="action-tile tile-primary">
      <div class="action-tile-left">
        <div class="tile-icon"><svg class="ico ico-lg"><use href="#ico-zap"/></svg></div>
        <div class="tile-info">
          <div class="tile-title">Prijslijsten &amp; Outlook Mails</div>
          <div class="tile-desc" id="status-text">Excels + .eml mails voor alle actieve klanten</div>
        </div>
      </div>
      <button class="btn-primary" id="btn-gen-all" onclick="generateAllActive()">
        <svg class="ico"><use href="#ico-zap"/></svg> Genereer
      </button>
    </div>

    <div class="action-tile">
      <div class="action-tile-left">
        <div class="tile-icon"><svg class="ico ico-lg"><use href="#ico-table"/></svg></div>
        <div class="tile-info">
          <div class="tile-title">Dynamics 365 F&amp;O Import</div>
          <div class="tile-desc">Importlijst brutoprijzen, staffels &amp; klantkortingen</div>
        </div>
      </div>
      <button class="btn-blue" onclick="generateDynamicsFO(this)">
        <svg class="ico"><use href="#ico-download"/></svg> F&amp;O Export
      </button>
    </div>

    <div class="action-tile">
      <div class="action-tile-left">
        <div class="tile-icon"><svg class="ico ico-lg"><use href="#ico-list"/></svg></div>
        <div class="tile-info">
          <div class="tile-title">Master Klantenconfig</div>
          <div class="tile-desc">Update <code>00_MASTER_KLANTENCONFIG.xlsx</code></div>
        </div>
      </div>
      <button class="btn-secondary" onclick="exportMasterExcel(this)">
        <svg class="ico"><use href="#ico-download"/></svg> Exporteer
      </button>
    </div>
  </div>

  <div class="filters">
    <div class="search-wrap">
      <svg class="ico"><use href="#ico-search"/></svg>
      <input type="text" id="search-input" placeholder="Zoek op klantnaam, contactpersoon, klantnr of opmerking..." oninput="renderTable()">
    </div>
    <select id="group-filter" onchange="renderTable()">
      <option value="ACTIEF">Enkel Actieve Klanten (Standaard + Blauw + Specials)</option>
      <option value="ALL">Alle Klanten (incl. Inactief/Stopgezet)</option>
      <option value="STANDAARD_ROOD">Groep: Standaard Rood</option>
      <option value="CATEGORIE_BLAUW">Groep: Voormalig Blauw (-6%)</option>
      <option value="SPECIALS">Groep: Specials (Maatwerk tabbladen)</option>
      <option value="INACTIEF">Groep: Inactief / Sporadisch / Stopgezet</option>
    </select>
    <select id="lang-filter" onchange="renderTable()">
      <option value="ALL">Taal: NL + FR</option>
      <option value="NL">Enkel Nederlands (NL)</option>
      <option value="FR">Enkel Frans (FR)</option>
    </select>
  </div>

  <div class="table-card">
    <table>
      <thead>
        <tr>
          <th>Klantnr</th>
          <th>Klantnaam &amp; Aanspreking</th>
          <th>Groep</th>
          <th>Taal</th>
          <th>RP/SP</th>
          <th>Band</th>
          <th>Poorten (&lt;10/≥10)</th>
          <th>Voorwaarden &amp; Vlaggen</th>
          <th>Tabs</th>
          <th style="text-align:right;">Acties</th>
        </tr>
      </thead>
      <tbody id="customers-tbody"></tbody>
    </table>
  </div>
</div>
</div> <!-- /#module-prijslijsten -->

<!-- =========================================================================
     MODULE 2: MAGAZIJN PAKBON & PICKLIJST (DYNAMICS 365 F&O)
     ========================================================================= -->
<div id="module-pakbon" style="display:none;">
  <div class="container">
    <div class="fx-page-head">
      <h2><svg class="ico ico-lg"><use href="#ico-box"/></svg> Magazijn Pakbon &amp; Picklijst (F&amp;O)</h2>
    </div>
    <div class="pakbon-dropzone" id="pakbon-dropzone"
         ondragover="pakbonDragOver(event)" ondragleave="pakbonDragLeave(event)" ondrop="pakbonDrop(event)">
      <div style="display:flex; align-items:center; gap:14px; min-width:0;">
        <div class="tile-icon" style="background:var(--accent-primary-soft); color:var(--accent-primary); width:42px; height:42px;">
          <svg class="ico ico-lg"><use href="#ico-box"/></svg>
        </div>
        <div>
          <div style="font-family:var(--font-display); font-size:15.5px; font-weight:700; color:var(--text-primary); margin-bottom:2px;">
            Openstaande Orderregels uit Dynamics 365 F&amp;O inladen
          </div>
          <div id="pakbon-file-meta" style="font-size:12.5px; color:var(--text-muted);">
            Sleep je geëxporteerde F&amp;O Excel (<code>.xlsx</code>) hierheen of klik rechts op <strong>Selecteer F&amp;O Excel</strong>.
          </div>
        </div>
      </div>
      <div style="display:flex; gap:8px; align-items:center; flex-shrink:0;">
        <input type="file" id="pakbon-file-input" accept=".xlsx" style="display:none;" onchange="uploadPakbonFromInput(this)">
        <button type="button" class="btn-primary" onclick="document.getElementById('pakbon-file-input').click()">
          <svg class="ico"><use href="#ico-upload"/></svg> Selecteer F&amp;O Excel (.xlsx)
        </button>
      </div>
    </div>

    <div id="pakbon-empty-state" class="pakbon-empty">
      <div class="empty-icon-circle"><svg class="ico ico-xl"><use href="#ico-list"/></svg></div>
      <div style="font-family:var(--font-display); font-size:16px; font-weight:700; color:var(--text-primary); margin-bottom:6px;">Nog geen F&amp;O-orderlijst geladen</div>
      <div style="font-size:13px; max-width:560px; margin:0 auto; color:var(--text-secondary);">
        Exporteer je gefilterde openstaande orderregels vanuit Dynamics 365 F&amp;O naar Excel en sleep het bestand hierboven in.
        Je klikt daarna razendsnel aan wat <strong>niet gelakt</strong> is, en met één klik rollen de 3 printklare overzichten (Picker, Chauffeur &amp; Nick) eruit.
      </div>
    </div>

    <div id="pakbon-workspace" style="display:none;">
      <div class="pakbon-kpi-grid">
        <div class="stat-card">
          <div class="label" style="color:var(--status-success);"><svg class="ico"><use href="#ico-box"/></svg> Picker (Gelakt)</div>
          <div class="val" id="pk-kpi-picker">0</div>
          <div class="sub" id="pk-kpi-picker-sub">0 stuks te picken</div>
        </div>
        <div class="stat-card">
          <div class="label" style="color:var(--accent-primary);"><svg class="ico"><use href="#ico-truck"/></svg> Chauffeur (Lever + Retour)</div>
          <div class="val" id="pk-kpi-chauf">0</div>
          <div class="sub" id="pk-kpi-chauf-sub">waarvan 0 retours op te halen</div>
        </div>
        <div class="stat-card">
          <div class="label" style="color:var(--status-danger);"><svg class="ico"><use href="#ico-alert"/></svg> Niet Gelakt (Verborgen)</div>
          <div class="val" style="color:var(--status-danger);" id="pk-kpi-ng">0</div>
          <div class="sub" id="pk-kpi-ng-sub">verdwenen uit Picker &amp; Chauffeur</div>
        </div>
        <div class="stat-card">
          <div class="label"><svg class="ico"><use href="#ico-list"/></svg> Totaal F&amp;O Regels</div>
          <div class="val" id="pk-kpi-total">0</div>
          <div class="sub" id="pk-kpi-klant">-</div>
        </div>
      </div>

      <div class="pakbon-export-bar">
        <div class="pakbon-export-top">
          <div>
            <div style="font-family:var(--font-display); font-size:14.5px; font-weight:700; color:var(--text-primary);">Direct Printen &amp; Exporteren — Kies voor wie je afdrukt</div>
            <div class="pakbon-role-picker-row" role="group" aria-label="Kies welke PDF-lijsten worden aangemaakt">
              <span class="pakbon-role-picker-lbl">Opnemen in PDF:</span>
              <button type="button" class="pdf-role-chip role-picker is-checked" id="pk-pdf-role-picker" onclick="togglePakbonPdfRole('picker')" aria-pressed="true">
                <span class="chip-box"><svg class="ico"><use href="#ico-check"/></svg></span>
                <svg class="ico"><use href="#ico-box"/></svg>
                <span>Picker</span>
              </button>
              <button type="button" class="pdf-role-chip role-chauf is-checked" id="pk-pdf-role-chauffeur" onclick="togglePakbonPdfRole('chauffeur')" aria-pressed="true">
                <span class="chip-box"><svg class="ico"><use href="#ico-check"/></svg></span>
                <svg class="ico"><use href="#ico-truck"/></svg>
                <span>Chauffeur</span>
              </button>
              <button type="button" class="pdf-role-chip role-nick is-checked" id="pk-pdf-role-nick" onclick="togglePakbonPdfRole('nick')" aria-pressed="true">
                <span class="chip-box"><svg class="ico"><use href="#ico-check"/></svg></span>
                <svg class="ico"><use href="#ico-edit"/></svg>
                <span>Master (Nick)</span>
              </button>
              <button type="button" class="pdf-role-all-btn" id="btn-pk-roles-all" onclick="selectAllPakbonPdfRoles()" style="display:none;">
                Alle 3 aanvinken
              </button>
            </div>
          </div>
          <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
            <button type="button" class="btn-primary" id="btn-pk-pdf" onclick="exportPakbonPdf()">
              <svg class="ico"><use href="#ico-printer"/></svg> Printklare PDF (Alle 3)
            </button>
            <button type="button" class="btn-blue" id="btn-pk-xlsx" onclick="exportPakbonXlsx()">
              <svg class="ico"><use href="#ico-table"/></svg> Excel Export (3 Tabs)
            </button>
            <button type="button" class="btn-secondary" onclick="openPakbonFolder()">
              <svg class="ico"><use href="#ico-folder"/></svg> Output Map
            </button>
          </div>
        </div>

        <div class="pakbon-note-bar">
          <label for="pk-opmerking" class="pakbon-note-label">
            <svg class="ico" style="color:var(--status-warning);"><use href="#ico-pin"/></svg>
            <span>Opmerking / Notitie:</span>
          </label>
          <div class="pakbon-note-input-wrap">
            <textarea id="pk-opmerking" class="pakbon-note-input" rows="1"
                      placeholder="Bv. 10/12 of 11/12 afhalen, leveren vóór 11u, heftruck nodig... (komt mooi in een opvallende notice bovenaan de lijst)"
                      oninput="onPakbonOpmerkingInput(this)"></textarea>
            <button type="button" class="btn-secondary btn-sm" id="btn-pk-note-clear" onclick="clearPakbonOpmerking()" style="display:none; height:36px;" title="Wis opmerking">
              <svg class="ico"><use href="#ico-x"/></svg> Wissen
            </button>
          </div>
          <span class="pakbon-note-status" id="pk-note-status" style="display:none;"></span>
        </div>
      </div>

      <div style="display:flex; justify-content:space-between; align-items:center; gap:12px; flex-wrap:wrap; margin-bottom:12px;">
        <div class="role-tabs">
          <button type="button" class="role-tab active" id="pk-tab-nick" onclick="setPakbonSubTab('nick')">
            <svg class="ico"><use href="#ico-edit"/></svg> <span>Werkblad Nick (<span id="pk-cnt-nick" class="tabular">0</span>)</span>
          </button>
          <button type="button" class="role-tab" id="pk-tab-picker" onclick="setPakbonSubTab('picker')">
            <svg class="ico"><use href="#ico-box"/></svg> <span>Preview Picker (<span id="pk-cnt-picker" class="tabular">0</span>)</span>
          </button>
          <button type="button" class="role-tab" id="pk-tab-chauffeur" onclick="setPakbonSubTab('chauffeur')">
            <svg class="ico"><use href="#ico-truck"/></svg> <span>Preview Chauffeur (<span id="pk-cnt-chauf" class="tabular">0</span>)</span>
          </button>
        </div>
        <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
          <div class="search-wrap" style="min-width:250px;">
            <svg class="ico"><use href="#ico-search"/></svg>
            <input type="text" id="pk-search" placeholder="Zoek op RAL, tekst, verkooporder, referentie..." oninput="renderPakbonTable()">
          </div>
          <button type="button" class="btn-secondary btn-sm" onclick="resetAllGelakt()" title="Zet alle niet-gelakte regels weer terug op Gelakt">
            <svg class="ico"><use href="#ico-refresh"/></svg> Alles weer Gelakt
          </button>
        </div>
      </div>

      <div id="pk-role-hint" class="role-hint-bar hint-nick">
        <svg class="ico" style="margin-top:2px;"><use href="#ico-info"/></svg>
        <div><strong>Werkwijze Nick:</strong> Alle positieve regels staan standaard <strong>geel (Gelakt)</strong>. Klik op een statusknop om een regel op <strong>NIET GELAKT (rood)</strong> te zetten — die verdwijnt dan meteen uit zowel de Picker- als Chauffeurslijst. Negatieve aantallen zijn automatisch <strong>RETOUR (paars)</strong>.</div>
      </div>

      <div id="pk-notice-preview" class="pakbon-notice-callout" style="display:none;" role="status">
        <span class="pakbon-notice-badge"><svg class="ico"><use href="#ico-alert"/></svg> OPMERKING</span>
        <div class="pakbon-notice-text" id="pk-notice-preview-text"></div>
      </div>

      <div class="table-card">
        <table>
          <thead id="pk-thead"></thead>
          <tbody id="pk-tbody"></tbody>
        </table>
      </div>
    </div>
  </div>
</div> <!-- /#module-pakbon -->

<!-- ========================================================================= -->
<!-- MODULE 3: WEEKPLANNING VRACHTWAGEN (Ma–Vr · CVRPTW + EU 561/2006)        -->
<!-- ========================================================================= -->
<div id="module-weekplanning" style="display:none;">
  <div class="container">
    <div class="wp-topbar">
      <div class="wp-topbar-row">
        <div class="wp-topbar-title">
          <h2><svg class="ico ico-lg" style="color:var(--accent-primary);"><use href="#ico-truck"/></svg> Weekplanning Vrachtwagen (Ma–Vr)</h2>
          <span class="wp-api-badge" id="wp-api-badge"><span class="wp-dot"></span> Verbinden...</span>
        </div>
        <div class="wp-actions">
          <input type="file" id="wp-upload-input" accept=".xlsx" multiple style="display:none;" onchange="wpUploadBackorders(this.files); this.value='';">
          <input type="file" id="wp-import-json-input" accept=".json" style="display:none;" onchange="wpImportResultJson(this)">
          <button type="button" class="btn-secondary btn-sm" onclick="wpOpenFolder('drop')" title="Open confidential/weekplanning/ in Verkenner/Finder">
            <svg class="ico"><use href="#ico-folder"/></svg> Drop-map
          </button>
          <button type="button" class="btn-secondary btn-sm" onclick="wpScanFolder()">
            <svg class="ico"><use href="#ico-refresh"/></svg> Herladen
          </button>
          <button type="button" class="btn-secondary btn-sm" onclick="document.getElementById('wp-upload-input').click()">
            <svg class="ico"><use href="#ico-upload"/></svg> Uploaden
          </button>
          <button type="button" class="btn-secondary btn-sm" onclick="wpOpenAddressBookModal(null)">
            <svg class="ico"><use href="#ico-book"/></svg> Adresboek
          </button>
          <button type="button" class="btn-secondary btn-sm" onclick="wpOpenSettingsModal()">
            <svg class="ico"><use href="#ico-sliders"/></svg> Instellingen
          </button>
          <button type="button" class="btn-primary" id="btn-wp-optimize" onclick="wpRunOptimize()">
            <svg class="ico"><use href="#ico-route"/></svg> Bereken Weekplanning
          </button>
        </div>
      </div>
      <div class="wp-kpi-strip" id="wp-kpi-strip"></div>
    </div>

    <!-- Week- & Chauffeursplanning (Ma–Vr · Feestdagen, Verlof & Uitzonderingen) -->
    <div id="wp-weekbar-wrap"></div>

    <!-- Lege staat / Drag & Drop -->
    <div class="wp-empty-drop" id="wp-empty-drop">
      <div class="empty-icon-circle"><svg class="ico ico-xl"><use href="#ico-upload"/></svg></div>
      <h3 style="font-size:16px;margin-bottom:6px;">Sleep MS Dynamics backorder-Excels hierheen (of plaats ze in <code>confidential/weekplanning/</code>)</h3>
      <p style="font-size:13px;color:var(--text-secondary);max-width:620px;margin:0 auto 18px;">
        Zowel losse klant-bestanden (bv. <em>backorderlist Lenaers.xlsx</em>) als één grote verzamel-Excel worden automatisch per <strong>Leveringsnaam</strong> gegroepeerd. Daarna klik je per klant het laadniveau (1/6 t/m 6/6) en eventuele verboden leverdagen aan.
      </p>
      <div style="display:flex;gap:8px;justify-content:center;flex-wrap:wrap;">
        <button type="button" class="btn-primary" onclick="document.getElementById('wp-upload-input').click()"><svg class="ico"><use href="#ico-upload"/></svg> Selecteer Backorder Excel(s)</button>
        <button type="button" class="btn-secondary" onclick="wpOpenFolder('drop')"><svg class="ico"><use href="#ico-folder"/></svg> Open Drop-map</button>
        <button type="button" class="btn-secondary" onclick="wpScanFolder()"><svg class="ico"><use href="#ico-refresh"/></svg> Map scannen</button>
      </div>
    </div>

    <!-- Stap 1: Backorders beoordelen -->
    <div id="wp-cards-section" style="display:none;">
      <div class="wp-section-head">
        <h3>1. Backorders beoordelen — kies laadniveau (1/6–6/6) &amp; verboden leverdagen</h3>
        <div style="display:flex;gap:8px;flex-wrap:wrap;">
          <button type="button" class="btn-secondary btn-sm" onclick="wpExportJson()" title="Exporteer weekinput als JSON (voor offline uitwisseling met route-optimizer)">
            <svg class="ico"><use href="#ico-download"/></svg> Exporteer JSON
          </button>
          <button type="button" class="btn-secondary btn-sm" onclick="document.getElementById('wp-import-json-input').click()" title="Laad een extern berekend weekplan JSON in">
            <svg class="ico"><use href="#ico-upload"/></svg> Importeer JSON
          </button>
          <button type="button" class="btn-danger-soft btn-sm" onclick="wpClearDropFolder()">
            <svg class="ico"><use href="#ico-trash"/></svg> Nieuwe week (map leegmaken)
          </button>
        </div>
      </div>
      <div class="wp-cards-list" id="wp-cards-list"></div>
    </div>

    <!-- Stap 2: Resultaat Weekbord + Kaart -->
    <div class="wp-result-wrap" id="wp-result-wrap" style="display:none;"></div>
  </div>
</div> <!-- /#module-weekplanning -->

<!-- Modal 3: VDM Leveringsadresboek & Dynamics Import -->
<div class="modal-backdrop" id="wp-address-modal" style="display:none;">
  <div class="modal" style="max-width:940px;width:94%;">
    <div class="modal-head">
      <h2><svg class="ico ico-lg"><use href="#ico-book"/></svg> VDM Leveringsadresboek (Dynamics F&amp;O)</h2>
      <div style="display:flex;gap:8px;align-items:center;">
        <input type="file" id="wp-ab-import-input" accept=".xlsx,.csv" style="display:none;" onchange="wpImportDynamicsAddresses(this)">
        <button type="button" class="btn-blue btn-sm" onclick="document.getElementById('wp-ab-import-input').click()">
          <svg class="ico"><use href="#ico-upload"/></svg> Importeer Dynamics Klantenlijst (.xlsx / .csv)
        </button>
        <button type="button" class="btn-secondary btn-sm" onclick="wpCloseAddressBookModal()">
          <svg class="ico"><use href="#ico-x"/></svg> Sluiten
        </button>
      </div>
    </div>
    <p style="font-size:12.5px;color:var(--text-secondary);margin-bottom:14px;">
      Bewaar hier exacte leveradressen, <code>Leveringsnaam</code>-aliassen (zoals <code>LENAERS</code>) en eventuele vaste sluitingsdagen. Geen KBO-gokwerk — 100% betrouwbaar op basis van jouw eigen adressen.
    </p>

    <div class="modal-inset">
      <input type="hidden" id="wp-ab-id">
      <div class="form-grid" style="grid-template-columns:repeat(3, 1fr);gap:10px;">
        <div class="form-group">
          <label>Klantnaam</label>
          <input type="text" id="wp-ab-klantnaam" placeholder="bv. Lenaers Afsluitingen BV">
        </div>
        <div class="form-group">
          <label>Dynamics Leveringsnaam / Alias</label>
          <input type="text" id="wp-ab-lev" placeholder="bv. LENAERS">
        </div>
        <div class="form-group">
          <label>Klantnr (optioneel)</label>
          <input type="text" id="wp-ab-klantnr" placeholder="bv. K00000123">
        </div>
        <div class="form-group" style="grid-column:span 2;">
          <label>Straat + huisnummer (losadres)</label>
          <input type="text" id="wp-ab-street" placeholder="bv. Industrielaan 12">
        </div>
        <div class="form-group">
          <label>Postcode</label>
          <input type="text" id="wp-ab-zip" placeholder="bv. 3500">
        </div>
        <div class="form-group">
          <label>Gemeente</label>
          <input type="text" id="wp-ab-city" placeholder="bv. Hasselt">
        </div>
        <div class="form-group">
          <label>Land</label>
          <input type="text" id="wp-ab-country" value="BE" placeholder="BE">
        </div>
        <div class="form-group">
          <label>Leverbaar van <span style="font-weight:400;color:var(--text-muted);">(optioneel)</span></label>
          <input type="time" id="wp-ab-open" title="Laat leeg voor globale standaard uit Instellingen (bv. 08:00)">
        </div>
        <div class="form-group">
          <label>Leverbaar tot <span style="font-weight:400;color:var(--text-muted);">(optioneel)</span></label>
          <input type="time" id="wp-ab-close" title="Laat leeg voor globale standaard uit Instellingen (bv. 16:30)">
        </div>
        <div class="form-group" style="grid-column:span 2;">
          <label>Losnotitie (voor chauffeur)</label>
          <input type="text" id="wp-ab-note" placeholder="bv. Achterpoort bellen, heftruck aanwezig">
        </div>
      </div>
      <div style="font-size:11.5px;color:var(--text-muted);margin-top:6px;">
        💡 Laat <strong>Leverbaar van / tot</strong> leeg om de globale standaard uit Instellingen te gebruiken. Vul enkel afwijkingen in (bv. <strong>Raster: 06:00 – 16:00</strong>) — deze gelden altijd centraal voor deze klant.
      </div>
      <div style="display:flex;justify-content:space-between;align-items:center;margin-top:10px;flex-wrap:wrap;gap:10px;">
        <div style="display:flex;gap:12px;align-items:center;font-size:12.5px;color:var(--text-secondary);flex-wrap:wrap;">
          <strong style="color:var(--text-primary);">Vaste sluitingsdagen (nooit leveren):</strong>
          <label><input type="checkbox" id="wp-ab-blk-1"> Ma</label>
          <label><input type="checkbox" id="wp-ab-blk-2"> Di</label>
          <label><input type="checkbox" id="wp-ab-blk-3"> Wo</label>
          <label><input type="checkbox" id="wp-ab-blk-4"> Do</label>
          <label><input type="checkbox" id="wp-ab-blk-5"> Vr</label>
        </div>
        <div style="display:flex;gap:8px;">
          <button type="button" class="btn-secondary btn-sm" onclick="wpResetAddressForm()"><svg class="ico"><use href="#ico-refresh"/></svg> Velden wissen</button>
          <button type="button" class="btn-primary btn-sm" onclick="wpSaveAddressEntry()"><svg class="ico"><use href="#ico-save"/></svg> Adres opslaan</button>
        </div>
      </div>
    </div>

    <div class="search-wrap" style="max-width:none; margin-bottom:10px;">
      <svg class="ico"><use href="#ico-search"/></svg>
      <input type="text" id="wp-ab-search" placeholder="Zoek in adresboek op klant, leveringsnaam, postcode of gemeente..." oninput="renderWpAddressBookTable()">
    </div>
    <div class="wp-book-table-wrap">
      <table class="wp-book-table">
        <thead>
          <tr>
            <th>Klant / Leveringsnaam</th>
            <th>Leveringsadres</th>
            <th>Leveringsuren</th>
            <th>Vaste blokkades</th>
            <th>Notitie</th>
            <th style="text-align:right;">Actie</th>
          </tr>
        </thead>
        <tbody id="wp-ab-tbody"></tbody>
      </table>
    </div>
  </div>
</div>

<!-- Modal 4: Rit-, Herlaad-, Chauffeurs-, Feestdagen- & EU 561/2006 Instellingen -->
<div class="modal-backdrop" id="wp-settings-modal" style="display:none;">
  <div class="modal" style="max-width:860px;width:95%;max-height:90vh;overflow-y:auto;">
    <div class="modal-head">
      <h2><svg class="ico ico-lg"><use href="#ico-sliders"/></svg> Rit-, Chauffeurs-, Feestdagen- &amp; EU 561/2006 Instellingen</h2>
      <button type="button" class="btn-secondary btn-sm" onclick="wpCloseSettingsModal()"><svg class="ico"><use href="#ico-x"/></svg> Sluiten</button>
    </div>

    <div class="modal-section-title" style="margin-top:0;"><svg class="ico"><use href="#ico-map"/></svg> Depot (Vertrek &amp; Herladen)</div>
    <div class="form-grid" style="grid-template-columns:repeat(4, 1fr);gap:10px;margin-bottom:14px;">
      <div class="form-group" style="grid-column:span 2;">
        <label>Naam depot</label>
        <input type="text" id="wp-set-depot-name">
      </div>
      <div class="form-group" style="grid-column:span 2;">
        <label>Straat + nr</label>
        <input type="text" id="wp-set-depot-street">
      </div>
      <div class="form-group">
        <label>Postcode</label>
        <input type="text" id="wp-set-depot-zip">
      </div>
      <div class="form-group" style="grid-column:span 3;">
        <label>Gemeente</label>
        <input type="text" id="wp-set-depot-city">
      </div>
    </div>

    <div class="modal-section-title"><svg class="ico"><use href="#ico-clock"/></svg> Werkvenster, Standaard Klanturen, Herladen &amp; Lostijd</div>
    <div class="form-grid" style="grid-template-columns:repeat(4, 1fr);gap:10px;margin-bottom:14px;">
      <div class="form-group">
        <label>Vroegste vertrek</label>
        <input type="time" id="wp-set-earliest">
      </div>
      <div class="form-group">
        <label>Voorkeurstart</label>
        <input type="time" id="wp-set-preferred">
      </div>
      <div class="form-group">
        <label>Laatste vertrek</label>
        <input type="time" id="wp-set-latest-dep">
      </div>
      <div class="form-group">
        <label>Uiterlijk terug</label>
        <input type="time" id="wp-set-latest-ret">
      </div>
      <div class="form-group" style="grid-column:span 2;">
        <label>Standaard klant open vanaf</label>
        <input type="time" id="wp-set-def-open" title="Geldt voor klanten zonder eigen leveringsuren in het Adresboek">
      </div>
      <div class="form-group" style="grid-column:span 2;">
        <label>Standaard klant open tot</label>
        <input type="time" id="wp-set-def-close" title="Geldt voor klanten zonder eigen leveringsuren in het Adresboek">
      </div>
      <div class="form-group" style="grid-column:span 2;display:flex;align-items:center;padding-top:16px;">
        <label style="display:flex;align-items:center;gap:8px;cursor:pointer;font-weight:600;color:var(--text-primary);">
          <input type="checkbox" id="wp-set-allow-reload"> Herladen op dezelfde dag toestaan (Rit 2)
        </label>
      </div>
      <div class="form-group">
        <label>Herlaadtijd depot (min)</label>
        <input type="number" id="wp-set-reload-min" min="0" max="180">
      </div>
      <div class="form-group">
        <label>EU-rijpauze na 4u30 (min)</label>
        <input type="number" id="wp-set-break-dur" min="0" max="90">
      </div>
      <div class="form-group" style="grid-column:span 2;">
        <label>Lostijd vast per stop (min)</label>
        <input type="number" id="wp-set-base-unload" min="0" max="120">
      </div>
      <div class="form-group" style="grid-column:span 2;">
        <label>Extra lostijd per 1/6e lading (min)</label>
        <input type="number" id="wp-set-unit-unload" min="0" max="60">
      </div>
    </div>

    <div class="modal-section-title" style="display:flex;justify-content:space-between;align-items:center;">
      <span><svg class="ico"><use href="#ico-truck"/></svg> Chauffeurs &amp; Vaste Voorkeuren</span>
      <button type="button" class="btn-secondary btn-sm" onclick="wpSettingsAddDriver()">+ Chauffeur toevoegen</button>
    </div>
    <p style="font-size:12px;color:var(--text-muted);margin:0 0 8px;">
      Beheer hier de chauffeurs (1 vrachtwagen: kies weekchauffeur of invaller per dag). Eigen tijden en vaste weekdagregels worden automatisch vooringevuld en blijven per week overschrijfbaar.
    </p>
    <div id="wp-set-drivers-list" class="wp-set-sublist"></div>

    <div class="modal-section-title" style="display:flex;justify-content:space-between;align-items:center;">
      <span><svg class="ico"><use href="#ico-calendar"/></svg> Extra Sluitingsdagen (Brugdagen &amp; Bouwverlof)</span>
    </div>
    <p style="font-size:12px;color:var(--text-muted);margin:0 0 8px;">
      Alle 10 wettelijke Belgische feestdagen (incl. Paasmaandag, Hemelvaart, Pinkstermaandag) worden <strong>automatisch</strong> herkend. Voeg hieronder eventuele extra brugdagen of bouwverlofperiodes toe.
    </p>
    <div class="modal-inset" style="margin-bottom:14px;">
      <div style="display:grid;grid-template-columns:1fr 1fr 1.6fr auto;gap:8px;align-items:end;margin-bottom:10px;">
        <div class="form-group" style="margin:0;">
          <label>Van datum</label>
          <input type="date" id="wp-set-cl-start">
        </div>
        <div class="form-group" style="margin:0;">
          <label>Tot en met (optioneel)</label>
          <input type="date" id="wp-set-cl-end">
        </div>
        <div class="form-group" style="margin:0;">
          <label>Omschrijving</label>
          <input type="text" id="wp-set-cl-label" placeholder="bv. Brugdag Hemelvaart of Bouwverlof">
        </div>
        <button type="button" class="btn-secondary btn-sm" style="height:36px;" onclick="wpSettingsAddClosure()">+ Toevoegen</button>
      </div>
      <div id="wp-set-closures-list"></div>
    </div>

    <div class="modal-section-title"><svg class="ico"><use href="#ico-alert"/></svg> EU 561/2006 Tachograaf Uitzonderingen</div>
    <div class="modal-inset" style="display:flex;flex-direction:column;gap:8px;font-size:12.5px;">
      <label style="display:flex;align-items:center;gap:8px;cursor:pointer;">
        <input type="checkbox" id="wp-set-ext-10h"> <span><strong>Uitgebreide rijtijd 10u/dag toestaan</strong> (max 2× per week per chauffeur; standaard strikt 9u zuivere rijtijd)</span>
      </label>
      <label style="display:flex;align-items:center;gap:8px;cursor:pointer;">
        <input type="checkbox" id="wp-set-red-9h"> <span><strong>Verkorte nachtrust 9u / 15u diensttijd (04:00–19:00) toestaan</strong> (max 3× per week per chauffeur; standaard 11u rust / 13u dienst)</span>
      </label>
    </div>

    <div class="modal-section-title"><svg class="ico"><use href="#ico-route"/></svg> Koppeling route-optimizer Engine</div>
    <div class="form-grid" style="grid-template-columns:1.2fr 1fr;gap:10px;margin-bottom:16px;">
      <div class="form-group">
        <label>API URL (lokaal :8104 of later gehoste server)</label>
        <input type="text" id="wp-set-api-url" placeholder="http://127.0.0.1:8104">
      </div>
      <div class="form-group">
        <label>API-sleutel (X-API-Key, optioneel)</label>
        <input type="password" id="wp-set-api-key" autocomplete="off">
      </div>
    </div>

    <div style="display:flex;justify-content:flex-end;gap:8px;">
      <button type="button" class="btn-secondary" onclick="wpCloseSettingsModal()">Annuleren</button>
      <button type="button" class="btn-primary" onclick="wpSaveSettings()"><svg class="ico"><use href="#ico-save"/></svg> Instellingen opslaan</button>
    </div>
  </div>
</div>

<!-- Modal 1: Klantvoorwaarden & Contactpersoon aanpassen -->
<div class="modal-backdrop" id="edit-modal">
  <div class="modal" style="max-width:780px;">
    <div class="modal-head">
      <h2 id="modal-title"><svg class="ico ico-lg"><use href="#ico-sliders"/></svg> Klantvoorwaarden &amp; Aanspreking aanpassen</h2>
      <button type="button" class="btn-secondary btn-sm" onclick="closeModal()"><svg class="ico"><use href="#ico-x"/></svg> Sluiten</button>
    </div>
    <input type="hidden" id="edit-id">
    <div class="form-grid">
      <div class="form-group">
        <label>Klantnaam</label>
        <input type="text" id="edit-klantnaam">
      </div>
      <div class="form-group">
        <label>Dynamics F&amp;O Klantnr.</label>
        <input type="text" id="edit-klantnr">
      </div>
      <div class="form-group">
        <label>Contactpersoon(en) (meerdere met ; scheiden)</label>
        <input type="text" id="edit-contact" placeholder="bv. Mario De Peet ; Anja Van Laer" oninput="autoUpdateGreeting()">
      </div>
      <div class="form-group">
        <label>E-mailadres(sen) (meerdere met ; scheiden)</label>
        <input type="text" id="edit-email" placeholder="bv. info@klant.be ; aankoop@klant.be" oninput="autoUpdateGreeting()">
      </div>
      <div class="form-group" style="grid-column: span 2;">
        <label>Exacte Aanspreking bovenaan de mail (gebruik / voor nieuwe regel)</label>
        <input type="text" id="edit-aanspreking" placeholder="bv. Goedemiddag Mario, / Goedemiddag Anja,">
      </div>
      <div class="form-group">
        <label>Taal (NL / FR)</label>
        <select id="edit-taal" onchange="autoUpdateGreeting()">
          <option value="NL">Nederlands (NL)</option>
          <option value="FR">Frans (FR)</option>
        </select>
      </div>
      <div class="form-group">
        <label>% Korting RP / RP Verpakt / SP (bv. 8 of -6)</label>
        <input type="number" step="0.01" id="edit-rp">
      </div>
      <div class="form-group">
        <label>% Korting VPI &amp; VPZ (bv. 8 of -6)</label>
        <input type="number" step="0.01" id="edit-vpi">
      </div>
      <div class="form-group">
        <label>% Korting VDM Band (Volle Pallet)</label>
        <input type="number" step="0.5" id="edit-band-vp">
      </div>
      <div class="form-group">
        <label>% Korting Poorten EP/DP/MAGNELUS (&lt; 10 stuks)</label>
        <input type="number" step="0.1" id="edit-ep1">
      </div>
      <div class="form-group">
        <label>% Korting Poorten EP/DP (&ge; 10 stuks)</label>
        <input type="number" step="0.1" id="edit-ep10">
      </div>
      <div class="form-group">
        <label>MEHA Prijskolom</label>
        <select id="edit-meha">
          <option value="STANDAARD">Standaard MEHA Prijzen</option>
          <option value="LENAERS">Speciale kolom LENAERS</option>
          <option value="LMDP">Speciale kolom LM - DE PRIL</option>
        </select>
      </div>
      <div class="form-group">
        <label>TO DO VERKOOP (Sales-notitie)</label>
        <input type="text" id="edit-todo" placeholder="bv. Terug benaderen voor VDM-poorten">
      </div>
    </div>

    <div style="margin-bottom:14px; display:flex; gap:16px; flex-wrap:wrap; font-size:13px; color:var(--text-primary);">
      <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="edit-toebeh-pal"> Toebehoren Palletprijzen tonen</label>
      <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="edit-spec-vpu"> Speciale VPU-tabel gebruiken</label>
      <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="edit-ral7016"> Geen meerkost voor RAL 7016</label>
      <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="edit-actief"> Actieve klant</label>
    </div>

    <div class="modal-section-title" style="margin-top:8px;">Actieve tabbladen voor deze klant (automatisch hernummerd op 'WELKOM')</div>
    <div class="tabs-grid" id="edit-tabs-container"></div>

    <div style="display:flex; justify-content:flex-end; gap:10px;">
      <button class="btn-secondary" onclick="closeModal()">Annuleren</button>
      <button class="btn-primary" onclick="saveCustomer()"><svg class="ico"><use href="#ico-save"/></svg> Opslaan &amp; Prijslijst + Mail Genereren</button>
    </div>
  </div>
</div>

<!-- Modal 2: Markdown Mail Template Editor & Live Preview -->
<div class="modal-backdrop" id="tpl-modal">
  <div class="modal" style="max-width:1120px;">
    <div class="modal-head">
      <h2><svg class="ico ico-lg"><use href="#ico-mail"/></svg> Markdown E-mail Templates</h2>
      <button class="btn-secondary btn-sm" onclick="closeTemplateModal()"><svg class="ico"><use href="#ico-x"/></svg> Sluiten</button>
    </div>

    <input type="hidden" id="tpl-filename">
    <div style="display:flex; gap:12px; align-items:end; margin-bottom:12px; flex-wrap:wrap;">
      <div class="form-group" style="flex:1; min-width:240px;">
        <label>Selecteer bestaande template</label>
        <select id="tpl-select" onchange="loadSelectedTemplateIntoEditor()"></select>
      </div>
      <div class="form-group" style="flex:1; min-width:220px;">
        <label>Templatenaam</label>
        <input type="text" id="tpl-naam" placeholder="bv. Najaarsactie">
      </div>
      <div class="form-group" style="width:90px;">
        <label>Taal</label>
        <select id="tpl-taal">
          <option value="NL">NL</option>
          <option value="FR">FR</option>
        </select>
      </div>
      <button class="btn-secondary" onclick="newBlankTemplate()"><svg class="ico"><use href="#ico-plus"/></svg> Nieuwe Template</button>
    </div>

    <div class="form-group" style="margin-bottom:12px;">
      <label>E-mail Onderwerp (Subject)</label>
      <input type="text" id="tpl-onderwerp" oninput="updateLiveMailPreview()">
    </div>

    <div class="modal-inset" style="display:flex; align-items:center; justify-content:space-between; gap:12px; flex-wrap:wrap; padding:12px 14px;">
      <div style="display:flex; align-items:center; gap:12px;">
        <img id="tpl-logo-thumb" src="/assets/active_mail_logo" alt="Mail afbeelding" style="height:44px; max-width:140px; object-fit:contain; background:#fff; border:1px solid var(--border-subtle); border-radius:7px; padding:3px;">
        <div>
          <div style="font-size:12.5px; font-weight:700; color:var(--text-primary); display:flex; align-items:center; gap:6px;"><svg class="ico"><use href="#ico-image"/></svg> Afbeelding in Mail-template / Handtekening</div>
          <div id="tpl-logo-status" style="font-size:11.5px; color:var(--text-muted);">Standaard logo (vdm_logo.png)</div>
        </div>
      </div>
      <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
        <label style="font-size:12px; color:var(--text-secondary); display:flex; align-items:center; gap:5px;">
          Breedte:
          <input type="number" id="tpl-logo-width" min="60" max="800" step="5" value="215" style="width:70px; height:32px; padding:4px 6px; font-size:12px;" onchange="saveMailLogoWidth()" oninput="updateLiveMailPreview()">
          <span>px</span>
        </label>
        <input type="file" id="tpl-logo-input" accept="image/png,image/jpeg,image/gif,image/webp,.png,.jpg,.jpeg,.gif,.webp" style="display:none;" onchange="uploadMailLogo(this)">
        <button type="button" class="btn-secondary btn-sm" onclick="document.getElementById('tpl-logo-input').click()"><svg class="ico"><use href="#ico-image"/></svg> Andere afbeelding</button>
        <button type="button" id="tpl-logo-reset-btn" class="btn-danger-soft btn-sm" style="display:none;" onclick="resetMailLogo()"><svg class="ico"><use href="#ico-refresh"/></svg> Standaard logo</button>
      </div>
    </div>

    <div style="font-size:12px; color:var(--text-muted); margin-bottom:10px;">
      <strong style="color:var(--text-secondary);">Klik om variabele in te voegen:</strong>
      <span class="var-chip" onclick="insertVar('{{aanspreking}}')">{{aanspreking}}</span>
      <span class="var-chip" onclick="insertVar('{{klantnaam}}')">{{klantnaam}}</span>
      <span class="var-chip" onclick="insertVar('{{contactpersoon}}')">{{contactpersoon}}</span>
      <span class="var-chip" onclick="insertVar('{{ingangsdatum_lang}}')">{{ingangsdatum_lang}}</span>
      <span class="var-chip" onclick="insertVar('{{ingangsdatum_kort}}')">{{ingangsdatum_kort}}</span>
      <span class="var-chip" onclick="insertVar('{{bijlage_naam}}')">{{bijlage_naam}}</span>
      <span class="var-chip" onclick="insertVar('{{handtekening}}')">{{handtekening}}</span>
      <span class="var-chip" onclick="insertVar('{{afbeelding}}')">{{afbeelding}}</span>
    </div>

    <div class="tpl-split">
      <div>
        <div style="font-size:11.5px; font-weight:700; text-transform:uppercase; letter-spacing:var(--tracking-wide); color:var(--text-muted); margin-bottom:6px;">Markdown Brontekst</div>
        <textarea id="tpl-body" rows="16" style="width:100%; font-family:var(--font-mono); font-size:12.5px; line-height:1.55;" oninput="updateLiveMailPreview()"></textarea>
      </div>
      <div>
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:6px;">
          <span style="font-size:11.5px; font-weight:700; text-transform:uppercase; letter-spacing:var(--tracking-wide); color:var(--text-muted);">Live Voorbeeld voor Klant</span>
          <select id="preview-customer-select" style="height:30px; padding:2px 8px; font-size:12px;" onchange="updateLiveMailPreview()"></select>
        </div>
        <div class="preview-pane">
          <div style="border-bottom:1px solid #e5e7eb; padding-bottom:8px; margin-bottom:10px; font-size:12px; color:#4b5563;">
            <div><strong>Onderwerp:</strong> <span id="prev-subj"></span></div>
            <div><strong>Bijlage:</strong> <code id="prev-att" style="background:#f3f4f6;color:#1d2129;"></code></div>
          </div>
          <div id="prev-html"></div>
        </div>
      </div>
    </div>

    <div style="display:flex; justify-content:flex-end; gap:10px; margin-top:16px;">
      <button class="btn-secondary" onclick="closeTemplateModal()">Sluiten</button>
      <button class="btn-primary" onclick="saveTemplateFromEditor()"><svg class="ico"><use href="#ico-save"/></svg> Template Opslaan</button>
    </div>
  </div>
</div>

<div id="toast"></div>

<script>
let CUSTOMERS = [];
let ALL_TABS = [];
let SETTINGS = {};
let TEMPLATES = [];
let DATE_VARS = {};
let FILES_STATUS = {};
let MAIL_LOGO = { is_custom: false, filename: 'vdm_logo.png', width: 215 };

function icoSvg(name, cls) {
  return `<svg class="ico${cls ? ' ' + cls : ''}"><use href="#ico-${name}"/></svg>`;
}

function toggleTheme() {
  const root = document.documentElement;
  const next = root.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
  root.setAttribute('data-theme', next);
  try { localStorage.setItem('vdm_theme', next); } catch (e) {}
}

async function init() {
  const res = await fetch('/api/customers');
  const data = await res.json();
  CUSTOMERS = data.customers;
  ALL_TABS = data.all_tabs;
  SETTINGS = data.settings;
  TEMPLATES = data.templates;
  DATE_VARS = data.date_vars;
  FILES_STATUS = data.files_status || {};
  MAIL_LOGO = data.mail_logo || { is_custom: false, filename: 'vdm_logo.png', width: 215 };

  if (data.just_updated && data.just_updated.length > 0) {
    const b = document.getElementById('update-banner');
    document.getElementById('update-files-txt').textContent = data.just_updated.join(', ');
    b.style.display = 'block';
    showToast(`✨ Software automatisch bijgewerkt naar v__APP_VERSION__!`);
  }

  renderFilesStatus();
  populateCampaignControls();
  updateStats();
  renderTable();
  updateHubSummary();
}

function renderFilesStatus() {
  const nlEl = document.getElementById('status-bron-nl');
  const cfgEl = document.getElementById('status-master-cfg');
  const frEl = document.getElementById('status-bron-fr');
  const box = document.getElementById('missing-files-box');
  const closeBtn = document.getElementById('btn-close-files-box');
  const titleEl = document.getElementById('files-box-title');

  const pf = FILES_STATUS.preflight || { sheet_count: 0, error_cells: [], nog_aanmaken_count: 0 };
  const sheetSuffix = pf.sheet_count ? ` · ${pf.sheet_count} tabbladen` : '';

  nlEl.innerHTML = FILES_STATUS.has_bron_nl
    ? `<span style="color:var(--status-success);">${icoSvg('check')} Aanwezig (${FILES_STATUS.bron_nl_name}${sheetSuffix})</span>`
    : `<span style="color:var(--status-danger);">${icoSvg('alert')} Ontbreekt — plaats in confidential/ of upload hieronder</span>`;

  cfgEl.innerHTML = FILES_STATUS.has_master_config
    ? `<span style="color:var(--status-success);">${icoSvg('check')} Aanwezig (${FILES_STATUS.master_config_name || '5-tab ingeladen'})</span>`
    : `<span style="color:var(--status-danger);">${icoSvg('alert')} Ontbreekt — plaats in confidential/ of upload hieronder</span>`;

  frEl.innerHTML = FILES_STATUS.has_bron_fr
    ? `<span style="color:var(--status-success);">${icoSvg('check')} Aanwezig (${FILES_STATUS.bron_fr_name})</span>`
    : `<span style="color:var(--text-muted);">${icoSvg('info')} Nog niet geladen (gebruikt voorlopig NL bronfile)</span>`;

  const subTxt = FILES_STATUS.has_bron_nl ? `Bronfile: ${FILES_STATUS.bron_nl_name}${sheetSuffix}` : 'Bronfile ontbreekt';
  document.getElementById('header-sub').textContent = subTxt;

  const pfBanner = document.getElementById('bron-preflight-banner');
  if (pfBanner) {
    const msgs = [];
    if (pf.error_cells && pf.error_cells.length > 0) {
      const items = pf.error_cells.slice(0, 4).map(e => `${e.sheet}: ${escapeHtml(e.omschrijving || e.cell)}`).join(', ');
      msgs.push(`<strong>${pf.error_cells.length} oningevulde bronprijs-cel(len)</strong> (${items}) — worden in klantlijsten veilig omgezet naar <em>"Op aanvraag"</em>.`);
    }
    if (pf.nog_aanmaken_count > 0) {
      msgs.push(`<strong>${pf.nog_aanmaken_count} nieuwe artikelen</strong> staan in de bronfile nog op <em>"Nog aanmaken"</em> (automatisch gebundeld op tabblad 4 van de Dynamics F&amp;O-export).`);
    }
    if (FILES_STATUS.has_bron_nl && msgs.length > 0) {
      pfBanner.innerHTML = `${icoSvg('info')} <span>${msgs.join(' &nbsp;•&nbsp; ')}</span>`;
      pfBanner.style.display = 'flex';
      pfBanner.style.alignItems = 'center';
      pfBanner.style.gap = '8px';
    } else {
      pfBanner.style.display = 'none';
    }
  }

  const genAllBtn = document.getElementById('btn-gen-all');
  if (!FILES_STATUS.ready) {
    box.style.display = 'block';
    box.className = 'alert-panel is-error';
    titleEl.innerHTML = `${icoSvg('alert')} Actie vereist: Gevoelige Bronbestanden Ontbreken`;
    closeBtn.style.display = 'none';
    if (genAllBtn) {
      genAllBtn.disabled = false;
      genAllBtn.title = 'Upload eerst de ontbrekende bronbestanden in confidential/';
    }
  } else {
    box.className = 'alert-panel is-neutral';
    titleEl.innerHTML = `${icoSvg('folder')} Bronbestanden &amp; Master Klantenconfig Beheren / Vervangen`;
    closeBtn.style.display = 'inline-flex';
    if (genAllBtn) {
      genAllBtn.disabled = false;
      genAllBtn.title = 'Genereer alle actieve prijslijsten & Outlook .eml mails';
    }
  }
}

function toggleFilesBox(show) {
  document.getElementById('missing-files-box').style.display = show ? 'block' : 'none';
}

function uploadSensitiveFile(inputEl, fileType) {
  const file = inputEl.files[0];
  if (!file) return;
  const reader = new FileReader();
  showToast(`⏳ Bezig met inladen van ${file.name}...`);
  reader.onload = async function(e) {
    const base64Data = e.target.result.split(',')[1];
    const res = await fetch('/api/upload_file', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({
        file_type: fileType,
        filename: file.name,
        content_base64: base64Data
      })
    });
    const out = await res.json();
    if (out.ok) {
      showToast(`✅ ${out.message}`);
      await init();
    } else {
      showToast(`❌ Fout: ${out.error}`);
    }
  };
  reader.readAsDataURL(file);
}

let _toastTimer = null;

function showToast(msg, isError = false, opts = {}) {
  const t = document.getElementById('toast');
  if (!t) return;
  if (_toastTimer) {
    clearTimeout(_toastTimer);
    _toastTimer = null;
  }
  t.innerHTML = '';
  t.classList.toggle('is-error', Boolean(isError));
  t.classList.toggle('is-success', !isError && Boolean(opts && opts.success));

  const span = document.createElement('span');
  span.textContent = msg;
  t.appendChild(span);

  if (opts && opts.openFolder) {
    const act = document.createElement('button');
    act.type = 'button';
    act.className = 'toast-action-btn';
    act.textContent = 'Open map';
    act.onclick = () => openOutputFolder();
    t.appendChild(act);
  }

  t.style.display = 'flex';
  if (!opts || !opts.persist) {
    const duration = (opts && opts.duration) || (isError ? 8000 : ((opts && opts.openFolder) ? 7000 : 4500));
    _toastTimer = setTimeout(() => {
      t.style.display = 'none';
      _toastTimer = null;
    }, duration);
  }
}

async function postJsonSafe(url, payload) {
  let res;
  const fetchOpts = { method: 'POST' };
  if (payload !== undefined) {
    fetchOpts.headers = { 'Content-Type': 'application/json' };
    fetchOpts.body = JSON.stringify(payload);
  }
  try {
    res = await fetch(url, fetchOpts);
  } catch (e) {
    throw new Error('Geen verbinding met de lokale VDM Studio-server. Controleer of het opstartvenster nog open staat.');
  }
  const text = await res.text();
  let data = null;
  if (text) {
    try { data = JSON.parse(text); } catch (e) { data = null; }
  }
  if (!res.ok || (data && data.ok === false)) {
    throw new Error((data && data.error) || ('Serverfout (HTTP ' + res.status + ')'));
  }
  return data || {};
}

function ensureFilesReadyOrWarn() {
  if (FILES_STATUS && FILES_STATUS.ready) return true;
  if (typeof switchModule === 'function') switchModule('prijslijsten');
  toggleFilesBox(true);
  const box = document.getElementById('missing-files-box');
  if (box) box.scrollIntoView({ behavior: 'smooth', block: 'nearest' });

  const missing = [];
  if (!FILES_STATUS || !FILES_STATUS.has_bron_nl) missing.push('NL Prijsberekening Bronfile');
  if (!FILES_STATUS || !FILES_STATUS.has_master_config) missing.push('Master Klantenconfig');
  const label = missing.length ? missing.join(' + ') : 'verplichte bronbestanden';
  showToast(`❌ Kan niet genereren: ${label} ontbreekt in confidential/. Upload het bestand hierboven.`, true);
  return false;
}

function populateCampaignControls() {
  document.getElementById('camp-date').value = SETTINGS.ingangsdatum_iso || '2026-06-01';
  const nlSel = document.getElementById('camp-tpl-nl');
  const frSel = document.getElementById('camp-tpl-fr');

  nlSel.innerHTML = TEMPLATES.map(t =>
    `<option value="${t.filename}" ${t.filename === SETTINGS.template_nl ? 'selected' : ''}>${t.naam}</option>`
  ).join('');
  frSel.innerHTML = TEMPLATES.map(t =>
    `<option value="${t.filename}" ${t.filename === SETTINGS.template_fr ? 'selected' : ''}>${t.naam}</option>`
  ).join('');

  document.getElementById('stat-tpls').textContent = `${TEMPLATES.length} Templates`;
  document.getElementById('date-vars-preview').innerHTML =
    `Actieve variabelen: <code>{{ingangsdatum_lang}}</code> = <strong>${DATE_VARS.ingangsdatum_lang_nl}</strong> (FR: <strong>${DATE_VARS.ingangsdatum_lang_fr}</strong>) • ` +
    `<code>{{ingangsdatum_kort}}</code> = <strong>${DATE_VARS.ingangsdatum_kort}</strong> • ` +
    `Excel &amp; Dynamics F&amp;O datum = <strong>${DATE_VARS.ingangsdatum_ddmmyyyy}</strong> (Bestandscode: <code>${DATE_VARS.datum_code}</code>)`;
}

async function saveCampaignSettings() {
  SETTINGS.ingangsdatum_iso = document.getElementById('camp-date').value;
  SETTINGS.template_nl = document.getElementById('camp-tpl-nl').value;
  SETTINGS.template_fr = document.getElementById('camp-tpl-fr').value;
  const res = await fetch('/api/save_settings', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify(SETTINGS)
  });
  const out = await res.json();
  DATE_VARS = out.date_vars;
  populateCampaignControls();
  updateHubSummary();
  showToast(`✅ Prijsronde-instellingen bijgewerkt (Vanaf ${DATE_VARS.ingangsdatum_ddmmyyyy})`);
}

function updateStats() {
  const active = CUSTOMERS.filter(c => c.actief);
  const rood = active.filter(c => c.groep === 'STANDAARD_ROOD').length;
  const blauw = active.filter(c => c.groep === 'CATEGORIE_BLAUW').length;
  const spec = active.filter(c => c.groep === 'SPECIALS').length;
  document.getElementById('stat-active').textContent = active.length;
  document.getElementById('stat-breakdown').textContent = `${rood} Rood • ${blauw} Blauw • ${spec} Specials`;
  updateHubSummary();
}

function groupBadge(grp) {
  if (grp === 'STANDAARD_ROOD') return '<span class="badge badge-rood">Standaard Rood</span>';
  if (grp === 'CATEGORIE_BLAUW') return '<span class="badge badge-blauw">Blauw (-6%)</span>';
  if (grp === 'SPECIALS') return '<span class="badge badge-special">Specials</span>';
  return `<span class="badge badge-inactief">${grp}</span>`;
}

function renderTable() {
  const q = document.getElementById('search-input').value.toLowerCase().trim();
  const gf = document.getElementById('group-filter').value;
  const lf = document.getElementById('lang-filter').value;

  const filtered = CUSTOMERS.filter(c => {
    if (gf === 'ACTIEF' && !c.actief) return false;
    if (gf === 'STANDAARD_ROOD' && c.groep !== 'STANDAARD_ROOD') return false;
    if (gf === 'CATEGORIE_BLAUW' && c.groep !== 'CATEGORIE_BLAUW') return false;
    if (gf === 'SPECIALS' && c.groep !== 'SPECIALS') return false;
    if (gf === 'INACTIEF' && c.actief) return false;
    if (lf !== 'ALL' && c.taal !== lf) return false;
    if (q) {
      const hay = `${c.klantnaam} ${c.klantnr} ${c.contactpersoon || ''} ${c.aanspreking || ''} ${c.todo_verkoop || ''} ${c.opmerking || ''} ${c.email || ''}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  const tbody = document.getElementById('customers-tbody');
  tbody.innerHTML = filtered.map(c => {
    const rpPct = (c.korting_rp * 100).toFixed(2).replace('.00', '') + '%';
    const bandTxt = c.band_op_aanvraag ? 'Op aanvr.' : (
      c.korting_band_stuk > 0
        ? `(1)${(c.korting_band_stuk*100).toFixed(0)}% / (VP)${(c.korting_band_pallet*100).toFixed(0)}%`
        : `(VP) ${(c.korting_band_pallet*100).toFixed(0)}%`
    );
    const epTxt = (c.korting_ep_lt10 > 0 || c.korting_ep_ge10 > 0)
      ? `${(c.korting_ep_lt10*100).toFixed(1).replace('.0','')}% / ${(c.korting_ep_ge10*100).toFixed(1).replace('.0','')}%`
      : '-';

    let flags = [];
    const tabsSet = new Set(c.tabbladen || []);
    if (c.toebeh_palletprijzen) flags.push('<span class="flag-pill">Toebeh. Pallet</span>');
    if (c.special_vpu) flags.push('<span class="flag-pill">Spec. VPU</span>');
    if (c.meha_mode !== 'STANDAARD') flags.push(`<span class="flag-pill">MEHA ${c.meha_mode}</span>`);
    if (c.pk_apart || tabsSet.has('PK')) flags.push('<span class="flag-pill">PK/PP/Sloten</span>');
    if (tabsSet.has('RP PRES')) flags.push('<span class="flag-pill">RP PRES</span>');
    if (tabsSet.has('RP VP 1')) flags.push('<span class="flag-pill">RP VP 1</span>');
    if (tabsSet.has('VPB')) flags.push('<span class="flag-pill">VPB</span>');
    if (tabsSet.has('RP SCHETS')) flags.push('<span class="flag-pill">RP SCHETS</span>');
    if (c.geen_meerkost_7016) flags.push('<span class="flag-pill flag-ok">7016 = 9005</span>');
    const todoTxt = (c.todo_verkoop || c.opmerking || '').trim();
    if (todoTxt) flags.push(`<div style="font-size:11.5px;color:var(--status-warning, #b45309);font-weight:600;margin-top:3px;">TO DO: ${escapeHtml(todoTxt)}</div>`);

    const aansprPreview = (c.aanspreking || '').replace(/\n/g, ' • ');

    return `<tr>
      <td class="td-mono" style="white-space:nowrap;">${c.klantnr || '-'}</td>
      <td>
        <strong>${c.klantnaam}</strong>
        <div class="td-greeting" title="${escapeHtml(aansprPreview)}">${icoSvg('mail')} <span>${aansprPreview}</span></div>
      </td>
      <td>${groupBadge(c.groep)}</td>
      <td><span class="badge ${c.taal === 'FR' ? 'badge-fr' : 'badge-nl'}">${c.taal}</span></td>
      <td class="td-num" style="white-space:nowrap;color:${c.korting_rp < 0 ? 'var(--status-danger)' : 'var(--text-primary)'};">${rpPct}</td>
      <td class="tabular" style="white-space:nowrap;">${bandTxt}</td>
      <td class="td-num" style="white-space:nowrap;">${epTxt}</td>
      <td style="max-width:210px;">${flags.join(' ') || '<span style="color:var(--text-muted);">Standaard</span>'}</td>
      <td class="tabular" style="white-space:nowrap;"><strong>${c.tabbladen.length}</strong> bladen</td>
      <td style="text-align:right;white-space:nowrap;">
        <button class="btn-secondary btn-sm" onclick="openEditModal('${c.id}')" title="Voorwaarden &amp; aanspreking bewerken">${icoSvg('sliders')} Bewerk</button>
        <button class="btn-primary btn-sm" onclick="generateSingle('${c.id}', this)">${icoSvg('zap')} Genereer</button>
      </td>
    </tr>`;
  }).join('');
}

function extractFirstNameJs(personName, rawEmail) {
  const clean = (personName || '').replace(/\s+/g, ' ').trim();
  if (!clean) return '';
  const up = clean.toUpperCase();
  if (up === 'LUX DANI') return 'Dani';
  if (up === 'SMEKENS GLENN') return 'Glenn';
  const tokens = clean.split(' ');
  if (tokens.length === 1) return tokens[0];
  if (tokens.length === 2 && rawEmail) {
    const t0 = tokens[0].toLowerCase().replace(/[^a-z0-9]/g, '');
    const t1 = tokens[1].toLowerCase().replace(/[^a-z0-9]/g, '');
    const locals = rawEmail.split(/[;,]+/).map(e => (e.split('@')[0] || '').toLowerCase().replace(/[^a-z0-9]/g, '')).filter(Boolean);
    if (t1.length >= 3 && locals.some(lp => lp.startsWith(t1)) && !locals.some(lp => lp.startsWith(t0))) {
      return tokens[1];
    }
  }
  return tokens[0];
}

function autoUpdateGreeting() {
  const contact = document.getElementById('edit-contact').value.trim();
  const rawEmail = (document.getElementById('edit-email').value || '').trim();
  const klantnaam = document.getElementById('edit-klantnaam').value.trim().replace(/\s*\((?:SPECIALS|STANDAARD_ROOD|CATEGORIE_BLAUW|INACTIEF|SPORADISCH|STOPGEZET)\)\s*$/, '');
  const lang = document.getElementById('edit-taal').value;
  if (contact) {
    const parts = contact.split(/[;,&/]|\s+en\s+|\s+et\s+/i).map(s => extractFirstNameJs(s, rawEmail)).filter(Boolean);
    const prefix = lang === 'FR' ? 'Bonjour' : 'Goedemiddag';
    document.getElementById('edit-aanspreking').value = parts.map(p => `${prefix} ${p},`).join(' / ');
  } else {
    document.getElementById('edit-aanspreking').value = lang === 'FR'
      ? `Bonjour l'équipe de ${klantnaam},`
      : `Beste team van ${klantnaam},`;
  }
}

function openEditModal(id) {
  const c = CUSTOMERS.find(x => x.id === id);
  if (!c) return;
  document.getElementById('edit-id').value = c.id;
  document.getElementById('modal-title').textContent = `Voorwaarden & Aanspreking: ${c.klantnaam}`;
  document.getElementById('edit-klantnaam').value = c.klantnaam;
  document.getElementById('edit-klantnr').value = c.klantnr;
  document.getElementById('edit-contact').value = c.contactpersoon || '';
  document.getElementById('edit-email').value = c.email || '';
  document.getElementById('edit-aanspreking').value = (c.aanspreking || '').replace(/\n/g, ' / ');
  document.getElementById('edit-taal').value = c.taal;
  document.getElementById('edit-rp').value = +(c.korting_rp * 100).toFixed(2);
  document.getElementById('edit-vpi').value = +((c.korting_vpi || 0) * 100).toFixed(2);
  document.getElementById('edit-ep1').value = +(c.korting_ep_lt10 * 100).toFixed(2);
  document.getElementById('edit-ep10').value = +(c.korting_ep_ge10 * 100).toFixed(2);
  document.getElementById('edit-band-vp').value = +(c.korting_band_pallet * 100).toFixed(2);
  document.getElementById('edit-meha').value = c.meha_mode;
  document.getElementById('edit-todo').value = c.todo_verkoop || c.opmerking || '';
  document.getElementById('edit-toebeh-pal').checked = c.toebeh_palletprijzen;
  document.getElementById('edit-spec-vpu').checked = c.special_vpu;
  document.getElementById('edit-ral7016').checked = c.geen_meerkost_7016;
  document.getElementById('edit-actief').checked = c.actief;

  const tabsCont = document.getElementById('edit-tabs-container');
  tabsCont.innerHTML = ALL_TABS.map(t => {
    const checked = c.tabbladen.includes(t.code) ? 'checked' : '';
    return `<label title="${escapeHtml(t.label)}"><input type="checkbox" class="tab-chk" value="${t.code}" ${checked}> <strong>${t.code}</strong></label>`;
  }).join('');

  document.getElementById('edit-modal').classList.add('open');
}

function closeModal() {
  document.getElementById('edit-modal').classList.remove('open');
}

async function saveCustomer() {
  const id = document.getElementById('edit-id').value;
  const c = CUSTOMERS.find(x => x.id === id);
  if (!c) return;
  c.klantnaam = document.getElementById('edit-klantnaam').value.trim();
  c.klantnr = document.getElementById('edit-klantnr').value.trim();
  c.contactpersoon = document.getElementById('edit-contact').value.trim();
  c.email = document.getElementById('edit-email').value.trim();
  c.aanspreking = document.getElementById('edit-aanspreking').value.split('/').map(s => s.trim()).join('\n');
  c.taal = document.getElementById('edit-taal').value;
  c.korting_rp = parseFloat(document.getElementById('edit-rp').value || '0') / 100.0;
  c.korting_vpi = parseFloat(document.getElementById('edit-vpi').value || '0') / 100.0;
  c.korting_ep_lt10 = parseFloat(document.getElementById('edit-ep1').value || '0') / 100.0;
  c.korting_ep_ge10 = parseFloat(document.getElementById('edit-ep10').value || '0') / 100.0;
  c.korting_band_pallet = parseFloat(document.getElementById('edit-band-vp').value || '0') / 100.0;
  c.meha_mode = document.getElementById('edit-meha').value;
  const todoVal = document.getElementById('edit-todo').value.trim();
  c.todo_verkoop = todoVal;
  c.opmerking = todoVal;
  c.toebeh_palletprijzen = document.getElementById('edit-toebeh-pal').checked;
  c.special_vpu = document.getElementById('edit-spec-vpu').checked;
  c.geen_meerkost_7016 = document.getElementById('edit-ral7016').checked;
  c.actief = document.getElementById('edit-actief').checked;
  c.tabbladen = Array.from(document.querySelectorAll('.tab-chk:checked')).map(el => el.value);
  c.pk_apart = c.tabbladen.some(t => ['PK', 'PK DS', 'PP SETS', 'SLOTEN'].includes(t));

  closeModal();
  updateStats();
  renderTable();
  if (!ensureFilesReadyOrWarn()) return;
  showToast('⏳ Opslaan & prijslijst genereren...', false, { persist: true });
  try {
    const out = await postJsonSafe('/api/save_and_generate', c);
    showToast(`✅ Opgeslagen & gegenereerd: ${out.xlsx_file} + ${out.eml_file}`, false, { success: true, openFolder: true });
  } catch (err) {
    showToast('❌ Opslaan/genereren mislukt: ' + err.message, true);
  }
}

/* Markdown Template Editor functies */
function openTemplateModal() {
  const sel = document.getElementById('tpl-select');
  sel.innerHTML = TEMPLATES.map(t => `<option value="${t.filename}">[${t.taal}] ${t.naam}</option>`).join('');

  const custSel = document.getElementById('preview-customer-select');
  const activeCusts = CUSTOMERS.filter(c => c.actief);
  custSel.innerHTML = activeCusts.map(c =>
    `<option value="${c.id}" ${c.klantnaam.includes('ANMABETON') ? 'selected' : ''}>${c.klantnaam} (${c.taal})</option>`
  ).join('');

  renderMailLogoControls();
  loadSelectedTemplateIntoEditor();
  document.getElementById('tpl-modal').classList.add('open');
}

function renderMailLogoControls() {
  const thumb = document.getElementById('tpl-logo-thumb');
  const statusEl = document.getElementById('tpl-logo-status');
  const widthInput = document.getElementById('tpl-logo-width');
  const resetBtn = document.getElementById('tpl-logo-reset-btn');
  if (!thumb) return;
  thumb.src = `/assets/active_mail_logo?t=${Date.now()}`;
  widthInput.value = MAIL_LOGO.width || 215;
  if (MAIL_LOGO.is_custom) {
    const cleanName = (MAIL_LOGO.filename || '').replace(/^mail_logo_/, '');
    statusEl.textContent = `Aangepaste afbeelding actief: ${cleanName}`;
    statusEl.style.color = 'var(--status-success)';
    statusEl.style.fontWeight = '600';
    resetBtn.style.display = 'inline-flex';
  } else {
    statusEl.textContent = 'Standaard Vandermaesen logo (vdm_logo.png)';
    statusEl.style.color = 'var(--text-muted)';
    statusEl.style.fontWeight = '400';
    resetBtn.style.display = 'none';
  }
}

async function uploadMailLogo(input) {
  const file = input.files && input.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = async function(e) {
    const b64 = e.target.result.split(',')[1];
    const widthVal = parseInt(document.getElementById('tpl-logo-width').value, 10) || 215;
    showToast(`⏳ Afbeelding "${file.name}" uploaden...`);
    const res = await fetch('/api/upload_logo', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ filename: file.name, content_base64: b64, width: widthVal })
    });
    const out = await res.json();
    input.value = '';
    if (!out.ok) {
      showToast(`❌ ${out.error || 'Upload mislukt'}`);
      return;
    }
    MAIL_LOGO = out.mail_logo;
    SETTINGS = out.settings;
    renderMailLogoControls();
    updateLiveMailPreview();
    showToast(`✅ Nieuwe mail-afbeelding actief: ${file.name}`);
  };
  reader.readAsDataURL(file);
}

async function saveMailLogoWidth() {
  const w = Math.max(60, Math.min(800, parseInt(document.getElementById('tpl-logo-width').value, 10) || 215));
  document.getElementById('tpl-logo-width').value = w;
  MAIL_LOGO.width = w;
  SETTINGS.mail_logo_width = w;
  await fetch('/api/save_logo_width', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({ width: w })
  });
  updateLiveMailPreview();
  showToast(`✅ Afbeeldingsbreedte opgeslagen (${w} px)`);
}

async function resetMailLogo() {
  const res = await fetch('/api/reset_logo', { method: 'POST' });
  const out = await res.json();
  if (out.ok) {
    MAIL_LOGO = out.mail_logo;
    SETTINGS = out.settings;
    renderMailLogoControls();
    updateLiveMailPreview();
    showToast('↩️ Standaard Vandermaesen logo hersteld!');
  }
}

function closeTemplateModal() {
  document.getElementById('tpl-modal').classList.remove('open');
}

function loadSelectedTemplateIntoEditor() {
  const fn = document.getElementById('tpl-select').value;
  const tpl = TEMPLATES.find(t => t.filename === fn) || TEMPLATES[0];
  if (!tpl) return;
  document.getElementById('tpl-filename').value = tpl.filename;
  document.getElementById('tpl-naam').value = tpl.naam;
  document.getElementById('tpl-taal').value = tpl.taal;
  document.getElementById('tpl-onderwerp').value = tpl.onderwerp;
  document.getElementById('tpl-body').value = tpl.body;
  updateLiveMailPreview();
}

function newBlankTemplate() {
  document.getElementById('tpl-filename').value = '';
  document.getElementById('tpl-naam').value = 'Nieuwe Mailtemplate';
  document.getElementById('tpl-taal').value = 'NL';
  document.getElementById('tpl-onderwerp').value = 'Prijslijst vanaf {{ingangsdatum_kort}} - {{klantnaam}}';
  document.getElementById('tpl-body').value = `{{aanspreking}}\n\nHierbij bezorgen wij u onze nieuwe prijslijst, geldig vanaf **{{ingangsdatum_lang}}**.\n\n- **Bijlage:** \`{{bijlage_naam}}\`\n\n{{handtekening}}`;
  document.getElementById('tpl-naam').focus();
  updateLiveMailPreview();
}

function insertVar(varText) {
  const ta = document.getElementById('tpl-body');
  const start = ta.selectionStart;
  const end = ta.selectionEnd;
  ta.value = ta.value.substring(0, start) + varText + ta.value.substring(end);
  ta.focus();
  ta.selectionStart = ta.selectionEnd = start + varText.length;
  updateLiveMailPreview();
}

async function updateLiveMailPreview() {
  const cid = document.getElementById('preview-customer-select').value;
  const onderwerp = document.getElementById('tpl-onderwerp').value;
  const body = document.getElementById('tpl-body').value;
  const taal = document.getElementById('tpl-taal').value;
  const logoW = parseInt(document.getElementById('tpl-logo-width').value, 10) || MAIL_LOGO.width || 215;
  const rawMd = `---\nnaam: Preview\ntaal: ${taal}\nonderwerp: ${onderwerp}\n---\n${body}`;

  const res = await fetch('/api/preview_mail', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({ customer_id: cid, raw_markdown: rawMd, logo_width: logoW })
  });
  const out = await res.json();
  document.getElementById('prev-subj').textContent = out.subject;
  document.getElementById('prev-att').textContent = out.attachment;
  document.getElementById('prev-html').innerHTML = out.html;
}

async function saveTemplateFromEditor() {
  const payload = {
    filename: document.getElementById('tpl-filename').value.trim(),
    naam: document.getElementById('tpl-naam').value.trim(),
    taal: document.getElementById('tpl-taal').value,
    onderwerp: document.getElementById('tpl-onderwerp').value.trim(),
    body: document.getElementById('tpl-body').value
  };
  const res = await fetch('/api/save_template', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify(payload)
  });
  const out = await res.json();
  TEMPLATES = out.templates;
  populateCampaignControls();
  document.getElementById('tpl-filename').value = out.saved;
  document.getElementById('tpl-select').innerHTML = TEMPLATES.map(t =>
    `<option value="${t.filename}" ${t.filename === out.saved ? 'selected' : ''}>[${t.taal}] ${t.naam}</option>`
  ).join('');
  showToast(`✅ Markdown template opgeslagen: ${payload.naam}`);
}

async function generateSingle(id, btnEl) {
  if (!ensureFilesReadyOrWarn()) return;
  const cust = CUSTOMERS.find(c => c.id === id);
  const label = cust ? cust.klantnaam : 'klant';
  const statusEl = document.getElementById('status-text');
  const origHtml = btnEl ? btnEl.innerHTML : null;
  if (btnEl) {
    btnEl.disabled = true;
    btnEl.innerHTML = `${icoSvg('refresh', 'ico-spin')} Bezig...`;
  }
  if (statusEl) statusEl.textContent = `Bezig met genereren voor ${label}...`;
  showToast(`⏳ Bezig met genereren voor ${label}...`, false, { persist: true });

  try {
    const out = await postJsonSafe(`/api/generate_single?id=${encodeURIComponent(id)}`);
    if (statusEl) statusEl.textContent = `Laatst gegenereerd: ${out.xlsx_file}`;
    showToast(`✅ Gegenereerd: ${out.xlsx_file} + Outlook .eml (${out.elapsed_ms} ms)`, false, { success: true, openFolder: true });
    if (btnEl && btnEl.isConnected) {
      btnEl.innerHTML = `${icoSvg('check')} Klaar!`;
      setTimeout(() => {
        if (btnEl.isConnected) {
          btnEl.disabled = false;
          btnEl.innerHTML = origHtml;
        }
      }, 1800);
    }
  } catch (err) {
    if (btnEl && btnEl.isConnected) {
      btnEl.disabled = false;
      btnEl.innerHTML = origHtml;
    }
    if (statusEl) statusEl.textContent = `Fout bij genereren: ${err.message}`;
    showToast(`❌ ${err.message}`, true);
  }
}

async function generateAllActive() {
  if (!ensureFilesReadyOrWarn()) return;
  const btn = document.getElementById('btn-gen-all');
  const statusEl = document.getElementById('status-text');
  if (btn) {
    btn.disabled = true;
    btn.innerHTML = `${icoSvg('refresh', 'ico-spin')} Bezig...`;
  }
  if (statusEl) statusEl.textContent = 'Bulk-generatie gestart...';
  showToast('⏳ Alle actieve prijslijsten & Outlook-mails genereren...', false, { persist: true });

  try {
    const out = await postJsonSafe('/api/generate_all');
    if (statusEl) statusEl.textContent = `${out.count} prijslijsten + ${out.count} .eml mails klaar (${out.elapsed_sec}s)`;
    showToast(`✅ ${out.count} prijslijsten + ${out.count} Outlook mails gegenereerd in ${out.elapsed_sec}s.`, false, { success: true, openFolder: true });
  } catch (err) {
    if (statusEl) statusEl.textContent = `Fout bij bulk-generatie: ${err.message}`;
    showToast('❌ Genereren mislukt: ' + err.message, true);
  } finally {
    if (btn) {
      btn.disabled = false;
      btn.innerHTML = `${icoSvg('zap')} Genereer`;
    }
  }
}

async function generateDynamicsFO(btnEl) {
  if (!ensureFilesReadyOrWarn()) return;
  const isSimpleBtn = btnEl && !btnEl.classList.contains('fx-tile');
  const origHtml = isSimpleBtn ? btnEl.innerHTML : null;
  if (btnEl) btnEl.disabled = true;
  if (isSimpleBtn) btnEl.innerHTML = `${icoSvg('refresh', 'ico-spin')} Bezig...`;
  showToast('⏳ Dynamics 365 F&O export aanmaken...', false, { persist: true });

  try {
    const out = await postJsonSafe('/api/generate_dynamics_fo');
    showToast(`📊 Dynamics 365 F&O importbestand aangemaakt: ${out.file}`, false, { success: true, openFolder: true });
  } catch (err) {
    showToast('❌ F&O export mislukt: ' + err.message, true);
  } finally {
    if (btnEl && btnEl.isConnected) {
      btnEl.disabled = false;
      if (isSimpleBtn) btnEl.innerHTML = origHtml;
    }
  }
}

async function exportMasterExcel(btnEl) {
  const isSimpleBtn = btnEl && !btnEl.classList.contains('fx-tile');
  const origHtml = isSimpleBtn ? btnEl.innerHTML : null;
  if (btnEl) btnEl.disabled = true;
  if (isSimpleBtn) btnEl.innerHTML = `${icoSvg('refresh', 'ico-spin')} Bezig...`;
  showToast('⏳ Master Config Excel bijwerken...', false, { persist: true });

  try {
    const out = await postJsonSafe('/api/export_master');
    showToast(`📋 Master Config Excel bijgewerkt: ${out.file}`, false, { success: true, openFolder: true });
  } catch (err) {
    showToast('❌ Master Excel export mislukt: ' + err.message, true);
  } finally {
    if (btnEl && btnEl.isConnected) {
      btnEl.disabled = false;
      if (isSimpleBtn) btnEl.innerHTML = origHtml;
    }
  }
}

async function openOutputFolder() {
  await fetch('/api/open_folder', { method: 'POST' });
}

async function checkForUpdates() {
  showToast('⏳ Controleren op updates...', false, { persist: true });
  try {
    const out = await postJsonSafe('/api/check_updates');
    if (out.restarting) {
      showToast('⏳ Update geïnstalleerd — VDM Studio herstart automatisch...', false, { persist: true });
      for (let i = 0; i < 35; i++) {
        await new Promise(r => setTimeout(r, 400));
        try {
          const res = await fetch('/api/health', { cache: 'no-store' });
          if (res.ok) {
            const h = await res.json();
            if (h && h.ok && h.pid !== out.old_pid) {
              window.location.reload();
              return;
            }
          }
        } catch (e) {}
      }
      showToast('Update staat klaar — druk op F5 om te herladen.', false, { duration: 10000 });
      return;
    }
    showToast('✅ ' + (out.message || 'Je werkt al met de nieuwste versie!'), false, { success: true });
  } catch (err) {
    showToast('❌ ' + err.message, true);
  }
}

async function shutdownStudio() {
  if (!confirm('VDM Studio afsluiten? Je kan dit tabblad daarna sluiten.')) return;
  try {
    await postJsonSafe('/api/shutdown');
    document.body.innerHTML = `
      <div style="min-height:100vh;display:flex;align-items:center;justify-content:center;padding:24px;background:var(--bg-page);color:var(--text-primary);font-family:var(--font-sans);">
        <div style="max-width:440px;width:100%;background:var(--bg-elevated);border:1px solid var(--border-subtle);border-radius:16px;padding:28px;text-align:center;box-shadow:var(--elevation-2);">
          <div style="font-size:20px;font-weight:800;margin-bottom:8px;">VDM Studio is afgesloten</div>
          <p style="font-size:14px;color:var(--text-secondary);margin:0;">De lokale server is netjes gestopt. Je kan dit browservenster nu sluiten.</p>
        </div>
      </div>`;
  } catch (err) {
    showToast('❌ Afsluiten mislukt: ' + err.message, true);
  }
}

// =========================================================================
// MODULE 2: MAGAZIJN PAKBON & PICKLIJST (DYNAMICS 365 F&O)
// =========================================================================
let PAKBON_DATA = null;
let PAKBON_SUBTAB = 'nick';
const PAKBON_ROLE_ORDER = ['picker', 'chauffeur', 'nick'];
const PAKBON_ROLE_SHORT = { picker: 'Picker', chauffeur: 'Chauffeur', nick: 'Master' };
let PAKBON_PDF_ROLES = ['picker', 'chauffeur', 'nick'];
let PAKBON_NOTE_TIMER = null;

function switchModule(mod, skipHash) {
  const valid = ['home', 'prijslijsten', 'pakbon', 'weekplanning'];
  const target = valid.includes(mod) ? mod : 'home';
  const isHome = target === 'home';
  const isPrijs = target === 'prijslijsten';
  const isPakbon = target === 'pakbon';
  const isWeek = target === 'weekplanning';

  document.getElementById('module-home').style.display = isHome ? 'block' : 'none';
  document.getElementById('module-prijslijsten').style.display = isPrijs ? 'block' : 'none';
  document.getElementById('module-pakbon').style.display = isPakbon ? 'block' : 'none';
  document.getElementById('module-weekplanning').style.display = isWeek ? 'block' : 'none';

  const backBtn = document.getElementById('fx-back');
  if (backBtn) backBtn.style.display = isHome ? 'none' : 'inline-flex';

  document.getElementById('nav-tab-home')?.classList.toggle('active', isHome);
  document.getElementById('nav-tab-prijslijsten')?.classList.toggle('active', isPrijs);
  document.getElementById('nav-tab-pakbon')?.classList.toggle('active', isPakbon);
  document.getElementById('nav-tab-weekplanning')?.classList.toggle('active', isWeek);

  if (!skipHash && window.location.hash !== '#' + target) {
    history.replaceState(null, '', '#' + target);
  }
  window.scrollTo({ top: 0, behavior: 'instant' });

  if (isPakbon) loadPakbonState();
  if (isWeek && typeof loadWeekplanState === 'function') loadWeekplanState();
  if (isHome) updateHubSummary();
}

function toggleTopMenu(ev) {
  if (ev) ev.stopPropagation();
  const dd = document.getElementById('top-menu-dropdown');
  const btn = document.getElementById('btn-menu-trigger');
  if (!dd || !btn) return;
  const open = !dd.classList.contains('open');
  dd.classList.toggle('open', open);
  btn.classList.toggle('open', open);
  btn.setAttribute('aria-expanded', open ? 'true' : 'false');
}

function closeTopMenu() {
  const dd = document.getElementById('top-menu-dropdown');
  const btn = document.getElementById('btn-menu-trigger');
  if (dd) dd.classList.remove('open');
  if (btn) {
    btn.classList.remove('open');
    btn.setAttribute('aria-expanded', 'false');
  }
}

document.addEventListener('click', (e) => {
  const dd = document.getElementById('top-menu-dropdown');
  const btn = document.getElementById('btn-menu-trigger');
  if (dd && dd.classList.contains('open') && !dd.contains(e.target) && !btn.contains(e.target)) {
    closeTopMenu();
  }
  const hDrop = document.getElementById('hub-search-drop');
  const hInp = document.getElementById('hub-search-inp');
  if (hDrop && hDrop.classList.contains('open') && !hDrop.contains(e.target) && e.target !== hInp) {
    hDrop.classList.remove('open');
  }
});

document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') {
    closeTopMenu();
    const hDrop = document.getElementById('hub-search-drop');
    if (hDrop) hDrop.classList.remove('open');
  }
});

function onHubSearch(inp) {
  const q = (inp.value || '').trim().toLowerCase();
  const clr = document.getElementById('hub-search-clear');
  if (clr) clr.classList.toggle('show', q.length > 0);
  const drop = document.getElementById('hub-search-drop');
  if (!drop) return;

  const list = CUSTOMERS.filter(c => {
    if (!q) return c.actief;
    const hay = `${c.klantnaam} ${c.klantnr} ${c.contactpersoon || ''} ${c.aanspreking || ''} ${c.email || ''} ${c.opmerking || ''}`.toLowerCase();
    return hay.includes(q);
  }).slice(0, 12);

  if (!list.length) {
    drop.innerHTML = `<div class="fx-ac-item" style="cursor:default;color:var(--text-muted);font-size:13px;">Geen klant gevonden voor “${escapeHtml(inp.value)}”.</div>`;
  } else {
    drop.innerHTML = list.map(c => {
      const rpPct = (c.korting_rp * 100).toFixed(2).replace('.00', '') + '%';
      return `<div class="fx-ac-item" onclick="closeHubSearch(); openEditModal('${c.id}')">
        <div style="min-width:0;flex:1;">
          <div style="display:flex;align-items:center;gap:7px;flex-wrap:wrap;">
            <strong style="font-size:14px;color:var(--text-primary);">${escapeHtml(c.klantnaam)}</strong>
            <span class="td-mono" style="font-size:11.5px;">${escapeHtml(c.klantnr || '')}</span>
            ${groupBadge(c.groep)}
            <span class="badge ${c.taal === 'FR' ? 'badge-fr' : 'badge-nl'}">${c.taal}</span>
          </div>
          <div style="font-size:12px;color:var(--text-muted);margin-top:2px;">
            RP/SP: <strong>${rpPct}</strong> · ${c.tabbladen.length} tabbladen${c.contactpersoon ? ' · ' + escapeHtml(c.contactpersoon) : ''}
          </div>
        </div>
        <div style="display:flex;gap:6px;flex-shrink:0;">
          <button type="button" class="btn-secondary btn-sm" onclick="event.stopPropagation(); closeHubSearch(); openEditModal('${c.id}')">${icoSvg('sliders')} Bewerk</button>
          <button type="button" class="btn-primary btn-sm" onclick="event.stopPropagation(); closeHubSearch(); generateSingle('${c.id}', this)">${icoSvg('zap')} Genereer</button>
        </div>
      </div>`;
    }).join('');
  }
  drop.classList.add('open');
}

function closeHubSearch() {
  const drop = document.getElementById('hub-search-drop');
  if (drop) drop.classList.remove('open');
}

function clearHubSearch() {
  const inp = document.getElementById('hub-search-inp');
  if (inp) { inp.value = ''; inp.focus(); }
  const clr = document.getElementById('hub-search-clear');
  if (clr) clr.classList.remove('show');
  closeHubSearch();
}

async function openWpAddressBookFromAnywhere() {
  if (typeof WP_STATE === 'undefined' || !WP_STATE) {
    if (typeof loadWeekplanState === 'function') await loadWeekplanState();
  }
  if (typeof wpOpenAddressBookModal === 'function') wpOpenAddressBookModal(null);
}

async function openWpSettingsFromAnywhere() {
  if (typeof WP_STATE === 'undefined' || !WP_STATE) {
    if (typeof loadWeekplanState === 'function') await loadWeekplanState();
  }
  if (typeof wpOpenSettingsModal === 'function') wpOpenSettingsModal();
}

function updateHubSummary() {
  const active = CUSTOMERS.filter(c => c.actief);
  const rood = active.filter(c => c.groep === 'STANDAARD_ROOD').length;
  const blauw = active.filter(c => c.groep === 'CATEGORIE_BLAUW').length;
  const spec = active.filter(c => c.groep === 'SPECIALS').length;

  const setTxt = (id, txt) => { const el = document.getElementById(id); if (el) el.textContent = txt; };
  setTxt('hub-cnt-prijs', String(active.length));
  setTxt('hub-cnt-tpl', String(TEMPLATES.length));
  setTxt('hub-aside-code', DATE_VARS.datum_code || '-');
  setTxt('hub-aside-date', DATE_VARS.ingangsdatum_lang_nl || '-');
  setTxt('hub-aside-cust', `${active.length} (${rood}R · ${blauw}B · ${spec}S)`);

  const navCust = document.getElementById('nav-cust-pill');
  if (navCust) { navCust.textContent = String(active.length); navCust.style.display = active.length ? 'inline-flex' : 'none'; }
  const navTpl = document.getElementById('nav-tpl-pill');
  if (navTpl) { navTpl.textContent = String(TEMPLATES.length); navTpl.style.display = TEMPLATES.length ? 'inline-flex' : 'none'; }

  const filesEl = document.getElementById('hub-aside-files');
  const missAlert = document.getElementById('hub-missing-alert');
  if (filesEl) {
    if (FILES_STATUS.ready) {
      filesEl.innerHTML = `<span style="color:var(--status-success);">${icoSvg('check')} Compleet</span>`;
    } else {
      filesEl.innerHTML = `<span style="color:var(--status-danger);">${icoSvg('alert')} Ontbreekt</span>`;
    }
  }
  if (missAlert) missAlert.style.display = FILES_STATUS.ready === false ? 'block' : 'none';

  // Pakbon status
  const pkCnt = document.getElementById('hub-cnt-pakbon');
  const pkSub = document.getElementById('hub-tile-pakbon-sub');
  const pkAside = document.getElementById('hub-aside-pakbon');
  if (PAKBON_DATA && PAKBON_DATA.loaded && PAKBON_DATA.stats) {
    const st = PAKBON_DATA.stats;
    if (pkCnt) { pkCnt.textContent = String(st.totaal_regels); pkCnt.style.display = 'inline-flex'; }
    if (pkSub) pkSub.textContent = `${PAKBON_DATA.state.klant_label || 'Actief'} · ${st.picker_regels} pick · ${st.niet_gelakt_regels} niet gelakt`;
    if (pkAside) pkAside.textContent = `${PAKBON_DATA.state.klant_label || 'Geladen'} (${st.picker_regels}/${st.totaal_regels})`;
  } else {
    if (pkCnt) pkCnt.style.display = 'none';
    if (pkSub) pkSub.textContent = 'F&O orderregels voor Picker, Chauffeur & Nick';
    if (pkAside) pkAside.textContent = 'Geen lijst geladen';
  }

  // Weekplanning status (from weekplan.js globals if loaded)
  const wpCnt = document.getElementById('hub-cnt-wp');
  const wpSub = document.getElementById('hub-tile-wp-sub');
  const wpAside = document.getElementById('hub-aside-wp');
  const abCnt = document.getElementById('hub-cnt-ab');
  if (typeof WP_STATE !== 'undefined' && WP_STATE) {
    const activeWp = (WP_STATE.items || []).filter(i => i.priority !== 'skip').length;
    const abLen = (typeof WP_ADDRESS_BOOK !== 'undefined' && Array.isArray(WP_ADDRESS_BOOK)) ? WP_ADDRESS_BOOK.length : 0;
    const online = typeof WP_HEALTH !== 'undefined' && WP_HEALTH && WP_HEALTH.online;
    if (wpCnt) { wpCnt.textContent = String(activeWp); wpCnt.style.display = activeWp > 0 ? 'inline-flex' : 'none'; }
    if (wpSub) wpSub.textContent = activeWp > 0 ? `${activeWp} klant(en) geladen · ${online ? 'optimizer online' : 'JSON modus'}` : '6-vakjes vrachtwagen, EU 561/2006 & weekbord';
    if (wpAside) wpAside.textContent = `${activeWp} klant(en) · ${online ? 'online' : 'offline'}`;
    if (abCnt) { abCnt.textContent = String(abLen); abCnt.style.display = abLen > 0 ? 'inline-flex' : 'none'; }
  }
}

function escapeHtml(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatNlMultiline(s) {
  return escapeHtml(s).replace(/\n/g, '<br>');
}

async function loadPakbonState() {
  try {
    const res = await fetch('/api/pakbon/state');
    const data = await res.json();
    applyPakbonPayload(data);
  } catch (err) {
    console.error(err);
  }
}

function applyPakbonPayload(data) {
  const pill = document.getElementById('nav-pakbon-pill');
  if (!data || !data.loaded) {
    PAKBON_DATA = null;
    document.getElementById('pakbon-empty-state').style.display = 'block';
    document.getElementById('pakbon-workspace').style.display = 'none';
    pill.style.display = 'none';
    updateHubSummary();
    return;
  }
  PAKBON_DATA = data;
  document.getElementById('pakbon-empty-state').style.display = 'none';
  document.getElementById('pakbon-workspace').style.display = 'block';

  const st = data.stats;
  pill.textContent = st.totaal_regels;
  pill.style.display = 'inline-flex';

  document.getElementById('pakbon-file-meta').innerHTML =
    `Actief bestand: <strong>${escapeHtml(data.state.source_filename)}</strong> • Klant: <strong>${escapeHtml(data.state.klant_label)}</strong> • Geladen: ${escapeHtml(data.state.loaded_at)}`;

  document.getElementById('pk-kpi-picker').textContent = `${st.picker_regels} regels`;
  document.getElementById('pk-kpi-picker-sub').textContent = `${st.picker_stuks} stuks te picken`;

  document.getElementById('pk-kpi-chauf').textContent = `${st.chauffeur_regels} regels`;
  document.getElementById('pk-kpi-chauf-sub').textContent =
    `${st.chauffeur_lever_regels} leveren + ${st.retour_regels} retour (${st.retour_stuks} stuks ophalen)`;

  document.getElementById('pk-kpi-ng').textContent = `${st.niet_gelakt_regels} regels`;
  document.getElementById('pk-kpi-ng-sub').textContent = `${st.niet_gelakt_stuks} stuks verborgen voor Picker & Chauffeur`;

  document.getElementById('pk-kpi-total').textContent = `${st.totaal_regels} regels`;
  document.getElementById('pk-kpi-klant').textContent = data.state.klant_label || '-';

  document.getElementById('pk-cnt-nick').textContent = st.totaal_regels;
  document.getElementById('pk-cnt-picker').textContent = st.picker_regels;
  document.getElementById('pk-cnt-chauf').textContent = st.chauffeur_regels;

  const noteEl = document.getElementById('pk-opmerking');
  if (noteEl && document.activeElement !== noteEl) {
    noteEl.value = (data.state && data.state.opmerking) ? data.state.opmerking : '';
    autoResizePakbonNote(noteEl);
  }
  syncPakbonNoticePreview();
  updatePakbonPdfRoleUi();

  renderPakbonTable();
  updateHubSummary();
}

function getOrderedPakbonPdfRoles() {
  return PAKBON_ROLE_ORDER.filter(r => PAKBON_PDF_ROLES.includes(r));
}

function formatPakbonPdfBtnLabel(roles) {
  if (!roles || roles.length === 0) return 'Kies minstens 1 PDF-lijst';
  if (roles.length === 3) return 'Printklare PDF (Alle 3)';
  if (roles.length === 1) return `Printklare PDF (Enkel ${PAKBON_ROLE_SHORT[roles[0]]})`;
  return `Printklare PDF (${roles.map(r => PAKBON_ROLE_SHORT[r]).join(' + ')})`;
}

function updatePakbonPdfRoleUi() {
  const ordered = getOrderedPakbonPdfRoles();
  for (const role of PAKBON_ROLE_ORDER) {
    const chip = document.getElementById(`pk-pdf-role-${role}`);
    if (!chip) continue;
    const checked = ordered.includes(role);
    chip.classList.toggle('is-checked', checked);
    chip.setAttribute('aria-pressed', checked ? 'true' : 'false');
  }
  const allBtn = document.getElementById('btn-pk-roles-all');
  if (allBtn) allBtn.style.display = ordered.length < 3 ? 'inline-flex' : 'none';

  const pdfBtn = document.getElementById('btn-pk-pdf');
  if (pdfBtn) {
    pdfBtn.disabled = ordered.length === 0;
    pdfBtn.innerHTML = `${icoSvg('printer')} ${escapeHtml(formatPakbonPdfBtnLabel(ordered))}`;
  }
}

function togglePakbonPdfRole(role) {
  if (PAKBON_PDF_ROLES.includes(role)) {
    PAKBON_PDF_ROLES = PAKBON_PDF_ROLES.filter(r => r !== role);
  } else {
    PAKBON_PDF_ROLES.push(role);
  }
  PAKBON_PDF_ROLES = getOrderedPakbonPdfRoles();
  updatePakbonPdfRoleUi();
}

function selectAllPakbonPdfRoles() {
  PAKBON_PDF_ROLES = [...PAKBON_ROLE_ORDER];
  updatePakbonPdfRoleUi();
}

function autoResizePakbonNote(el) {
  if (!el) return;
  el.style.height = 'auto';
  el.style.height = Math.min(120, Math.max(36, el.scrollHeight)) + 'px';
}

function syncPakbonNoticePreview() {
  const noteEl = document.getElementById('pk-opmerking');
  const val = noteEl ? noteEl.value.trim() : '';
  if (noteEl) noteEl.classList.toggle('has-value', val.length > 0);

  const clearBtn = document.getElementById('btn-pk-note-clear');
  if (clearBtn) clearBtn.style.display = val.length > 0 ? 'inline-flex' : 'none';

  const statusEl = document.getElementById('pk-note-status');
  if (statusEl) {
    if (val.length > 0) {
      statusEl.style.display = 'inline-flex';
      statusEl.textContent = '✓ Komt in notice op afdruk';
    } else {
      statusEl.style.display = 'none';
      statusEl.textContent = '';
    }
  }

  const box = document.getElementById('pk-notice-preview');
  const txt = document.getElementById('pk-notice-preview-text');
  if (box && txt) {
    if (val.length > 0) {
      txt.textContent = val;
      box.style.display = 'flex';
    } else {
      txt.textContent = '';
      box.style.display = 'none';
    }
  }
}

async function savePakbonOpmerkingNow(rawVal) {
  if (!PAKBON_DATA || !PAKBON_DATA.loaded) return;
  const clean = (rawVal || '').trim();
  if (PAKBON_DATA.state) PAKBON_DATA.state.opmerking = clean;
  try {
    await fetch('/api/pakbon/set_opmerking', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ opmerking: clean })
    });
  } catch (err) {
    console.error(err);
  }
}

function onPakbonOpmerkingInput(el) {
  autoResizePakbonNote(el);
  syncPakbonNoticePreview();
  if (PAKBON_DATA && PAKBON_DATA.state) {
    PAKBON_DATA.state.opmerking = (el.value || '').trim();
  }
  if (PAKBON_NOTE_TIMER) clearTimeout(PAKBON_NOTE_TIMER);
  PAKBON_NOTE_TIMER = setTimeout(() => {
    savePakbonOpmerkingNow(el.value);
  }, 350);
}

function clearPakbonOpmerking() {
  const noteEl = document.getElementById('pk-opmerking');
  if (!noteEl) return;
  noteEl.value = '';
  autoResizePakbonNote(noteEl);
  syncPakbonNoticePreview();
  if (PAKBON_NOTE_TIMER) clearTimeout(PAKBON_NOTE_TIMER);
  savePakbonOpmerkingNow('');
}

function setPakbonSubTab(tab) {
  PAKBON_SUBTAB = tab;
  document.getElementById('pk-tab-nick').classList.toggle('active', tab === 'nick');
  document.getElementById('pk-tab-picker').classList.toggle('active', tab === 'picker');
  document.getElementById('pk-tab-chauffeur').classList.toggle('active', tab === 'chauffeur');

  const hint = document.getElementById('pk-role-hint');
  if (tab === 'nick') {
    hint.className = 'role-hint-bar hint-nick';
    hint.innerHTML = `${icoSvg('info')} <div><strong>Werkwijze Nick:</strong> Positieve regels staan standaard <strong>geel (Gelakt)</strong>. Klik op de statusknop om een regel op <strong>NIET GELAKT (rood)</strong> te zetten — die verdwijnt dan direct uit zowel de Picker- als Chauffeurslijst. Negatieve aantallen zijn automatisch <strong>RETOUR (paars)</strong>.</div>`;
  } else if (tab === 'picker') {
    hint.className = 'role-hint-bar hint-picker';
    hint.innerHTML = `${icoSvg('box')} <div><strong>Preview Picker:</strong> Exacte lijst zoals de magazijnier ze op papier krijgt — enkel gelakte positieve orders, gesorteerd op verkooporder, met echte RAL-kleuren, leesbaar contrast en witregel bij elke kleurwissel.</div>`;
  } else {
    hint.className = 'role-hint-bar hint-chauf';
    hint.innerHTML = `${icoSvg('truck')} <div><strong>Preview Chauffeur:</strong> Alle gepickte leveringen + opvallend <strong>paars</strong> gemarkeerde retours die bij de klant moeten worden opgehaald. Niet-gelakte regels zijn automatisch weggelaten.</div>`;
  }
  renderPakbonTable();
  updateHubSummary();
}

function renderRalBadge(r) {
  return `<span class="ral-pill" style="background:#${r.ral_bg}; color:#${r.ral_fg};">${escapeHtml(r.kleur || '-')}</span>`;
}

function renderPakbonTable() {
  if (!PAKBON_DATA || !PAKBON_DATA.loaded) return;
  const q = (document.getElementById('pk-search').value || '').trim().toLowerCase();
  const thead = document.getElementById('pk-thead');
  const tbody = document.getElementById('pk-tbody');
  const items = PAKBON_DATA.views[PAKBON_SUBTAB] || [];

  function matchesQuery(r) {
    if (!q) return true;
    const hay = `${r.leveringsnaam} ${r.kleur} ${r.tekst} ${r.verkooporder} ${r.klantverwijzing} ${r.bestelopdracht} ${r.productie}`.toLowerCase();
    return hay.includes(q);
  }

  let colCount = 8;
  if (PAKBON_SUBTAB === 'nick') {
    colCount = 9;
    thead.innerHTML = `<tr>
      <th style="width:142px;">Status (klik = wissel)</th>
      <th>Klant</th>
      <th style="text-align:center;">Kleur</th>
      <th>Tekst / Omschrijving</th>
      <th style="text-align:right;">Aantal</th>
      <th>Productie</th>
      <th>Verkooporder</th>
      <th>Klantverwijzing</th>
      <th>Bestelopdracht</th>
    </tr>`;
  } else if (PAKBON_SUBTAB === 'picker') {
    colCount = 8;
    thead.innerHTML = `<tr>
      <th>Klant</th>
      <th style="text-align:center;">Kleur</th>
      <th>Tekst / Omschrijving</th>
      <th style="text-align:right;">Aantal</th>
      <th style="text-align:center;">Klaar gezet</th>
      <th>Verkooporder</th>
      <th>Klantverwijzing</th>
      <th>Bestelopdracht</th>
    </tr>`;
  } else {
    colCount = 9;
    thead.innerHTML = `<tr>
      <th style="text-align:center;">Actie</th>
      <th>Klant</th>
      <th style="text-align:center;">Kleur</th>
      <th>Tekst / Omschrijving</th>
      <th style="text-align:right;">Aantal</th>
      <th style="text-align:center;">Geladen</th>
      <th>Verkooporder</th>
      <th>Klantverwijzing</th>
      <th>Bestelopdracht</th>
    </tr>`;
  }

  const htmlRows = [];
  let prevWasSpacer = true;
  for (const item of items) {
    if (item === null) {
      if (!q && !prevWasSpacer) {
        htmlRows.push(`<tr class="spacer-row"><td colspan="${colCount}"></td></tr>`);
        prevWasSpacer = true;
      }
      continue;
    }
    if (!matchesQuery(item)) continue;
    prevWasSpacer = false;

    const isRet = !!item.is_retour;
    const isNg = !!item.niet_gelakt;
    const rowCls = isRet ? 'row-retour' : (isNg ? 'row-niet-gelakt' : '');

    if (PAKBON_SUBTAB === 'nick') {
      let statusHtml = '';
      let qtyCls = 'qty-yellow';
      if (isRet) {
        statusHtml = `<span class="badge-retour-pill">RETOUR</span>`;
        qtyCls = 'qty-purple';
      } else if (isNg) {
        statusHtml = `<button type="button" class="btn-status-niet-gelakt" onclick="toggleNietGelakt('${item.id}')" title="Klik om weer op Gelakt te zetten">${icoSvg('x')} NIET GELAKT</button>`;
        qtyCls = 'qty-red';
      } else {
        statusHtml = `<button type="button" class="btn-status-gelakt" onclick="toggleNietGelakt('${item.id}')" title="Klik om als NIET GELAKT (rood) te markeren">${icoSvg('check')} Gelakt / Pick</button>`;
        qtyCls = 'qty-yellow';
      }
      htmlRows.push(`<tr class="${rowCls}">
        <td>${statusHtml}</td>
        <td><strong>${escapeHtml(item.leveringsnaam)}</strong></td>
        <td style="text-align:center;">${renderRalBadge(item)}</td>
        <td>${formatNlMultiline(item.tekst)}</td>
        <td style="text-align:right;"><span class="qty-pill ${qtyCls}">${escapeHtml(item.aantal_str)}</span></td>
        <td style="font-size:12px;">${escapeHtml(item.productie)}</td>
        <td><strong>${escapeHtml(item.verkooporder)}</strong></td>
        <td>${escapeHtml(item.klantverwijzing)}</td>
        <td>${escapeHtml(item.bestelopdracht)}</td>
      </tr>`);
    } else if (PAKBON_SUBTAB === 'picker') {
      htmlRows.push(`<tr>
        <td><strong>${escapeHtml(item.leveringsnaam)}</strong></td>
        <td style="text-align:center;">${renderRalBadge(item)}</td>
        <td>${formatNlMultiline(item.tekst)}</td>
        <td style="text-align:right;"><span class="qty-pill qty-plain">${escapeHtml(item.aantal_str)}</span></td>
        <td style="text-align:center;"><span class="print-checkbox"></span></td>
        <td><strong>${escapeHtml(item.verkooporder)}</strong></td>
        <td>${escapeHtml(item.klantverwijzing)}</td>
        <td>${escapeHtml(item.bestelopdracht)}</td>
      </tr>`);
    } else {
      const actHtml = isRet
        ? `<span class="badge-retour-pill" style="min-width:110px;">RETOUR</span>`
        : `<span class="badge-lever-pill">${icoSvg('check')} LEVEREN</span>`;
      const qtyCls = isRet ? 'qty-purple' : 'qty-plain';
      htmlRows.push(`<tr class="${rowCls}">
        <td style="text-align:center;">${actHtml}</td>
        <td><strong>${escapeHtml(item.leveringsnaam)}</strong></td>
        <td style="text-align:center;">${renderRalBadge(item)}</td>
        <td>${formatNlMultiline(item.tekst)}</td>
        <td style="text-align:right;"><span class="qty-pill ${qtyCls}">${escapeHtml(item.aantal_str)}</span></td>
        <td style="text-align:center;"><span class="print-checkbox"></span></td>
        <td><strong>${escapeHtml(item.verkooporder)}</strong></td>
        <td>${escapeHtml(item.klantverwijzing)}</td>
        <td>${escapeHtml(item.bestelopdracht)}</td>
      </tr>`);
    }
  }

  if (!htmlRows.length) {
    tbody.innerHTML = `<tr><td colspan="${colCount}" style="text-align:center; padding:26px; color:var(--muted);">Geen orderregels om te tonen in dit overzicht.</td></tr>`;
  } else {
    tbody.innerHTML = htmlRows.join('');
  }
}

function pakbonDragOver(e) {
  e.preventDefault();
  document.getElementById('pakbon-dropzone').classList.add('dragover');
}

function pakbonDragLeave(e) {
  e.preventDefault();
  document.getElementById('pakbon-dropzone').classList.remove('dragover');
}

function pakbonDrop(e) {
  e.preventDefault();
  document.getElementById('pakbon-dropzone').classList.remove('dragover');
  const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
  if (file) uploadPakbonFile(file);
}

function uploadPakbonFromInput(inputEl) {
  const file = inputEl.files && inputEl.files[0];
  if (file) uploadPakbonFile(file);
  inputEl.value = '';
}

function uploadPakbonFile(file) {
  if (!file.name.toLowerCase().endsWith('.xlsx')) {
    showToast('❌ Kies een geldig .xlsx Excel-bestand uit Dynamics 365 F&O.');
    return;
  }
  const reader = new FileReader();
  reader.onload = async function(e) {
    const b64 = e.target.result.split(',')[1];
    showToast('⏳ F&O-orderlijst inlezen...');
    const res = await fetch('/api/pakbon/upload', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ filename: file.name, content_base64: b64 })
    });
    const out = await res.json();
    if (out.ok) {
      PAKBON_SUBTAB = 'nick';
      PAKBON_PDF_ROLES = [...PAKBON_ROLE_ORDER];
      const noteEl = document.getElementById('pk-opmerking');
      if (noteEl) {
        noteEl.value = '';
        autoResizePakbonNote(noteEl);
      }
      setPakbonSubTab('nick');
      applyPakbonPayload(out);
      showToast(`✅ ${out.stats.totaal_regels} orderregels ingeladen (${out.state.klant_label})!`);
    } else {
      showToast('❌ Fout bij inlezen: ' + (out.error || 'Onbekende fout'));
    }
  };
  reader.readAsDataURL(file);
}

async function toggleNietGelakt(rowId) {
  const res = await fetch('/api/pakbon/toggle_niet_gelakt', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ row_id: rowId })
  });
  const out = await res.json();
  if (out.ok) {
    applyPakbonPayload(out);
  }
}

async function resetAllGelakt() {
  const res = await fetch('/api/pakbon/reset_gelakt', { method: 'POST' });
  const out = await res.json();
  if (out.ok) {
    applyPakbonPayload(out);
    showToast('↺ Alle positieve regels staan weer op Gelakt.');
  }
}

async function exportPakbonPdf() {
  const roles = getOrderedPakbonPdfRoles();
  if (!roles.length) {
    showToast('⚠️ Vink minstens één lijst aan (Picker, Chauffeur of Master).');
    return;
  }
  if (PAKBON_NOTE_TIMER) {
    clearTimeout(PAKBON_NOTE_TIMER);
    PAKBON_NOTE_TIMER = null;
  }
  const noteEl = document.getElementById('pk-opmerking');
  const opmerking = noteEl ? noteEl.value.trim() : '';

  const btn = document.getElementById('btn-pk-pdf');
  btn.disabled = true;
  btn.innerHTML = `${icoSvg('refresh')} PDF maken...`;
  try {
    const res = await fetch('/api/pakbon/export_pdf', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ roles: roles, opmerking: opmerking })
    });
    const out = await res.json();
    if (out.ok) {
      if (PAKBON_DATA && PAKBON_DATA.state) PAKBON_DATA.state.opmerking = opmerking;
      window.open(out.url, '_blank');
      const label = roles.length === 3 ? 'Alle 3' : roles.map(r => PAKBON_ROLE_SHORT[r]).join(' + ');
      showToast(`Printklare PDF (${label}) geopend & opgeslagen: ${out.filename}`);
    } else {
      showToast('Fout bij PDF: ' + (out.error || 'Onbekende fout'));
    }
  } finally {
    updatePakbonPdfRoleUi();
  }
}

async function exportPakbonXlsx() {
  if (PAKBON_NOTE_TIMER) {
    clearTimeout(PAKBON_NOTE_TIMER);
    PAKBON_NOTE_TIMER = null;
  }
  const noteEl = document.getElementById('pk-opmerking');
  const opmerking = noteEl ? noteEl.value.trim() : '';

  const btn = document.getElementById('btn-pk-xlsx');
  btn.disabled = true;
  btn.innerHTML = `${icoSvg('refresh')} Excel maken...`;
  try {
    const res = await fetch('/api/pakbon/export_xlsx', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ opmerking: opmerking })
    });
    const out = await res.json();
    if (out.ok) {
      if (PAKBON_DATA && PAKBON_DATA.state) PAKBON_DATA.state.opmerking = opmerking;
      const a = document.createElement('a');
      a.href = out.url;
      a.download = out.filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      showToast(`Excel met 3 tabs gedownload & opgeslagen: ${out.filename}`);
    } else {
      showToast('Fout bij Excel: ' + (out.error || 'Onbekende fout'));
    }
  } finally {
    btn.disabled = false;
    btn.innerHTML = `${icoSvg('table')} Excel Export (3 Tabs)`;
  }
}

async function openPakbonFolder() {
  await fetch('/api/pakbon/open_folder', { method: 'POST' });
}

window.addEventListener('hashchange', () => {
  const h = (window.location.hash || '#home').replace(/^#/, '');
  switchModule(h, true);
});

init();
loadPakbonState();
window.addEventListener('DOMContentLoaded', () => {
  const initial = (window.location.hash || '#home').replace(/^#/, '');
  switchModule(initial, true);
  if (typeof loadWeekplanState === 'function') loadWeekplanState();
});
</script>
</body>
</html>
""".replace("__APP_VERSION__", APP_VERSION)


JUST_UPDATED_FILES = []
PENDING_RESTART_ARGS = None


class ReusableHTTPServer(HTTPServer):
    allow_reuse_address = True


class StudioHandler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        pass

    def _send_json(self, obj, status=200):
        data = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _is_local_origin(self):
        origin = self.headers.get("Origin", "")
        return (
            not origin
            or origin.startswith("http://127.0.0.1")
            or origin.startswith("http://localhost")
        )

    def _run_generation_action(self, fn):
        """Voert een generatie-actie uit en zet fouten om in nette JSON-responses."""
        try:
            payload, status = fn()
            self._send_json(payload, status)
        except PermissionError as e:
            fname = os.path.basename(getattr(e, "filename", "") or "")
            detail = f" ({fname})" if fname else ""
            self._send_json({
                "ok": False,
                "error": f"Bestand is nog geopend in Excel of vergrendeld{detail}. Sluit het bestand in Excel en probeer opnieuw.",
            }, 409)
        except FileNotFoundError as e:
            self._send_json({
                "ok": False,
                "error": f"Bronbestand niet gevonden: {e}. Controleer de map confidential/.",
            }, 400)
        except Exception as e:
            traceback.print_exc()
            self._send_json({"ok": False, "error": f"Fout bij genereren: {e}"}, 500)

    def do_GET(self):
        global JUST_UPDATED_FILES
        parsed = urlparse(self.path)
        if parsed.path == "/":
            body = HTML_UI.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif parsed.path == "/assets/vdm_logo.png":
            if os.path.exists(LOGO_PATH):
                with open(LOGO_PATH, "rb") as f:
                    img = f.read()
                self.send_response(200)
                self.send_header("Content-Type", "image/png")
                self.send_header("Content-Length", str(len(img)))
                self.end_headers()
                self.wfile.write(img)
            else:
                self.send_error(404)
        elif parsed.path == "/assets/active_mail_logo":
            logo = get_active_mail_logo()
            if logo["bytes"]:
                self.send_response(200)
                self.send_header("Content-Type", logo["mime"])
                self.send_header("Cache-Control", "no-store")
                self.send_header("Content-Length", str(len(logo["bytes"])))
                self.end_headers()
                self.wfile.write(logo["bytes"])
            else:
                self.send_error(404)
        elif parsed.path == "/api/health":
            self._send_json({
                "ok": True,
                "version": APP_VERSION,
                "pid": os.getpid(),
            })
        elif parsed.path == "/api/customers":
            customers = load_config_json()
            settings = load_campaign_settings()
            templates = list_mail_templates()
            dvars = get_date_variables(settings.get("ingangsdatum_iso", "2026-06-01"))
            fstatus = get_files_status()
            logo_info = get_active_mail_logo(settings)
            all_tabs = [{"code": k, "label": ALL_TAB_LABELS.get(k, k)} for k, _ in MASTER_5TAB_TAB_COLUMNS]
            updated_now = list(JUST_UPDATED_FILES)
            JUST_UPDATED_FILES = []
            self._send_json({
                "customers": customers,
                "all_tabs": all_tabs,
                "settings": settings,
                "templates": templates,
                "date_vars": dvars,
                "files_status": fstatus,
                "mail_logo": {
                    "is_custom": logo_info["is_custom"],
                    "filename": logo_info["filename"],
                    "width": logo_info["width"],
                },
                "just_updated": updated_now,
            })
        elif parsed.path == "/api/pakbon/state":
            st = pakbon_engine.load_pakbon_state()
            if not st:
                self._send_json({"ok": True, "loaded": False})
            else:
                views = pakbon_engine.build_role_views(st.get("rows", []))
                self._send_json({
                    "ok": True,
                    "loaded": True,
                    "state": st,
                    "views": {
                        "picker": views["picker"],
                        "chauffeur": views["chauffeur"],
                        "nick": views["nick"],
                    },
                    "stats": views["stats"],
                })
        elif parsed.path.startswith("/api/pakbon/download/"):
            fname = os.path.basename(parsed.path[len("/api/pakbon/download/"):])
            fpath = os.path.join(pakbon_engine.PAKBON_OUT_DIR, fname)
            if not fname or not os.path.isfile(fpath):
                self.send_error(404)
                return
            with open(fpath, "rb") as f:
                raw = f.read()
            is_pdf = fname.lower().endswith(".pdf")
            ctype = "application/pdf" if is_pdf else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            disp = "inline" if is_pdf else "attachment"
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Disposition", f'{disp}; filename="{fname}"')
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
        elif parsed.path in ("/static/weekplan.css", "/static/weekplan.js"):
            fname = os.path.basename(parsed.path)
            fpath = os.path.join(BASE_DIR, "static", fname)
            if not os.path.isfile(fpath):
                self.send_error(404)
                return
            with open(fpath, "rb") as f:
                raw = f.read()
            ctype = "text/css; charset=utf-8" if fname.endswith(".css") else "application/javascript; charset=utf-8"
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
        elif parsed.path == "/api/weekplan/state":
            st = weekplan_engine.load_weekplan_state()
            # Automatically scan drop folder on first load if drop folder has files and state is empty
            weekplan_engine.ensure_weekplan_dirs()
            has_drop = any(
                f.lower().endswith(".xlsx") and not f.startswith("~$")
                for f in os.listdir(weekplan_engine.WEEKPLAN_DROP_DIR)
            )
            if has_drop and not st.get("items"):
                st = weekplan_engine.scan_weekplan_folder(st)
            else:
                weekplan_engine.refresh_items_with_address_book(st)
            st_copy = json.loads(json.dumps(st))
            st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
            st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(st)
            health = weekplan_engine.check_optimizer_health(st.get("settings"))
            self._send_json({
                "ok": True,
                "state": st_copy,
                "address_book": weekplan_engine.load_address_book(),
                "health": health,
            })
        elif parsed.path.startswith("/api/weekplan/download/"):
            fname = os.path.basename(parsed.path[len("/api/weekplan/download/"):])
            fpath = os.path.join(weekplan_engine.WEEKPLAN_OUT_DIR, fname)
            if not fname or not os.path.isfile(fpath):
                self.send_error(404)
                return
            with open(fpath, "rb") as f:
                raw = f.read()
            if fname.lower().endswith(".pdf"):
                ctype, disp = "application/pdf", "inline"
            elif fname.lower().endswith(".json"):
                ctype, disp = "application/json; charset=utf-8", "attachment"
            else:
                ctype, disp = "application/octet-stream", "attachment"
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Disposition", f'{disp}; filename="{fname}"')
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
        else:
            self.send_error(404)

    def do_POST(self):
        global PENDING_RESTART_ARGS
        parsed = urlparse(self.path)
        if parsed.path == "/api/save_settings":
            length = int(self.headers.get("Content-Length", "0"))
            new_settings = json.loads(self.rfile.read(length).decode("utf-8"))
            save_campaign_settings(new_settings)
            dvars = get_date_variables(new_settings.get("ingangsdatum_iso", "2026-06-01"))
            self._send_json({"ok": True, "date_vars": dvars})

        elif parsed.path == "/api/save_template":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            saved_fn = save_mail_template(
                payload.get("filename", "template.md"),
                payload.get("naam", "Template"),
                payload.get("taal", "NL"),
                payload.get("onderwerp", "Prijslijst {{ingangsdatum_kort}}"),
                payload.get("body", ""),
            )
            self._send_json({"ok": True, "saved": saved_fn, "templates": list_mail_templates()})

        elif parsed.path == "/api/preview_mail":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            customers = load_config_json()
            if not customers:
                cust = {
                    "id": "DEMO",
                    "klantnaam": "VOORBEELD KLANT BV",
                    "klantnr": "K00000001",
                    "taal": "NL",
                    "contactpersoon": "Jan",
                    "aanspreking": "Goedemiddag Jan,",
                }
            else:
                cust = next((c for c in customers if c["id"] == payload.get("customer_id")), customers[0])
            settings = load_campaign_settings()
            dvars = get_date_variables(settings.get("ingangsdatum_iso", "2026-06-01"))
            lang_tag = "_FRANS" if cust.get("taal") == "FR" else ""
            att_name = f"Art. Prijzen_{cust['klantnaam']}{lang_tag}_{dvars['datum_code']}.xlsx"
            subj, html_body, _ = render_customer_mail_content(
                cust,
                att_name,
                settings=settings,
                template_override=payload.get("raw_markdown"),
                logo_width_override=payload.get("logo_width"),
            )
            html_preview = html_body.replace(
                'src="cid:vdm_logo_001"',
                f'src="/assets/active_mail_logo?v={int(time.time() * 1000)}"'
            )
            self._send_json({"subject": subj, "attachment": att_name, "html": html_preview})

        elif parsed.path == "/api/upload_logo":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            fname = os.path.basename(payload.get("filename", "logo.png"))
            raw_bytes = base64.b64decode(payload.get("content_base64", ""))
            width = payload.get("width")
            try:
                logo_info, new_settings = save_custom_mail_logo(fname, raw_bytes, width=width)
                self._send_json({
                    "ok": True,
                    "settings": new_settings,
                    "mail_logo": {
                        "is_custom": logo_info["is_custom"],
                        "filename": logo_info["filename"],
                        "width": logo_info["width"],
                    },
                })
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 400)

        elif parsed.path == "/api/save_logo_width":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            settings = load_campaign_settings()
            try:
                w = max(60, min(800, int(payload.get("width", 215))))
            except Exception:
                w = 215
            settings["mail_logo_width"] = w
            save_campaign_settings(settings)
            self._send_json({"ok": True, "width": w})

        elif parsed.path == "/api/reset_logo":
            logo_info, new_settings = reset_custom_mail_logo()
            self._send_json({
                "ok": True,
                "settings": new_settings,
                "mail_logo": {
                    "is_custom": logo_info["is_custom"],
                    "filename": logo_info["filename"],
                    "width": logo_info["width"],
                },
            })

        elif parsed.path == "/api/upload_file":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            ftype = payload.get("file_type")
            fname = os.path.basename(payload.get("filename", "bestand.xlsx"))
            raw_bytes = base64.b64decode(payload.get("content_base64", ""))

            os.makedirs(RAW_DIR, exist_ok=True)
            settings = load_campaign_settings()

            if ftype == "bron_nl":
                dest = os.path.join(RAW_DIR, fname)
                with open(dest, "wb") as f:
                    f.write(raw_bytes)
                settings["bron_nl"] = fname
                save_campaign_settings(settings)
                self._send_json({"ok": True, "message": f"Nederlandse Bronfile '{fname}' opgeslagen in confidential/!"})

            elif ftype == "bron_fr":
                dest = os.path.join(RAW_DIR, fname)
                with open(dest, "wb") as f:
                    f.write(raw_bytes)
                settings["bron_fr"] = fname
                save_campaign_settings(settings)
                self._send_json({"ok": True, "message": f"Franstalige Bronfile '{fname}' opgeslagen in confidential/!"})

            elif ftype == "master_config":
                # Check of het een 00_MASTER_KLANTENCONFIG.xlsx is of het oude Overzicht speciale voorwaarden
                with open(MASTER_EXCEL_PATH, "wb") as f:
                    f.write(raw_bytes)
                custs = parse_master_klantenconfig_complete(MASTER_EXCEL_PATH)
                if not custs:
                    # Misschien uploadde Nick zijn originele 'Overzicht speciale voorwaarden klanten.xlsx'
                    with open(VOORWAARDEN_PATH, "wb") as f:
                        f.write(raw_bytes)
                    custs = parse_voorwaarden_excel(VOORWAARDEN_PATH)
                    generate_master_klantenconfig_excel(custs, MASTER_EXCEL_PATH)
                save_config_json(custs, CONFIG_JSON_PATH)
                act_cnt = sum(1 for c in custs if c.get("actief"))
                self._send_json({"ok": True, "message": f"Klantenconfiguratie ingeladen ({act_cnt} actieve / {len(custs)} totale klanten)!"})
            else:
                self._send_json({"ok": False, "error": "Onbekend bestandstype"}, 400)

        elif parsed.path == "/api/generate_single":
            def _action():
                qs = parse_qs(parsed.query)
                cid = qs.get("id", [""])[0]
                customers = load_config_json()
                cust = next((c for c in customers if c["id"] == cid), None)
                if not cust:
                    return {"ok": False, "error": "Klant niet gevonden"}, 404
                t0 = time.time()
                settings = load_campaign_settings()
                xlsx_path = generate_customer_workbook(cust, settings=settings)
                eml_path = generate_customer_eml(cust, xlsx_path, settings=settings)
                audit = audit_workbook_security(xlsx_path)
                ms = int((time.time() - t0) * 1000)
                return {
                    "ok": True,
                    "xlsx_file": os.path.basename(xlsx_path),
                    "eml_file": os.path.basename(eml_path),
                    "audit": audit,
                    "elapsed_ms": ms,
                }, 200
            self._run_generation_action(_action)

        elif parsed.path == "/api/save_and_generate":
            def _action():
                length = int(self.headers.get("Content-Length", "0"))
                updated = json.loads(self.rfile.read(length).decode("utf-8"))
                customers = load_config_json()
                for i, c in enumerate(customers):
                    if c["id"] == updated["id"]:
                        customers[i] = updated
                        break
                save_config_json(customers)
                generate_master_klantenconfig_excel(customers)
                settings = load_campaign_settings()
                xlsx_path = generate_customer_workbook(updated, settings=settings)
                eml_path = generate_customer_eml(updated, xlsx_path, settings=settings)
                return {
                    "ok": True,
                    "xlsx_file": os.path.basename(xlsx_path),
                    "eml_file": os.path.basename(eml_path),
                }, 200
            self._run_generation_action(_action)

        elif parsed.path == "/api/generate_all":
            def _action():
                t0 = time.time()
                settings = load_campaign_settings()
                customers = [c for c in load_config_json() if c.get("actief")]
                if not customers:
                    return {"ok": False, "error": "Geen actieve klanten gevonden in de klantenconfiguratie."}, 400
                for cust in customers:
                    xlsx_path = generate_customer_workbook(cust, settings=settings)
                    generate_customer_eml(cust, xlsx_path, settings=settings)
                generate_dynamics_fo_export(customers, settings=settings)
                sec = round(time.time() - t0, 1)
                return {"ok": True, "count": len(customers), "elapsed_sec": sec}, 200
            self._run_generation_action(_action)

        elif parsed.path in ("/api/generate_dynamics_fo", "/api/generate_navision"):
            def _action():
                settings = load_campaign_settings()
                customers = [c for c in load_config_json() if c.get("actief")]
                d365_path = generate_dynamics_fo_export(customers, settings=settings)
                return {"ok": True, "file": os.path.basename(d365_path)}, 200
            self._run_generation_action(_action)

        elif parsed.path == "/api/export_master":
            def _action():
                customers = load_config_json()
                m_path = generate_master_klantenconfig_excel(customers)
                return {"ok": True, "file": os.path.basename(m_path)}, 200
            self._run_generation_action(_action)

        elif parsed.path == "/api/check_updates":
            if not self._is_local_origin():
                self._send_json({"ok": False, "error": "Alleen lokaal toegestaan"}, 403)
                return
            res = check_and_apply_updates()
            if res.get("ok") and res.get("updated"):
                PENDING_RESTART_ARGS = [
                    f"--updated={','.join(res['updated'])}",
                    "--no-browser",
                ]
                res["restarting"] = True
                res["old_pid"] = os.getpid()
                self._send_json(res)
                self.wfile.flush()
                threading.Thread(target=self.server.shutdown, daemon=True).start()
            else:
                self._send_json(res)

        elif parsed.path == "/api/shutdown":
            if not self._is_local_origin():
                self._send_json({"ok": False, "error": "Alleen lokaal toegestaan"}, 403)
                return
            PENDING_RESTART_ARGS = None
            self._send_json({"ok": True, "message": "VDM Studio is afgesloten."})
            self.wfile.flush()
            threading.Thread(target=self.server.shutdown, daemon=True).start()

        elif parsed.path == "/api/open_folder":
            os.makedirs(OUT_DIR, exist_ok=True)
            if sys.platform == "darwin":
                subprocess.Popen(["open", OUT_DIR])
            elif sys.platform.startswith("win"):
                subprocess.Popen(["explorer", OUT_DIR])
            self._send_json({"ok": True})

        elif parsed.path == "/api/pakbon/upload":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            fname = os.path.basename(payload.get("filename", "Orderregels.xlsx"))
            raw_bytes = base64.b64decode(payload.get("content_base64", ""))
            try:
                os.makedirs(pakbon_engine.PAKBON_UPLOAD_DIR, exist_ok=True)
                dest = os.path.join(pakbon_engine.PAKBON_UPLOAD_DIR, fname)
                with open(dest, "wb") as f:
                    f.write(raw_bytes)
                st = pakbon_engine.parse_fo_orderregels_xlsx(dest)
                pakbon_engine.save_pakbon_state(st)
                views = pakbon_engine.build_role_views(st["rows"])
                self._send_json({
                    "ok": True,
                    "loaded": True,
                    "state": st,
                    "views": {
                        "picker": views["picker"],
                        "chauffeur": views["chauffeur"],
                        "nick": views["nick"],
                    },
                    "stats": views["stats"],
                })
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 400)

        elif parsed.path == "/api/pakbon/toggle_niet_gelakt":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            row_id = payload.get("row_id")
            st = pakbon_engine.load_pakbon_state()
            if not st:
                self._send_json({"ok": False, "error": "Geen orderlijst geladen"}, 404)
                return
            for r in st.get("rows", []):
                if r.get("id") == row_id and not r.get("is_retour"):
                    r["niet_gelakt"] = not bool(r.get("niet_gelakt"))
                    break
            pakbon_engine.save_pakbon_state(st)
            views = pakbon_engine.build_role_views(st["rows"])
            self._send_json({
                "ok": True,
                "loaded": True,
                "state": st,
                "views": {
                    "picker": views["picker"],
                    "chauffeur": views["chauffeur"],
                    "nick": views["nick"],
                },
                "stats": views["stats"],
            })

        elif parsed.path == "/api/pakbon/reset_gelakt":
            st = pakbon_engine.load_pakbon_state()
            if not st:
                self._send_json({"ok": False, "error": "Geen orderlijst geladen"}, 404)
                return
            for r in st.get("rows", []):
                if not r.get("is_retour"):
                    r["niet_gelakt"] = False
            pakbon_engine.save_pakbon_state(st)
            views = pakbon_engine.build_role_views(st["rows"])
            self._send_json({
                "ok": True,
                "loaded": True,
                "state": st,
                "views": {
                    "picker": views["picker"],
                    "chauffeur": views["chauffeur"],
                    "nick": views["nick"],
                },
                "stats": views["stats"],
            })

        elif parsed.path == "/api/pakbon/set_opmerking":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
            st = pakbon_engine.load_pakbon_state()
            if not st:
                self._send_json({"ok": False, "error": "Geen orderlijst geladen"}, 404)
                return
            st["opmerking"] = str(payload.get("opmerking") or "").strip()
            pakbon_engine.save_pakbon_state(st)
            self._send_json({"ok": True, "opmerking": st["opmerking"]})

        elif parsed.path == "/api/pakbon/export_pdf":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
            st = pakbon_engine.load_pakbon_state()
            if not st:
                self._send_json({"ok": False, "error": "Geen orderlijst geladen"}, 404)
                return
            try:
                raw_roles = payload.get("roles") if "roles" in payload else ["picker", "chauffeur", "nick"]
                roles = pakbon_engine.normalize_pakbon_roles(raw_roles)
                if "opmerking" in payload:
                    st["opmerking"] = str(payload.get("opmerking") or "").strip()
                    pakbon_engine.save_pakbon_state(st)
                pdf_path = pakbon_engine.generate_pakbon_pdf(st, roles=roles)
                fname = os.path.basename(pdf_path)
                self._send_json({
                    "ok": True,
                    "filename": fname,
                    "url": f"/api/pakbon/download/{fname}",
                })
            except ValueError as e:
                self._send_json({"ok": False, "error": str(e)}, 400)
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 500)

        elif parsed.path == "/api/pakbon/export_xlsx":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
            st = pakbon_engine.load_pakbon_state()
            if not st:
                self._send_json({"ok": False, "error": "Geen orderlijst geladen"}, 404)
                return
            try:
                if "opmerking" in payload:
                    st["opmerking"] = str(payload.get("opmerking") or "").strip()
                    pakbon_engine.save_pakbon_state(st)
                xlsx_path = pakbon_engine.generate_pakbon_xlsx(st)
                fname = os.path.basename(xlsx_path)
                self._send_json({
                    "ok": True,
                    "filename": fname,
                    "url": f"/api/pakbon/download/{fname}",
                })
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 500)

        elif parsed.path == "/api/pakbon/open_folder":
            os.makedirs(pakbon_engine.PAKBON_OUT_DIR, exist_ok=True)
            if sys.platform == "darwin":
                subprocess.Popen(["open", pakbon_engine.PAKBON_OUT_DIR])
            elif sys.platform.startswith("win"):
                subprocess.Popen(["explorer", pakbon_engine.PAKBON_OUT_DIR])
            self._send_json({"ok": True})

        # ── MODULE 3: WEEKPLANNING VRACHTWAGEN (Ma–Vr) ──────────────────────
        elif parsed.path == "/api/weekplan/scan":
            st = weekplan_engine.scan_weekplan_folder()
            st_copy = json.loads(json.dumps(st))
            st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
            st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(st)
            health = weekplan_engine.check_optimizer_health(st.get("settings"))
            self._send_json({
                "ok": True,
                "state": st_copy,
                "address_book": weekplan_engine.load_address_book(),
                "health": health,
            })

        elif parsed.path == "/api/weekplan/upload":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            files_in = []
            for fobj in payload.get("files") or []:
                files_in.append({
                    "filename": fobj.get("filename", "backorder.xlsx"),
                    "bytes": base64.b64decode(fobj.get("data_b64", "")),
                })
            try:
                res = weekplan_engine.save_uploaded_backorders(files_in)
                st_copy = json.loads(json.dumps(res["state"]))
                st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
                st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(res["state"])
                res["state"] = st_copy
                self._send_json(res)
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 400)

        elif parsed.path == "/api/weekplan/clear_folder":
            res = weekplan_engine.clear_weekplan_drop_folder()
            st_copy = json.loads(json.dumps(res["state"]))
            st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
            st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(res["state"])
            res["state"] = st_copy
            self._send_json(res)

        elif parsed.path == "/api/weekplan/update_item":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            item_id = payload.get("id")
            patch = payload.get("patch") or {}
            st = weekplan_engine.load_weekplan_state()
            target = next((it for it in st.get("items") or [] if it["id"] == item_id), None)
            if not target:
                self._send_json({"ok": False, "error": "Backorder-item niet gevonden"}, 404)
                return
            allowed_keys = ("load_units", "load_confirmed", "blocked_days", "blocked_days_edited", "priority", "locked_day", "locked_trip", "note")
            for k in allowed_keys:
                if k in patch:
                    target[k] = patch[k]
            weekplan_engine.save_weekplan_state(st)
            st_copy = json.loads(json.dumps(st))
            st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
            st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(st)
            self._send_json({"ok": True, "state": st_copy})

        elif parsed.path == "/api/weekplan/week_schedule":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            st = weekplan_engine.load_weekplan_state()
            try:
                weekplan_engine.update_week_schedule(st, payload)
                st_copy = json.loads(json.dumps(st))
                st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
                st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(st)
                self._send_json({"ok": True, "state": st_copy})
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 400)

        elif parsed.path == "/api/weekplan/settings":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            st = weekplan_engine.load_weekplan_state()
            if payload.get("api_url"):
                st["settings"]["api_url"] = str(payload["api_url"]).strip().rstrip("/")
            if payload.get("api_key"):
                weekplan_engine.save_api_key(payload["api_key"])
            if isinstance(payload.get("depot"), dict):
                old_dep = st["settings"]["depot"]
                new_dep = payload["depot"]
                if (old_dep.get("address"), old_dep.get("zipcode"), old_dep.get("city")) != (
                    new_dep.get("address"), new_dep.get("zipcode"), new_dep.get("city")
                ):
                    new_dep["lat"] = None
                    new_dep["lng"] = None
                old_dep.update(new_dep)
            if isinstance(payload.get("params"), dict):
                st["settings"]["params"].update(payload["params"])
            if "drivers" in payload and isinstance(payload.get("drivers"), list):
                st["settings"]["drivers"] = weekplan_engine._normalize_drivers(payload["drivers"])
            if "company_closures" in payload and isinstance(payload.get("company_closures"), list):
                st["settings"]["company_closures"] = weekplan_engine._normalize_closures(payload["company_closures"])
            st["settings"] = weekplan_engine._deep_merge_settings(st["settings"])
            st["week_schedule"] = weekplan_engine._normalize_week_schedule(st.get("week_schedule"), st["settings"]["drivers"])
            weekplan_engine.save_weekplan_state(st)
            st_copy = json.loads(json.dumps(st))
            st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
            st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(st)
            health = weekplan_engine.check_optimizer_health(st.get("settings"))
            self._send_json({"ok": True, "state": st_copy, "health": health})

        elif parsed.path == "/api/weekplan/addresses/save":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            try:
                weekplan_engine.upsert_address_entry(payload)
                st = weekplan_engine.load_weekplan_state()
                weekplan_engine.refresh_items_with_address_book(st)
                weekplan_engine.save_weekplan_state(st)
                st_copy = json.loads(json.dumps(st))
                st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
                st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(st)
                self._send_json({"ok": True, "address_book": weekplan_engine.load_address_book(), "state": st_copy})
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 400)

        elif parsed.path == "/api/weekplan/addresses/delete":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            weekplan_engine.delete_address_entry(payload.get("id", ""))
            st = weekplan_engine.load_weekplan_state()
            weekplan_engine.refresh_items_with_address_book(st)
            weekplan_engine.save_weekplan_state(st)
            st_copy = json.loads(json.dumps(st))
            st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
            st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(st)
            self._send_json({"ok": True, "address_book": weekplan_engine.load_address_book(), "state": st_copy})

        elif parsed.path == "/api/weekplan/addresses/import":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            try:
                raw_bytes = base64.b64decode(payload.get("data_b64", ""))
                res = weekplan_engine.import_dynamics_addresses_bytes(payload.get("filename", "adressen.csv"), raw_bytes)
                st = weekplan_engine.load_weekplan_state()
                weekplan_engine.refresh_items_with_address_book(st)
                weekplan_engine.save_weekplan_state(st)
                st_copy = json.loads(json.dumps(st))
                st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
                st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(st)
                res["address_book"] = weekplan_engine.load_address_book()
                res["state"] = st_copy
                self._send_json(res)
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 400)

        elif parsed.path == "/api/weekplan/optimize":
            st = weekplan_engine.load_weekplan_state()
            weekplan_engine.refresh_items_with_address_book(st)
            try:
                weekplan_engine.run_weekplan_optimize(st)
                st_copy = json.loads(json.dumps(st))
                st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
                st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(st)
                self._send_json({"ok": True, "state": st_copy})
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 502)

        elif parsed.path == "/api/weekplan/recalculate":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            st = weekplan_engine.load_weekplan_state()
            try:
                weekplan_engine.run_weekplan_recalculate(
                    st,
                    payload.get("assignments") or [],
                    auto_order_stops=bool(payload.get("auto_order_stops", True)),
                )
                st_copy = json.loads(json.dumps(st))
                st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
                st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(st)
                self._send_json({"ok": True, "state": st_copy})
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 502)

        elif parsed.path == "/api/weekplan/export_pdf":
            st = weekplan_engine.load_weekplan_state()
            try:
                res = weekplan_engine.generate_weekplan_pdf(st)
                res["url"] = f"/api/weekplan/download/{res['filename']}"
                self._send_json(res)
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 400)

        elif parsed.path == "/api/weekplan/export_json":
            st = weekplan_engine.load_weekplan_state()
            try:
                res = weekplan_engine.export_weekplan_exchange_json(st)
                res["url"] = f"/api/weekplan/download/{res['filename']}"
                self._send_json(res)
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 400)

        elif parsed.path == "/api/weekplan/import_result_json":
            length = int(self.headers.get("Content-Length", "0"))
            raw_bytes = self.rfile.read(length)
            st = weekplan_engine.load_weekplan_state()
            try:
                weekplan_engine.import_weekplan_result_json(st, raw_bytes)
                st_copy = json.loads(json.dumps(st))
                st_copy["settings"]["api_key_masked"] = weekplan_engine.mask_api_key(weekplan_engine.load_api_key())
                st_copy["resolved_week"] = weekplan_engine.resolve_week_schedule(st)
                self._send_json({"ok": True, "state": st_copy})
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 400)

        elif parsed.path == "/api/weekplan/send_to_pakbon":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            st = weekplan_engine.load_weekplan_state()
            try:
                res = weekplan_engine.send_customer_to_pakbon(st, payload.get("id"))
                self._send_json(res)
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, 400)

        elif parsed.path == "/api/weekplan/open_folder":
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8")) if length else {}
            weekplan_engine.ensure_weekplan_dirs()
            target_dir = weekplan_engine.WEEKPLAN_OUT_DIR if payload.get("which") == "output" else weekplan_engine.WEEKPLAN_DROP_DIR
            if sys.platform == "darwin":
                subprocess.Popen(["open", target_dir])
            elif sys.platform.startswith("win"):
                subprocess.Popen(["explorer", target_dir])
            self._send_json({"ok": True})
        else:
            self.send_error(404)


def is_port_in_use(port):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        return s.connect_ex(("127.0.0.1", port)) == 0


def _restart_self(extra_args):
    """Herstart VDM Studio in hetzelfde terminalvenster (ook op Windows)."""
    cmd = [sys.executable, os.path.abspath(__file__), *extra_args]
    if sys.platform.startswith("win"):
        rc = subprocess.call(cmd)
        sys.exit(rc)
    os.execv(sys.executable, cmd)


def _request_running_server_shutdown(port, timeout=3.0):
    """Vraagt een draaiende lokale server netjes af te sluiten en wacht tot de poort vrij is."""
    try:
        req = urllib.request.Request(f"http://127.0.0.1:{port}/api/shutdown", method="POST")
        with urllib.request.urlopen(req, timeout=1.5):
            pass
    except Exception:
        pass
    deadline = time.time() + timeout
    while time.time() < deadline:
        if not is_port_in_use(port):
            return True
        time.sleep(0.1)
    return not is_port_in_use(port)


def main():
    global JUST_UPDATED_FILES, PENDING_RESTART_ARGS

    open_browser = "--no-browser" not in sys.argv[1:]
    # Als we herstart zijn na een silent update, lees welke bestanden geüpdatet zijn
    for arg in sys.argv[1:]:
        if arg.startswith("--updated="):
            JUST_UPDATED_FILES = [x for x in arg.split("=", 1)[1].split(",") if x]

    # Silent auto-update check bij het opstarten (alleen als we nog niet net herstart zijn)
    if not JUST_UPDATED_FILES:
        res = check_and_apply_updates()
        if res.get("ok") and res.get("updated"):
            upd_str = ",".join(res["updated"])
            print(f"  [Auto-update] Bijgewerkt: {upd_str} — herstarten...")
            if is_port_in_use(PORT):
                _request_running_server_shutdown(PORT)
            # Herstart het proces direct met de nieuw binnengehaalde code
            _restart_self([f"--updated={upd_str}"])
        elif not res.get("ok"):
            print(f"  [Auto-update] Waarschuwing: {res.get('message', 'onbekende fout')}")

    if not os.path.exists(MASTER_EXCEL_PATH) and os.path.exists(VOORWAARDEN_PATH):
        customers = parse_voorwaarden_excel(VOORWAARDEN_PATH)
        save_config_json(customers)
        generate_master_klantenconfig_excel(customers)

    url = f"http://127.0.0.1:{PORT}"
    if is_port_in_use(PORT):
        print("=" * 68)
        print(f"  VDM Prijslijst Studio draait al op {url}!")
        print("  Het scherm wordt nu geopend in je browser...")
        print("=" * 68)
        if open_browser:
            try:
                webbrowser.open(url)
            except Exception:
                pass
        return

    print("=" * 68)
    print(f"  VDM Prijslijst Studio v{APP_VERSION} (100% Lokaal & Offline)")
    print(f"  Open in je browser: {url}")
    print("  Druk op Ctrl+C om af te sluiten.")
    print("=" * 68)
    if open_browser:
        try:
            webbrowser.open(url)
        except Exception:
            pass
    server = ReusableHTTPServer(("127.0.0.1", PORT), StudioHandler)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nAfgesloten.")
    finally:
        server.server_close()

    if PENDING_RESTART_ARGS is not None:
        args = list(PENDING_RESTART_ARGS)
        PENDING_RESTART_ARGS = None
        _restart_self(args)


if __name__ == "__main__":
    main()
