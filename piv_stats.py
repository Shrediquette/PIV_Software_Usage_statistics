#!/usr/bin/env python3
# encoding: utf-8
"""
PIV Software Academic Usage Statistics
=======================================
Fetches data from OpenAlex to compare how often PIV software packages
appear in the scientific literature, and in which research fields.

Unified methodology (same metric applied across all software):
  - Full-text boolean search using quoted exact phrases:
      default.search:"SoftwareName" AND "particle image velocimetry"
  - "particle image velocimetry" must appear literally in the text —
    this ensures PIV context without relying on ML concept tags
  - Spelling variants covered with OR:
      ("OpenPIV" OR "open piv") AND "particle image velocimetry"
  - Commercial software: company name must also appear:
      "Dantec" AND "Dynamic Studio" AND "particle image velocimetry"

This ensures:
  (a) Names are found in full text (title + abstract + body where indexed)
  (b) PIV context is guaranteed by the literal phrase in text
  (c) Same metric for every package — applied identically across all software
  (d) Quoted phrases prevent stemming false-positives

Run:  python piv_stats.py
Output: output/piv_report.html   (interactive Plotly report)
        output/piv_data.xlsx      (all data as Excel workbook)
"""

import html as html_lib
import json
import os
import re
import sys
import time
import urllib.parse
from datetime import date
from pathlib import Path

import requests
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
EMAIL = "thielickeoptolution@gmail.com"   # OpenAlex polite-pool identifier
YEAR_WINDOW = 10             # how many fully completed years to analyse
YEAR_MAX = date.today().year - 1  # last fully completed year
YEAR_MIN = YEAR_MAX - YEAR_WINDOW + 1  # e.g. 2016 when YEAR_MAX is 2025
CACHE_DIR = Path("cache")
OUTPUT_DIR = Path("output")
# Public address of the published report (GitHub Pages, served from docs/).
# Used for search-engine and link-preview tags.
PAGE_URL = "https://shrediquette.github.io/PIV_Software_Usage_statistics/"
BASE_URL = "https://api.openalex.org"
REQUEST_DELAY = 0.15          # seconds between API calls (polite crawling)
# Free OpenAlex API key (https://openalex.org/settings/api). Without a key the
# daily budget is tiny and shared per IP address, which is not enough on
# GitHub's shared runners. Read from the environment so it never lands in git.
OPENALEX_API_KEY = os.environ.get("OPENALEX_API_KEY", "").strip()
MAX_RETRIES = 6               # attempts per request on 429 / 5xx / network error
MAX_RETRY_WAIT = 120          # seconds; if OpenAlex asks for longer, give up
TOP_N_FIELDS = 12             # fields shown in distributions
TOP_N_JOURNALS = 10
TOP_N_COUNTRIES = 15

# ---------------------------------------------------------------------------
# Software registry
# ---------------------------------------------------------------------------
# Unified metric for ALL software:
#   default.search:<fulltext_query>,publication_year:<YEAR_MIN>-<YEAR_MAX>
#
# fulltext_query : term(s) passed to OpenAlex default.search (searches title,
#                 abstract, and full-text body where indexed).  Quote phrases
#                 to avoid stemming false-positives (e.g. "PaIRS-UniNa").
#
# Every fulltext_query includes the literal phrase "particle image
# velocimetry", so multi-purpose software names are only counted in a PIV
# context.  No ML concept/topic tags are used.
#
# cite_ids : kept for reference / future supplementary analysis only.
# ---------------------------------------------------------------------------
SOFTWARE = [
    # ---- Open-source ----
    {
        "id": "pivlab",
        "name": "PIVlab",
        "category": "Open Source",
        "developer": "W. Thielicke",
        "url": "https://github.com/Shrediquette/PIVlab",
        "color": "#1565C0",
        "fulltext_query": '("PIVlab" OR "PIV lab") AND "particle image velocimetry"',
        "cite_ids": ["W2138221697", "W3172557238"],
        "active_since": 2010,
        "note": 'Exact phrase "PIVlab" + PIV phrase',
    },
    {
        "id": "matpiv",
        "name": "MatPIV",
        "category": "Open Source",
        "developer": "J.K. Sveen",
        "url": "https://github.com/alexlib/matpiv",
        "color": "#2E7D32",
        "fulltext_query": '"MatPIV" AND "particle image velocimetry"',
        "cite_ids": ["W593841176"],
        "active_since": 2000,
        "note": 'Exact phrase "MatPIV" + PIV phrase',
    },
    {
        "id": "geopiv",
        "name": "GeoPIV / GeoPIV-RG",
        "category": "Free / Academic",
        "developer": "White, Stanier et al.",
        "url": "https://www.geopivrg.com/",
        "color": "#6A1B9A",
        "fulltext_query": '("GeoPIV" OR "GeoPIV-RG" OR "Geo PIV") AND "particle image velocimetry"',
        "cite_ids": ["W2199344813"],
        "active_since": 2003,
        "note": '"GeoPIV" OR "GeoPIV-RG" OR "Geo PIV" (spacing variant; all geotechnical) + PIV phrase',
    },
    {
        "id": "openpiv",
        "name": "OpenPIV",
        "category": "Open Source",
        "developer": "OpenPIV Team",
        "url": "https://www.openpiv.net/",
        "color": "#00838F",
        "fulltext_query": '("OpenPIV" OR "open piv" OR "openpiv-matlab" OR "openpiv matlab") AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2010,
        "note": '"OpenPIV" OR "open piv" OR "openpiv-matlab" OR "openpiv matlab" + PIV phrase',
    },
    {
        "id": "pairs_unina",
        "name": "PaIRS-UniNa",
        "category": "Free / Academic",
        "developer": "Univ. of Naples",
        "url": "https://www.pairs.unina.it/",
        "color": "#E65100",
        "fulltext_query": '"PaIRS-UniNa" AND "particle image velocimetry"',
        "cite_ids": ["W4400499824"],
        "active_since": 2016,
        "note": 'Exact phrase "PaIRS-UniNa" + PIV phrase (unquoted "PaIRS" matches "pairs")',
    },
    {
        "id": "fluidimage",
        "name": "FluidImage",
        "category": "Open Source",
        "developer": "P. Augier et al.",
        "url": "https://github.com/fluiddyn/fluidimage",
        "color": "#558B2F",
        "fulltext_query": '("fluidimage" OR "fluiddyn") AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2016,
        "note": '"fluidimage" OR "fluiddyn" (parent project) + PIV phrase',
    },
    {
        "id": "uvmat",
        "name": "UVMAT / CIVx",
        "category": "Open Source",
        "developer": "J.-M. Foucaut et al.",
        "url": "https://legi.gricad-pages.univ-grenoble-alpes.fr/soft/uvmat-doc/",
        "color": "#4527A0",
        "fulltext_query": '"UVMAT" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2003,
        "note": 'Exact phrase "UVMAT" + PIV phrase',
    },
    {
        "id": "jpiv",
        "name": "JPIV",
        "category": "Open Source",
        "developer": "P. Vennemann",
        "url": "https://github.com/eguvep/jpiv",
        "color": "#AD1457",
        "fulltext_query": '"JPIV" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2007,
        "note": 'Exact phrase "JPIV" + PIV phrase',
    },
    {
        "id": "gpiv",
        "name": "GPIV",
        "category": "Open Source",
        "developer": "G.H. de Graaf",
        "url": "https://gpiv.sourceforge.net/",
        "color": "#37474F",
        # Requiring "particle image velocimetry" in text eliminates medical false positives
        "fulltext_query": '"GPIV" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2005,
        "note": 'Exact phrase "GPIV" + PIV phrase (removes medical-literature false positives)',
    },
    {
        "id": "prana",
        "name": "PRANA",
        "category": "Open Source",
        "developer": "Eckstein & Vlachos",
        "url": "https://github.com/aether-lab/prana",
        "color": "#FF8F00",
        # "particle image velocimetry" phrase eliminates yoga/Sanskrit uses of "prana"
        "fulltext_query": '"PRANA" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2009,
        "note": 'Exact phrase "PRANA" + PIV phrase (removes non-PIV uses)',
    },
    {
        "id": "pivmat",
        "name": "PIVmat",
        "category": "Open Source",
        "developer": "F. Moisy",
        # Old home www.fast.u-psud.fr no longer resolves; File Exchange is current.
        "url": "https://www.mathworks.com/matlabcentral/fileexchange/10902",
        "color": "#BF360C",
        "fulltext_query": '"PIVmat" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2005,
        "note": 'Exact phrase "PIVmat" + PIV phrase',
    },
    {
        "id": "digiflow",
        "name": "DigiFlow",
        "category": "Commercial",
        "developer": "Dalziel Research Partners",
        "url": "https://www.damtp.cam.ac.uk/user/fdl/digiflow/digiflow.htm",
        "color": "#1B5E20",
        "fulltext_query": '"DigiFlow" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2000,
        "note": 'Exact phrase "DigiFlow" + PIV phrase',
    },
    {
        "id": "civx",
        "name": "CIVx",
        "category": "Open Source",
        "developer": "Gostiaux, Salort (ENS Lyon)",
        "url": "https://sourceforge.net/projects/civx/",
        "color": "#880E4F",
        "fulltext_query": '"CIVx" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2005,
        "note": 'Exact phrase "CIVx" + PIV phrase',
    },
    {
        "id": "mpiv",
        "name": "mpiv",
        "category": "Open Source",
        "developer": "N. Mori & K.-A. Chang",
        "url": "https://www.mathworks.com/matlabcentral/fileexchange/2411-mpiv",
        "color": "#9C27B0",
        # "mpiv" alone is contaminated: it matches "uPIV"/"micro-PIV" tokenisation
        # (bare "mpiv" + PIV phrase = 120, mostly microfluidics/blood-flow papers).
        # The toolbox is canonically cited as "mpiv (Mori & Chang, 2003)", so we
        # require both author surnames.  Empirical (2010-2025): bare=120, +Mori=42,
        # +Mori+Chang=35 (clean: riverine, tidal, estuary, bacterial, cloud PIV).
        "fulltext_query": '"mpiv" AND "Mori" AND "Chang" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2003,
        "note": '"mpiv" AND "Mori" AND "Chang" + PIV phrase (authors required: bare "mpiv" matches micro-PIV/uPIV)',
    },
    {
        "id": "dpivsoft",
        "name": "DPIVSoft",
        "category": "Open Source",
        "developer": "P. Meunier & T. Leweke",
        # P. Meunier's page (IRPHE) hosts the original Matlab DPIVSoft download.
        "url": "https://www.irphe.fr/~meunier/",
        "color": "#009688",
        # "DPIVSoft" is a highly specific token; 22/23 results co-occur with the
        # author "Meunier".  Empirical (2010-2025): "DPIVSoft" + PIV = 23 (clean).
        "fulltext_query": '"DPIVSoft" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2003,
        "note": 'Exact phrase "DPIVSoft" + PIV phrase (specific token; 22/23 co-occur with Meunier)',
    },
    {
        "id": "pivsuite",
        "name": "PIVsuite",
        "category": "Open Source",
        "developer": "PIVsuite project",
        "url": "https://www.mathworks.com/matlabcentral/fileexchange/45028-pivsuite",
        "color": "#3949AB",
        # Bare "PIVsuite" is specific and clean.  The two-word "PIV suite" is
        # generic and rejected (only +1 net, risks "suite of PIV tools" phrasing).
        # Empirical (2010-2025): "PIVsuite" + PIV = 6.
        "fulltext_query": '"PIVsuite" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2014,
        "note": 'Exact phrase "PIVsuite" + PIV phrase ("PIV suite" 2-word rejected as generic)',
    },
    {
        "id": "fluere",
        "name": "Fluere",
        "category": "Free / Academic",
        "developer": "Fluere project",
        "url": "https://www.softpedia.com/get/Science-CAD/Fluere.shtml",
        "color": "#7CB342",
        # "Fluere" is Latin for "to flow"; requiring the PIV phrase removes
        # non-software uses.  Empirical (2010-2025): "Fluere" + PIV = 7 (all PIV).
        "fulltext_query": '"Fluere" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2010,
        "note": 'Exact phrase "Fluere" + PIV phrase (PIV phrase removes Latin-word false positives)',
    },
    {
        "id": "edpiv",
        "name": "EDPIV",
        "category": "Free / Academic",
        "developer": "L. Gui",
        # lcgui.net no longer resolves; archived copy of the original site.
        "url": "https://web.archive.org/web/20190918032612/http://lcgui.net/",
        "color": "#F4511E",
        # "EDPIV" (Easy Digital PIV) is a specific token.  Empirical (2010-2025):
        # "EDPIV" + PIV = 10 (river surface velocimetry, microfluidics — all clean).
        "fulltext_query": '"EDPIV" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2003,
        "note": 'Exact phrase "EDPIV" + PIV phrase (specific token; clean)',
    },
    {
        "id": "pivtools",
        "name": "PIVtools",
        "category": "Open Source",
        "developer": "Taylor, Lawson & Ganapathisubramani (Univ. of Southampton)",
        "url": "https://github.com/MTT69/python-PIVTOOLs",
        "color": "#00ACC1",
        # Python PIV framework (planar, stereo, ensemble), GPL-3.0; described in
        # SoftwareX 35 (2026) 102967, doi:10.1016/j.softx.2026.102967.
        # Bare "PIVtools" is a specific token; "gpivtools" (the GPIV CLI suite)
        # is a different token and does not match.  The two-word "PIV tools" is
        # rejected as generic (same reasoning as "PIV suite").
        "fulltext_query": '"PIVtools" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2023,
        "note": 'Exact phrase "PIVtools" + PIV phrase ("PIV tools" 2-word rejected as generic)',
    },
    # ---- Commercial (company name required) ----
    {
        "id": "lavision_davis",
        "name": "LaVision DaVis",
        "category": "Commercial",
        "developer": "LaVision GmbH",
        "url": "https://www.lavision.de/en/products/davis-software/",
        "color": "#C62828",
        # Company "LaVision" AND software "DaVis" as separate terms (not adjacent phrase).
        # Reason: papers routinely write "DaVis 8.3 (LaVision, Göttingen)" where the
        # words are not adjacent.  Adjacent-phrase search misses ~3× papers.
        # This aligns with the methodology of the PIVlab popularity blog post (2022).
        # "FlowMaster" is LaVision's name for its (DaVis-based) PIV system; some
        # papers name only that.  Empirical (2016-2025): DaVis-only = 1512,
        # +FlowMaster = 1550 (+38, all PIV).
        "fulltext_query": '"LaVision" AND ("DaVis" OR "FlowMaster") AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 1995,
        "note": '"LaVision" (company) AND ("DaVis" OR "FlowMaster", non-adjacent) AND PIV phrase',
    },
    {
        "id": "dantec_ds",
        "name": "Dantec Dynamic Studio / FlowManager",
        "category": "Commercial",
        "developer": "Dantec Dynamics",
        "url": "https://www.dantecdynamics.com/components/dynamicstudio/",
        "color": "#FF6F00",
        # Company "Dantec" AND software (DynamicStudio = current, FlowManager =
        # its pre-2010 predecessor) AND PIV phrase.  FlowManager merged in here
        # since it is the same vendor's earlier PIV package.  Requiring "Dantec"
        # disambiguates the generic two-word "Flow Manager" spelling.
        # Empirical (2010-2025): DynamicStudio-only=404, +FlowManager/Flow Manager=463.
        "fulltext_query": '"Dantec" AND ("Dynamic Studio" OR "dynamicstudio" OR "FlowManager" OR "Flow Manager") AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 1998,
        "note": '"Dantec" AND (DynamicStudio | FlowManager spellings) AND PIV phrase (FlowManager = pre-2010 predecessor, merged)',
    },
    {
        "id": "tsi_insight",
        "name": "TSI Insight",
        "category": "Commercial",
        "developer": "TSI Inc.",
        # TSI lists its PIV systems (Insight 4G) under discontinued products.
        "url": "https://tsi.com/discontinued-products/piv-system-2d-measurement",
        "color": "#00695C",
        # "TSI Insight" phrase includes company + software; "Insight 4G" is a newer version name.
        # "TSI" AND "Insight" separately is risky: "insight" is a very common English word.
        # "Insight 3G" is the version before 4G.  Empirical (2016-2025):
        # without 3G = 233, with 3G = 290 (+57).
        "fulltext_query": '("TSI Insight" OR "Insight 4G" OR "Insight4G" OR "Insight 3G" OR "Insight3G") AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 1999,
        "note": 'Phrase "TSI Insight" OR "Insight 4G"/"Insight 3G" (version names, both spellings) + PIV phrase',
    },
    {
        "id": "pivview",
        "name": "PIVview",
        "category": "Commercial",
        "developer": "PIVTEC GmbH",
        "url": "https://www.pivtec.com/pivview.html",
        "color": "#4A148C",
        # Software name "PIVview" OR company "PIVTEC"
        "fulltext_query": '("PIVview" OR "PIVTEC") AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2000,
        "note": '"PIVview" (software) OR "PIVTEC" (company) + PIV phrase',
    },
    {
        "id": "idt_provision",
        "name": "IDT ProVision",
        "category": "Commercial",
        "developer": "IDT",
        # The old page now redirects to idtcameras.com, which no longer lists
        # proVISION; archived copy of the product page.
        "url": "https://web.archive.org/web/20250116141853/https://idtvision.com/products/software/provision/",
        "color": "#01579B",
        # Company "IDT" AND software "ProVision" AND PIV phrase
        "fulltext_query": '"IDT" AND "ProVision" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2005,
        "note": '"IDT" (company) AND "ProVision" (software) AND PIV phrase',
    },
    {
        "id": "microvec",
        "name": "MicroVec",
        "category": "Commercial",
        "developer": "MicroVec Inc.",
        "url": "https://piv.com.sg/piv-products/microvec-piv-software/",
        "color": "#1A237E",
        "fulltext_query": '"MicroVec" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2005,
        "note": 'Exact phrase "MicroVec" + PIV phrase',
    },
    {
        "id": "flownizer",
        "name": "Flownizer",
        "category": "Commercial",
        "developer": "Ditect Co. Ltd.",
        "url": "https://www.ditect.co.jp/en/software/flownizer.html",
        "color": "#E91E63",
        # Quoted exact phrase prevents stemming ("Flownizer" → "flown" without quotes).
        # "Ditect" is excluded: Ditect makes cameras used in many PIV labs regardless
        # of which PIV software they use — including it inflates the count ~10x.
        "fulltext_query": '"Flownizer" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2005,
        "note": 'Exact phrase "Flownizer" + PIV phrase; "Ditect" excluded (camera brand, not software)',
    },
    {
        "id": "ftrpiv",
        "name": "FTR-PIV",
        "category": "Commercial",
        "developer": "FlowTech Research",
        "url": "https://www.ft-r.jp/en/piv-soft/",
        "color": "#795548",
        "fulltext_query": '("FTR-PIV" OR "FTRPIV") AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2005,
        "note": '"FTR-PIV" OR "FTRPIV" (one-word form; 12/13 co-occur with FlowTech) + PIV phrase',
    },
    {
        "id": "vidpiv",
        "name": "VidPIV",
        "category": "Commercial",
        "developer": "Oxford Lasers",
        # Oxford Lasers no longer lists PIV products (page 404); archived copy.
        "url": "https://web.archive.org/web/20191118183933/https://www.oxfordlasers.com/imaging/particle-image-velocimetry-piv/particle-image-velocimetry-software-vidpiv/",
        "color": "#9E9D24",
        "fulltext_query": '"VidPIV" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 1996,
        "note": 'Exact phrase "VidPIV" + PIV phrase',
    },
    {
        "id": "ila",
        "name": "ILA PIVtec",
        "category": "Commercial",
        "developer": "ILA GmbH / PIVtec",
        "url": "https://www.ila5150.de/components/software",
        "color": "#006064",
        # "PIVtec" is the specific product brand; "ILA" alone is too ambiguous
        "fulltext_query": '"PIVtec" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2000,
        "note": 'Exact phrase "PIVtec" (product brand) + PIV phrase',
    },
    {
        "id": "ysc",
        "name": "YSC Flow Analyzer",
        "category": "Commercial",
        "developer": "YSC Corp.",
        # ysctech.com no longer resolves; archived copy of the company site.
        "url": "https://web.archive.org/web/20180510112129/http://www.ysctech.com/",
        "color": "#4E342E",
        "fulltext_query": '"YSC" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2005,
        "note": 'Exact phrase "YSC" + PIV phrase',
    },
    {
        "id": "eyepiv",
        "name": "eyePIV",
        "category": "Commercial",
        "developer": "eye4you",
        "url": "https://eye-4you.com/eyepiv/",
        "color": "#5D4037",
        # GPU optical-flow velocimetry plug-in for eye4you's eyeMOTION software
        # (one vector per pixel, real time).  Related papers: Pimienta & Aider
        # ("live optical flow velocimetry").  "eyePIV" is a specific token, so
        # the company name is not also required (same as MicroVec, VidPIV).
        # Empirical (2016-2025): "eyePIV" + PIV = 1 (clean, the 2024 real-time
        # optical-flow PIV paper); "eyePIV" alone = same 1.  "eye PIV" rejected:
        # 8 hits, all noise ("multiple-eye PIV", PIV symposium proceedings).
        # "eye4you"/"eyeMOTION" + PIV = 0.
        "fulltext_query": '"eyePIV" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2024,
        "note": 'Exact phrase "eyePIV" + PIV phrase',
    },
    # ---- Added Nov 2026 after a broader search (general, river LSPIV, biology) ----
    # Empirical counts are for 2016-2025; sample titles were checked for each.
    {
        "id": "koncerto",
        "name": "Koncerto (Seika)",
        "category": "Commercial",
        "developer": "Seika Digital Image Corp.",
        "url": "https://www.seika-di.com/measurement/combustion/piv.html",
        "color": "#827717",
        # Specific product token.  Empirical: 24 (Japanese wind-tunnel, spray,
        # ventilation studies; clean).
        "fulltext_query": '"Koncerto" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2005,
        "note": 'Exact phrase "Koncerto" + PIV phrase',
    },
    {
        "id": "flowexpert",
        "name": "Flow Expert (Kato Koken)",
        "category": "Commercial",
        "developer": "Kato Koken Co., Ltd.",
        # Company site not reachable from outside Japan; product-family listing.
        "url": "https://www.ipros.com/product/detail/2000534076/",
        "color": "#C2185B",
        # "Flow Expert" alone is generic, so the company name is required.
        # Empirical: 20 (clean).
        "fulltext_query": '"Flow Expert" AND ("Kato Koken" OR "Katokoken") AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2005,
        "note": '"Flow Expert" AND company ("Kato Koken" | "Katokoken") + PIV phrase',
    },
    {
        "id": "folki",
        "name": "FOLKI-SPIV (ONERA)",
        "category": "Free / Academic",
        "developer": "ONERA (Champagnat et al.)",
        "url": "https://www.onera.fr/en/news/computing-power-at-the-service-of-measurement",
        "color": "#512DA8",
        # GPU Lucas-Kanade PIV (Champagnat et al., Exp Fluids 2011).  Specific
        # token; covers FOLKI, FOLKI-PIV and FOLKI-SPIV.  Empirical: 33 (ONERA
        # studies plus method comparisons).
        "fulltext_query": '"FOLKI" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2011,
        "note": 'Exact phrase "FOLKI" (covers FOLKI-PIV / FOLKI-SPIV) + PIV phrase',
    },
    {
        "id": "openopticalflow",
        "name": "OpenOpticalFlow",
        "category": "Open Source",
        "developer": "T. Liu (Western Michigan Univ.)",
        "url": "https://github.com/Tianshu-Liu/OpenOpticalFlow",
        "color": "#0097A7",
        # Covers OpenOpticalFlow_PIV too.  Empirical: 13 (clean).
        "fulltext_query": '"OpenOpticalFlow" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2017,
        "note": 'Exact phrase "OpenOpticalFlow" (covers OpenOpticalFlow_PIV) + PIV phrase',
    },
    {
        "id": "fudaa_lspiv",
        "name": "Fudaa-LSPIV",
        "category": "Free / Academic",
        "developer": "INRAE & EDF",
        "url": "https://riverhydraulics.riverly.inrae.fr/eng/tools/measurement-software/fudaa-lspiv",
        "color": "#689F38",
        # River-surface LSPIV.  Empirical: 92 (river discharge / UAV studies;
        # clean).
        "fulltext_query": '("Fudaa-LSPIV" OR "Fudaa LSPIV") AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2015,
        "note": '"Fudaa-LSPIV" OR "Fudaa LSPIV" + PIV phrase',
    },
    {
        "id": "river",
        "name": "RIVeR",
        "category": "Open Source",
        "developer": "A. Patalano et al. (UNC, Argentina)",
        "url": "https://github.com/aPatal/RIVeR",
        "color": "#D84315",
        # "RIVeR" alone matches the word "river" (search is case-insensitive),
        # so the full name is required.  Empirical: 62 (clean).  The looser
        # "RIVeR" AND "Patalano" (= 109) also matches papers citing Patalano's
        # other work, so it was rejected.
        "fulltext_query": '"Rectification of Image Velocity Results" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2017,
        "note": 'Full name "Rectification of Image Velocity Results" + PIV phrase ("RIVeR" alone = "river")',
    },
    {
        "id": "klt_iv",
        "name": "KLT-IV",
        "category": "Open Source",
        "developer": "M. Perks (Newcastle Univ.)",
        "url": "https://github.com/catchmentsci/klt-iv",
        "color": "#5C6BC0",
        # Specific token.  Empirical: 40 (river velocimetry; clean).
        "fulltext_query": '"KLT-IV" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2020,
        "note": 'Exact phrase "KLT-IV" + PIV phrase',
    },
    {
        "id": "hydro_stiv",
        "name": "Hydro-STIV",
        "category": "Commercial",
        "developer": "Hydro Technology Institute Co., Ltd.",
        "url": "https://hydrosoken.co.jp/en/hydrostiv/",
        "color": "#8D6E63",
        # Space-time image velocimetry for rivers (from I. Fujita's KU-STIV).
        # Empirical: 19 (clean).
        "fulltext_query": '("Hydro-STIV" OR "HydroSTIV") AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2016,
        "note": '"Hydro-STIV" OR "HydroSTIV" + PIV phrase',
    },
    {
        "id": "imagej_piv",
        "name": "ImageJ PIV plugin (Tseng)",
        "category": "Open Source",
        "developer": "Q. Tseng",
        "url": "https://sites.google.com/site/qingzongtseng/piv",
        "color": "#00897B",
        # Iterative PIV plugin for ImageJ/Fiji, widely used in cell biology.
        # "Tseng" as the anchor is too noisy (common surname: 171 hits), so the
        # plugin wording is required next to ImageJ/Fiji.  Empirical: 74
        # (mostly cell/tissue motion; a few doubtful).
        "fulltext_query": '("ImageJ" OR "Fiji") AND ("PIV plugin" OR "iterative PIV") AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2012,
        "note": '("ImageJ" OR "Fiji") AND ("PIV plugin" OR "iterative PIV") + PIV phrase',
    },
    {
        "id": "quickpiv",
        "name": "QuickPIV",
        "category": "Open Source",
        "developer": "M. Pereyra et al.",
        "url": "https://github.com/Marc-3d/quickPIV",
        "color": "#AFB42B",
        # 3D PIV in Julia for cell migration.  Empirical: 7 (clean).
        "fulltext_query": '"QuickPIV" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2021,
        "note": 'Exact phrase "QuickPIV" + PIV phrase',
    },
    {
        "id": "piv_myomonitor",
        "name": "PIV-MyoMonitor",
        "category": "Open Source",
        "developer": "Lee et al.",
        "url": "https://github.com/soahleelab/PIV-MyoMonitor",
        "color": "#7B1FA2",
        # Cardiac-organoid contractility (uses PIVlab's piv_FFTmulti).
        # Empirical: 7 (clean).
        "fulltext_query": '"PIV-MyoMonitor" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2024,
        "note": 'Exact phrase "PIV-MyoMonitor" + PIV phrase',
    },
    {
        "id": "revealer_rflow",
        "name": "Revealer RFlow",
        "category": "Commercial",
        "developer": "HF Agile Device Co., Ltd. (Revealer)",
        "url": "https://www.revealerhighspeed.com/products/particle-image-velocimetry-piv-measurement-system/",
        "color": "#546E7A",
        # PIV software bundled with Revealer PIV systems (2D2C, stereo, tomo,
        # micro).  Bare "RFlow" also matches "RFlow" = regurgitant flow in a
        # cardiology paper, so the brand "Revealer" is required.  Empirical
        # (2016-2025): with Revealer = 5 (clean, all 2023+); adding company
        # names "Agile Device" / "Fuhuang" finds no more RFlow papers.
        "fulltext_query": '("RFlow" OR "RFlow4" OR "RFlow 4") AND "Revealer" AND "particle image velocimetry"',
        "cite_ids": [],
        "active_since": 2023,
        "note": '("RFlow" | "RFlow4" | "RFlow 4") AND brand "Revealer" + PIV phrase',
    },
]

# ---------------------------------------------------------------------------
# OpenAlex API helper
# ---------------------------------------------------------------------------

_session = requests.Session()
_session.headers.update({"User-Agent": f"PIVStats/1.0 (mailto:{EMAIL})"})


class OpenAlexRateLimited(Exception):
    """OpenAlex keeps answering 429 (Too Many Requests) even after retrying.
    Usually this means the daily budget is used up, so there is no point in
    continuing: every further request would fail too."""


def _retry_wait(resp: requests.Response | None, attempt: int) -> float:
    """Seconds to wait before the next attempt: use the server's Retry-After
    header if it sent a number, otherwise exponential backoff (2, 4, 8, ...)."""
    if resp is not None:
        retry_after = resp.headers.get("Retry-After", "")
        if retry_after.strip().isdigit():
            return float(retry_after)
    return float(2 ** attempt)


def _openalex_get(endpoint: str, params: dict) -> dict:
    """GET from OpenAlex with API key, polite delay and retries.

    Retries on 429 (rate limited), 5xx (server hiccup) and network errors.
    If OpenAlex is still saying 429 after all retries, or asks us to wait
    longer than MAX_RETRY_WAIT, raise OpenAlexRateLimited so the whole run
    stops instead of quietly recording zeros.
    """
    p = {"mailto": EMAIL, **params}
    if OPENALEX_API_KEY:
        p["api_key"] = OPENALEX_API_KEY
    url = f"{BASE_URL}{endpoint}"

    for attempt in range(1, MAX_RETRIES + 1):
        resp = None
        try:
            resp = _session.get(url, params=p, timeout=60)
        except (requests.ConnectionError, requests.Timeout) as exc:
            if attempt == MAX_RETRIES:
                raise
            wait = _retry_wait(None, attempt)
            print(f"\n    (network error: {exc}; retry {attempt}/{MAX_RETRIES - 1} "
                  f"in {wait:.0f}s)", end="", flush=True)
            time.sleep(wait)
            continue

        if resp.status_code == 429 or resp.status_code >= 500:
            wait = _retry_wait(resp, attempt)
            if attempt == MAX_RETRIES or wait > MAX_RETRY_WAIT:
                if resp.status_code == 429:
                    raise OpenAlexRateLimited(
                        f"OpenAlex still answers 429 Too Many Requests after "
                        f"{attempt} attempt(s). "
                        f"The daily request budget is probably used up."
                    )
                resp.raise_for_status()
            print(f"\n    (HTTP {resp.status_code}; retry {attempt}/{MAX_RETRIES - 1} "
                  f"in {wait:.0f}s)", end="", flush=True)
            time.sleep(wait)
            continue

        resp.raise_for_status()
        time.sleep(REQUEST_DELAY)
        return resp.json()

    raise RuntimeError("unreachable")  # loop always returns or raises


def _cache_path(key: str) -> Path:
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    return CACHE_DIR / f"{key}.json"


def cached_get(cache_key: str, endpoint: str, params: dict, force: bool = False) -> dict:
    """GET with filesystem cache (one JSON file per query)."""
    cp = _cache_path(cache_key)
    if cp.exists() and not force:
        return json.loads(cp.read_text(encoding="utf-8"))
    data = _openalex_get(endpoint, params)
    cp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return data


def group_by_query(filter_str: str, group_by: str, cache_key: str,
                   extra_filter: str = "", per_page: int = 200) -> list[dict]:
    """
    Run an OpenAlex works query with group_by and return the group list.
    Also returns the total count as group_list[0]["_total"] = meta.count.
    """
    year_filter = f"publication_year:{YEAR_MIN}-{YEAR_MAX}"
    full_filter = ",".join(f for f in [filter_str, year_filter, extra_filter] if f)
    params = {
        "filter": full_filter,
        "group_by": group_by,
        "per_page": per_page,
    }
    # Year range in the cache name: a cached answer for another range is never reused
    data = cached_get(f"{cache_key}_{YEAR_MIN}-{YEAR_MAX}", "/works", params)
    groups = data.get("group_by", [])
    total = data.get("meta", {}).get("count", 0)
    # tag total onto first element for convenience
    if groups:
        groups[0]["_total"] = total
    else:
        groups = [{"_total": total}]
    return groups, total


def build_filter(sw: dict) -> str:
    """Build the OpenAlex filter string for a software entry.

    Unified strategy: full-text boolean search combining the software name
    (exact quoted phrase) with "particle image velocimetry" (also quoted).
    The PIV phrase is baked into every fulltext_query — no separate concept
    filter needed.
    """
    q = sw["fulltext_query"]
    return f"default.search:{q}"


# ---------------------------------------------------------------------------
# Data collection
# ---------------------------------------------------------------------------

def collect_yearly(sw: dict) -> dict[str, int]:
    """Return {year_str: paper_count} for the given software."""
    filt = build_filter(sw)
    cache_key = f"yearly_{sw['id']}"
    groups, _ = group_by_query(filt, "publication_year", cache_key)
    result = {}
    for g in groups:
        k = g.get("key", "")
        # keep only years inside the analysis window (safety net: the query
        # already filters by year, but totals must never include other years)
        if k and k.isdigit() and YEAR_MIN <= int(k) <= YEAR_MAX:
            result[k] = g.get("count", 0)
    return result


def collect_field_distribution(sw: dict) -> list[dict]:
    """Return top research fields for citing papers."""
    filt = build_filter(sw)
    cache_key = f"fields_{sw['id']}"
    # Use primary_topic.field.id (valid key); display name is in key_display_name
    groups, _ = group_by_query(filt, "primary_topic.field.id", cache_key, per_page=50)
    return [{"field": g.get("key_display_name", g["key"]), "count": g["count"]}
            for g in groups if g.get("key") and g.get("key_display_name")]


def collect_country_distribution(sw: dict) -> list[dict]:
    """Return top countries of citing paper authors."""
    filt = build_filter(sw)
    cache_key = f"countries_{sw['id']}"
    groups, _ = group_by_query(filt, "authorships.institutions.country_code",
                               cache_key, per_page=100)
    result = []
    for g in groups:
        key = g.get("key", "")
        if not key or key == "unknown":
            continue
        # key is a URI like https://openalex.org/countries/US — extract code
        iso2 = key.split("/")[-1] if "/" in key else key
        result.append({
            "country_code": iso2,
            "country": g.get("key_display_name", iso2),
            "count": g["count"],
        })
    return result


def collect_journal_distribution(sw: dict) -> list[dict]:
    """Return top journals/venues for citing papers."""
    filt = build_filter(sw)
    cache_key = f"journals_{sw['id']}"
    # Use source.id (valid); display name is in key_display_name
    groups, _ = group_by_query(filt, "primary_location.source.id",
                               cache_key, per_page=50)
    return [{"journal": g.get("key_display_name", g["key"]),
             "source_id": g.get("key", ""),
             "count": g["count"]}
            for g in groups if g.get("key") and g.get("key_display_name")]


def fetch_source_impacts(all_data: dict) -> dict[str, float | None]:
    """Fetch 2yr_mean_citedness for every unique journal seen across all software.
    Returns {openalex_source_uri: float | None}. A value of None means the lookup
    failed or the journal has no impact stat, and such journals are EXCLUDED from
    the weighted mean (rather than counted as a real 0.0, which would bias tools
    with obscure/newer venues downward). Results are persisted in a cache file."""
    cache_path = _cache_path("source_impacts")
    cache: dict[str, float | None] = (
        json.loads(cache_path.read_text(encoding="utf-8")) if cache_path.exists() else {}
    )

    all_ids = {
        j["source_id"]
        for dat in all_data.values()
        for j in dat.get("journals", [])
        if j.get("source_id")
    }
    missing = [sid for sid in all_ids if sid not in cache]

    if missing:
        print(f"\n    fetching {len(missing)} journal impact scores", end="", flush=True)
        for uri in missing:
            short_id = uri.split("/")[-1]
            try:
                data = _openalex_get(f"/sources/{short_id}", {})
                raw = (data.get("summary_stats") or {}).get("2yr_mean_citedness")
                # None = genuinely absent; keep it None so it's excluded, not zero.
                cache[uri] = float(raw) if raw is not None else None
            except OpenAlexRateLimited:
                # keep what we fetched so far, then stop the run
                cache_path.write_text(json.dumps(cache, ensure_ascii=False, indent=2),
                                      encoding="utf-8")
                raise
            except Exception:
                cache[uri] = None  # lookup failed -> exclude, don't count as 0
        cache_path.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
        print(" done")

    return cache


_failed_queries: list[str] = []   # every query that failed, for the sanity check


def _safe_collect(fn, sw: dict, default):
    """Run a collection function; return default on error (and remember the
    failure). A rate-limit stop is passed on, because then all later queries
    would fail as well."""
    try:
        return fn(sw)
    except OpenAlexRateLimited:
        raise
    except Exception as exc:
        print(f"\n    (warning: {fn.__name__} failed: {exc})", end="")
        _failed_queries.append(f"{sw['name']}: {fn.__name__} ({exc})")
        return default


def collect_piv_baseline() -> dict[str, int]:
    """Total PIV papers per year — papers containing the phrase
    'particle image velocimetry' in full text.  Used as denominator for
    market-share normalization (consistent with the per-software queries)."""
    cache_key = "piv_baseline_total"
    piv_filter = 'default.search:"particle image velocimetry"'
    groups, _ = group_by_query(piv_filter, "publication_year", cache_key)
    return {g["key"]: g["count"] for g in groups
            if g.get("key", "").isdigit() and YEAR_MIN <= int(g["key"]) <= YEAR_MAX}


def collect_all(force: bool = False) -> dict:
    """Collect all data for every software entry. Returns nested dict."""
    all_data = {}
    total_sw = len(SOFTWARE)
    for i, sw in enumerate(SOFTWARE, 1):
        name = sw["name"]
        print(f"  [{i:2d}/{total_sw}] {name} ...", end="", flush=True)
        yearly = _safe_collect(collect_yearly, sw, {})
        total = sum(yearly.values())
        fields = _safe_collect(collect_field_distribution, sw, [])
        countries = _safe_collect(collect_country_distribution, sw, [])
        journals = _safe_collect(collect_journal_distribution, sw, [])
        all_data[sw["id"]] = {
            "meta": sw,
            "yearly": yearly,
            "total": total,
            "fields": fields,
            "countries": countries,
            "journals": journals,
        }
        print(f" {total:5d} papers")
    return all_data


# ---------------------------------------------------------------------------
# Data frames
# ---------------------------------------------------------------------------

def build_yearly_df(all_data: dict) -> pd.DataFrame:
    """Long-form DataFrame: software, year, count."""
    rows = []
    years = list(range(YEAR_MIN, YEAR_MAX + 1))
    for sw_id, dat in all_data.items():
        yearly = dat["yearly"]
        sw = dat["meta"]
        for y in years:
            rows.append({
                "software": sw["name"],
                "id": sw_id,
                "year": int(y),
                "count": yearly.get(str(y), 0),
                "category": sw["category"],
            })
    return pd.DataFrame(rows)


def build_totals_df(all_data: dict) -> pd.DataFrame:
    rows = []
    for sw_id, dat in all_data.items():
        sw = dat["meta"]
        rows.append({
            "software": sw["name"],
            "id": sw_id,
            "total": dat["total"],
            "category": sw["category"],
            "developer": sw["developer"],
            "note": sw.get("note", ""),
        })
    df = pd.DataFrame(rows).sort_values("total", ascending=False)
    return df


def build_fields_df(all_data: dict) -> pd.DataFrame:
    rows = []
    for sw_id, dat in all_data.items():
        sw = dat["meta"]
        for f in dat["fields"][:TOP_N_FIELDS]:
            rows.append({
                "software": sw["name"],
                "field": f["field"],
                "count": f["count"],
                "total": dat["total"],
            })
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    df["pct"] = df["count"] / df["total"].replace(0, 1) * 100
    return df


def build_countries_df(all_data: dict) -> pd.DataFrame:
    rows = []
    for sw_id, dat in all_data.items():
        sw = dat["meta"]
        for c in dat["countries"]:
            rows.append({
                "software": sw["name"],
                "country": c["country"],
                "country_code": c["country_code"],
                "count": c["count"],
            })
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# Visualizations
# ---------------------------------------------------------------------------

PLOTLY_TEMPLATE = "plotly_white"
FONT_FAMILY = "Arial, sans-serif"


def fig_yearly_lines(df_yearly: pd.DataFrame, df_totals: pd.DataFrame) -> go.Figure:
    """Interactive line chart: papers per year for each software."""
    # Sort legend by total papers
    order = df_totals.sort_values("total", ascending=False)["software"].tolist()

    # Color map
    color_map = {sw["name"]: sw["color"] for sw in SOFTWARE}

    fig = px.line(
        df_yearly,
        x="year", y="count",
        color="software",
        color_discrete_map=color_map,
        category_orders={"software": order},
        labels={"count": "Papers per year", "year": "Year", "software": "Software"},
        template=PLOTLY_TEMPLATE,
        title="PIV Software — Papers per Year (OpenAlex)",
    )
    fig.update_traces(line_width=2, mode="lines+markers", marker_size=4)
    fig.update_layout(
        font_family=FONT_FAMILY,
        legend_title_text="Software",
        hovermode="x unified",
        height=550,
        legend=dict(orientation="v", x=1.01, y=1),
        margin=dict(r=220),
    )
    fig.add_annotation(
        text='Unified metric: exact-phrase full-text search (title + abstract + body) for the software name AND "particle image velocimetry".',
        xref="paper", yref="paper", x=0, y=-0.14,
        showarrow=False, font=dict(size=10), align="left",
    )
    return fig


def fig_yearly_log(df_yearly: pd.DataFrame, df_totals: pd.DataFrame) -> go.Figure:
    """Same as above but log-scale Y to show small software."""
    color_map = {sw["name"]: sw["color"] for sw in SOFTWARE}
    order = df_totals.sort_values("total", ascending=False)["software"].tolist()
    df_plot = df_yearly[df_yearly["count"] > 0].copy()
    fig = px.line(
        df_plot,
        x="year", y="count",
        color="software",
        color_discrete_map=color_map,
        category_orders={"software": order},
        log_y=True,
        labels={"count": "Papers per year (log)", "year": "Year", "software": "Software"},
        template=PLOTLY_TEMPLATE,
        title="PIV Software — Papers per Year (log scale)",
    )
    fig.update_traces(line_width=2, mode="lines+markers", marker_size=4)
    fig.update_layout(
        font_family=FONT_FAMILY,
        legend_title_text="Software",
        hovermode="x unified",
        height=550,
        legend=dict(orientation="v", x=1.01, y=1),
        margin=dict(r=220),
    )
    return fig


def fig_total_bars(df_totals: pd.DataFrame) -> go.Figure:
    """Horizontal bar chart: total papers per software."""
    df = df_totals[df_totals["total"] > 0].sort_values("total")
    color_map = {sw["name"]: sw["color"] for sw in SOFTWARE}
    colors = [color_map.get(n, "#888") for n in df["software"]]
    fig = go.Figure(go.Bar(
        x=df["total"],
        y=df["software"],
        orientation="h",
        marker_color=colors,
        text=df["total"],
        textposition="outside",
        hovertemplate="<b>%{y}</b><br>Total papers: %{x}<extra></extra>",
    ))
    fig.update_layout(
        title=f"PIV Software — Total Papers {YEAR_MIN}–{YEAR_MAX} (OpenAlex)",
        xaxis_title="Number of papers",
        yaxis_title="",
        template=PLOTLY_TEMPLATE,
        font_family=FONT_FAMILY,
        height=max(400, 28 * len(df)),
        margin=dict(r=80, l=200),
        showlegend=False,
    )
    return fig


def fig_field_heatmap(df_fields: pd.DataFrame) -> go.Figure:
    """Heatmap: software × research field (percentage of papers)."""
    if df_fields.empty:
        return go.Figure().update_layout(title="No field data available")

    # Keep top N most common fields overall
    top_fields = (
        df_fields.groupby("field")["count"].sum()
        .nlargest(TOP_N_FIELDS).index.tolist()
    )
    df_h = df_fields[df_fields["field"].isin(top_fields)].copy()
    pivot = df_h.pivot_table(index="software", columns="field", values="pct", fill_value=0)
    # Sort software by total papers
    order = [sw["name"] for sw in SOFTWARE if sw["name"] in pivot.index]
    pivot = pivot.reindex([n for n in order if n in pivot.index])

    fig = go.Figure(go.Heatmap(
        z=pivot.values,
        x=pivot.columns.tolist(),
        y=pivot.index.tolist(),
        colorscale="Blues",
        text=[[f"{v:.1f}%" for v in row] for row in pivot.values],
        texttemplate="%{text}",
        textfont_size=9,
        hovertemplate="<b>%{y}</b><br>Field: %{x}<br>Share: %{z:.1f}%<extra></extra>",
        colorbar_title="% of papers",
    ))
    fig.update_layout(
        title="Research Field Distribution per Software (% of papers)",
        template=PLOTLY_TEMPLATE,
        font_family=FONT_FAMILY,
        height=max(400, 30 * len(pivot)),
        xaxis_tickangle=-35,
        margin=dict(b=160, l=220),
    )
    return fig


def fig_top_fields_treemap(df_fields: pd.DataFrame) -> go.Figure:
    """Treemap of field distribution across all software (total paper counts)."""
    if df_fields.empty:
        return go.Figure().update_layout(title="No field data available")
    df_agg = df_fields.groupby("field")["count"].sum().reset_index()
    df_agg = df_agg[df_agg["count"] > 0].sort_values("count", ascending=False)
    fig = px.treemap(
        df_agg, path=["field"], values="count",
        title="Overall Research Field Distribution (all PIV software combined)",
        template=PLOTLY_TEMPLATE,
        color="count",
        color_continuous_scale="Blues",
    )
    fig.update_layout(font_family=FONT_FAMILY, height=450)
    return fig


def fig_country_choropleth(df_countries: pd.DataFrame) -> go.Figure:
    """World map: total papers per country across all software."""
    if df_countries.empty:
        return go.Figure().update_layout(title="No country data available")
    df_agg = df_countries.groupby(["country", "country_code"])["count"].sum().reset_index()
    df_agg = df_agg.sort_values("count", ascending=False)
    fig = px.choropleth(
        df_agg,
        locations="country",
        locationmode="country names",
        color="count",
        hover_name="country",
        color_continuous_scale="Blues",
        title=f"Geographic Distribution of PIV Research ({YEAR_MIN}–{YEAR_MAX})",
        template=PLOTLY_TEMPLATE,
    )
    fig.update_layout(font_family=FONT_FAMILY, height=450,
                      geo=dict(showframe=False, showcoastlines=True))
    return fig


def fig_country_per_software(df_countries: pd.DataFrame, df_totals: pd.DataFrame,
                              top_n: int = 8) -> go.Figure:
    """Grouped bar: top countries for each software (normalized %)."""
    if df_countries.empty:
        return go.Figure().update_layout(title="No country data")

    # Total per software
    sw_totals = df_totals.set_index("software")["total"]

    # Keep top N countries overall
    top_c = df_countries.groupby("country")["count"].sum().nlargest(top_n).index.tolist()
    df_p = df_countries[df_countries["country"].isin(top_c)].copy()
    df_p["pct"] = df_p.apply(
        lambda r: r["count"] / sw_totals.get(r["software"], 1) * 100, axis=1
    )

    # Sort software by total
    sw_order = df_totals.sort_values("total", ascending=False)["software"].tolist()
    fig = px.bar(
        df_p, x="software", y="pct", color="country",
        category_orders={"software": sw_order},
        labels={"pct": "% of papers", "software": "Software", "country": "Country"},
        title=f"Top {top_n} Countries per Software (% of papers)",
        template=PLOTLY_TEMPLATE,
        barmode="group",
        height=500,
    )
    fig.update_layout(font_family=FONT_FAMILY, xaxis_tickangle=-30, margin=dict(b=120))
    return fig


def fig_category_comparison(df_yearly: pd.DataFrame) -> go.Figure:
    """Area chart: Open Source vs Commercial over time (combined totals)."""
    df_agg = (df_yearly.groupby(["year", "category"])["count"]
              .sum().reset_index())
    fig = px.area(
        df_agg, x="year", y="count", color="category",
        labels={"count": "Papers per year", "year": "Year"},
        title="Open Source vs. Commercial PIV Software — Combined Paper Counts",
        template=PLOTLY_TEMPLATE,
        color_discrete_map={
            "Open Source": "#1565C0",
            "Commercial": "#C62828",
            "Free / Academic": "#558B2F",
        },
    )
    fig.update_layout(font_family=FONT_FAMILY, height=400, hovermode="x unified")
    return fig


def fig_growth_heatmap(df_yearly: pd.DataFrame) -> go.Figure:
    """Year-over-year growth heatmap."""
    pivot = df_yearly.pivot_table(index="software", columns="year",
                                  values="count", fill_value=0)
    # YoY growth rate (%) - skip first year
    growth = pivot.pct_change(axis=1) * 100
    growth = growth.iloc[:, 1:]  # drop first year (NaN)
    # Clip extreme values for readability
    growth = growth.clip(-100, 200)
    growth = growth.fillna(0)

    # Sort by total
    sw_totals = pivot.sum(axis=1).sort_values(ascending=False)
    growth = growth.reindex(sw_totals.index)

    fig = go.Figure(go.Heatmap(
        z=growth.values,
        x=[str(c) for c in growth.columns],
        y=growth.index.tolist(),
        colorscale=[
            [0.0, "#C62828"], [0.4, "#FFEB3B"], [0.5, "#F5F5F5"],
            [0.6, "#90CAF9"], [1.0, "#1565C0"],
        ],
        zmid=0,
        zmin=-100, zmax=200,
        hovertemplate="<b>%{y}</b><br>Year: %{x}<br>YoY growth: %{z:.0f}%<extra></extra>",
        colorbar_title="YoY growth %",
    ))
    fig.update_layout(
        title="Year-over-Year Growth Rate per Software (%)",
        template=PLOTLY_TEMPLATE,
        font_family=FONT_FAMILY,
        height=max(400, 28 * len(growth)),
        xaxis_tickangle=-45,
        margin=dict(l=220),
    )
    return fig


def fig_market_share(df_yearly: pd.DataFrame, piv_baseline: dict) -> go.Figure:
    """Line chart: each software's papers as % of total PIV papers that year."""
    if not piv_baseline:
        return go.Figure().update_layout(title="No baseline data")

    color_map = {sw["name"]: sw["color"] for sw in SOFTWARE}
    rows = []
    for _, row in df_yearly.iterrows():
        y = str(row["year"])
        base = piv_baseline.get(y, 0)
        if base > 0 and row["count"] > 0:
            rows.append({
                "software": row["software"],
                "year": row["year"],
                "share_pct": row["count"] / base * 100,
                "category": row["category"],
            })
    if not rows:
        return go.Figure().update_layout(title="No data")

    df_share = pd.DataFrame(rows)
    # Only include top 10 software by share (to keep chart readable)
    top_sw = (df_share.groupby("software")["share_pct"].max()
              .nlargest(10).index.tolist())
    df_share = df_share[df_share["software"].isin(top_sw)]

    fig = px.line(
        df_share, x="year", y="share_pct", color="software",
        color_discrete_map=color_map,
        labels={"share_pct": "% of total PIV papers", "year": "Year"},
        title="Software Market Share (papers mentioning software name as % of total PIV papers/year)",
        template=PLOTLY_TEMPLATE,
    )
    fig.update_traces(line_width=2, mode="lines+markers", marker_size=5)
    fig.update_layout(
        font_family=FONT_FAMILY,
        hovermode="x unified",
        height=500,
        legend=dict(orientation="v", x=1.01, y=1),
        margin=dict(r=220),
        yaxis_ticksuffix="%",
    )
    fig.add_annotation(
        text='Denominator: all papers in OpenAlex whose full text contains "particle image velocimetry".',
        xref="paper", yref="paper", x=0, y=-0.12,
        showarrow=False, font=dict(size=10), align="left",
    )
    return fig


def build_impact_df(all_data: dict, source_impacts: dict) -> pd.DataFrame:
    """Mean venue citedness (JIF proxy) per software, weighted by paper count per
    journal. Journals whose impact could not be looked up are EXCLUDED (not counted
    as 0). `n_papers` records how many papers the average is actually based on, so
    the reader can judge how much evidence each score rests on."""
    rows = []
    for sw_id, dat in all_data.items():
        sw = dat["meta"]
        journals = dat.get("journals", [])
        if not journals:
            continue
        n_papers = 0          # papers actually contributing to the average
        weighted_sum = 0.0
        for j in journals:
            impact = source_impacts.get(j.get("source_id", ""))
            if impact is None:   # no impact stat available -> skip this journal
                continue
            n = j["count"]
            weighted_sum += impact * n
            n_papers += n
        if n_papers > 0:
            rows.append({
                "software": sw["name"],
                "category": sw["category"],
                "mean_venue_citedness": round(weighted_sum / n_papers, 1),
                "n_papers": n_papers,
                "total": dat["total"],
            })
    if not rows:
        return pd.DataFrame(rows)
    return pd.DataFrame(rows).sort_values("mean_venue_citedness", ascending=False)


def fig_journal_impact(df_impact: pd.DataFrame) -> go.Figure:
    """Horizontal bar chart: mean venue citedness (JIF proxy) per software, with the
    number of papers each score is based on shown next to every bar so the reader can
    judge how much evidence a score rests on."""
    if df_impact.empty:
        return go.Figure().update_layout(title="No journal impact data available")

    # Sort ascending so the highest score sits at the top of the horizontal chart.
    df = df_impact.sort_values("mean_venue_citedness", ascending=True)

    cat_colors = {"Open Source": "#1565C0", "Commercial": "#C62828", "Free / Academic": "#558B2F"}
    colors = [cat_colors.get(c, "#888") for c in df["category"]]

    # Bar label: the score plus the paper count the score rests on.
    text = [
        f"{v:.1f}  (n={n})"
        for v, n in zip(df["mean_venue_citedness"], df["n_papers"])
    ]

    fig = go.Figure(go.Bar(
        x=df["mean_venue_citedness"],
        y=df["software"],
        orientation="h",
        marker_color=colors,
        text=text,
        textposition="outside",
        cliponaxis=False,
        customdata=list(df["n_papers"]),
        hovertemplate=(
            "<b>%{y}</b><br>Mean venue citedness: %{x:.2f}"
            "<br>Based on %{customdata} papers<extra></extra>"
        ),
    ))
    fig.update_layout(
        title="Publication Venue Impact — Mean Journal Citedness (JIF proxy)",
        xaxis_title="Mean 2yr journal citedness, paper-weighted (OpenAlex proxy for impact factor)",
        yaxis_title="",
        template=PLOTLY_TEMPLATE,
        font_family=FONT_FAMILY,
        height=max(400, 28 * len(df)),
        margin=dict(r=210, l=200),
        showlegend=False,
    )
    # Give the outside bar labels headroom so the longest bar's "(n=…)" isn't clipped.
    _max_x = float(df["mean_venue_citedness"].max())
    fig.update_xaxes(range=[0, _max_x * 1.18])
    fig.add_annotation(
        text=(
            "Mean OpenAlex '2yr_mean_citedness' of the journals each tool appears in, "
            "weighted by paper count. Reflects VENUE reputation, not software or paper "
            "quality, and is field-dependent. n = papers the score is based on; scores "
            "resting on few papers are far less reliable. "
            "Blue = Open Source, Red = Commercial, Green = Free / Academic."
        ),
        xref="paper", yref="paper", x=0, y=-0.12,
        showarrow=False, font=dict(size=10), align="left",
    )
    return fig


# ---------------------------------------------------------------------------
# Summary table
# ---------------------------------------------------------------------------

def build_summary_html(df_totals: pd.DataFrame, all_data: dict) -> str:
    """Build an HTML summary table."""
    rows = []
    for _, row in df_totals.iterrows():
        sw_id = row["id"]
        dat = all_data.get(sw_id, {})
        yearly = dat.get("yearly", {})
        top_field = ""
        if dat.get("fields"):
            top_field = dat["fields"][0]["field"] if dat["fields"] else ""
        top_country = ""
        if dat.get("countries"):
            top_country = dat["countries"][0]["country"] if dat["countries"] else ""

        # Peak year
        peak_year = max(yearly, key=yearly.get) if yearly else "N/A"
        peak_count = yearly.get(peak_year, 0) if yearly else 0

        # Recent = last completed year only
        recent = yearly.get(str(YEAR_MAX), 0)

        rows.append({
            "Software": row["software"],
            "Category": row["category"],
            "Developer": row["developer"],
            f"Total ({YEAR_MIN}-{YEAR_MAX})": row["total"],
            f"Recent ({YEAR_MAX})": recent,
            "Peak year": peak_year,
            "Peak count": peak_count,
            "Top field": top_field,
            "Top country": top_country,
        })

    url_map = {sw["name"]: sw.get("url", "") for sw in SOFTWARE}
    df = pd.DataFrame(rows)
    df["Software"] = df["Software"].apply(
        lambda n: f'<a href="{url_map[n]}" target="_blank">{n}</a>'
        if url_map.get(n) else n
    )
    html = df.to_html(
        index=False,
        border=0,
        classes="summary-table",
        escape=False,
    )
    # Inject onclick + sort icon into every <th> to enable client-side sorting
    html = re.sub(
        r"<th>(.*?)</th>",
        lambda m: (
            f'<th onclick="sortTable(this)" '
            f'style="cursor:pointer;user-select:none">'
            f'{m.group(1)}'
            f'<span class="sort-icon" style="font-size:10px;opacity:0.5;margin-left:4px">⇅</span>'
            f"</th>"
        ),
        html,
    )
    return html


# ---------------------------------------------------------------------------
# HTML Report
# ---------------------------------------------------------------------------

def fig_to_html(fig: go.Figure) -> str:
    """Convert figure to embedded HTML div (no full-page wrapper)."""
    return fig.to_html(full_html=False, include_plotlyjs=False, div_id=None,
                       config={"displayModeBar": True, "responsive": True})


def _top_list(pairs: list[tuple[str, int]], n: int) -> str:
    """'A (12 papers), B (7), C (3)' for the n largest non-zero entries."""
    pairs = [(name, c) for name, c in pairs if c > 0][:n]
    parts = [f"{html_lib.escape(name)} ({c}{' papers' if i == 0 else ''})"
             for i, (name, c) in enumerate(pairs)]
    return ", ".join(parts)


def build_intro_html(df_yearly: pd.DataFrame, df_totals: pd.DataFrame,
                     piv_baseline: dict) -> str:
    """Plain-text summary at the top of the page. Search engines read text much
    better than charts, so the key numbers are also written out as sentences.
    Regenerated on every run, so it is always current."""
    last = df_yearly[df_yearly["year"] == YEAR_MAX].sort_values("count", ascending=False)
    last_year_top = _top_list(list(zip(last["software"], last["count"])), 5)
    total_top = _top_list(list(zip(df_totals["software"], df_totals["total"])), 5)
    base_last = piv_baseline.get(str(YEAR_MAX), 0)
    base_txt = (f" For comparison: OpenAlex lists {base_last:,} papers from {YEAR_MAX} "
                f"that contain the phrase \"particle image velocimetry\"." if base_last else "")
    return f"""<div class="section intro">
  <p>This page compares how often <strong>{len(SOFTWARE)} PIV (particle image velocimetry)
  software packages</strong> are mentioned in scientific papers. Every package is counted
  with the same exact-phrase full-text search in <a href="https://openalex.org" target="_blank">OpenAlex</a>,
  covering the last {YEAR_WINDOW} fully completed years ({YEAR_MIN}&ndash;{YEAR_MAX}).
  The page is updated automatically every month.</p>
  <p><strong>Most mentioned in {YEAR_MAX}:</strong> {last_year_top}.<br>
  <strong>Most mentioned {YEAR_MIN}&ndash;{YEAR_MAX} in total:</strong> {total_top}.{base_txt}</p>
</div>"""


def build_seo_head(df_totals: pd.DataFrame, today: str) -> str:
    """<head> tags for search engines and link previews (description, canonical
    URL, Open Graph / Twitter cards) plus schema.org Dataset markup, which makes
    the page eligible for Google Dataset Search."""
    top_names = [n for n in df_totals.sort_values("total", ascending=False)["software"]][:4]
    description = (
        f"How often PIV software ({', '.join(top_names)} and {len(SOFTWARE) - len(top_names)} more) "
        f"is mentioned in scientific papers, {YEAR_MIN}\u2013{YEAR_MAX}. "
        f"Monthly statistics from OpenAlex, same search for every package."
    )
    title = f"PIV Software Usage Statistics {YEAR_MIN}\u2013{YEAR_MAX}"
    image = PAGE_URL + "piv_top10.png"
    dataset = {
        "@context": "https://schema.org",
        "@type": "Dataset",
        "name": f"PIV software usage in the scientific literature ({YEAR_MIN}\u2013{YEAR_MAX})",
        "description": (
            f"Number of scientific papers per year that mention each of {len(SOFTWARE)} "
            f"particle image velocimetry (PIV) software packages, {YEAR_MIN}\u2013{YEAR_MAX}, "
            "with market share, research fields, countries and publication venues. "
            "Every package is counted with the same exact-phrase full-text search in OpenAlex "
            "(software name AND \"particle image velocimetry\"). Updated monthly."
        ),
        "url": PAGE_URL,
        "keywords": ["particle image velocimetry", "PIV", "PIV software",
                     "bibliometrics", "software citations", "OpenAlex"]
                    + [sw["name"] for sw in SOFTWARE],
        "creator": {"@type": "Person", "name": "W. Thielicke"},
        "temporalCoverage": f"{YEAR_MIN}/{YEAR_MAX}",
        "dateModified": today,
        "isAccessibleForFree": True,
        "license": "https://creativecommons.org/publicdomain/zero/1.0/",
        "isBasedOn": "https://openalex.org",
        "measurementTechnique": "Exact-phrase full-text search via the OpenAlex API",
        "variableMeasured": ["Papers per year per software", "Share of all PIV papers",
                             "Research field distribution", "Country distribution",
                             "Publication venue citedness"],
        "image": image,
    }
    ld_json = json.dumps(dataset, ensure_ascii=False, indent=1).replace("</", "<\\/")
    e = html_lib.escape
    return f"""<meta name="description" content="{e(description)}">
<link rel="canonical" href="{PAGE_URL}">
<meta property="og:type" content="website">
<meta property="og:title" content="{e(title)}">
<meta property="og:description" content="{e(description)}">
<meta property="og:url" content="{PAGE_URL}">
<meta property="og:image" content="{image}">
<meta property="og:image:width" content="2000">
<meta property="og:image:height" content="960">
<meta name="twitter:card" content="summary_large_image">
<meta name="twitter:title" content="{e(title)}">
<meta name="twitter:description" content="{e(description)}">
<meta name="twitter:image" content="{image}">
<script type="application/ld+json">
{ld_json}
</script>"""


def generate_html_report(all_data: dict, df_yearly: pd.DataFrame,
                         df_totals: pd.DataFrame, df_fields: pd.DataFrame,
                         df_countries: pd.DataFrame,
                         piv_baseline: dict | None = None,
                         df_impact: pd.DataFrame | None = None) -> str:
    """Build complete HTML report string."""
    today = date.today().strftime("%Y-%m-%d")
    piv_baseline = piv_baseline or {}

    # ---- Generate figures ----
    print("  Generating figures...")
    f_linear = fig_yearly_lines(df_yearly, df_totals)
    f_log = fig_yearly_log(df_yearly, df_totals)
    figs = {
        "yearly_linear": f_linear,
        "yearly_log": f_log,
        "total_bars": fig_total_bars(df_totals),
        "market_share": fig_market_share(df_yearly, piv_baseline),
        "field_heatmap": fig_field_heatmap(df_fields),
        "field_treemap": fig_top_fields_treemap(df_fields),
        "country_map": fig_country_choropleth(df_countries),
        "country_bars": fig_country_per_software(df_countries, df_totals),
        "category": fig_category_comparison(df_yearly),
        "journal_impact": fig_journal_impact(df_impact if df_impact is not None else pd.DataFrame()),
    }

    summary_html = build_summary_html(df_totals, all_data)
    intro_html = build_intro_html(df_yearly, df_totals, piv_baseline)
    seo_head = build_seo_head(df_totals, today)

    # ---- Search term table ----
    search_rows = ""
    for sw in SOFTWARE:
        q = sw["fulltext_query"]
        search_rows += (
            f"<tr><td style='padding:2px 8px'>{sw['name']}</td>"
            f"<td style='font-family:monospace;font-size:11px'>{q}</td>"
            f"<td style='font-size:11px;color:#555'>{sw.get('note','')}</td></tr>"
        )

    # ---- HTML template ----
    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>PIV Software Usage Statistics {YEAR_MIN}–{YEAR_MAX}: Papers per Software (OpenAlex)</title>
{seo_head}
<script src="https://cdn.plot.ly/plotly-2.35.0.min.js"></script>
<style>
  body {{ font-family: Arial, sans-serif; margin: 0; background: #f8f9fa; color: #212529; }}
  .header {{ background: #1565C0; color: white; padding: 24px 36px; }}
  .header h1 {{ margin: 0 0 6px; font-size: 28px; }}
  .header p {{ margin: 0; opacity: 0.85; font-size: 14px; }}
  .intro p {{ margin: 0 0 8px; line-height: 1.5; }}
  .content {{ max-width: 1400px; margin: 0 auto; padding: 24px 24px 60px; }}
  .section {{ background: white; border-radius: 8px; box-shadow: 0 1px 4px rgba(0,0,0,0.1);
              margin-bottom: 24px; padding: 20px; }}
  h2 {{ color: #1565C0; margin-top: 0; border-bottom: 2px solid #e9ecef; padding-bottom: 8px; }}
  h3 {{ color: #333; }}
  .grid-2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }}
  .summary-table {{ border-collapse: collapse; width: 100%; font-size: 13px; }}
  .summary-table th {{ background: #1565C0; color: white; padding: 8px 12px; text-align: left; }}
  .summary-table td {{ padding: 6px 12px; border-bottom: 1px solid #e9ecef; }}
  .summary-table tr:hover td {{ background: #f0f4ff; }}
  .badge-oss {{ background:#1565C0; color:white; padding:2px 6px; border-radius:3px; font-size:11px }}
  .badge-com {{ background:#C62828; color:white; padding:2px 6px; border-radius:3px; font-size:11px }}
  .badge-free {{ background:#558B2F; color:white; padding:2px 6px; border-radius:3px; font-size:11px }}
  .note-box {{ background:#fff3cd; border:1px solid #ffc107; border-radius:6px;
               padding:12px 16px; margin-bottom:16px; font-size:13px; }}
  table.metric-legend {{ font-size: 12px; border-collapse: collapse; }}
  table.metric-legend td {{ padding: 3px 8px; }}
  .footer {{ text-align: center; color: #888; font-size: 12px; margin-top: 32px; }}
  .section h2 {{ cursor: pointer; display: flex; justify-content: space-between;
                 align-items: center; margin-bottom: 0; }}
  .section h2 .toggle-icon {{ font-size: 14px; opacity: 0.5; transition: transform 0.2s; }}
  .section h2.collapsed .toggle-icon {{ transform: rotate(-90deg); }}
  .section-body {{ margin-top: 16px; }}
  .section-body.hidden {{ display: none; }}
</style>
<script>
function sortTable(th) {{
  const table = th.closest('table');
  const tbody = table.querySelector('tbody');
  const rows = Array.from(tbody.querySelectorAll('tr'));
  const headers = Array.from(th.closest('tr').querySelectorAll('th'));
  const col = headers.indexOf(th);
  const asc = th.dataset.sort !== 'asc';
  headers.forEach(h => {{
    h.dataset.sort = '';
    h.querySelector('.sort-icon').textContent = '⇅';
  }});
  th.dataset.sort = asc ? 'asc' : 'desc';
  th.querySelector('.sort-icon').textContent = asc ? '▲' : '▼';
  rows.sort((a, b) => {{
    const av = a.cells[col].textContent.trim();
    const bv = b.cells[col].textContent.trim();
    const an = parseFloat(av.replace(/,/g, ''));
    const bn = parseFloat(bv.replace(/,/g, ''));
    if (!isNaN(an) && !isNaN(bn)) return asc ? an - bn : bn - an;
    return asc ? av.localeCompare(bv) : bv.localeCompare(av);
  }});
  rows.forEach(r => tbody.appendChild(r));
}}
function toggleSection(h2) {{
  const body = h2.nextElementSibling;
  const collapsed = body.classList.toggle('hidden');
  h2.classList.toggle('collapsed', collapsed);
}}
</script>
</head>
<body>
<div class="header">
  <h1>PIV Software — Academic Usage Statistics</h1>
  <p>Based on OpenAlex data &bull; Generated {today} &bull; Years {YEAR_MIN}–{YEAR_MAX}</p>
</div>
<div class="content">

{intro_html}

<div class="section">
  <h2 onclick="toggleSection(this)" class="collapsed">Methodology <span class="toggle-icon">▼</span></h2>
  <div class="section-body hidden">
  <div class="note-box">
    This tool was built by W. Thielicke (PIVlab). The same metric is applied to
    every software package. The complete
    <a href="https://github.com/Shrediquette/PIV_Software_Usage_statistics" target="_blank">source code</a>
    and the full
    <a href="https://github.com/Shrediquette/PIV_Software_Usage_statistics/blob/main/METHODOLOGY.md" target="_blank">methodology</a>
    (including every search query and a
    <a href="https://github.com/Shrediquette/PIV_Software_Usage_statistics/blob/main/METHODOLOGY.md#build-a-similar-comparison-for-your-field-reusable-ai-prompt" target="_blank">reusable recipe</a>)
    are public.
  </div>
  <div class="note-box">
    <strong>How every package is counted (same metric for all):</strong>
    Every software package is counted with the <em>same metric</em>:
    <ul style="margin:4px 0">
      <li><strong>Exact-phrase full-text search</strong> via OpenAlex <code>default.search</code>:
          software names are searched as <em>quoted exact phrases</em> in the full text
          (title + abstract + body where indexed). Quotes prevent stemming false-positives.</li>
      <li><strong>"particle image velocimetry" required</strong>: this phrase must appear
          literally in the text. Guarantees PIV context without relying on ML tags.
          Eliminates false positives from multi-purpose names (e.g. DaVis, TSI, GPIV).</li>
      <li><strong>Spelling variants</strong>: alternate forms are OR-combined
          (e.g. "OpenPIV" OR "open piv").</li>
      <li><strong>Commercial software</strong>: the company name must also appear in the text
          (e.g. "Dantec" AND "Dynamic Studio").</li>
    </ul>
    Example filter: <code>default.search:"LaVision" AND "DaVis" AND "particle image velocimetry",publication_year:{YEAR_MIN}-{YEAR_MAX}</code><br>
    <strong>Known limitation:</strong> open-source tools (PIVlab, OpenPIV, …) are almost always
    named explicitly by authors; commercial tools are sometimes described only as "commercial software"
    without naming them. This means commercial tools may still be <em>undercounted</em> relative
    to their true usage, even with full-text search.<br>
    Note: OpenAlex covers ~96% of the literature. Only the last {YEAR_WINDOW} fully completed years ({YEAR_MIN}&ndash;{YEAR_MAX}) are shown;
    the window moves forward by one year every January.
  </div>
  <h3>Search terms per software</h3>
  <table class="metric-legend"><thead><tr>
    <th style="padding:2px 8px;text-align:left">Software</th>
    <th style="padding:2px 8px;text-align:left">Search term</th>
    <th style="padding:2px 8px;text-align:left">Note</th>
  </tr></thead><tbody>{search_rows}</tbody></table>
  </div>
</div>

<div class="section">
  <h2 onclick="toggleSection(this)">Summary Table <span class="toggle-icon">▼</span></h2>
  <div class="section-body">
  {summary_html}
  </div>
</div>

<div class="section">
  <h2 onclick="toggleSection(this)">Papers per Year (linear scale) <span class="toggle-icon">▼</span></h2>
  <div class="section-body">
  {fig_to_html(figs["yearly_linear"])}
  </div>
</div>

<div class="section">
  <h2 onclick="toggleSection(this)">Papers per Year (log scale — shows smaller software) <span class="toggle-icon">▼</span></h2>
  <div class="section-body">
  {fig_to_html(figs["yearly_log"])}
  </div>
</div>

<div class="section">
  <h2 onclick="toggleSection(this)">Total Papers {YEAR_MIN}–{YEAR_MAX} <span class="toggle-icon">▼</span></h2>
  <div class="section-body">
  {fig_to_html(figs["total_bars"])}
  </div>
</div>

<div class="section">
  <h2 onclick="toggleSection(this)">Publication Venue Impact (JIF proxy) <span class="toggle-icon">▼</span></h2>
  <div class="section-body">
  <div class="note-box">
    Shows the paper-weighted mean <strong>2-year journal citedness</strong> of the venues in
    which papers mentioning each software are published &mdash; OpenAlex&rsquo;s open stand-in
    for the journal impact factor. <strong>Read this carefully:</strong> it measures the citation
    reputation of the <em>journals</em> a tool appears in, <em>not</em> the quality of the software
    or of the individual papers. It is also strongly <strong>field-dependent</strong> (e.g.
    biomedical/microfluidics journals carry higher citedness than experimental fluid-mechanics
    journals for structural reasons), so tools used in different subfields are not directly
    comparable here. Bars show <strong>n</strong>, the number of papers each score rests on
    &mdash; a high score based on only a handful of papers is largely chance and should be read
    with caution. Treat this chart as a rough indicator, not a verdict.
  </div>
  {fig_to_html(figs["journal_impact"])}
  </div>
</div>

<div class="section">
  <h2 onclick="toggleSection(this)">Market Share (% of Total PIV Literature) <span class="toggle-icon">▼</span></h2>
  <div class="section-body">
  {fig_to_html(figs["market_share"])}
  </div>
</div>

<div class="section">
  <h2 onclick="toggleSection(this)">Open Source vs. Commercial (combined) <span class="toggle-icon">▼</span></h2>
  <div class="section-body">
  {fig_to_html(figs["category"])}
  </div>
</div>

<div class="section">
  <h2 onclick="toggleSection(this)">Research Field Distribution <span class="toggle-icon">▼</span></h2>
  <div class="section-body">
  {fig_to_html(figs["field_treemap"])}
  </div>
</div>

<div class="section">
  <h2 onclick="toggleSection(this)">Field Distribution per Software (% of papers) <span class="toggle-icon">▼</span></h2>
  <div class="section-body">
  {fig_to_html(figs["field_heatmap"])}
  </div>
</div>

<div class="section">
  <h2 onclick="toggleSection(this)">Top Countries per Software <span class="toggle-icon">▼</span></h2>
  <div class="section-body">
  {fig_to_html(figs["country_bars"])}
  </div>
</div>

<div class="section">
  <h2 onclick="toggleSection(this)">Geographic Distribution (all software) <span class="toggle-icon">▼</span></h2>
  <div class="section-body">
  {fig_to_html(figs["country_map"])}
  </div>
</div>


<div class="footer">
  Data source: <a href="https://openalex.org">OpenAlex</a> &mdash;
  Last updated: {today} &mdash;
  Auto-refreshed monthly via <a href="https://github.com/Shrediquette/PIV_Software_Usage_statistics">GitHub Actions</a> &mdash;
  Statistics released under <a href="https://creativecommons.org/publicdomain/zero/1.0/">CC0 1.0</a>
</div>

</div>
</body>
</html>"""
    return html


# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------

def export_excel(all_data: dict, df_yearly: pd.DataFrame,
                 df_totals: pd.DataFrame, df_fields: pd.DataFrame,
                 df_countries: pd.DataFrame,
                 df_impact: pd.DataFrame | None = None) -> Path:
    """Write an Excel workbook with all data."""
    path = OUTPUT_DIR / "piv_data.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df_totals.to_excel(writer, sheet_name="Summary", index=False)

        # Wide yearly table
        pivot = df_yearly.pivot_table(
            index="software", columns="year", values="count", fill_value=0
        )
        pivot.to_excel(writer, sheet_name="Yearly counts")

        df_fields.to_excel(writer, sheet_name="Field distribution", index=False)

        if not df_countries.empty:
            df_countries_agg = (
                df_countries.groupby(["country", "country_code"])["count"]
                .sum().reset_index().sort_values("count", ascending=False)
            )
            df_countries_agg.to_excel(writer, sheet_name="Countries (all)", index=False)

        # Per-software country tables
        for sw_id, dat in all_data.items():
            sw_name = dat["meta"]["name"][:25]
            countries = dat.get("countries", [])
            if countries:
                df_c = pd.DataFrame(countries).head(TOP_N_COUNTRIES)
                sheet = f"Country_{sw_id[:15]}"
                df_c.to_excel(writer, sheet_name=sheet, index=False)

        # Journals
        journal_rows = []
        for sw_id, dat in all_data.items():
            sw_name = dat["meta"]["name"]
            for j in dat.get("journals", []):
                journal_rows.append({"software": sw_name,
                                     "journal": j["journal"],
                                     "count": j["count"]})
        if journal_rows:
            pd.DataFrame(journal_rows).to_excel(
                writer, sheet_name="Journals", index=False
            )

        if df_impact is not None and not df_impact.empty:
            df_impact.to_excel(writer, sheet_name="Journal Impact", index=False)

    return path


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def check_data_sane(all_data: dict, piv_baseline: dict) -> list[str]:
    """Return a list of reasons why the fetched data must NOT be published
    (empty list = all good). Better to keep last month's report online than
    to publish a report full of zeros."""
    problems = []
    if _failed_queries:
        problems.append(f"{len(_failed_queries)} OpenAlex queries failed:")
        problems += [f"    - {q}" for q in _failed_queries[:10]]
        if len(_failed_queries) > 10:
            problems.append(f"    ... and {len(_failed_queries) - 10} more")
    if sum(piv_baseline.values()) == 0:
        problems.append("The baseline (all PIV papers) is 0.")
    if sum(dat["total"] for dat in all_data.values()) == 0:
        problems.append("Every software package has 0 papers.")
    return problems


def _abort(lines: list[str]) -> None:
    print("\n" + "!" * 70, file=sys.stderr)
    print("ABORTED - no report written, the published report stays as it is.",
          file=sys.stderr)
    for line in lines:
        print(f"  {line}", file=sys.stderr)
    print("!" * 70, file=sys.stderr)
    sys.exit(1)


def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    CACHE_DIR.mkdir(parents=True, exist_ok=True)

    print(f"\n=== PIV Software Usage Statistics ===")
    print(f"  Range: {YEAR_MIN}-{YEAR_MAX}  |  {len(SOFTWARE)} software packages")
    if OPENALEX_API_KEY:
        print("  OpenAlex API key: found")
    else:
        print("  OpenAlex API key: NOT SET (set the OPENALEX_API_KEY environment "
              "variable; without it the daily budget is very small)")
    print("\nFetching data from OpenAlex (cached results reused)...")

    try:
        all_data = collect_all()

        print("  [baseline] Total PIV papers per year ...", end="", flush=True)
        try:
            piv_baseline = collect_piv_baseline()
        except OpenAlexRateLimited:
            raise
        except Exception as exc:
            print(f" (warning: {exc})", end="")
            _failed_queries.append(f"baseline ({exc})")
            piv_baseline = {}
        total_piv = sum(piv_baseline.values())
        print(f" {total_piv} total PIV papers in OpenAlex")

        problems = check_data_sane(all_data, piv_baseline)
        if problems:
            _abort(problems)

        print("\nBuilding data frames...")
        df_yearly = build_yearly_df(all_data)
        df_totals = build_totals_df(all_data)
        df_fields = build_fields_df(all_data)
        df_countries = build_countries_df(all_data)

        print("  Fetching journal impact scores ...", end="", flush=True)
        try:
            source_impacts = fetch_source_impacts(all_data)
            df_impact = build_impact_df(all_data, source_impacts)
            print(f" {len(source_impacts)} journals looked up")
        except OpenAlexRateLimited:
            raise
        except Exception as exc:
            print(f" (warning: {exc})")
            df_impact = pd.DataFrame()
    except OpenAlexRateLimited as exc:
        hint = ("Is the OPENALEX_API_KEY secret set and valid?" if OPENALEX_API_KEY
                else "No API key was used. Set OPENALEX_API_KEY (free key from "
                     "https://openalex.org/settings/api).")
        _abort([str(exc), hint,
                "Try again later (when run locally, results fetched so far are cached)."])

    print("\nGenerating HTML report...")
    html = generate_html_report(all_data, df_yearly, df_totals, df_fields,
                                df_countries, piv_baseline=piv_baseline,
                                df_impact=df_impact)
    report_path = OUTPUT_DIR / "piv_report.html"
    report_path.write_text(html, encoding="utf-8")
    print(f"  Report: {report_path}")
    save_piv_top10_png(df_yearly, df_totals)
    save_pivlab_timeline_png(df_yearly)
  
    print("Exporting Excel workbook...")
    xl_path = export_excel(all_data, df_yearly, df_totals, df_fields, df_countries, df_impact)
    print(f"  Excel:  {xl_path}")

    print("\nDone! Top 10 by total papers:")
    top10 = df_totals.head(10)[["software", "category", "total"]]
    for _, r in top10.iterrows():
        print(f"  {r['software']:<30} {r['total']:>6}  ({r['category']})")

    return report_path, xl_path

def save_pivlab_timeline_png(df_yearly):
    pivlab = df_yearly[df_yearly["id"] == "pivlab"].copy()
    fig = px.bar(
        pivlab,
        x="year", y="count",
        labels={"count": "Papers per year", "year": "Year"},
        title="PIVlab — papers per year (OpenAlex)",
        color_discrete_sequence=["#1565C0"],
    )
    fig.update_layout(
        plot_bgcolor="white",
        paper_bgcolor="white",
        font_family="Open Sans, Arial, sans-serif",
        title_font_size=16,
        margin=dict(l=60, r=30, t=60, b=50),
    )
    fig.write_image(OUTPUT_DIR / "pivlab_timeline.png", width=900, height=400, scale=2)
    print(f"  PNG:    {OUTPUT_DIR / 'pivlab_timeline.png'}")

def save_piv_top10_png(df_yearly: pd.DataFrame, df_totals: pd.DataFrame) -> None:
    top10_names = df_totals.sort_values("total", ascending=False).head(10)["software"].tolist()
    df_top10 = df_yearly[df_yearly["software"].isin(top10_names)].copy()
    color_map = {sw["name"]: sw["color"] for sw in SOFTWARE}

    fig = px.line(
        df_top10,
        x="year", y="count",
        color="software",
        color_discrete_map=color_map,
        category_orders={"software": top10_names},
        labels={"count": "Papers per year", "year": "Year", "software": ""},
    )
    for trace in fig.data:
        if trace.name == "PIVlab":
            trace.line.width = 4
            trace.marker.size = 8
        else:
            trace.line.width = 2
            trace.marker.size = 4
    fig.update_traces(mode="lines+markers")

    BG, PLOT_BG, TEXT, GRID = "#1a1a1a", "#222222", "#f5f5f5", "rgba(255,255,255,0.10)"
    fig.update_layout(
        paper_bgcolor=BG,
        plot_bgcolor=PLOT_BG,
        font=dict(family="Open Sans, Arial, sans-serif", color=TEXT, size=14),
        title=dict(text="PIV software — papers per year (OpenAlex)", font=dict(size=18, color=TEXT), x=0.01, xanchor="left"),
        xaxis=dict(gridcolor=GRID, linecolor=GRID, tickfont=dict(size=13), title_font=dict(size=14), title="Year"),
        yaxis=dict(gridcolor=GRID, linecolor=GRID, tickfont=dict(size=13), title_font=dict(size=14), title="Papers per year"),
        legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(size=12), orientation="v", x=1.01, y=1),
        hovermode="x unified",
        margin=dict(l=65, r=185, t=65, b=60),
    )

    out = OUTPUT_DIR / "piv_top10.png"
    fig.write_image(out, width=1000, height=480, scale=2)
    print(f"  PNG:    {out}")  
if __name__ == "__main__":
    main()
