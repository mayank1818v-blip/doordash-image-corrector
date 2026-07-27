"""
DoorDash Image Corrector — single-file FastAPI app.

Upload a DoorDash inventory Excel (keyed on MSID), visually audit product
images, click any wrong one to trigger an on-demand NZ-focused image search,
and export the original sheet with an appended "Right Image Links" column.

Run:  uvicorn main:app --port 8000   (or: python main.py)
Open: http://localhost:8000
"""

import io
import re
import threading
import urllib.parse
from typing import Optional

import requests
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, Response, StreamingResponse
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from pydantic import BaseModel

# DuckDuckGo image search (keyless). Package renamed over time.
try:
    from ddgs import DDGS
except ImportError:  # pragma: no cover
    from duckduckgo_search import DDGS

app = FastAPI(title="DoorDash Image Corrector")

# ----------------------------------------------------------------------------
# In-memory state (single-user local tool)
# ----------------------------------------------------------------------------
STATE = {
    "filename": None,
    "original_bytes": None,   # raw uploaded xlsx bytes (for structure-preserving export)
    "sheet": None,
    "header_row": 1,
    "msid_col": None,         # 1-based column indexes
    "name_col": None,
    "image_col": None,
    "products": {},           # row_number -> product dict
    "order": [],              # row numbers in sheet order
}
STATE_LOCK = threading.Lock()
IMG_CACHE = {}                # url -> (content_type, bytes)

URL_RE = re.compile(r"^https?://", re.I)


def _norm(v):
    return str(v).strip().lower() if v is not None else ""


def detect_columns(ws, header_row=1):
    """Find MSID, product-name, and image-URL columns from headers/values."""
    headers = {}
    for cell in ws[header_row]:
        if cell.value is not None:
            headers[cell.column] = _norm(cell.value)

    msid_col = next((c for c, h in headers.items() if h == "msid"), None)
    if msid_col is None:
        msid_col = next((c for c, h in headers.items() if "msid" in h), None)

    # Product name: rank likely headers
    name_scores = {}
    for c, h in headers.items():
        score = 0
        if h in ("item name", "product name", "consumer item name", "item_name",
                 "product_name", "name", "title", "item title", "description"):
            score += 10
        if "name" in h or "title" in h:
            score += 5
        if "brand" in h or "category" in h or "file" in h:
            score -= 4
        if score > 0:
            name_scores[c] = score
    name_col = max(name_scores, key=name_scores.get) if name_scores else None

    # Image column: header hints, then verify values look like URLs
    def url_ratio(col):
        total = hits = 0
        for row in ws.iter_rows(min_row=header_row + 1, min_col=col, max_col=col,
                                max_row=min(ws.max_row, header_row + 50)):
            v = row[0].value
            if v is not None and str(v).strip():
                total += 1
                if URL_RE.match(str(v).strip()):
                    hits += 1
        return (hits / total) if total else 0.0

    img_candidates = [c for c, h in headers.items()
                      if any(k in h for k in ("photo", "image", "img", "picture"))]
    image_col = None
    best = 0.0
    for c in img_candidates:
        r = url_ratio(c)
        if r > best:
            best, image_col = r, c
    if image_col is None:  # fall back: any column whose values are mostly URLs
        for c in headers:
            r = url_ratio(c)
            if r > 0.6 and r > best:
                best, image_col = r, c
    return msid_col, name_col, image_col, headers


@app.post("/api/upload")
async def upload(file: UploadFile = File(...)):
    data = await file.read()
    try:
        wb = load_workbook(io.BytesIO(data), read_only=False, data_only=True)
    except Exception as e:
        raise HTTPException(400, f"Could not read Excel file: {e}")
    ws = wb.active
    msid_col, name_col, image_col, headers = detect_columns(ws)
    if msid_col is None:
        raise HTTPException(400, "No 'MSID' column found in the sheet.")
    if image_col is None:
        raise HTTPException(400, "Could not find an image-URL column.")

    products, order = {}, []
    for row in ws.iter_rows(min_row=STATE["header_row"] + 1, max_row=ws.max_row):
        r = row[0].row
        msid = ws.cell(row=r, column=msid_col).value
        if msid is None or str(msid).strip() == "":
            continue
        name = ws.cell(row=r, column=name_col).value if name_col else ""
        img = ws.cell(row=r, column=image_col).value
        products[r] = {
            "row": r,
            "msid": str(msid).strip(),
            "name": str(name).strip() if name else "",
            "original_url": str(img).strip() if img else "",
            "status": "ok",            # ok | flagged | corrected | failed
            "candidates": [],
            "candidate_idx": 0,
            "corrected_url": "",
        }
        order.append(r)

    with STATE_LOCK:
        STATE.update({
            "filename": file.filename,
            "original_bytes": data,
            "sheet": ws.title,
            "msid_col": msid_col,
            "name_col": name_col,
            "image_col": image_col,
            "products": products,
            "order": order,
        })
    return {
        "filename": file.filename,
        "count": len(order),
        "columns": {
            "msid": get_column_letter(msid_col),
            "name": get_column_letter(name_col) if name_col else None,
            "image": get_column_letter(image_col),
        },
        "products": [products[r] for r in order],
    }


@app.get("/api/products")
def list_products():
    with STATE_LOCK:
        return {"filename": STATE["filename"],
                "products": [STATE["products"][r] for r in STATE["order"]]}


# ----------------------------------------------------------------------------
# On-demand scraping
# ----------------------------------------------------------------------------
def scrape_images(query: str, max_results: int = 8):
    results = []
    with DDGS() as ddgs:
        for r in ddgs.images(query, region="nz-en", safesearch="moderate",
                             max_results=max_results):
            url = r.get("image") or ""
            if not URL_RE.match(url):
                continue
            results.append({
                "image": url,
                "thumbnail": r.get("thumbnail") or url,
                "title": r.get("title") or "",
                "source": r.get("url") or "",
            })
    # Prefer NZ grocery domains for correct local packaging
    NZ_HINTS = ("countdown.co.nz", "woolworths.co.nz", "newworld.co.nz",
                "paknsave.co.nz", "freshchoice.co.nz", "supervalue.co.nz",
                ".co.nz", ".nz")
    results.sort(key=lambda x: 0 if any(h in (x["source"] + x["image"]).lower()
                                        for h in NZ_HINTS) else 1)
    return results


@app.post("/api/flag/{row}")
def flag(row: int):
    with STATE_LOCK:
        p = STATE["products"].get(row)
    if not p:
        raise HTTPException(404, "Unknown product row")
    query = f"{p['name']} New Zealand Supermarket"
    try:
        candidates = scrape_images(query)
    except Exception as e:
        candidates = []
        err = str(e)
    else:
        err = None
    with STATE_LOCK:
        p["candidates"] = candidates
        p["candidate_idx"] = 0
        if candidates:
            p["status"] = "corrected"
            p["corrected_url"] = candidates[0]["image"]
        else:
            p["status"] = "failed"
            p["corrected_url"] = ""
    return {"product": p, "query": query, "error": err}


class ChooseBody(BaseModel):
    url: str = ""
    candidate_idx: Optional[int] = None


@app.post("/api/choose/{row}")
def choose(row: int, body: ChooseBody):
    """Cycle to another candidate, or set a manually pasted URL."""
    with STATE_LOCK:
        p = STATE["products"].get(row)
        if not p:
            raise HTTPException(404, "Unknown product row")
        if body.candidate_idx is not None and p["candidates"]:
            i = body.candidate_idx % len(p["candidates"])
            p["candidate_idx"] = i
            p["corrected_url"] = p["candidates"][i]["image"]
            p["status"] = "corrected"
        elif body.url and URL_RE.match(body.url.strip()):
            p["corrected_url"] = body.url.strip()
            p["status"] = "corrected"
        else:
            raise HTTPException(400, "Provide candidate_idx or a valid http(s) url")
        return {"product": p}


@app.post("/api/unflag/{row}")
def unflag(row: int):
    with STATE_LOCK:
        p = STATE["products"].get(row)
        if not p:
            raise HTTPException(404, "Unknown product row")
        p.update({"status": "ok", "corrected_url": "", "candidates": [],
                  "candidate_idx": 0})
        return {"product": p}


# ----------------------------------------------------------------------------
# Image proxy — guarantees thumbnails render (bypasses hotlink/CORS blocks)
# ----------------------------------------------------------------------------
@app.get("/api/proxy")
def proxy(url: str):
    if not URL_RE.match(url):
        raise HTTPException(400, "Bad url")
    if url in IMG_CACHE:
        ct, blob = IMG_CACHE[url]
        return Response(content=blob, media_type=ct)
    try:
        r = requests.get(url, timeout=12, headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
            "Referer": "https://www.google.com/",
        })
        r.raise_for_status()
    except Exception:
        raise HTTPException(404, "Image fetch failed")
    ct = r.headers.get("content-type", "image/jpeg").split(";")[0]
    if len(IMG_CACHE) < 2000:
        IMG_CACHE[url] = (ct, r.content)
    return Response(content=r.content, media_type=ct)


# ----------------------------------------------------------------------------
# Export — original workbook + appended "Right Image Links" column
# ----------------------------------------------------------------------------
@app.get("/api/export")
def export(fill_unflagged: str = "blank"):
    with STATE_LOCK:
        if not STATE["original_bytes"]:
            raise HTTPException(400, "No file uploaded yet")
        data = STATE["original_bytes"]
        products = dict(STATE["products"])
        header_row = STATE["header_row"]
        filename = STATE["filename"] or "inventory.xlsx"

    wb = load_workbook(io.BytesIO(data))  # keeps all original columns/rows/values
    ws = wb.active
    new_col = ws.max_column + 1
    ws.cell(row=header_row, column=new_col, value="Right Image Links")
    for r, p in products.items():
        if p["status"] == "corrected" and p["corrected_url"]:
            ws.cell(row=r, column=new_col, value=p["corrected_url"])
        elif fill_unflagged == "original" and p["original_url"]:
            ws.cell(row=r, column=new_col, value=p["original_url"])
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    base = filename.rsplit(".", 1)[0]
    return StreamingResponse(
        out,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition":
                 f'attachment; filename="{urllib.parse.quote(base)}_corrected.xlsx"'},
    )


# ----------------------------------------------------------------------------
# Frontend (embedded single page)
# ----------------------------------------------------------------------------
INDEX_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>DoorDash Image Corrector</title>
<script src="https://cdn.tailwindcss.com"></script>
</head>
<body class="bg-slate-100 min-h-screen">
<div class="max-w-7xl mx-auto p-4">

  <header class="flex flex-wrap items-center justify-between gap-3 mb-4">
    <div>
      <h1 class="text-2xl font-bold text-slate-800">DoorDash Image Corrector</h1>
      <p class="text-sm text-slate-500">Click any product with a wrong image — a correct NZ image is fetched instantly.</p>
    </div>
    <div id="toolbar" class="hidden items-center gap-3 flex-wrap">
      <span id="counter" class="text-sm font-medium bg-white border rounded-lg px-3 py-2 shadow-sm"></span>
      <label class="flex items-center gap-2 text-sm bg-white border rounded-lg px-3 py-2 shadow-sm cursor-pointer">
        <input type="checkbox" id="copyOriginal" class="accent-indigo-600">
        Copy original link for unflagged rows
      </label>
      <button onclick="doExport()" class="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold px-4 py-2 rounded-lg shadow">
        Export Updated Excel
      </button>
    </div>
  </header>

  <!-- Upload zone -->
  <div id="dropzone"
       class="border-2 border-dashed border-slate-300 rounded-2xl bg-white p-16 text-center cursor-pointer transition hover:border-indigo-400 hover:bg-indigo-50">
    <div class="text-5xl mb-3">📦</div>
    <p class="text-lg font-semibold text-slate-700">Drag & drop your DoorDash Excel file here</p>
    <p class="text-sm text-slate-500 mt-1">or click to browse (.xlsx) — rows are keyed on <b>MSID</b></p>
    <input type="file" id="fileInput" accept=".xlsx,.xlsm" class="hidden">
  </div>
  <div id="uploadStatus" class="text-sm text-slate-500 mt-2"></div>

  <!-- Filter -->
  <div id="filterbar" class="hidden my-3 flex gap-2 flex-wrap">
    <input id="search" placeholder="Search name or MSID…" oninput="render()"
           class="border rounded-lg px-3 py-2 text-sm w-64 shadow-sm">
    <select id="statusFilter" onchange="render()" class="border rounded-lg px-3 py-2 text-sm shadow-sm">
      <option value="">All statuses</option>
      <option value="ok">Not flagged</option>
      <option value="corrected">Corrected</option>
      <option value="flagged">Fetching…</option>
      <option value="failed">Needs manual link</option>
    </select>
  </div>

  <div id="grid" class="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5 gap-4"></div>
</div>

<script>
let products = [];

const dz = document.getElementById('dropzone');
const fi = document.getElementById('fileInput');
dz.addEventListener('click', () => fi.click());
dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('border-indigo-400','bg-indigo-50'); });
dz.addEventListener('dragleave', () => dz.classList.remove('border-indigo-400','bg-indigo-50'));
dz.addEventListener('drop', e => { e.preventDefault(); if (e.dataTransfer.files[0]) uploadFile(e.dataTransfer.files[0]); });
fi.addEventListener('change', () => { if (fi.files[0]) uploadFile(fi.files[0]); });

async function uploadFile(file) {
  document.getElementById('uploadStatus').textContent = 'Parsing ' + file.name + '…';
  const fd = new FormData();
  fd.append('file', file);
  const res = await fetch('/api/upload', { method: 'POST', body: fd });
  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    document.getElementById('uploadStatus').textContent = '❌ ' + (err.detail || 'Upload failed');
    return;
  }
  const data = await res.json();
  products = data.products;
  document.getElementById('uploadStatus').textContent =
    `✅ ${data.count} products loaded from ${data.filename} (MSID col ${data.columns.msid}, image col ${data.columns.image})`;
  dz.classList.add('hidden');
  document.getElementById('toolbar').classList.remove('hidden');
  document.getElementById('toolbar').classList.add('flex');
  document.getElementById('filterbar').classList.remove('hidden');
  render();
}

function proxied(url) { return url ? '/api/proxy?url=' + encodeURIComponent(url) : ''; }

function badge(p) {
  if (p.status === 'corrected') return '<span class="absolute top-2 right-2 bg-emerald-500 text-white text-xs font-bold px-2 py-1 rounded-full shadow">✓ Corrected</span>';
  if (p.status === 'flagged')   return '<span class="absolute top-2 right-2 bg-amber-500 text-white text-xs font-bold px-2 py-1 rounded-full shadow animate-pulse">⏳ Fetching…</span>';
  if (p.status === 'failed')    return '<span class="absolute top-2 right-2 bg-rose-500 text-white text-xs font-bold px-2 py-1 rounded-full shadow">✗ No result</span>';
  return '';
}

function cardBorder(p) {
  return { corrected: 'border-emerald-500 ring-2 ring-emerald-200',
           flagged:   'border-amber-400 ring-2 ring-amber-100',
           failed:    'border-rose-400 ring-2 ring-rose-100' }[p.status]
         || 'border-slate-200 hover:border-indigo-400 hover:shadow-lg';
}

function render() {
  const q = (document.getElementById('search').value || '').toLowerCase();
  const sf = document.getElementById('statusFilter').value;
  const grid = document.getElementById('grid');
  grid.innerHTML = '';
  let flagged = 0, corrected = 0;

  for (const p of products) {
    if (p.status !== 'ok') flagged++;
    if (p.status === 'corrected') corrected++;
    if (sf && p.status !== sf) continue;
    if (q && !(p.name.toLowerCase().includes(q) || p.msid.toLowerCase().includes(q))) continue;

    const card = document.createElement('div');
    card.className = `relative bg-white rounded-xl border-2 ${cardBorder(p)} shadow-sm transition cursor-pointer overflow-hidden`;
    card.onclick = (e) => { if (!e.target.closest('button,input,a')) toggleFlag(p); };

    let imgs = `
      <div class="aspect-square bg-white flex items-center justify-center p-2">
        <img src="${proxied(p.original_url)}" loading="lazy" referrerpolicy="no-referrer"
             class="max-h-full max-w-full object-contain"
             onerror="this.outerHTML='<div class=&quot;text-slate-300 text-4xl&quot;>🖼️</div>'">
      </div>`;

    let extra = '';
    if (p.status === 'corrected' && p.corrected_url) {
      imgs = `
      <div class="grid grid-cols-2">
        <div class="aspect-square bg-white flex flex-col items-center justify-center p-1 opacity-50">
          <img src="${proxied(p.original_url)}" loading="lazy" class="max-h-full max-w-full object-contain"
               onerror="this.outerHTML='<div class=&quot;text-slate-300 text-3xl&quot;>🖼️</div>'">
          <span class="text-[10px] text-slate-400">old</span>
        </div>
        <div class="aspect-square bg-white flex flex-col items-center justify-center p-1">
          <img src="${proxied(p.corrected_url)}" loading="lazy" class="max-h-full max-w-full object-contain"
               onerror="this.outerHTML='<div class=&quot;text-rose-300 text-3xl&quot;>⚠️</div>'">
          <span class="text-[10px] text-emerald-600 font-semibold">new</span>
        </div>
      </div>`;
      extra = `
      <div class="flex gap-1 px-2 pb-2">
        <button onclick="nextCandidate(${p.row})" class="flex-1 text-xs bg-slate-100 hover:bg-slate-200 rounded px-2 py-1">↻ Try next</button>
        <button onclick="unflag(${p.row})" class="flex-1 text-xs bg-slate-100 hover:bg-slate-200 rounded px-2 py-1">Undo</button>
      </div>`;
    } else if (p.status === 'failed') {
      extra = `
      <div class="px-2 pb-2 flex gap-1">
        <input id="manual-${p.row}" placeholder="Paste image URL…" class="flex-1 text-xs border rounded px-2 py-1">
        <button onclick="manualUrl(${p.row})" class="text-xs bg-indigo-600 text-white rounded px-2 py-1">Set</button>
        <button onclick="unflag(${p.row})" class="text-xs bg-slate-100 rounded px-2 py-1">Undo</button>
      </div>`;
    }

    card.innerHTML = `
      ${badge(p)}
      ${imgs}
      <div class="px-3 py-2 border-t bg-slate-50">
        <p class="text-xs font-mono text-slate-400">${p.msid}</p>
        <p class="text-sm font-medium text-slate-800 leading-tight line-clamp-2" title="${p.name}">${p.name}</p>
      </div>
      ${extra}`;
    grid.appendChild(card);
  }
  document.getElementById('counter').textContent =
    `${flagged} flagged · ${corrected} corrected · ${products.length} total`;
}

function upsert(prod) {
  const i = products.findIndex(x => x.row === prod.row);
  if (i >= 0) products[i] = prod;
  render();
}

async function toggleFlag(p) {
  if (p.status !== 'ok') return;           // already handled; use Undo instead
  p.status = 'flagged';
  render();
  const res = await fetch('/api/flag/' + p.row, { method: 'POST' });
  const data = await res.json();
  upsert(data.product);
}

async function nextCandidate(row) {
  const p = products.find(x => x.row === row);
  const res = await fetch('/api/choose/' + row, {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({ candidate_idx: (p.candidate_idx || 0) + 1 })
  });
  if (res.ok) upsert((await res.json()).product);
}

async function manualUrl(row) {
  const url = document.getElementById('manual-' + row).value.trim();
  if (!url) return;
  const res = await fetch('/api/choose/' + row, {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({ url })
  });
  if (res.ok) upsert((await res.json()).product);
  else alert('URL must start with http:// or https://');
}

async function unflag(row) {
  const res = await fetch('/api/unflag/' + row, { method: 'POST' });
  if (res.ok) upsert((await res.json()).product);
}

function doExport() {
  const mode = document.getElementById('copyOriginal').checked ? 'original' : 'blank';
  window.location = '/api/export?fill_unflagged=' + mode;
}
</script>
</body>
</html>"""


@app.get("/", response_class=HTMLResponse)
def index():
    return INDEX_HTML


if __name__ == "__main__":
    import os
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=int(os.environ.get("PORT", 8000)))
