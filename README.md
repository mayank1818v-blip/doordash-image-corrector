# DoorDash Image Corrector

Audit and fix product images in a DoorDash inventory Excel, keyed on **MSID**.

## Run it

Double-click **run.bat** (installs dependencies, opens http://localhost:8000).

Or manually:

```
pip install -r requirements.txt
python main.py
```

## Workflow

1. Drag & drop your DoorDash `.xlsx` onto the page. All products render as image cards (MSID + name + thumbnail, served through a proxy so nothing shows broken).
2. Click any card with a wrong image. The backend instantly searches DuckDuckGo Images (region NZ) for `"[Product Name] New Zealand Supermarket"`, prioritising Woolworths/Countdown, New World, Pak'nSave and other .nz domains, and shows the top result as old vs new.
3. Per flagged card: **↻ Try next** cycles alternative results, **Undo** unflags, and if search finds nothing you can paste a URL manually.
4. Counter in the header shows `X flagged · Y corrected · Z total`.
5. Click **Export Updated Excel** — the original file is preserved exactly and a new **`Right Image Links`** column is appended, filled only for corrected rows. Tick "Copy original link for unflagged rows" to fill every row instead.

## Notes

- Columns are auto-detected: `MSID` (required), product name, and the image-URL column (header keywords + URL sniffing).
- No API keys needed. If DuckDuckGo rate-limits, wait a moment or paste a URL manually.
- State is in-memory: keep the app running until you export.
