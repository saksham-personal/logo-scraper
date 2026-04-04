"""
Interactive Extraction Engine — Patchright-based Google Images scraper.
Opens browser, injects a selection overlay, lets the user click images to select them.
Processes multiple queries sequentially in the same browser window.
"""

import json
import os
import random
import time
import urllib.parse
from patchright.sync_api import sync_playwright

PROFILE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".browser_profile")
OUTPUT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "selections.json")

JS_OVERLAY = r"""
(function() {
    console.log('[SCRAPER] Overlay injecting...');
    const QUERY = '__QUERY__';
    const QUERY_NUM = __QUERY_NUM__;
    const TOTAL_QUERIES = __TOTAL_QUERIES__;
    const ENABLE_PREV = __ENABLE_PREV__;
    const ENABLE_NEXT = __ENABLE_NEXT__;
    
    const existingRaw = `__EXISTING_SELECTIONS__`;
    window.__scraperSelections = [];
    try { window.__scraperSelections = JSON.parse(existingRaw); } catch(e) {}
    window.__scraperAction = null;

    const old = document.getElementById('scraper-panel');
    if (old) old.remove();

    const panel = document.createElement('div');
    panel.id = 'scraper-panel';
    panel.innerHTML = `
        <div style="position:fixed;top:15px;right:15px;
            background:rgba(4, 30, 66, 0.85);color:#fff;backdrop-filter:blur(12px);-webkit-backdrop-filter:blur(12px);
            padding:15px 20px;display:flex;flex-direction:column;gap:12px;
            z-index:2147483647;font-family:system-ui,-apple-system,sans-serif;
            box-shadow:0 8px 32px rgba(0,0,0,0.4);border:1px solid rgba(255,255,255,0.1);
            border-radius:14px;min-width:260px;">
            <div style="font-size:15px;font-weight:700;letter-spacing:0.3px;color:#fff;">
                ${QUERY}
                <span style="opacity:0.6;font-size:12px;font-weight:400;margin-left:5px">(${QUERY_NUM}/${TOTAL_QUERIES})</span>
            </div>
            
            <label style="font-size:13px;display:flex;align-items:center;gap:8px;cursor:pointer;user-select:none;">
                <input type="checkbox" id="sp-edit-image" checked style="cursor:pointer;width:16px;height:16px;accent-color:#936946;"> 
                <span>Remove Bkg and Crop</span>
            </label>
            
            <div style="background:rgba(255,255,255,0.08);border-radius:8px;padding:8px;text-align:center;">
                <span id="sp-count" style="font-size:14px;font-weight:600;color:#ccc;">0 selected</span>
            </div>
            
            <div style="display:flex;gap:8px;margin-top:2px">
                <button id="sp-prev" ${ENABLE_PREV ? '' : 'disabled'} style="background:rgba(255,255,255,0.15);color:${ENABLE_PREV ? '#f5f5f5' : '#666'};border:none;padding:8px;border-radius:8px;cursor:${ENABLE_PREV ? 'pointer' : 'not-allowed'};flex:1;font-weight:600;transition:0.2s">&#8592; Prev</button>
                <button id="sp-next" ${ENABLE_NEXT ? '' : 'disabled'} style="background:rgba(255,255,255,0.15);color:${ENABLE_NEXT ? '#f5f5f5' : '#666'};border:none;padding:8px;border-radius:8px;cursor:${ENABLE_NEXT ? 'pointer' : 'not-allowed'};flex:1;font-weight:600;transition:0.2s">Next &#8594;</button>
            </div>
            <button id="sp-done" style="background:linear-gradient(135deg, rgb(183,85,48), rgb(147,105,70));color:#fff;border:none;
                padding:12px;border-radius:8px;cursor:pointer;font-size:14px;
                text-shadow: 0 1px 2px rgba(0,0,0,0.3);
                font-weight:700;letter-spacing:0.5px;transition:0.2s;
                box-shadow:0 4px 15px rgba(147,105,70,0.5);margin-top:4px;">
                FINISH ALL
            </button>
        </div>
    `;
    document.body.appendChild(panel);

    // Dynamic selection styling
    const cssStyle = document.createElement('style');
    cssStyle.textContent = `
        .scraper-selected-link {
            position: relative !important;
            transition: all 0.2s;
            transform: scale(0.96);
        }
        .scraper-selected-link::after {
            content: '';
            position: absolute;
            top: 0; left: 0; right: 0; bottom: 0;
            background: rgba(76, 175, 80, 0.2) !important;
            border: 6px solid #4CAF50 !important;
            border-radius: 8px;
            pointer-events: none;
            z-index: 99999;
            box-shadow: inset 0 0 15px rgba(0,0,0,0.3);
        }
    `;
    document.head.appendChild(cssStyle);

    const updateCount = () => {
        const count = window.__scraperSelections.length;
        const countSpan = document.getElementById('sp-count');
        countSpan.textContent = count + ' selected';
        countSpan.style.color = count > 0 ? '#4CAF50' : '#ccc';
    };
    updateCount();

    const setAction = (act) => {
        document.getElementById('sp-prev').disabled = true;
        document.getElementById('sp-next').disabled = true;
        document.getElementById('sp-done').textContent = 'Processing...';
        window.__scraperAction = act;
    };
    document.getElementById('sp-prev').addEventListener('click', () => setAction('prev'));
    document.getElementById('sp-next').addEventListener('click', () => setAction('next'));
    document.getElementById('sp-done').addEventListener('click', () => setAction('done'));
    
    const tooltip = document.createElement('div');
    tooltip.id = 'scraper-tooltip';
    tooltip.style.cssText = `
        position:fixed;display:none;background:rgba(0,0,0,0.9);color:#fff;
        padding:8px 12px;border-radius:8px;font-size:11px;z-index:2147483646;
        max-width:400px;word-break:break-all;pointer-events:none;
        font-family:monospace;line-height:1.5;box-shadow:0 4px 16px rgba(0,0,0,0.5);
        backdrop-filter:blur(4px);
    `;
    document.body.appendChild(tooltip);

        function parseImageInfo(link) {
        const href = link.getAttribute('href') || '';
        let info = { url: '', w: '?', h: '?', source: '' };
        try {
            if (href.includes('imgurl=')) {
                const qIndex = href.indexOf('?');
                if (qIndex !== -1) {
                    const params = new URLSearchParams(href.substring(qIndex + 1));
                    info.url = params.get('imgurl') || '';
                    info.w = params.get('w') || params.get('imgw') || '?';
                    info.h = params.get('h') || params.get('imgh') || '?';
                    info.source = params.get('imgrefurl') || '';
                }
            }
            if (!info.url) {
                let dataEl = link.querySelector('div[jsdata]') || link;
                let jsdata = dataEl.getAttribute('jsdata');
                if (jsdata) {
                    let id = jsdata.split(';')[1];
                    if (id) {
                        let scripts = document.querySelectorAll('script');
                        for (let i=0; i<scripts.length; i++) {
                            let text = scripts[i].textContent;
                            let idx = text.indexOf('"' + id + '"');
                            if (idx > -1) {
                                let match = text.substring(idx).match(/\["([^"]+)"\,\d+\,\d+\]\,\["([^"]+)"\,(\d+)\,(\d+)\]/);
                                if (!match) match = text.substring(idx).match(/\["([^"]+)"\,\d+\,\d+\]\,\["([^"]+)"/);
                                if (match) {
                                    info.url = match[2].replace(/\\u003d/g, '=').replace(/\\u0026/g, '&').replace(/\\x3d/g, '=').replace(/\\x26/g, '&');
                                    info.w = match[3] || '?';
                                    info.h = match[4] || '?';
                                    info.source = link.getAttribute('href') || '';
                                    break;
                                }
                            }
                        }
                    }
                }
            }
            if (!info.url && href) info.url = href;
            if (!info.url) info.url = '(unknown)';
        } catch(e) {}
        return info;
    }
    // Interval to attach listeners continuously to newly loaded images
    setInterval(() => {
        let links = document.querySelectorAll('#rso h3 a, div[role="main"] h3 a');
        links.forEach(link => {
            if (link.dataset.scraperBound) return;
            link.dataset.scraperBound = 'true';
            
            // Hover tooltips
            link.addEventListener('mouseenter', (e) => {
                tooltip.style.display = 'block';
                const info = parseImageInfo(link);
                if (info.url) {
                    let domain = '';
                    try { domain = new URL(info.source || info.url).hostname; } catch(err) {}
                    tooltip.innerHTML = `
                        <div style="color:#4CAF50;font-weight:bold;margin-bottom:4px;font-size:12px">${info.w} x ${info.h} px</div>
                        <div style="opacity:0.8">${domain}</div>
                        <div style="margin-top:6px;opacity:0.5;font-size:10px">${info.url.substring(0, 100)}${info.url.length > 100 ? '...' : ''}</div>
                    `;
                }
            });
            
            link.addEventListener('mousemove', (e) => {
                tooltip.style.left = (e.clientX + 15) + 'px';
                tooltip.style.top = (e.clientY + 15) + 'px';
            });
            
            link.addEventListener('mouseleave', () => {
                tooltip.style.display = 'none';
            });
            
            // Selection clicks
            link.addEventListener('click', (e) => {
                // Let native Google side-panel clicks pass completely through

                const isSelected = link.dataset.scraperSelected === 'true';
                if (isSelected) {
                    link.dataset.scraperSelected = 'false';
                    link.classList.remove('scraper-selected-link');
                    const href = link.getAttribute('href') || '';
                    window.__scraperSelections = window.__scraperSelections.filter(s => s.href !== href);
                } else {
                    link.dataset.scraperSelected = 'true';
                    link.classList.add('scraper-selected-link');

                    const href = link.getAttribute('href') || '';
                    const img = link.querySelector('img');
                    const thumbSrc = img ? (img.getAttribute('src') || '') : '';
                    let imgInfo = parseImageInfo(link);
                    let highResUrl = imgInfo.url && imgInfo.url !== '(unknown)' ? imgInfo.url : '';
                    const editCb = document.getElementById('sp-edit-image');
                    
                    let dataEl = link.querySelector('div[jsdata]') || link;
                    let jsdata = dataEl.getAttribute('jsdata') || '';
                    let jsid = jsdata ? jsdata.split(';')[1] : null;
                    
                    window.__scraperSelections.push({
                        jsid: jsid,
                        thumbSrc: thumbSrc,
                        highResUrl: highResUrl,
                        href: href,
                        editImage: editCb ? editCb.checked : true
                    });
                }
                updateCount();
            }, true); // use capture phase so Google cannot stop us
        });
    }, 500);

    // Rehydrate
    function restoreHighlights() {
        const links = document.querySelectorAll('#rso h3 a, div[role="main"] h3 a');
        links.forEach(link => {
            const href = link.getAttribute('href') || '';
            let dataEl = link.querySelector('div[jsdata]') || link;
            let jsdata = dataEl.getAttribute('jsdata') || '';
            let jsid = jsdata ? jsdata.split(';')[1] : null;

            let isMatch = false;
            if (jsid) {
                isMatch = window.__scraperSelections.some(s => s.jsid === jsid);
            }
            if (!isMatch && href && href !== '#' && !href.startsWith('javascript:')) {
                isMatch = window.__scraperSelections.some(s => s.href === href);
            }

            if (!link.dataset.scraperSelected && isMatch) {
                link.dataset.scraperSelected = 'true';
                link.classList.add('scraper-selected-link');
            }
        });
        updateCount();
    }
    
    // Instead of MutationObserver which causes infinite loops when textContent is modified, 
    // run rehydration safely via interval
    setInterval(restoreHighlights, 500);
    restoreHighlights();

})();
"""


def interactive_scrape(queries, suffix="logo"):
    all_selections = {}

    with sync_playwright() as p:
        print("[INFO] Launching Chromium browser...", flush=True)
        context = p.chromium.launch_persistent_context(
            user_data_dir=PROFILE_DIR,
            headless=False,
            viewport={"width": 1400, "height": 900},
            locale="en-US",
            timezone_id="America/New_York",
        )
        print(f"[INFO] Browser ready. Processing {len(queries)} queries...", flush=True)
        page = context.new_page()
        idx = 0
        while idx < len(queries):
            query = queries[idx]
            clean_q = query.strip()
            search_query = f"{clean_q} {suffix}".strip()
            url = f"https://www.google.com/search?udm=2&q={urllib.parse.quote(search_query)}"

            print(f"[DEBUG] Navigating to Google Images for: '{query.strip()}'", flush=True)
            page.goto(url, wait_until="domcontentloaded")

            # Load previously saved selections for this query to rehydrate UI
            existing_sels = all_selections.get(query.strip(), [])
            existing_json = json.dumps(existing_sels)

            js = (
                JS_OVERLAY
                .replace("__QUERY__", search_query.replace("'", "\\'"))
                .replace("__QUERY_NUM__", str(idx + 1))
                .replace("__TOTAL_QUERIES__", str(len(queries)))
                .replace("__EXISTING_SELECTIONS__", existing_json.replace("\\", "\\\\").replace("'", "\\'").replace('`', '\\`'))
                .replace("__ENABLE_PREV__", "true" if idx > 0 else "false")
                .replace("__ENABLE_NEXT__", "true" if idx < len(queries) - 1 else "false")
            )
            try:
                page.evaluate(js)
            except Exception as e:
                print(f"[ERROR] JS overlay injection failed: {e}", flush=True)
                break

            print(f"[INFO] '{search_query}' — overlay active, awaiting selection...", flush=True)

            action = None
            start_wait = time.time()
            wait_timeout = 600
            while not action:
                try:
                    time.sleep(0.2)
                    if time.time() - start_wait > wait_timeout:
                        print(f"[ERROR] Wait timeout reached after {wait_timeout}s. Auto-saving.", flush=True)
                        action = "done"
                        break
                    action = page.evaluate("() => window.__scraperAction")
                except Exception:
                    print(f"[ERROR] Browser closed unexpectedly.", flush=True)
                    action = "closed"
                    break

            # Read selections from UI before navigating
            try:
                selections = page.evaluate('() => window.__scraperSelections')
                if not selections: selections = []
            except Exception:
                selections = []

            all_selections[query.strip()] = selections
            print(f"[INFO] Query '{query.strip()}': {len(selections)} image(s) captured.", flush=True)

            # Dump temporary state
            try:
                with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
                    json.dump(all_selections, f, indent=2)
            except:
                pass

            if action == "prev":
                idx -= 1
            elif action == "next":
                idx += 1
            elif action in ("done", "closed"):
                break

        try:
            context.close()
        except Exception:
            pass

    return all_selections


if __name__ == "__main__":
    import sys
    import json

    if len(sys.argv) < 2:
        print("Usage: scraper.py 'Query1\\nQuery2' [suffix]")
        sys.exit(1)

    raw = sys.argv[1]
    queries = [q.strip() for q in raw.split("\n") if q.strip()]

    suffix = sys.argv[2] if len(sys.argv) > 2 else "logo"

    print(f"[INFO] Starting interactive scrape for {len(queries)} queries with suffix: '{suffix}'", flush=True)
    results = interactive_scrape(queries, suffix)

    # Save to JSON file
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(results, f, indent=2)

    print(f"[INFO] Selections saved to {OUTPUT_FILE}", flush=True)
