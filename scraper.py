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

JS_OVERLAY = """
(function() {
    console.log('[SCRAPER] Overlay injecting...');
    const QUERY = '__QUERY__';
    const QUERY_NUM = __QUERY_NUM__;
    const TOTAL_QUERIES = __TOTAL_QUERIES__;

    // Remove old panel if re-injected
    const old = document.getElementById('scraper-panel');
    if (old) old.remove();

    // Reset state
    window.__scraperDone = false;
    window.__scraperSelections = [];

    // --- Floating Panel (top-right) ---
    const panel = document.createElement('div');
    panel.id = 'scraper-panel';
    panel.innerHTML = `
        <div style="position:fixed;top:10px;right:10px;
            background:linear-gradient(135deg,#1a1a2e,#16213e);color:#fff;
            padding:12px 18px;display:flex;flex-direction:column;gap:8px;
            z-index:2147483647;font-family:system-ui,-apple-system,sans-serif;
            box-shadow:0 4px 24px rgba(0,0,0,0.5);border:2px solid #4CAF50;
            border-radius:12px;min-width:220px">
            <div style="font-size:14px;font-weight:700;letter-spacing:0.3px">
                ${QUERY}
                <span style="opacity:0.5;font-size:11px;font-weight:400">(${QUERY_NUM}/${TOTAL_QUERIES})</span>
            </div>
            <div style="font-size:11px;opacity:0.6">Click images to select</div>
            <div style="display:flex;align-items:center;gap:10px;margin-top:4px">
                <span id="sp-count" style="font-size:13px;background:rgba(76,175,80,0.25);
                    border:1px solid #4CAF50;padding:4px 12px;border-radius:20px;
                    font-weight:600;flex:1;text-align:center">0 selected</span>
                <button id="sp-done" style="background:#4CAF50;color:#fff;border:none;
                    padding:8px 20px;border-radius:6px;cursor:pointer;font-size:13px;
                    font-weight:700;letter-spacing:0.5px;transition:all 0.2s;
                    box-shadow:0 2px 8px rgba(76,175,80,0.4);white-space:nowrap">
                    DONE &#10003;
                </button>
            </div>
        </div>
    `;
    document.body.appendChild(panel);

    // --- Hover effect on done button ---
    const doneBtn = document.getElementById('sp-done');
    doneBtn.addEventListener('mouseenter', () => {
        doneBtn.style.background = '#45a049';
        doneBtn.style.transform = 'scale(1.05)';
    });
    doneBtn.addEventListener('mouseleave', () => {
        doneBtn.style.background = '#4CAF50';
        doneBtn.style.transform = 'scale(1)';
    });

    // --- Hover tooltip for image info ---
    const tooltip = document.createElement('div');
    tooltip.id = 'scraper-tooltip';
    tooltip.style.cssText = `
        position:fixed;display:none;background:rgba(0,0,0,0.9);color:#fff;
        padding:8px 12px;border-radius:8px;font-size:11px;z-index:2147483646;
        max-width:400px;word-break:break-all;pointer-events:none;
        font-family:monospace;line-height:1.5;box-shadow:0 2px 12px rgba(0,0,0,0.5);
    `;
    document.body.appendChild(tooltip);

    function parseImageInfo(link) {
        const href = link.getAttribute('href') || '';
        let info = {};
        try {
            if (href.includes('imgurl=')) {
                const qIndex = href.indexOf('?');
                if (qIndex !== -1) {
                    const params = new URLSearchParams(href.substring(qIndex + 1));
                    info.url = params.get('imgurl') || '(unknown)';
                    info.w = params.get('w') || params.get('imgw') || '?';
                    info.h = params.get('h') || params.get('imgh') || '?';
                    info.source = params.get('imgrefurl') || '';
                }
            }
        } catch(e) {}
        return info;
    }

    // --- Attach click handlers to image results ---
    function attachListeners() {
        const links = document.querySelectorAll('#rso h3 a, div[role="main"] h3 a');

        links.forEach(link => {
            if (link.dataset.scraperBound) return;
            link.dataset.scraperBound = 'true';

            // Hover tooltip
            link.addEventListener('mouseenter', function(e) {
                const info = parseImageInfo(this);
                if (info.url) {
                    let domain = '';
                    try { domain = new URL(info.source || info.url).hostname; } catch(e) {}
                    tooltip.innerHTML = `
                        <div style="color:#4CAF50;font-weight:bold;margin-bottom:4px">${info.w} x ${info.h} px</div>
                        <div style="opacity:0.7">${domain}</div>
                        <div style="margin-top:4px;opacity:0.5;font-size:10px">${info.url.substring(0, 120)}${info.url.length > 120 ? '...' : ''}</div>
                    `;
                    tooltip.style.display = 'block';
                }
            });
            link.addEventListener('mousemove', function(e) {
                tooltip.style.left = (e.clientX + 15) + 'px';
                tooltip.style.top = (e.clientY + 15) + 'px';
            });
            link.addEventListener('mouseleave', function() {
                tooltip.style.display = 'none';
            });

            // Prevent Google's default click (opening side panel)
            link.addEventListener('mousedown', (e) => {
                e.stopImmediatePropagation();
            }, true);

            link.addEventListener('click', function(e) {
                e.preventDefault();
                e.stopPropagation();
                e.stopImmediatePropagation();

                const isSelected = this.dataset.scraperSelected === 'true';

                if (isSelected) {
                    // Deselect
                    this.dataset.scraperSelected = 'false';
                    this.style.outline = '';
                    this.style.outlineOffset = '';
                    this.style.borderRadius = '';
                    this.style.boxShadow = '';
                    const href = this.getAttribute('href') || '';
                    window.__scraperSelections = window.__scraperSelections.filter(
                        s => s.href !== href
                    );
                } else {
                    // Select
                    this.dataset.scraperSelected = 'true';
                    this.style.outline = '4px solid #4CAF50';
                    this.style.outlineOffset = '3px';
                    this.style.borderRadius = '8px';
                    this.style.boxShadow = '0 0 12px rgba(76,175,80,0.5)';

                    const href = this.getAttribute('href') || '';
                    const img = this.querySelector('img');
                    const thumbSrc = img ? (img.getAttribute('src') || '') : '';

                    let highResUrl = '';
                    try {
                        if (href.includes('imgurl=')) {
                            const qIndex = href.indexOf('?');
                            if (qIndex !== -1) {
                                const params = new URLSearchParams(href.substring(qIndex + 1));
                                highResUrl = params.get('imgurl') || '';
                            }
                        }
                    } catch(err) {
                        console.log('URL parse error:', err);
                    }

                    window.__scraperSelections.push({
                        thumbSrc: thumbSrc,
                        highResUrl: highResUrl,
                        href: href
                    });
                }

                // Update counter
                const count = window.__scraperSelections.length;
                document.getElementById('sp-count').textContent = count + ' selected';
                document.getElementById('sp-count').style.background =
                    count > 0 ? 'rgba(76,175,80,0.4)' : 'rgba(76,175,80,0.25)';

            }, true);  // capture phase
        });
    }

    // Self-activating: use MutationObserver to attach as soon as links appear
    attachListeners();
    const observer = new MutationObserver(() => { attachListeners(); });
    observer.observe(document.body, { childList: true, subtree: true });
    // Also periodic fallback
    window.__scraperInterval = setInterval(attachListeners, 2000);

    // --- Done button ---
    doneBtn.addEventListener('click', () => {
        console.log('[SCRAPER] DONE clicked! Selections: ' + window.__scraperSelections.length);
        clearInterval(window.__scraperInterval);
        window.__scraperDone = true;
        doneBtn.textContent = 'SAVED!';
        doneBtn.style.background = '#888';
    });

    console.log('[SCRAPER] Overlay ready. Found ' + document.querySelectorAll('#rso h3 a, div[role="main"] h3 a').length + ' image links.');
})();
"""


def interactive_scrape(queries):
    """
    Open browser for each query, let user select images interactively.
    Returns dict: {query: [{"thumbSrc": ..., "highResUrl": ...}, ...]}
    """
    all_selections = {}

    with sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            user_data_dir=PROFILE_DIR,
            headless=False,
            viewport={"width": 1400, "height": 900},
            locale="en-US",
            timezone_id="America/New_York",
        )
        page = context.new_page()

        for idx, query in enumerate(queries):
            search_query = f"{query.strip()} logo"
            url = f"https://www.google.com/search?udm=2&q={urllib.parse.quote(search_query)}"

            # Navigate — don't wait for full load
            page.goto(url, wait_until="domcontentloaded")

            # Inject overlay immediately — MutationObserver inside JS
            # will auto-attach click handlers as image links appear
            js = (
                JS_OVERLAY
                .replace("__QUERY__", search_query.replace("'", "\\'"))
                .replace("__QUERY_NUM__", str(idx + 1))
                .replace("__TOTAL_QUERIES__", str(len(queries)))
            )
            try:
                page.evaluate(js)
            except Exception as e:
                print(f"JS injection failed: {e}", flush=True)
                break

            print(f"'{search_query}' ready. Select images, click DONE.", flush=True)

            # Poll for Done click (more reliable than wait_for_function)
            done = False
            while not done:
                try:
                    time.sleep(0.5)
                    done = page.evaluate("() => window.__scraperDone === true")
                except Exception:
                    print(f"Browser closed for '{query.strip()}'. Saving what we have.", flush=True)
                    done = True
                    break

            # Read selections from JS
            try:
                selections = page.evaluate("""() => {
                    return window.__scraperSelections.map(s => ({
                        thumbSrc: s.thumbSrc,
                        highResUrl: s.highResUrl
                    }));
                }""")
            except Exception:
                selections = []

            all_selections[query.strip()] = selections
            print(f"Query '{query.strip()}': {len(selections)} image(s) selected", flush=True)

        try:
            context.close()
        except Exception:
            pass

    return all_selections


if __name__ == "__main__":
    import sys

    if len(sys.argv) < 2:
        print("Usage: python scraper.py \"dettol\\napple\"")
        sys.exit(1)

    raw = sys.argv[1]
    queries = [q.strip() for q in raw.split("\n") if q.strip()]

    print(f"Starting interactive scrape for {len(queries)} queries: {queries}", flush=True)
    results = interactive_scrape(queries)

    # Save to JSON file
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(results, f, indent=2)

    print(f"\nSelections saved to {OUTPUT_FILE}")
