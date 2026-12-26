# Chạy #selftest của Yomi-Office trong Chromium headless (Playwright), in các dòng OOSTEST
import sys, asyncio, http.server, threading, functools, os
from playwright.async_api import async_playwright
root = sys.argv[1]; port = int(sys.argv[2]) if len(sys.argv) > 2 else 8831; shot = sys.argv[3] if len(sys.argv) > 3 else None
class Q(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a): pass
    extensions_map = dict(http.server.SimpleHTTPRequestHandler.extensions_map, **{'.js': 'text/javascript', '.wasm': 'application/wasm', '.json': 'application/json'})
srv = http.server.ThreadingHTTPServer(('127.0.0.1', port), functools.partial(Q, directory=root)); threading.Thread(target=srv.serve_forever, daemon=True).start()
async def main():
    async with async_playwright() as p:
        b = await p.chromium.launch(); pg = await b.new_page(viewport={'width': 1440, 'height': 860})
        lines = []; pg.on('console', lambda m: (lines.append(m.text), print(m.text, flush=True)) if m.text.startswith('OOSTEST') else None)
        pg.on('pageerror', lambda e: print('PAGEERROR', e, flush=True))
        await pg.goto(f'http://127.0.0.1:{port}/index.html#selftest')
        for i in range(600):
            await asyncio.sleep(1)
            if any(l.startswith('OOSTEST DONE') for l in lines): break
        if shot: await pg.screenshot(path=shot)
        await b.close()
asyncio.run(main())
